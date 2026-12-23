// Checks the Gmail operations on Gmail itself. `npm test` runs them over a mailbox in
// memory, which shows what this package asks of Gmail, not what Gmail makes of it.
//
//   npm run smoke:gmail -- test@example.com --client ~/Downloads/client_secret_….json
//
// --client is the file Google gives for a client of type "Desktop app".
//
// It signs in through the browser, to that mailbox and no other, and keeps the sign-in
// only until it ends. It sends two emails, both from the mailbox to itself. Everything
// it makes has the run's name on it, and nothing else is changed: at the end its emails
// and drafts go to Trash, and its labels are taken off. Two checks ask what the browser
// shows, as only a person can say. Ctrl+C stops it, and it still clears up.
const assert = require('node:assert/strict');
const {spawn} = require('node:child_process');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const readline = require('node:readline');
const {setTimeout: sleep} = require('node:timers/promises');
const {parseArgs} = require('node:util');

const {createGmailBridge, createGmailSignIn, parseGoogleClient} = require('../dist/index.js');
const {composeMessage} = require('../dist/gmail/compose.js');

/** The run's name, a word of its own in every subject so that Gmail's search finds it. */
const RUN = `smoke${Date.now().toString(36)}`;
const FOLDER = `outlook-bridge ${RUN}`;
const titled = what => `${what} ${RUN} 提单确认 – №1`;

/** How long an email has to come in, and a change to show in Gmail's lists, which can be seconds behind. */
const ARRIVAL_MS = 90_000;
const SETTLE_MS = 20_000;

/** A picture of one dot. */
const DOT = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64');

const stop = new AbortController();
const passed = [];
const failed = [];
const unchecked = [];

function quit(message) {
    console.error(message);
    process.exit(1);
}

function readArgs() {
    const usage = 'npm run smoke:gmail -- test@example.com --client client_secret_….json';
    let args;
    try {
        args = parseArgs({allowPositionals: true, options: {client: {type: 'string'}}});
    } catch (error) {
        quit(`${error.message}\n${usage}`);
    }
    const {positionals: [mailbox, ...rest], values: {client: file}} = args;
    if (!mailbox?.includes('@') || rest.length > 0 || !file) quit(`Name one mailbox and the Google client's file:\n${usage}`);
    try {
        return {mailbox, client: parseGoogleClient(fs.readFileSync(file, 'utf8'), file)};
    } catch (error) {
        return quit(error.message);
    }
}

async function openInBrowser(url) {
    const [command, ...args] = process.platform === 'win32'
        ? ['rundll32', 'url.dll,FileProtocolHandler', url]
        : [process.platform === 'darwin' ? 'open' : 'xdg-open', url];
    await new Promise((resolve, reject) => {
        spawn(command, args, {stdio: 'ignore'}).once('error', reject).once('spawn', resolve);
    }).catch(() => console.log(`No browser would open. Open this page yourself:\n${url}`));
}

/** Whether there is anybody to ask, until a question finds there isn't. */
let attended = true;

/** What the person running this says to a question, or null when nobody does. */
async function ask(question) {
    if (!attended) return null;
    const terminal = readline.createInterface({input: process.stdin, output: process.stdout});
    const answer = await new Promise(resolve => {
        terminal.once('close', () => resolve(null));
        terminal.once('SIGINT', () => {
            stop.abort();
            terminal.close();
        });
        terminal.question(`        ${question} [y/n] `, typed => {
            resolve(/^\s*y/i.test(typed));
            terminal.close();
        });
    });
    attended = answer !== null;
    return answer;
}

/** What `look` gives once it gives anything, asked again until `ms` are up; undefined when it never does. */
async function eventually(look, ms) {
    for (const until = Date.now() + ms; ; await sleep(3_000, undefined, {signal: stop.signal})) {
        const found = await look();
        if (found || Date.now() >= until) return found || undefined;
    }
}

/** Run one check and say how it went. Gives what the check does, for others to go on from; undefined when it failed. */
async function check(what, run) {
    if (stop.signal.aborted) return undefined;
    try {
        const result = await run();
        passed.push(what);
        console.log(`  ok    ${what}`);
        return result;
    } catch (error) {
        if (stop.signal.aborted) return undefined;
        failed.push(what);
        console.log(`  FAIL  ${what}\n        ${String(error.message).replace(/\n/g, '\n        ')}`);
        return undefined;
    }
}

/** Do something that shows in the browser, and check it with whoever is looking. */
async function checkByEye(what, show, question) {
    if (stop.signal.aborted) return;
    let seen = false;
    try {
        await show();
        seen = await ask(question);
    } catch (error) {
        await check(what, () => Promise.reject(error));
        return;
    }
    if (stop.signal.aborted) return;
    if (seen === null) {
        unchecked.push(what);
        console.log(`\n  --    ${what}: nobody answered`);
        return;
    }
    await check(what, async () => assert.ok(seen, 'It did not show.'));
}

const headerOf = (part, name) => part.headers?.find(h => h.name.toLowerCase() === name.toLowerCase())?.value ?? '';
const partsOf = part => [part, ...(part.parts ?? []).flatMap(partsOf)];

async function runChecks({mailbox, bridge, gmail, dir}) {
    /** The email with this subject, once it is in the Inbox. */
    async function arrived(subject) {
        const email = await eventually(async () =>
            (await bridge.readInboxEmails(mailbox, {
                daysBack: 1,
                limit: 25
            })).find(e => e.subject === subject), ARRIVAL_MS);
        assert.ok(email, `"${subject}" had not come in after ${ARRIVAL_MS / 1000} seconds.`);
        return email;
    }

    const draftOf = (id, format) => gmail(`drafts/${encodeURIComponent(id)}?format=${format}`).then(draft => draft.message);
    /** Whether Drafts comes to have this draft in it, or with `gone`, to have it no more. */
    const inDrafts = (id, {gone = false} = {}) => eventually(async () =>
        (await bridge.listOutlookDrafts(mailbox)).drafts.some(d => d.entryId === id) !== gone, SETTLE_MS);
    const threadOf = async email => (await gmail(`messages/${email.entryId}?format=minimal`)).threadId;

    console.log('\nSending and replying');
    const first = titled('Sent');
    const file = path.join(dir, '报价, Q4 (1).csv');
    fs.writeFileSync(file, Array.from({length: 12_000}, (_, i) => `${i},询价,${i * 7}`).join('\r\n'));
    const email = await check('an email is sent, and comes in', async () => {
        const {draftEntryId} = await bridge.sendOutlookEmail({
            emailAccount: mailbox,
            to: mailbox,
            subject: first,
            htmlBody: '<p>Rate: <b>$900</b> &amp; fuel</p><p>王芳</p>',
            attachments: [file],
            sendImmediately: true,
        });
        assert.equal(draftEntryId, '');
        const received = await arrived(first);
        assert.equal(received.senderEmail.toLowerCase(), mailbox.toLowerCase());
        return received;
    });
    if (email) await check('its text and its attachment come in whole', async () => {
        const {body, attachmentNames} = await bridge.readEmailBody(email);
        assert.ok(body.includes('Rate: $900 & fuel\n\n王芳'), `Its text came in as ${JSON.stringify(body)}`);
        assert.deepEqual(attachmentNames, [path.basename(file)]);
        const saved = await bridge.saveEmailAttachment(email, path.basename(file), {destDir: path.join(dir, 'saved')});
        assert.ok(fs.readFileSync(saved.path).equals(fs.readFileSync(file)), 'Its attachment came in changed.');
    });

    const reply = email && await check('a reply is drafted in the thread of the email it answers', async () => {
        const drafted = await bridge.replyOutlookEmail({
            emailAccount: mailbox,
            entryId: email.entryId,
            storeId: email.storeId,
            htmlBody: '<p>Received, thank you.</p>',
            openDraftWindow: false,
        });
        assert.deepEqual([drafted.to.toLowerCase(), drafted.subject], [mailbox.toLowerCase(), `RE: ${first}`]);
        assert.ok(await inDrafts(drafted.draftEntryId), 'It is not in Drafts under the id it was given.');
        const draft = await draftOf(drafted.draftEntryId, 'metadata');
        const original = await gmail(`messages/${email.entryId}?format=metadata`);
        assert.equal(draft.threadId, original.threadId, 'Gmail put it in a thread of its own.');
        assert.equal(headerOf(draft.payload, 'In-Reply-To'), headerOf(original.payload, 'Message-ID'));
        return drafted;
    });

    if (reply) await check('that draft is sent by its id, only once, and comes in in the same thread', async () => {
        assert.deepEqual(await bridge.sendDrafts(mailbox, [reply.draftEntryId]), {sent: 1, failed: []});
        const again = await bridge.sendDrafts(mailbox, [reply.draftEntryId]);
        assert.deepEqual([again.sent, again.failed.length], [0, 1], 'The same draft could be sent again.');
        assert.equal(await threadOf(await arrived(`RE: ${first}`)), await threadOf(email), 'It came in in another thread.');
    });

    await check('a reply takes the original’s picture with it, and its draft can be deleted', async () => {
        // Put in the mailbox, not sent, and the reply isn't either: `.invalid` is no one's address.
        const subject = titled('Picture');
        const raw = composeMessage({
            from: '"Smoke test" <smoke@mail.invalid>',
            to: [mailbox],
            cc: [],
            bcc: [],
            subject,
            html: '<html><body><p>See <img src="cid:dot@smoke"></p></body></html>',
            inline: [{fileName: 'dot.png', mimeType: 'image/png', bytes: DOT, contentId: 'dot@smoke'}],
        });
        await gmail('messages', {method: 'POST', body: {raw: raw.toString('base64url'), labelIds: ['INBOX']}});
        const original = await arrived(subject);
        const {to, draftEntryId} = await bridge.replyOutlookEmail({
            emailAccount: mailbox,
            entryId: original.entryId,
            storeId: original.storeId,
            htmlBody: '<p>Noted.</p>',
            openDraftWindow: false,
        });
        assert.equal(to, 'smoke@mail.invalid');
        const parts = partsOf((await draftOf(draftEntryId, 'full')).payload);
        const html = Buffer.from(parts.find(p => p.mimeType === 'text/html')?.body.data ?? '', 'base64url').toString();
        assert.ok(html.includes('Noted.') && html.includes('cid:dot@smoke'), 'The original is not quoted below the reply.');
        assert.ok(parts.some(p => p.mimeType === 'image/png' && headerOf(p, 'Content-ID') === '<dot@smoke>'),
            'The picture is not in the draft.');
        assert.deepEqual(await bridge.deleteOutlookDrafts(mailbox, [draftEntryId]), {deleted: 1, failed: []});
        assert.ok(await inDrafts(draftEntryId, {gone: true}), 'It is still in Drafts.');
    });

    if (email) {
        console.log('\nFiling');
        /** File the email, and say which labels Gmail then has on it, by name. */
        const moveTo = async folder => {
            const {moved, failed: refused, folderCreated, folderPath} =
                await bridge.moveOutlookEmails(mailbox, [email.entryId], folder, {createIfMissing: true});
            assert.deepEqual([moved, refused], [1, []]);
            const names = new Map((await gmail('labels')).labels.map(({id, name}) => [id, name]));
            const {labelIds = []} = await gmail(`messages/${email.entryId}?format=minimal`);
            const labels = labelIds.map(id => names.get(id)).filter(name => name === 'INBOX' || name?.includes(RUN));
            return {labels, folderCreated, folderPath};
        };
        await check('an email is filed in a folder made for it beside the Inbox, and read there', async () => {
            const {labels, folderCreated, folderPath} = await moveTo(`\\\\${mailbox}\\${FOLDER}`);
            assert.deepEqual([labels, folderCreated], [[FOLDER], true]);
            const there = await eventually(async () =>
                (await bridge.readInboxEmails(mailbox, {
                    folder: folderPath,
                    daysBack: 1
                })).find(e => e.entryId === email.entryId), SETTLE_MS);
            assert.ok(there, 'It is not listed there.');
        });
        await check('in a folder made two deep inside the Inbox', async () => {
            const {labels, folderCreated} = await moveTo(`Inbox\\${FOLDER}\\Deeper`);
            assert.deepEqual([labels, folderCreated], [[`INBOX/${FOLDER}/Deeper`], true]);
        });
        await check('and back in the Inbox', async () => assert.deepEqual((await moveTo('Inbox')).labels, ['INBOX']));
    }

    console.log('\nIn the browser');
    const review = titled('To review');
    await checkByEye('a draft to review opens in Gmail', () => bridge.sendOutlookEmail({
        emailAccount: mailbox,
        to: mailbox,
        subject: review,
        htmlBody: '<p>There is no need to send this.</p>',
    }), `Is the draft "${review}" open in Gmail, ready to edit?`);
    if (email) await checkByEye('an email opens in Gmail', () => bridge.openOutlookEmail(email), `Is the email "${first}" open in Gmail?`);

    if (email) {
        console.log('\nDeleting');
        await check('received mail goes to Trash, and only when that is allowed', async () => {
            const outcome = async options => (await bridge.deleteOutlookEmails(mailbox, [email.entryId], options)).items[0].status;
            assert.equal(await outcome(), 'refused');
            assert.equal(await outcome({allowProtected: true}), 'deleted');
            assert.ok((await gmail(`messages/${email.entryId}?format=minimal`)).labelIds.includes('TRASH'), 'It is not in Trash.');
        });
    }
}

/** Put what this run made in Trash, and take its labels off. */
async function clearUp({mailbox, bridge, gmail}) {
    const {drafts} = await bridge.listOutlookDrafts(mailbox, {limit: 1_000, previewChars: 0});
    const ownDrafts = drafts.filter(d => d.subject.includes(RUN)).map(d => d.entryId);
    const binned = await bridge.deleteOutlookDrafts(mailbox, ownDrafts);
    // Found by the run's name, as one that came in late was never seen above.
    const {messages = []} = await gmail(`messages?q=${RUN}&maxResults=100`);
    const deleted = await bridge.deleteOutlookEmails(mailbox, messages.map(m => m.id), {allowProtected: true});
    const own = (await gmail('labels')).labels.filter(l => l.type !== 'system' && l.name.includes(FOLDER));
    // The deepest first: a label may not go while others sit in it.
    for (const {id} of own.sort((a, b) => b.name.length - a.name.length)) await gmail(`labels/${id}`, {method: 'DELETE'});
    const left = binned.failed.length + deleted.failed;
    if (left > 0) throw new Error(`${left} of its emails would not go to Trash.`);
    const count = (n, what) => `${n} ${what}${n === 1 ? '' : 's'}`;
    console.log(`\nCleared up: ${count(binned.deleted + deleted.deleted, 'email')} in Trash, drafts included, and ${count(own.length, 'label')} removed.`);
}

async function main() {
    const {mailbox, client} = readArgs();
    // A failure, until it has got to its end.
    process.exitCode = 1;
    const signIns = new Map();
    const google = createGmailSignIn({
        appName: 'the outlook-bridge smoke test',
        client: () => client,
        store: {
            load: () => [...signIns.values()],
            save: record => void signIns.set(record.email.toLowerCase(), record),
            remove: address => void signIns.delete(address.toLowerCase()),
        },
        open: openInBrowser,
    });
    process.once('SIGINT', () => {
        stop.abort();
        google.cancelSignIn();
    });

    console.log(`This sends two emails from ${mailbox} to itself, and files, drafts and deletes a few more it makes there.`);
    console.log(`All of them have ${RUN} in the subject. Sign in to ${mailbox} in the browser window that opens.`);
    await google.signIn(mailbox);

    /** Gmail's own answer, for what the bridge doesn't say: an email's thread, labels and headers. */
    const gmail = async (route, {method = 'GET', body} = {}) => {
        const response = await fetch(`https://gmail.googleapis.com/gmail/v1/users/me/${route}`, {
            method,
            headers: {
                Authorization: `Bearer ${await google.accessToken(mailbox)}`,
                ...(body ? {'Content-Type': 'application/json'} : {}),
            },
            body: body && JSON.stringify(body),
        });
        const text = await response.text();
        if (!response.ok) throw new Error(`Gmail answered ${response.status} to ${method} ${route}: ${text}`);
        return text ? JSON.parse(text) : {};
    };
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'gmail-smoke-'));
    let cleared = true;
    try {
        await runChecks({mailbox, bridge: createGmailBridge(google, {signal: stop.signal}), gmail, dir});
    } finally {
        fs.rmSync(dir, {recursive: true, force: true});
        try {
            await clearUp({mailbox, bridge: createGmailBridge(google), gmail});
        } catch (error) {
            cleared = false;
            console.log(`\nIt couldn't clear up: ${error.message}`);
            console.log(`Search Gmail for ${RUN}, and look for labels with that in their names.`);
        }
    }

    const counts = [`${passed.length} passed`, `${failed.length} failed`, ...(unchecked.length ? [`${unchecked.length} not checked`] : [])];
    console.log(`\n${stop.signal.aborted ? 'Stopped: ' : ''}${counts.join(', ')}.`);
    for (const what of failed) console.log(`  - ${what}`);
    // The questions leave it open, which would keep a run with its input piped in from ending.
    process.stdin.destroy();
    process.exitCode = failed.length === 0 && cleared && !stop.signal.aborted ? 0 : 1;
}

main().catch(error => quit(error.message));
