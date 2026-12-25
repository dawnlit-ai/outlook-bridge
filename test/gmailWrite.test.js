// What the Gmail backend changes in a mailbox, over one in memory: nothing here reaches Google.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const timers = require('node:timers/promises');

const {composeMessage, encodeAddress, encodeHeader} = require('../dist/gmail/compose.js');
const {header} = require('../dist/gmail/message.js');
const {gmailBridge, tempDir} = require('./support.js');

const b64 = text => Buffer.from(text).toString('base64url');
const part = (mimeType, text) => ({mimeType, filename: '', headers: [], body: {data: b64(text)}});
const MODIFIABLE = new Set(['UNREAD', 'INBOX', 'SPAM', 'TRASH', 'STARRED']);

let nextId = 0;

function mail({subject = 'Hello', labels = ['INBOX'], headers = {}, text = 'Hi', html, parts = [], age = 1}) {
    const all = {Subject: subject, From: 'Jo Doe <jo@example.com>', To: 'me@example.com', ...headers};
    return {
        id: (0x1a00000000000000n + BigInt(nextId++)).toString(16), threadId: `t${nextId}`, labelIds: labels,
        internalDate: String(Date.now() - age * 86_400_000),
        payload: {
            mimeType: 'multipart/mixed', filename: '', body: {size: 0},
            headers: Object.entries(all).map(([name, value]) => ({name, value})),
            parts: [part('text/plain', text), ...(html ? [part('text/html', html)] : []), ...parts],
        },
    };
}

/** The two halves of a multipart upload: what Gmail is told, and the email itself. */
function readUpload(init) {
    const boundary = /boundary=(\S+)/.exec(init.headers['Content-Type'])[1];
    const [, about, email] = Buffer.from(init.body).toString('utf8').split(`--${boundary}`);
    return {
        about: JSON.parse(about.slice(about.indexOf('\r\n\r\n') + 4)),
        email: email.slice(email.indexOf('\r\n\r\n') + 4),
    };
}

/** The decoded text of the first part of this type in a composed email. */
function partOf(email, type) {
    const at = email.indexOf(`Content-Type: ${type}`);
    const body = email.slice(email.indexOf('\r\n\r\n', at) + 4).split(/\r\n--|$(?![\s\S])/)[0];
    return Buffer.from(body, 'base64').toString('utf8');
}

/** No answer until the request is cut off, as `fetch` is. */
const hang = ({signal}) => new Promise((_resolve, reject) => {
    if (signal.aborted) reject(signal.reason);
    signal.addEventListener('abort', () => reject(signal.reason));
});

/** Keep the process going while only a time allowance, which doesn't, is waited for. */
function stayAlive(t) {
    const alive = setTimeout(() => undefined, 5_000);
    t.after(() => clearTimeout(alive));
}

let nextAccount = 0;

function setup(t, {labels = [], messages = [], drafts = [], sendAs, answer} = {}) {
    const account = `writer${nextAccount++}@example.com`;
    const opened = [];
    const requests = [];
    const json = (body, status = 200) => new Response(JSON.stringify(body), {status});
    const missing = () => json({error: {code: 404, message: 'Not found'}}, 404);
    const original = globalThis.fetch;
    globalThis.fetch = async (input, init = {}) => {
        const url = new URL(input);
        const method = init.method ?? 'GET';
        const route = url.pathname.replace(/^(\/upload)?\/gmail\/v1\/users\/me\//, '');
        const request = {method, route, upload: url.pathname.startsWith('/upload/')};
        if (request.upload) Object.assign(request, readUpload(init));
        else if (init.body) request.body = JSON.parse(init.body);
        requests.push(request);
        const taken = await answer?.(request, init);
        if (taken) return taken;

        if (route === 'settings/sendAs') return json({
            sendAs: sendAs ?? [{
                sendAsEmail: account,
                displayName: 'Ops Team',
                signature: '<b>Ops</b>'
            }]
        });
        if (route === 'labels' && method === 'POST') {
            const label = {id: `new${labels.length}`, type: 'user', ...request.body};
            labels.push(label);
            return json(label);
        }
        if (route === 'labels') return json({labels});
        if (route === 'drafts' && method === 'POST') {
            const draft = {id: `r-${drafts.length + 1}`, message: {...mail({labels: ['DRAFT']})}};
            drafts.push(draft);
            return json(draft);
        }
        if (route === 'drafts') return json({drafts: drafts.map(d => ({id: d.id, message: {id: d.message.id}}))});
        if (route === 'drafts/send') return json({id: 'sent'});
        if (route.startsWith('drafts/')) return json(drafts.find(d => d.id === decodeURIComponent(route.slice(7))) ?? null);
        if (route === 'messages' && method === 'POST') {
            // Gmail files what it's given under Sent too, when it's from the mailbox itself.
            const own = /^From: .*/m.exec(request.email)[0].includes(account);
            const saved = mail({
                subject: header({
                    headers: [{
                        name: 'Subject',
                        value: /^Subject: (.*)$/m.exec(request.email)[1]
                    }]
                }, 'subject')
            });
            saved.labelIds = [...(own ? ['SENT'] : []), ...request.about.labelIds];
            messages.push(saved);
            return json({id: saved.id});
        }
        if (route === 'messages/send') return json({id: 'sent'});
        if (route === 'messages') {
            const label = url.searchParams.get('labelIds');
            return json({messages: messages.filter(m => m.labelIds.includes(label)).map(({id}) => ({id}))});
        }
        const [, id, action] = route.split('/');
        const message = [...messages, ...drafts.map(d => d.message)].find(m => m.id === id);
        if (!message) return missing();
        if (action === 'attachments') return json({data: b64('PNG')});
        if (action === 'trash') message.labelIds = [...message.labelIds.filter(l => l !== 'INBOX'), 'TRASH'];
        if (action === 'modify') {
            const {addLabelIds, removeLabelIds} = request.body;
            for (const l of [...addLabelIds, ...removeLabelIds]) {
                if (/^[A-Z]+$/.test(l) && !MODIFIABLE.has(l)) return json({
                    error: {
                        code: 400,
                        message: `Invalid label: ${l}`
                    }
                }, 400);
            }
            message.labelIds = [...message.labelIds.filter(l => !removeLabelIds.includes(l)), ...addLabelIds];
        }
        return json(message);
    };
    const sleep = timers.setTimeout;
    timers.setTimeout = async () => undefined;
    t.after(() => {
        globalThis.fetch = original;
        timers.setTimeout = sleep;
    });
    const bridge = gmailBridge({accounts: () => [account], open: url => void opened.push(url)});
    return {account, bridge, requests, opened, posts: () => requests.filter(r => r.method === 'POST')};
}

const LABELS = () => [
    {id: 'INBOX', name: 'INBOX', type: 'system'},
    {id: 'L1', name: 'INBOX/CARRIER/CMA', type: 'user'},
    {id: 'L2', name: 'INBOX/Pre-alert', type: 'user'},
    {id: 'L3', name: 'Processed', type: 'user'},
    {id: 'L4', name: 'Templates', type: 'user'},
];

// ── Writing an email ─────────────────────────────────────────────────────

test('a header survives its trip, and can never start another', () => {
    for (const text of ['Plain', 'Q询价 – 到港通知 '.repeat(12).trim(), 'has =?odd?= text']) {
        assert.equal(header({headers: [{name: 'Subject', value: encodeHeader(text)}]}, 'subject'), text);
    }
    assert.ok(encodeHeader('询'.repeat(200)).split('\r\n').every(line => line.length <= 76));
    assert.equal(encodeHeader('a\r\nBcc: x@example.com'), 'a Bcc: x@example.com');
    assert.equal(encodeAddress('"Doe, Jo" <jo@example.com>'), '"Doe, Jo" <jo@example.com>');
    assert.match(encodeAddress('王 <w@example.com>'), /^=\?UTF-8\?B\?.+\?= <w@example\.com>$/);
    for (const bad of ['Jo Doe', 'a@b.com\r\nBcc: x@y.com, z', '<>']) {
        assert.throws(() => encodeAddress(bad), error => error.code === 'INVALID_REQUEST');
    }
});

test('an attachment keeps its name and bytes', () => {
    const file = path.join(tempDir('gmail-write-'), 'MBL 到港.pdf');
    const bytes = Buffer.from(Array.from({length: 500}, (_, i) => i % 256));
    fs.writeFileSync(file, bytes);
    const {fileToAttach} = require('../dist/gmail/compose.js');
    const email = composeMessage({
        from: 'me@example.com',
        to: ['a@example.com'],
        cc: [],
        bcc: [],
        subject: 's',
        html: '<p>Hi</p>',
        attachments: [fileToAttach(file)],
    }).toString();
    assert.ok(email.includes(`filename*=UTF-8''${encodeURIComponent('MBL 到港.pdf')}`));
    const at = email.indexOf('Content-Disposition: attachment');
    assert.deepEqual(Buffer.from(email.slice(email.indexOf('\r\n\r\n', at) + 4).split('\r\n--')[0], 'base64'), bytes);
    assert.ok(email.split('\r\n').every(line => line.length < 998));
});

// ── Sending ──────────────────────────────────────────────────────────────

test('an email is sent, filed, or filed and opened', async t => {
    const {account, bridge, posts, opened} = setup(t);
    const email = {
        to: 'a@example.com; b@example.com',
        cc: 'c@example.com',
        subject: 'Rate 询价',
        htmlBody: '<p>Hi</p>'
    };

    assert.deepEqual(await bridge.sendEmail(account, {...email, as: 'draft'}), {draftEntryId: 'r-1'});
    assert.deepEqual(opened, []);
    assert.deepEqual(await bridge.sendEmail(account, email), {draftEntryId: ''});
    assert.match(opened[0], /^https:\/\/mail\.google\.com\/mail\/\?authuser=writer\d+%40example\.com#drafts\?compose=1a/);
    await bridge.sendEmail(account, {...email, as: 'send'});

    assert.deepEqual(posts().map(p => p.route), ['drafts', 'drafts', 'messages/send']);
    const sent = posts()[2].email;
    assert.ok(sent.includes(`From: "Ops Team" <${account}>\r\n`));
    assert.ok(sent.includes('To: a@example.com,\r\n b@example.com\r\nCc: c@example.com\r\n'));
    assert.equal(partOf(sent, 'text/html'), '<p>Hi</p>');
    assert.equal(partOf(sent, 'text/plain'), 'Hi');
});

test('a send with no clear answer is never made again; one Google turned away is', async t => {
    for (const [failure, tries] of [[() => new Response('{}', {status: 503}), 1], [() => {
        throw new TypeError('fetch failed');
    }, 1]]) {
        const {account, bridge, posts} = setup(t, {answer: r => r.route === 'messages/send' ? failure() : undefined});
        await assert.rejects(bridge.sendEmail(account, {
                to: 'a@example.com',
                subject: 's',
                htmlBody: 'x',
                as: 'send'
            }),
            error => error.code === 'API_FAILED');
        assert.equal(posts().length, tries);
    }
    let refusals = 2;
    const {account, bridge, posts} = setup(t, {
        answer: r => r.route === 'messages/send' && refusals-- > 0 ? new Response('{}', {status: 429}) : undefined,
    });
    await bridge.sendEmail(account, {
        to: 'a@example.com',
        subject: 's',
        htmlBody: 'x',
        as: 'send'
    });
    assert.equal(posts().length, 3);
});

test('a send cut off once Google has it says it may have gone; one cut off sooner does not', async t => {
    stayAlive(t);
    const send = ({account, bridge}, options) => bridge.withOptions(options).sendEmail(account, {
        to: 'a@example.com',
        subject: 's',
        htmlBody: 'x',
        as: 'send'
    });
    const late = setup(t, {answer: (r, init) => r.route === 'messages/send' ? hang(init) : undefined});
    await assert.rejects(send(late, {timeoutMs: 20}), error => error.code === 'TIMEOUT' && /may have gone/.test(error.message));
    await assert.rejects(send(late, {signal: AbortSignal.timeout(20)}),
        error => error.code === 'ABORTED' && /may have gone/.test(error.message));
    assert.equal(late.posts().length, 2, 'neither made again');

    const early = setup(t, {answer: (r, init) => r.route === 'settings/sendAs' ? hang(init) : undefined});
    await assert.rejects(send(early, {timeoutMs: 20}), error => error.code === 'TIMEOUT' && !/may have gone/.test(error.message));
    assert.equal(early.posts().length, 0);
});

// ── Replying ─────────────────────────────────────────────────────────────

test('a reply stays in its thread, quotes the original with its pictures, and answers whom it should', async t => {
    const original = mail({
        subject: 'Pre-alert MBL1', html: '<html><body><p>See <img src="cid:logo@x"></p></body></html>',
        headers: {'Message-ID': '<m1@x>', References: '<m0@x>', To: 'me, <ME@x.com>', Cc: 'Al <al@example.com>'},
        parts: [{
            mimeType: 'image/png', filename: 'logo.png', body: {attachmentId: 'a1', size: 3},
            headers: [{name: 'Content-ID', value: '<logo@x>'}],
        }],
    });
    const {account, bridge, posts} = setup(t, {messages: [original]});
    original.payload.headers.find(h => h.name === 'To').value = `${account.toUpperCase()}, "Bo, B" <bo@example.com>`;
    const params = {
        htmlBody: '<p>Received</p>',
        as: 'draft'
    };

    assert.deepEqual(await bridge.replyToEmail(account, {entryId: original.id, storeId: account}, params),
        {to: 'jo@example.com', subject: 'RE: Pre-alert MBL1', repliedToSender: 'jo@example.com', draftEntryId: 'r-1'});
    assert.equal((await bridge.replyToEmail(account, {entryId: original.id, storeId: account}, {
        ...params,
        replyAll: true
    })).to, 'jo@example.com, bo@example.com');

    const [{about, email}, all] = posts();
    assert.deepEqual(about, {message: {threadId: original.threadId}});
    assert.ok(email.includes('In-Reply-To: <m1@x>\r\nReferences: <m0@x>\r\n <m1@x>\r\n'));
    assert.ok(!/^Cc:/m.test(email));
    assert.ok(all.email.includes('\r\nCc: "Al" <al@example.com>\r\n'));
    const html = partOf(email, 'text/html');
    assert.ok(html.indexOf('Received') < html.indexOf('<b>From:</b> Jo Doe &lt;jo@example.com&gt;'));
    assert.ok(html.includes('<img src="cid:logo@x">'));
    assert.ok(email.includes('Content-ID: <logo@x>'));
});

test('mail sent to undisclosed recipients can be answered to all, and a report on it counts only real ones', async t => {
    const headers = {To: 'undisclosed-recipients:;'};
    const blast = mail({headers});
    const {account, bridge} = setup(t, {
        messages: [
            blast, mail({subject: 'Undeliverable', text: 'Failed: bad@example.com'}),
            mail({subject: 'Offer', labels: ['SENT'], headers: {...headers, Bcc: 'bad@example.com'}}),
        ]
    });
    const {to} = await bridge.replyToEmail(account, {entryId: blast.id}, {htmlBody: 'x', replyAll: true, as: 'draft'});
    assert.equal(to, 'jo@example.com');
    const {sends: [send]} = await bridge.readBounceReport(account);
    assert.deepEqual([send.recipients, send.allFailed], [['bad@example.com'], true]);
});

test('an email whose sender has no address is refused an answer, not answered to those it went to', async t => {
    const nameless = mail({headers: {From: 'MAILER-DAEMON', To: 'me@example.com, bo@example.com'}});
    const {account, bridge, posts} = setup(t, {messages: [nameless]});
    await assert.rejects(bridge.replyToEmail(account, {entryId: nameless.id}, {htmlBody: 'x', as: 'send'}),
        error => error.code === 'INVALID_REQUEST' && /'MAILER-DAEMON' is not an email address/.test(error.message));
    assert.equal(posts().length, 0);
});

test('quoting an email that never closes what it opens takes no longer than another its size', async t => {
    const original = mail({html: '<body>'.repeat(30_000) + '<style '.repeat(30_000)});
    const {account, bridge} = setup(t, {messages: [original]});
    const startedAt = performance.now();
    await bridge.replyToEmail(account, {entryId: original.id, storeId: account}, {
        htmlBody: 'x',
        as: 'draft'
    });
    assert.ok(performance.now() - startedAt < 1_000);
});

// ── Drafts ───────────────────────────────────────────────────────────────

test('only the drafts named are sent or binned, by the id they were filed under', async t => {
    const drafts = ['r-a', 'r-b', 'r-c'].map(id => ({
        id,
        message: mail({subject: id, labels: ['DRAFT'], headers: {To: 'x@example.com'}})
    }));
    const {account, bridge, posts} = setup(t, {drafts});
    const listed = await bridge.listDrafts(account);
    assert.deepEqual(listed.map(d => [d.entryId, d.toEmails]), ['r-a', 'r-b', 'r-c'].map(id => [id, ['x@example.com']]));
    assert.equal((await bridge.listDrafts(account, {includeBody: false})).length, 3);
    const sent = await bridge.sendDrafts(account, ['r-b', 'someone-elses']);
    assert.equal(sent.sent, 1);
    assert.deepEqual(sent.failed.map(f => f.entryId), ['someone-elses']);
    assert.deepEqual((await bridge.deleteDrafts(account, ['r-c'])).deleted, 1);
    assert.deepEqual(posts().map(p => [p.route, p.body]), [
        ['drafts/send', {id: 'r-b'}], [`messages/${drafts[2].message.id}/trash`, undefined],
    ]);
});

// ── Filing ───────────────────────────────────────────────────────────────

test('filing swaps the folder an email was in for the new one, and leaves its other labels', async t => {
    const inbox = mail({labels: ['INBOX', 'UNREAD', 'L3']});
    const sent = mail({labels: ['SENT']});
    const {account, bridge} = setup(t, {labels: LABELS(), messages: [inbox, sent]});
    const result = await bridge.moveEmails(account, [inbox.id, sent.id, '1a0000000000ffff'], 'Pre-alert');
    assert.equal(result.folderPath, `\\\\${account}\\Inbox\\Pre-alert`);
    assert.deepEqual(result.movedEmails, [inbox, sent].map(({id}) => ({entryId: id, newEntryId: id})));
    assert.deepEqual(result.failed.map(f => f.entryId), ['1a0000000000ffff']);
    assert.deepEqual(inbox.labelIds, ['UNREAD', 'L3', 'L2']);
    assert.deepEqual(sent.labelIds, ['SENT', 'L2']);
    await assert.rejects(bridge.moveEmails(account, [inbox.id], 'Drafts'), error => error.code === 'INVALID_REQUEST');
});

test('a missing folder is made only when asked, named as Outlook would nest it', async t => {
    const email = mail({});
    const {account, bridge, posts} = setup(t, {labels: LABELS(), messages: [email]});
    await assert.rejects(bridge.moveEmails(account, [email.id], 'CARRIER\\ZIM\\2026'), error => error.code === 'NOT_FOUND');
    const made = await bridge.moveEmails(account, [email.id], 'CARRIER\\ZIM\\2026', {createIfMissing: true});
    assert.deepEqual([made.folderCreated, made.folderPath], [true, `\\\\${account}\\Inbox\\CARRIER\\ZIM\\2026`]);
    assert.deepEqual(posts().filter(p => p.route === 'labels').map(p => p.body.name), ['INBOX/CARRIER/ZIM', 'INBOX/CARRIER/ZIM/2026']);
    await bridge.moveEmails(account, [email.id], `\\\\${account}\\Done`, {createIfMissing: true});
    assert.equal(posts().filter(p => p.route === 'labels').at(-1).body.name, 'Done');
});

test('a dry run says where each email is and deletes none', async t => {
    const [filed, template] = [mail({labels: ['L1']}), mail({labels: ['L4']})];
    const {account, bridge, posts} = setup(t, {labels: LABELS(), messages: [filed, template]});
    const ids = [filed.id, template.id, '1a0000000000ffff'];
    const dry = await bridge.deleteEmails(account, ids, {dryRun: true});
    assert.deepEqual(dry.emails.map(e => [e.entryId, e.folderPath]), [
        [filed.id, `\\\\${account}\\Inbox\\CARRIER\\CMA`], [template.id, `\\\\${account}\\Templates`],
    ]);
    assert.deepEqual(dry.failed.map(f => f.entryId), ['1a0000000000ffff']);
    assert.equal(posts().length, 0);
    assert.deepEqual(await bridge.deleteEmails(account, ids), dry);
    assert.deepEqual(posts().map(p => p.route).sort(), [filed, template].map(m => `messages/${m.id}/trash`).sort());
});

test('a batch called off, or out of time, rejects as Outlook’s do, and one bad item is only reported', async t => {
    stayAlive(t);
    const [first, second] = [mail({}), mail({subject: 'Undeliverable: x'})];
    const drafts = [{id: 'r-a', message: mail({labels: ['DRAFT']})}, {id: 'r-b', message: mail({labels: ['DRAFT']})}];
    const {account, bridge, posts} = setup(t, {
        labels: LABELS(), messages: [first, second], drafts,
        answer: (r, init) => r.method === 'POST' ? hang(init) : undefined,
    });
    const ids = [first.id, second.id];
    const batches = [
        b => b.moveEmails(account, ids, 'Pre-alert'),
        b => b.deleteEmails(account, ids),
        b => b.deleteDrafts(account, ['r-a', 'r-b']),
        b => b.sendDrafts(account, ['r-a', 'r-b']),
    ];
    for (const batch of batches) {
        await assert.rejects(batch(bridge.withOptions({timeoutMs: 20})), error => error.code === 'TIMEOUT');
        await assert.rejects(batch(bridge.withOptions({signal: AbortSignal.timeout(20)})), error => error.code === 'ABORTED');
    }
    assert.deepEqual(posts().filter(p => p.route === 'drafts/send').map(p => p.body.id), ['r-a', 'r-a'], 'it stops there');
});

// ── Templates, signatures, bounces ───────────────────────────────────────

test('a template is kept in its folder, read back, and signed with Gmail’s signature', async t => {
    const messages = [
        mail({subject: 'RateReply', labels: ['L4'], html: '<p>Old</p>', age: 400}),
        mail({subject: 'RateReply', labels: ['L4'], html: '<p>Thanks {{SIGNATURE}}</p>', age: 2}),
    ];
    const {account, bridge, posts} = setup(t, {labels: LABELS(), messages});
    const templates = await bridge.listTemplates(account, 'ratereply');
    assert.deepEqual(templates.map(x => x.htmlBody), ['<p>Thanks {{SIGNATURE}}</p>', '<p>Old</p>']);
    assert.deepEqual(templates[0].placeholders, ['SIGNATURE']);
    assert.deepEqual(await bridge.saveTemplate(account, {subject: 'New', htmlBody: '<p>n</p>'}), {
        folderPath: `\\\\${account}\\Templates`,
        folderCreated: false
    });
    assert.deepEqual([posts()[0].route, posts()[0].about], ['messages', {labelIds: ['L4']}]);
    assert.deepEqual((await bridge.listTemplates(account)).map(x => x.subject), ['New', 'RateReply', 'RateReply'], 'every one, newest first');

    assert.deepEqual(await bridge.listSignatures(), [account]);
    await bridge.sendEmail(account, {
        to: 'a@example.com',
        subject: 's',
        template: {subject: 'RateReply'},
        signatureName: account,
        as: 'draft',
    });
    assert.equal(partOf(posts().at(-1).email, 'text/html'), '<p>Thanks <b>Ops</b></p>');
});

test('a mailbox with no template folder names the ones it has, and gets one with its first template', async t => {
    const {account, bridge, posts} = setup(t, {labels: LABELS().filter(l => l.name !== 'Templates')});
    await assert.rejects(bridge.listTemplates(account), error =>
        error.code === 'NOT_FOUND' && error.kind === 'folder' && /^There is no Templates folder in .*: Inbox, .*Processed$/.test(error.message));
    assert.deepEqual(await bridge.saveTemplate(account, {subject: 'New', htmlBody: '<p>n</p>'}), {
        folderPath: `\\\\${account}\\Templates`,
        folderCreated: true
    });
    assert.equal(posts().find(p => p.route === 'labels').body.name, 'Templates');
    assert.deepEqual((await bridge.listTemplates(account)).map(x => x.subject), ['New']);
});

test('a template saved is not sent mail, so a newer copy can take its place', async t => {
    const {account, bridge} = setup(t, {labels: LABELS()});
    await bridge.saveTemplate(account, {subject: 'PreAlertReply', htmlBody: '<p>one</p>'});
    const [saved] = await bridge.listTemplates(account, 'PreAlertReply');
    const {emails: [email]} = await bridge.deleteEmails(account, [saved.entryId]);
    assert.equal(email.folderPath, `\\\\${account}\\Templates`);
});

test('bounces are matched to what was sent, and cleared away by the ids they are listed with', async t => {
    const bounce = mail({
        subject: 'Anything',
        text: 'Your message to bad@example.com failed',
        headers: {'Content-Type': 'multipart/report; report-type=delivery-status'},
    });
    const messages = [bounce, mail({subject: 'Ordinary'}),
        mail({subject: 'Rate', labels: ['SENT'], headers: {To: 'Bad <BAD@example.com>'}}),
        mail({subject: 'Rate', labels: ['SENT'], headers: {To: 'good@example.com'}})];
    const {account, bridge, posts} = setup(t, {labels: LABELS(), messages});
    const report = await bridge.readBounceReport(account);
    assert.deepEqual(report.bouncedAddresses, ['bad@example.com']);
    assert.deepEqual(report.sends.map(s => [s.recipients, s.allFailed]), [[['bad@example.com'], true]]);
    const ids = (await bridge.listBounces(account)).map(b => b.entryId);
    assert.deepEqual(ids, [bounce.id]);
    assert.equal(posts().length, 0, 'finding them changes nothing');
    assert.equal((await bridge.deleteEmails(account, ids)).emails.length, 1);
    assert.deepEqual(bounce.labelIds, ['TRASH']);
    assert.deepEqual(await bridge.listBounces(account), []);
    assert.deepEqual((await bridge.readBounceReport(account)).bouncedAddresses, ['bad@example.com'], 'the report still counts them');
});

test('an email opens in Gmail, and one that has gone does not', async t => {
    const email = mail({});
    const {account, bridge, opened} = setup(t, {messages: [email]});
    await bridge.openEmail({entryId: email.id, storeId: account});
    assert.deepEqual(opened, [`https://mail.google.com/mail/?authuser=${encodeURIComponent(account)}#all/${email.id}`]);
    await assert.rejects(bridge.openEmail({
        entryId: '1a0000000000eeee',
        storeId: account
    }), error => error.code === 'NOT_FOUND');
    assert.equal(opened.length, 1);
});

test('a reply can come from another mailbox signed in to, outside the thread', async t => {
    const original = mail({subject: 'Hi'});
    const {account, requests, posts} = setup(t, {messages: [original]});
    const both = gmailBridge({accounts: () => [account, 'office@example.com'], accessToken: a => a});
    const {to} = await both.replyToEmail('office@example.com', {entryId: original.id, storeId: account}, {
        htmlBody: '<p>x</p>',
        as: 'draft',
    });
    assert.equal(to, 'jo@example.com');
    assert.deepEqual(posts()[0].about, {message: {}});
    assert.ok(requests.some(r => r.route === `messages/${original.id}`));
});

test('a folder looked at again asks only for its list, and a deleted email is still gone', async t => {
    const messages = [mail({subject: 'one'}), mail({subject: 'two'})];
    const {account, bridge, requests} = setup(t, {labels: LABELS(), messages});
    const first = await bridge.listEmails(account);
    const reads = () => requests.filter(r => /^messages\/\w/.test(r.route)).length;
    assert.equal(reads(), 2);
    messages.unshift(mail({subject: 'three'}));
    assert.deepEqual((await bridge.listEmails(account)).map(e => e.subject), ['three', 'one', 'two']);
    assert.equal(reads(), 3);
    messages.splice(1, 1);
    assert.deepEqual((await bridge.listEmails(account)).map(e => e.subject), ['three', 'two']);
    await assert.rejects(bridge.readEmail(first[0]), error => error.code === 'NOT_FOUND');
});
