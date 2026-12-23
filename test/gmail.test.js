// The Gmail backend, over a small Gmail of its own: `fetch` is replaced by one that
// answers from a mailbox in memory, so nothing here reaches Google or needs a
// sign-in.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const timers = require('node:timers/promises');

const {createGmailBridge, capabilities, GmailApiError, GmailSignInError} = require('../dist/index.js');
const {book, UNITS_PER_MINUTE} = require('../dist/gmail/client.js');
const {bodyText, header, recipientsOf, senderOf} = require('../dist/gmail/message.js');
const {htmlToText} = require('../dist/gmail/htmlText.js');
const {tempDir} = require('./support.js');

const DAY = 86_400_000;
const b64 = (text, encoding = 'utf8') => Buffer.from(text, encoding).toString('base64url');
const textPart = (mimeType, text, headers = []) => ({mimeType, filename: '', headers, body: {data: b64(text)}});

let nextId = 0;

/** A message as the API returns it. `age` is in days. */
function mail({
                  subject,
                  from = 'Jo Doe <jo@example.com>',
                  to = 'me@example.com',
                  labels = ['INBOX'],
                  age = 1,
                  text = 'Hello',
                  files = []
              }) {
    const id = (0x1900000000000000n + BigInt(nextId++)).toString(16);
    const headers = Object.entries({Subject: subject, From: from, To: to}).map(([name, value]) => ({name, value}));
    const parts = [textPart('text/plain', text), ...files.map((name, i) => ({
        mimeType: 'application/pdf', filename: name, headers: [], body: {attachmentId: `att-${i}`, size: 3},
    }))];
    return {
        id, labelIds: labels, internalDate: String(Date.now() - age * DAY),
        payload: {mimeType: 'multipart/mixed', filename: '', headers, body: {size: 0}, parts},
    };
}

/**
 * Put a mailbox behind `fetch` for one test. `answer` may take a request over, by
 * returning a Response for it. Returns every request made.
 */
function fakeGmail(t, {messages = [], labels = [], answer} = {}) {
    const requests = [];
    const json = (body, status = 200) => new Response(JSON.stringify(body), {status});
    const original = globalThis.fetch;
    globalThis.fetch = async (input, init = {}) => {
        const url = new URL(input);
        const route = url.pathname.replace('/gmail/v1/users/me/', '');
        const request = {
            method: init.method ?? 'GET', host: url.host, route, query: url.searchParams,
            token: init.headers.Authorization.replace('Bearer ', ''),
        };
        requests.push(request);
        init.signal?.throwIfAborted();
        const taken = await answer?.(request, init);
        if (taken) return taken;

        if (route === 'labels') return json({labels});
        if (route.startsWith('labels/')) {
            const id = decodeURIComponent(route.slice('labels/'.length));
            return json({id, messagesTotal: messages.filter(m => m.labelIds.includes(id)).length});
        }
        if (route === 'messages') {
            const since = Number(/after:(\d+)/.exec(url.searchParams.get('q') ?? '')?.[1] ?? 0) * 1000;
            const label = url.searchParams.get('labelIds');
            const hidden = url.searchParams.get('includeSpamTrash') !== 'true';
            const found = messages
                .filter(m => m.labelIds.includes(label) && Number(m.internalDate) >= since)
                .filter(m => !(hidden && m.labelIds.some(l => l === 'SPAM' || l === 'TRASH')))
                .sort((a, b) => b.internalDate - a.internalDate);
            const start = Number(url.searchParams.get('pageToken') ?? 0);
            const end = start + Number(url.searchParams.get('maxResults'));
            return json({
                messages: found.slice(start, end).map(({id}) => ({id})),
                ...(end < found.length ? {nextPageToken: String(end)} : {}),
            });
        }
        const [, id, kind] = route.split('/');
        const message = messages.find(m => m.id === id && !m.gone);
        if (!message) return json({error: {code: 404, message: 'Requested entity was not found.'}}, 404);
        if (kind === 'attachments') return json({data: b64('PDF')});
        if (url.searchParams.get('format') === 'metadata') {
            const {parts: _parts, ...payload} = message.payload;
            return json({...message, payload});
        }
        return json(message);
    };
    t.after(() => {
        globalThis.fetch = original;
    });
    return requests;
}

/** Skip the waits between tries, recording how long each would have been. */
function skipWaits(t) {
    const waits = [];
    const original = timers.setTimeout;
    timers.setTimeout = async ms => void waits.push(ms);
    t.after(() => {
        timers.setTimeout = original;
    });
    return waits;
}

// Every bridge has an address of its own, as the quota is kept by address.
let nextAccount = 0;

function gmail(options, access = {}) {
    const account = `me${nextAccount++}@example.com`;
    const bridge = createGmailBridge({accounts: () => [account], accessToken: () => 'token', ...access}, options);
    return {account, bridge};
}

const LABELS = [
    {id: 'INBOX', name: 'INBOX', type: 'system'},
    {id: 'STARRED', name: 'STARRED', type: 'system'},
    {id: 'L1', name: 'INBOX/CARRIER', type: 'user'},
    {id: 'L2', name: 'INBOX/CARRIER/CMA', type: 'user'},
    {id: 'L3', name: 'INBOX/Q询价', type: 'user'},
    {id: 'L4', name: 'A main trucking/Customs', type: 'user'},
];

// ── Folders ──────────────────────────────────────────────────────────────

test('labels named under INBOX are the Inbox’s folders, and the rest sit beside it', async t => {
    fakeGmail(t, {
        labels: LABELS,
        messages: [mail({subject: 'a', labels: ['L2']}), mail({subject: 'b', labels: ['L2']})]
    });
    const {account, bridge} = gmail();
    const under = await bridge.listInboxFolders(account, {maxDepth: 4});
    assert.deepEqual(under, [
        {name: 'CARRIER', folderPath: `\\\\${account}\\Inbox\\CARRIER`, itemCount: 0, depth: 1},
        {name: 'CMA', folderPath: `\\\\${account}\\Inbox\\CARRIER\\CMA`, itemCount: 2, depth: 2},
        {name: 'Q询价', folderPath: `\\\\${account}\\Inbox\\Q询价`, itemCount: 0, depth: 1},
    ]);
    const all = await bridge.listInboxFolders(account, {from: 'mailbox', maxDepth: 1});
    assert.deepEqual(all.map(f => f.name), ['Inbox', 'Drafts', 'Sent Mail', 'Spam', 'Trash', 'A main trucking']);
});

test('a folder Gmail wrongly counts as empty is counted by its mail', async t => {
    fakeGmail(t, {
        labels: LABELS,
        messages: [mail({subject: 'a', labels: ['L2'], age: 400}), mail({subject: 'b', labels: ['L2']})],
        answer: ({route}) => route === 'labels/L2' ? new Response(JSON.stringify({
            id: 'L2',
            messagesTotal: 0
        })) : undefined,
    });
    const {account, bridge} = gmail();
    const folders = await bridge.listInboxFolders(account, {maxDepth: 4});
    assert.equal(folders.find(f => f.name === 'CMA').itemCount, 2);
});

test('maxDepth cuts the listing, and a folder only there to hold others is not asked about', async t => {
    const requests = fakeGmail(t, {labels: LABELS});
    const {account, bridge} = gmail();
    assert.deepEqual((await bridge.listInboxFolders(account, {maxDepth: 1})).map(f => f.name), ['CARRIER', 'Q询价']);
    const beside = await bridge.listInboxFolders(account, {from: 'mailbox', maxDepth: 5});
    assert.equal(beside.find(f => f.name === 'A main trucking').itemCount, 0);
    assert.ok(requests.every(r => r.route !== 'labels/undefined'));
});

// ── Reading a folder ─────────────────────────────────────────────────────

test('readInboxEmails reads the Inbox root, newest first, up to the limit', async t => {
    fakeGmail(t, {
        labels: LABELS, messages: [
            mail({subject: 'older', age: 3}), mail({subject: 'newest', age: 1, files: ['a.pdf']}),
            mail({subject: 'middle', age: 2}), mail({subject: 'filed', labels: ['L2']}), mail({
                subject: 'old',
                age: 30
            }),
        ]
    });
    const {account, bridge} = gmail();
    const rows = await bridge.readInboxEmails(account, {daysBack: 7});
    assert.deepEqual(rows.map(r => r.subject), ['newest', 'middle', 'older']);
    const [{receivedTime, entryId, ...row}] = rows;
    assert.match(receivedTime, /^\d{4}-\d\d-\d\d \d\d:\d\d$/);
    assert.match(entryId, /^[0-9a-f]{16}$/);
    assert.deepEqual(row, {
        storeId: account, subject: 'newest', senderName: 'Jo Doe', senderEmail: 'jo@example.com',
        bodyPreview: 'Hello', attachmentNames: ['a.pdf'], attachmentCount: 1, folderPath: `\\\\${account}\\Inbox`,
    });
    assert.equal((await bridge.readInboxEmails(account, {limit: 2})).length, 2);
});

test('a folder is found by name, path or role, and sent mail says who it went to', async t => {
    fakeGmail(t, {
        labels: LABELS, messages: [
            mail({subject: 'rate', labels: ['L2']}),
            mail({subject: 'out', labels: ['SENT'], to: '"Doe, Jo" <jo@example.com>, al@example.com'}),
            mail({subject: 'binned', labels: ['TRASH']}),
        ]
    });
    const {account, bridge} = gmail();
    const subjects = async folder => (await bridge.readInboxEmails(account, {folder})).map(r => r.subject);
    assert.deepEqual(await subjects('carrier\\cma'), ['rate']);
    assert.deepEqual(await subjects('CMA'), ['rate'], 'a bare name is found below a folder of the Inbox');
    assert.deepEqual(await subjects(`\\\\${account}\\Inbox\\CARRIER\\CMA`), ['rate']);
    assert.deepEqual(await subjects('Deleted Items'), ['binned']);
    const [sent] = await bridge.readInboxEmails(account, {folder: 'Sent Items'});
    assert.equal(sent.senderName, 'Doe, Jo; al@example.com');
    assert.equal(sent.senderEmail, 'jo@example.com; al@example.com');
    await assert.rejects(subjects('Nowhere'), error => error.code === 'NOT_FOUND' && error.kind === 'folder' && /CARRIER, Q询价/.test(error.message));
});

// ── Searching ────────────────────────────────────────────────────────────

test('a search walks the Inbox tree only, matching part of a word as Outlook does', async t => {
    const requests = fakeGmail(t, {
        labels: LABELS, messages: [
            mail({subject: 'Prealerts 1234', files: ['HBL.pdf']}),
            mail({subject: 'RE: PRE-ALERT 99', labels: ['L2'], files: ['x.pdf']}),
            mail({subject: 'pre alert, no file'}),
            mail({subject: 'Invoice', files: ['x.pdf']}),
            mail({subject: 'pre-alert beside', labels: ['L4'], files: ['x.pdf']}),
            mail({subject: 'pre-alert old', age: 40, files: ['x.pdf']}),
        ]
    });
    const {account, bridge} = gmail();
    const filter = {daysBack: 30, subjectLike: '*pre*alert*', requireAttachment: true};
    const found = await bridge.searchInboxByFilter(account, filter);
    assert.deepEqual(found.map(m => m.subject).sort(), ['Prealerts 1234', 'RE: PRE-ALERT 99']);
    assert.equal(found.find(m => m.subject.startsWith('RE')).folderPath, `\\\\${account}\\Inbox\\CARRIER\\CMA`);
    assert.equal(found[0].body, 'Hello');
    // Only what passed on its subject is fetched whole.
    assert.equal(requests.filter(r => r.query.get('format') === 'full').length, 3);
    // Gmail narrows by date and nothing else: its word search would drop "Prealerts".
    for (const r of requests.filter(q => q.route === 'messages')) assert.match(r.query.get('q'), /^after:\d+$/);
    assert.deepEqual((await bridge.searchInboxByFilter(account, {
        ...filter,
        excludeReplies: true
    })).map(m => m.subject), ['Prealerts 1234']);
});

test('an included folder brings only itself, and an excluded one takes its folders with it', async t => {
    fakeGmail(t, {
        labels: LABELS, messages: [
            mail({subject: 'root'}), mail({subject: 'carrier', labels: ['L1']}), mail({subject: 'cma', labels: ['L2']}),
        ]
    });
    const {account, bridge} = gmail();
    const subjects = async filter => (await bridge.searchInboxByFilter(account, filter)).map(m => m.subject);
    assert.deepEqual(await subjects({}), ['root', 'carrier', 'cma']);
    assert.deepEqual(await subjects({includeFolders: [`\\\\${account}\\Inbox`]}), ['root']);
    assert.deepEqual(await subjects({includeFolders: ['cma']}), ['cma']);
    assert.deepEqual(await subjects({excludeFolders: ['CARRIER']}), ['root']);
});

test('an email with two labels comes once, and one deleted meanwhile is left out', async t => {
    const gone = mail({subject: 'gone'});
    gone.gone = true;
    fakeGmail(t, {labels: LABELS, messages: [mail({subject: 'twice', labels: ['INBOX', 'L1']}), gone]});
    const {account, bridge} = gmail();
    const found = await bridge.searchInboxByFilter(account, {includeBody: false});
    assert.deepEqual(found.map(m => [m.subject, m.body]), [['twice', '']]);
});

test('a listing longer than a page is read to its end', async t => {
    const messages = Array.from({length: 501}, (_, i) => mail({
        subject: i === 500 ? 'last' : `n${i}`,
        age: 1 + i / 1000
    }));
    const requests = fakeGmail(t, {labels: [], messages});
    skipWaits(t);
    const {account, bridge} = gmail();
    const found = await bridge.searchInboxByFilter(account, {subjectPattern: /^last$/});
    assert.equal(found.length, 1);
    assert.equal(requests.filter(r => r.route === 'messages').length, 2);
});

test('locateEmail finds an email from what was kept about it', async t => {
    const wanted = mail({subject: 'Rate request 77', labels: ['L2'], age: 5});
    fakeGmail(t, {labels: LABELS, messages: [wanted, mail({subject: 'Rate request 78'})]});
    const {bridge} = gmail();
    const found = await bridge.locateEmail({subject: 'RE: Rate request 77', sender: 'jo@example.com'});
    assert.equal(found.entryId, wanted.id);
});

// ── One email ────────────────────────────────────────────────────────────

test('readEmailBody splits the reply from the thread it quotes', async t => {
    const message = mail({
        subject: 'RE: Rate',
        text: 'All in $900.\r\n\r\nOn Tue, Jul 21, 2026 at 9:14 AM Al <al@example.com> wrote:\r\n> Rate?'
    });
    fakeGmail(t, {messages: [message]});
    const {bridge} = gmail();
    const read = await bridge.readEmailBody(message.id, {includeQuoted: true});
    assert.equal(read.body, 'All in $900.');
    assert.match(read.quotedOriginal, /> Rate\?/);
});

test('an id is looked for in the mailbox its row names, or in each when it names none', async t => {
    const message = mail({subject: 'b only'});
    const requests = fakeGmail(t, {
        messages: [message],
        answer: r => r.token === 'a@example.com' ? new Response('{"error":{"message":"no"}}', {status: 404}) : undefined,
    });
    const bridge = createGmailBridge({
        accounts: () => ['a@example.com', 'b@example.com'],
        accessToken: account => account
    });
    assert.equal((await bridge.readEmailBody(message.id)).subject, 'b only');
    assert.deepEqual(requests.map(r => r.token), ['a@example.com', 'b@example.com']);
    await assert.rejects(bridge.readEmailBody({
        entryId: message.id,
        storeId: 'A@example.com'
    }), e => e.code === 'NOT_FOUND');
});

test('an id from Outlook is refused before anything is asked', async t => {
    const requests = fakeGmail(t);
    const {bridge} = gmail();
    for (const id of ['48213', '0'.repeat(140), '../labels', '19000000000000zz']) {
        await assert.rejects(bridge.readEmailBody(id), error => error.code === 'INVALID_REQUEST', id);
    }
    assert.equal(requests.length, 0);
});

test('an address that is not signed in is ACCOUNT_NOT_FOUND', async t => {
    fakeGmail(t);
    const {bridge} = gmail();
    await assert.rejects(bridge.readInboxEmails('other@example.com'), error => error.code === 'ACCOUNT_NOT_FOUND');
});

// ── Attachments ──────────────────────────────────────────────────────────

test('attachments are saved in the order asked, under safe names that overwrite nothing', async t => {
    const message = mail({subject: 'files', files: ['a.pdf', '..\\..\\evil.pdf']});
    message.payload.parts.push({mimeType: 'text/csv', filename: 'small.csv', body: {size: 2, data: b64('ok')}});
    fakeGmail(t, {messages: [message]});
    const {account, bridge} = gmail();
    const destDir = tempDir();
    fs.writeFileSync(path.join(destDir, 'a.pdf'), 'mine');
    const saved = await bridge.saveEmailAttachments({
        entryId: message.id,
        storeId: account
    }, ['small.csv', 'A.PDF', '..\\..\\evil.pdf'], {destDir});
    assert.deepEqual(saved.map(s => path.relative(destDir, s.path)), ['small.csv', 'a (1).pdf', '.._.._evil.pdf']);
    assert.deepEqual(saved.map(s => fs.readFileSync(s.path, 'utf8')), ['ok', 'PDF', 'PDF']);
    assert.equal(fs.readFileSync(path.join(destDir, 'a.pdf'), 'utf8'), 'mine');
    assert.equal(saved[1].fileName, 'a.pdf');
});

test('a name that matches nothing saves nothing, and says what the email carries', async t => {
    const message = mail({subject: 'files', files: ['a.pdf']});
    fakeGmail(t, {messages: [message]});
    const {bridge} = gmail();
    const destDir = tempDir();
    await assert.rejects(bridge.saveEmailAttachments(message.id, ['a.pdf', 'b.pdf'], {destDir}),
        error => error.code === 'NOT_FOUND' && error.kind === 'attachment' && /a\.pdf/.test(error.message));
    assert.deepEqual(fs.readdirSync(destDir), []);
});

// ── Decoding ─────────────────────────────────────────────────────────────

const withHeaders = headers => ({
    id: '1',
    payload: {headers: Object.entries(headers).map(([name, value]) => ({name, value}))}
});

test('headers are decoded, and a sender with no name goes by the address', () => {
    const message = withHeaders({
        SUBJECT: '=?gb2312?B?0a+82w==?= =?utf-8?Q?_rate=3F?=',
        From: '=?utf-8?Q?Doe=2C_Jo?= <jo@example.com>',
        To: '=?utf-8?Q?Doe=2C_Jo?= <jo@example.com>, <al@example.com>',
    });
    assert.equal(header(message.payload, 'subject'), '询价 rate?');
    assert.deepEqual(senderOf(message), {senderName: 'Doe, Jo', senderEmail: 'jo@example.com'});
    assert.deepEqual(senderOf(withHeaders({From: 'jo@example.com'})), {
        senderName: 'jo@example.com',
        senderEmail: 'jo@example.com'
    });
    assert.deepEqual(recipientsOf(message), {
        names: 'Doe, Jo; al@example.com',
        addresses: 'jo@example.com; al@example.com'
    });
});

test('a body is read in its own charset, and as UTF-8 when it is that whatever it says', () => {
    const body = (bytes, charset) => bodyText({
        id: '1', payload: {
            mimeType: 'text/plain', headers: [{name: 'Content-Type', value: `text/plain; charset="${charset}"`}],
            body: {data: Buffer.from(bytes).toString('base64url')},
        }
    });
    assert.equal(body([0xd1, 0xaf, 0xbc, 0xdb], 'gb2312'), '询价');
    assert.equal(body(Buffer.from('询价'), 'gb2312'), '询价');
    assert.equal(body([0x1b, 0x24, 0x42, 0x46, 0x7c, 0x1b, 0x28, 0x42], 'iso-2022-jp'), '日');
    assert.equal(body([0xe9], 'made-up'), 'é');
});

test('the text is made from the HTML, else it’s the plain text, and never an attached email’s', () => {
    const attached = {
        mimeType: 'message/rfc822',
        filename: 'fwd.eml',
        body: {size: 9},
        parts: [textPart('text/plain', 'not mine')]
    };
    const message = (...parts) => ({id: '1', payload: {mimeType: 'multipart/mixed', filename: '', parts}});
    assert.equal(bodyText(message(attached, {
        mimeType: 'multipart/alternative',
        parts: [textPart('text/plain', 'plain'), textPart('text/html', '<p>html</p>')]
    })), 'html');
    assert.equal(bodyText(message(textPart('text/plain', 'plain'), textPart('text/html', '<style>p{}</style><p> </p>'))), 'plain');
    assert.equal(bodyText(message(attached, textPart('text/html', '<p>html</p>'))), 'html');
    assert.equal(bodyText(message(textPart('text/plain', ' \r\n'), textPart('text/html', '<p>html</p>'))), 'html');
    assert.equal(bodyText(message(attached)), '');
    // The rule above a signature, which the plain-text version leaves out.
    assert.match(bodyText(message(textPart('text/plain', 'Remark\nB.rgds'), textPart('text/html', '<p>Remark</p><hr><p>B.rgds</p>'))),
        /^Remark\s+_{10,}\s+B\.rgds$/);
});

test('HTML becomes lines: one a paragraph, one a table row with tabs between cells', () => {
    assert.equal(htmlToText(`<html><head><style>p{color:red}</style></head><body>
        <!-- note --><p>Rate:&nbsp;<b>$900</b> &amp; fuel</p><p>Line one<br>line two</p>
        <table><tr><td>Base</td> <td>&#36;900</td></tr><tr><td>Fuel</td><td>&#x24;90</td></tr></table></body></html>`),
        'Rate: $900 & fuel\n\nLine one\nline two\n\nBase\t$900\nFuel\t$90');
    assert.equal(htmlToText('a &lt;b&gt; &bogus; &#0;'), 'a <b> &bogus; &#0;');
});

test('an email that never closes what it opens takes no longer than another its size', () => {
    for (const opening of ['<!--', '<style ', '<title>', '<br ', '<p ', '<']) {
        const startedAt = performance.now();
        const text = htmlToText(`<p>Rate</p>${opening.repeat(200_000 / opening.length)}`);
        // It takes milliseconds. Read again from each opening, it took seconds.
        assert.ok(performance.now() - startedAt < 1_000, opening);
        assert.match(text, /^Rate/);
    }
    // What has an end is still found among what hasn't.
    assert.equal(htmlToText('<title>x<style>p{}</style>a<!-- b --><!-- c<br>d<p'), 'xa<!-- c\nd<p');
});

// ── Requests ─────────────────────────────────────────────────────────────

test('a token Google refuses is replaced once, for every request refused with it', async t => {
    const messages = Array.from({length: 5}, (_, i) => mail({subject: `n${i}`}));
    fakeGmail(t, {
        messages,
        answer: r => r.token === 'stale' ? new Response('{"error":{"message":"Invalid Credentials"}}', {status: 401}) : undefined
    });
    const asked = [];
    let current = 'fresh at first';
    const {account, bridge} = gmail({}, {
        accessToken: (_account, rejected) => {
            asked.push(rejected);
            if (rejected) current = 'renewed';
            return current;
        }
    });
    await bridge.readInboxEmails(account);
    assert.deepEqual(asked, [undefined]);
    asked.length = 0;
    current = 'stale';
    assert.equal((await bridge.readInboxEmails(account)).length, 5);
    assert.deepEqual(asked, [undefined, 'stale']);
});

test('a refusal that a new token does not fix is PERMISSION_DENIED, in Google’s words', async t => {
    for (const status of [401, 403]) {
        const requests = fakeGmail(t, {answer: () => new Response('{"error":{"message":"Gmail API has not been used"}}', {status})});
        const {account, bridge} = gmail();
        await assert.rejects(bridge.readInboxEmails(account),
            error => error.code === 'PERMISSION_DENIED' && /Gmail API has not been used/.test(error.message));
        assert.equal(requests.length, status === 401 ? 2 : 1);
    }
});

test('a busy Gmail is asked again, later each time, and given up on in the end', async t => {
    const waits = skipWaits(t);
    const busy = () => new Response('{"error":{"message":"Too many","errors":[{"reason":"rateLimitExceeded"}]}}', {status: 403});
    let refusals = 2;
    fakeGmail(t, {answer: () => refusals-- > 0 ? busy() : undefined});
    const {account, bridge} = gmail();
    assert.deepEqual(await bridge.readInboxEmails(account), []);
    assert.equal(waits.length, 2);
    assert.ok(waits[0] >= 1000 && waits[1] >= 2000);
    refusals = Infinity;
    await assert.rejects(bridge.readInboxEmails(account), error => error instanceof GmailApiError
        && error.code === 'API_FAILED' && error.status === 403 && error.reason === 'rateLimitExceeded');
});

test('no connection is API_FAILED, saying why', async t => {
    skipWaits(t);
    fakeGmail(t, {
        answer: () => {
            throw new TypeError('fetch failed', {cause: new Error('getaddrinfo ENOTFOUND gmail.googleapis.com')});
        }
    });
    const {account, bridge} = gmail();
    await assert.rejects(bridge.readInboxEmails(account),
        error => error.code === 'API_FAILED' && error.status === 0 && /ENOTFOUND/.test(error.message));
});

test('a request is cut off by the caller’s signal and by the time allowed', async t => {
    fakeGmail(t, {
        answer: (_r, init) => new Promise((_resolve, reject) => {
            init.signal.addEventListener('abort', () => reject(init.signal.reason));
        })
    });
    const controller = new AbortController();
    const {account, bridge} = gmail({signal: controller.signal});
    const call = bridge.readInboxEmails(account);
    setImmediate(() => controller.abort());
    await assert.rejects(call, error => error.code === 'ABORTED' && error.runner === 'gmail');
    // The timer behind a time allowance doesn't keep the process alive by itself.
    const alive = setTimeout(() => undefined, 5_000);
    await assert.rejects(gmailTimed(20), error => error.code === 'TIMEOUT' && error.timeoutMs === 20);
    clearTimeout(alive);

    function gmailTimed(timeoutMs) {
        const timed = gmail({timeoutMs});
        return timed.bridge.readInboxEmails(timed.account);
    }
});

test('the debug hook sees each request and never the token', async t => {
    fakeGmail(t, {messages: [mail({subject: 'a'})]});
    const events = [];
    const {account, bridge} = gmail({debug: event => events.push(event)}, {accessToken: () => 'ya29.secret'});
    await bridge.readInboxEmails(account);
    assert.equal(events.length, 3);
    assert.ok(events.every(e => e.runner === 'gmail' && e.script.startsWith('GET /gmail/v1/users/me/')));
    assert.ok(!JSON.stringify(events).includes('ya29'));
});

test('requests are booked so that no minute goes over the quota, in the order made', () => {
    const bookings = [];
    const now = 1_000_000;
    const at = Array.from({length: 300}, () => book(bookings, 60, now));
    const perMinute = UNITS_PER_MINUTE / 60;
    assert.equal(at[perMinute - 1], now, 'a minute’s worth goes at once');
    assert.equal(at[perMinute], now + 60_000);
    assert.equal(at[perMinute * 2], now + 120_000);
    assert.deepEqual(at, [...at].sort((a, b) => a - b));
    for (const start of at) {
        const spent = bookings.filter(b => b.at > start - 60_000 && b.at <= start).reduce((sum, b) => sum + b.units, 0);
        assert.ok(spent <= UNITS_PER_MINUTE);
    }
    assert.equal(book(bookings, 60, now + 600_000), now + 600_000);
    assert.equal(bookings.length, 1, 'what is over a minute old is forgotten');
});

test('a request waits only until there is room for it, whatever those before it cost', () => {
    const bookings = [...Array.from({length: 269}, () => ({at: 0, units: 20})), {at: 59_000, units: 20}];
    assert.equal(book(bookings, 60, 59_500), 60_000);
});

/**
 * What `call` comes to on a clock of its own, which moves on once every request that
 * can be answered has been. `requests` is the list fakeGmail gave.
 */
async function onFastClock(t, requests, call) {
    let settled = false;
    const outcome = call().finally(() => {
        settled = true;
    });
    outcome.catch(() => undefined);
    while (!settled) {
        for (let quiet = 0, seen = -1; quiet < 5; quiet = requests.length === seen ? quiet + 1 : 0) {
            seen = requests.length;
            await new Promise(setImmediate);
        }
        if (!settled) t.mock.timers.tick(5_000);
    }
    return outcome;
}

test('a search takes as long as its quota does, unless its caller set a ceiling, and never reads a subject twice', async t => {
    t.mock.timers.enable({apis: ['setTimeout', 'Date'], now: 1_800_000_000_000});
    // Five minutes, a search's own budget, is time for about 1,350 subjects.
    const messages = Array.from({length: 1_700}, (_, i) => mail({subject: `n${i}`}));
    const requests = fakeGmail(t, {messages});
    const subjectsRead = () => requests.filter(r => r.query.get('format') === 'metadata').length;
    const {account, bridge} = gmail();
    const search = (options = {}) => onFastClock(t, requests, () =>
        bridge.withOptions(options).searchInboxByFilter(account, {subjectPattern: /^n1699$/}));

    const startedAt = Date.now();
    await assert.rejects(search({timeoutMs: 120_000}), error => error.code === 'TIMEOUT');
    assert.equal(Date.now() - startedAt, 120_000);
    const before = subjectsRead();
    assert.ok(before > 500 && before < 1_000, `${before} read in two minutes`);

    // Goes on from there, for longer than its budget if it has to.
    assert.equal((await search()).length, 1);
    assert.equal(subjectsRead(), 1_700);
    messages.push(mail({subject: 'new', age: 0}));
    await search();
    assert.equal(subjectsRead(), 1_701);

    const other = gmail();
    const from = Date.now();
    const found = await onFastClock(t, requests, () => other.bridge.searchInboxByFilter(other.account, {subjectPattern: /^n1699$/}));
    assert.equal(found.length, 1);
    assert.equal(Date.now() - from, 360_000, 'a minute more than a search’s own budget');
});

test('a request Google never answers is still ended, by the budget of what it was for', async t => {
    t.mock.timers.enable({apis: ['setTimeout', 'Date'], now: 1_800_000_000_000});
    const requests = fakeGmail(t, {
        answer: (_r, init) => new Promise((_resolve, reject) => {
            init.signal.addEventListener('abort', () => reject(init.signal.reason));
        })
    });
    const {account, bridge} = gmail();
    const startedAt = Date.now();
    await assert.rejects(onFastClock(t, requests, () => bridge.readInboxEmails(account)),
        error => error.code === 'TIMEOUT' && error.timeoutMs === 120_000);
    assert.equal(Date.now() - startedAt, 120_000);
});

test('a token that never comes is given up on when the time is up', async t => {
    fakeGmail(t);
    const {account, bridge} = gmail({timeoutMs: 20}, {accessToken: () => new Promise(() => undefined)});
    const alive = setTimeout(() => undefined, 5_000);
    await assert.rejects(bridge.readInboxEmails(account), error => error.code === 'TIMEOUT');
    clearTimeout(alive);
});

test('a sign-in that lapses is heard of at once, with the quota spent too', async t => {
    // 5,346 units for the folder and 54 for the labels: all there are for a minute.
    const labels = Array.from({length: 53}, (_, i) => ({id: `L${i}`, name: `INBOX/${i}`, type: 'user'}));
    fakeGmail(t, {
        labels, messages: Array.from({length: 89}, (_, i) => mail({subject: `n${i}`})),
        answer: ({route}) => {
            if (route === 'labels/L52') return new Response('{"error":{"message":"Invalid Credentials"}}', {status: 401});
            return route.startsWith('labels/') ? new Response('{"messagesTotal":3}') : undefined;
        },
    });
    const {account, bridge} = gmail({}, {
        accessToken: async (_account, rejected) => {
            if (rejected) throw new GmailSignInError('It has lapsed.');
            return 'token';
        }
    });
    await bridge.readInboxEmails(account, {limit: 89});
    const startedAt = Date.now();
    await assert.rejects(bridge.listInboxFolders(account), /It has lapsed/);
    assert.ok(Date.now() - startedAt < 5_000);
});

// ── Read-only ────────────────────────────────────────────────────────────

test('only what Gmail has no counterpart for is refused, before it is asked', async t => {
    const requests = fakeGmail(t);
    const {account, bridge} = gmail();
    const map = bridge.capabilities();
    assert.deepEqual(Object.keys(map).filter(name => !map[name]).sort(), ['editEmailTemplate', 'purgeDeletedItems', 'readSelectedEmail']);
    const refused = [() => bridge.readSelectedEmail(), () => bridge.editEmailTemplate('x', 'y'), () => bridge.purgeDeletedItems(account)];
    for (const call of refused) await assert.rejects(call(), error => error.code === 'NOT_IMPLEMENTED' && /Gmail/.test(error.message));
    assert.equal(requests.length, 0);
    assert.deepEqual(Object.keys(capabilities()).sort(), Object.keys(map).sort());
});

test('reading an account sends nothing but reads', async t => {
    const requests = fakeGmail(t, {labels: LABELS, messages: [mail({subject: 'a', files: ['a.pdf']})]});
    const {account, bridge} = gmail();
    const [row] = await bridge.readInboxEmails(account);
    await bridge.listInboxFolders(account);
    await bridge.searchInboxByFilter(account, {subjectLike: '*a*'});
    await bridge.saveEmailAttachment(row, 'a.pdf', {destDir: tempDir()});
    assert.ok(requests.length > 0);
    assert.ok(requests.every(r => r.method === 'GET' && r.host === 'gmail.googleapis.com'));
});
