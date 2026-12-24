// The public operations over a fake backend: what each one validates, which
// defaults it applies, and the shared work it does before a platform sees the
// request. Runs anywhere — this is the layer both platforms have in common.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');

const {createOperations} = require('../dist/bridge.js');
const {fakeBackend, rawEmail, tempFileWith} = require('./support.js');

const ACCOUNT = 'me@example.com';

function setup(overrides) {
    const fake = fakeBackend(overrides);
    return {...fake, outlook: createOperations(fake.backend)};
}

async function rejectsWith(promise, code) {
    await assert.rejects(promise, error => {
        assert.equal(error.code, code, error.message);
        return true;
    });
}

// ── Reading ──────────────────────────────────────────────────────────────

test('listEmails applies its defaults and trims the account', async () => {
    const {outlook, last} = setup();
    await outlook.listEmails(`  ${ACCOUNT} `);
    const [request] = last('listEmails').args;
    assert.equal(request.account, ACCOUNT);
    assert.deepEqual(request.folder, {rootId: 6, rootLabel: 'Inbox', segments: []});
    assert.equal(request.daysBack, 60);
    assert.equal(request.limit, 50);
    assert.equal(request.includeBody, true);
});

test('listEmails resolves a folder and clamps counts into range', async () => {
    const {outlook, last} = setup();
    await outlook.listEmails(ACCOUNT, {folder: 'Sent Items\\2026', daysBack: 0, limit: 7.9, includeBody: false});
    const [request] = last('listEmails').args;
    assert.deepEqual(request.folder, {rootId: 5, rootLabel: 'Sent Items', segments: ['2026']});
    assert.equal(request.folderLabel, 'Sent Items\\2026');
    assert.equal(request.daysBack, 1);
    assert.equal(request.limit, 7);
    assert.equal(request.includeBody, false);
});

test('a blank folder means the Inbox root; a folder of only separators is refused', async () => {
    const {outlook, last} = setup();
    await outlook.listEmails(ACCOUNT, {folder: '   '});
    assert.equal(last('listEmails').args[0].folder.rootId, 6);
    await rejectsWith(outlook.listEmails(ACCOUNT, {folder: '\\\\'}), 'INVALID_REQUEST');
});

test('a full folder path to the Inbox itself names the Inbox root', async () => {
    const {outlook, last} = setup();
    await outlook.listEmails(ACCOUNT, {folder: '\\\\me@example.com\\Inbox'});
    assert.deepEqual(last('listEmails').args[0].folder, {rootId: 6, rootLabel: 'Inbox', segments: []});
});

test('listFolders starts at the Inbox unless asked for the top of the mailbox', async () => {
    const {outlook, last, calls} = setup();
    await outlook.listFolders(ACCOUNT);
    assert.deepEqual(last('listFolders').args[0], {account: ACCOUNT, from: 'inbox'});
    await outlook.listFolders(ACCOUNT, {from: 'mailbox'});
    assert.deepEqual(last('listFolders').args[0], {account: ACCOUNT, from: 'mailbox'});
    const before = calls.length;
    await assert.rejects(outlook.listFolders(ACCOUNT, {from: 'root'}),
        error => error.code === 'INVALID_REQUEST' && /'inbox', 'mailbox' \(got 'root'\)/.test(error.message));
    assert.equal(calls.length, before);
});

test('arguments of the wrong type never reach the backend', async () => {
    const {outlook, calls} = setup();
    await rejectsWith(outlook.listEmails(ACCOUNT, {daysBack: '7; Remove-Item x'}), 'INVALID_REQUEST');
    await rejectsWith(outlook.listEmails(''), 'INVALID_REQUEST');
    await rejectsWith(outlook.searchInbox(ACCOUNT, {subjectLike: /not a glob/}), 'INVALID_REQUEST');
    await rejectsWith(outlook.moveEmails(ACCOUNT, 'not-an-array', 'Archive'), 'INVALID_REQUEST');
    assert.equal(calls.length, 0);
});

test('searchInbox normalizes its options', async () => {
    const {outlook, last} = setup();
    await outlook.searchInbox(ACCOUNT, {
        subjectLike: ' *invoice* ',
        includeFolders: [' Clients '],
        includeBody: false,
    });
    const [request] = last('searchInbox').args;
    assert.equal(request.daysBack, 60);
    assert.equal(request.subjectLike, '*invoice*');
    assert.deepEqual(request.includeFolders, ['Clients']);
    assert.equal(request.includeBody, false);
});

test('whatever reads an email gives the same thing: the sender\'s text whole, apart from the thread it quotes', async () => {
    const raw = rawEmail({
        entryId: 'E1',
        storeId: 'S1',
        folderPath: '\\\\me@example.com\\Inbox',
        subject: 'S',
        senderName: 'Jo',
        senderEmail: 'jo@x.com',
        receivedTime: '2026-09-01 10:00',
        attachmentNames: ['a.pdf'],
        body: `${'a'.repeat(20_000)}\n\n-----Original Message-----\n${'q'.repeat(20_000)}`,
    });
    const {outlook, last} = setup({
        getAccounts: () => [ACCOUNT], listEmails: () => [raw], searchInbox: () => [raw],
        readEmail: () => raw, readSelectedEmail: () => raw,
    });
    const email = {...raw, body: 'a'.repeat(20_000), quoted: `-----Original Message-----\n${'q'.repeat(20_000)}`};
    assert.deepEqual(await outlook.readEmail({entryId: 'E1', storeId: ' S1 ', subject: 'ignored'}), email);
    assert.deepEqual(last('readEmail').args, [{entryId: 'E1', storeId: 'S1'}]);
    assert.deepEqual(await outlook.readSelectedEmail(), email);
    assert.deepEqual(await outlook.listEmails(ACCOUNT), [email]);
    assert.deepEqual(await outlook.searchInbox(ACCOUNT), [email]);
    assert.deepEqual(await outlook.locateEmail({subject: 'S', sender: 'jo@x.com'}), email);
});

test('a search answers newest first, whatever order the folders were walked in', async () => {
    const at = (entryId, receivedTime) => rawEmail({entryId, receivedTime});
    const {outlook} = setup({
        searchInbox: () => [
            at('MID', '2026-09-01 10:00'), at('UNDATED', ''), at('OLD', '2026-08-30 23:59'), at('NEW', '2026-09-01 10:01'),
        ],
    });
    assert.deepEqual((await outlook.searchInbox(ACCOUNT)).map(e => e.entryId), ['NEW', 'MID', 'OLD', 'UNDATED']);
});

test('an email can be passed back in as the one to act on', async () => {
    const {outlook, last} = setup();
    const row = {entryId: 'E9', storeId: 'S9', subject: 'Hello', body: 'Hi'};
    await outlook.openEmail(row);
    assert.deepEqual(last('openEmail').args[0], {entryId: 'E9', storeId: 'S9'});
    await outlook.openEmail({entryId: 'E10'});
    assert.deepEqual(last('openEmail').args[0], {entryId: 'E10'});
    await rejectsWith(outlook.openEmail('E10'), 'INVALID_REQUEST');
});

// ── Finding an email again ───────────────────────────────────────────────

const match = fields => rawEmail({entryId: 'X', storeId: 'S', ...fields});

test('locateEmail needs two fields to tell an email from its thread', async () => {
    const {outlook, calls} = setup();
    await rejectsWith(outlook.locateEmail({subject: 'RE: Offer'}), 'INVALID_REQUEST');
    await rejectsWith(outlook.locateEmail({subject: 'RE: Offer', receivedTime: 'last Tuesday'}), 'INVALID_REQUEST');
    assert.equal(calls.length, 0);
});

test('locateEmail narrows the search, starts with the mailbox the folder names, and prefers the exact minute', async () => {
    const searched = [];
    const {outlook} = setup({
        getAccounts: () => ['me@example.com', 'team@example.com'],
        searchInbox: request => {
            searched.push(request);
            if (request.account !== 'team@example.com') return [];
            return [
                match({
                    entryId: 'DAY',
                    subject: 'RE: FW: Rate for Savannah',
                    senderEmail: 'jo@x.com',
                    receivedTime: '2026-09-01 08:00'
                }),
                match({
                    entryId: 'MIN',
                    subject: 'Re: Rate for Savannah',
                    senderEmail: 'Jo@X.com',
                    receivedTime: '2026-09-01 14:32'
                }),
                match({
                    entryId: 'OTHER',
                    subject: 'RE: Rate for Savannah',
                    senderEmail: 'amy@x.com',
                    receivedTime: '2026-09-01 14:32'
                }),
            ];
        },
    });
    const found = await outlook.locateEmail({
        subject: 'RE: Rate for Savannah',
        sender: 'Jo Doe <jo@x.com>',
        receivedTime: '2026-09-01T14:32',
        folderPath: '\\\\team@example.com\\Inbox\\Savannah',
    });
    assert.equal(found.entryId, 'MIN');
    assert.equal(searched.length, 1, 'the named mailbox answered, so no other was searched');
    assert.equal(searched[0].account, 'team@example.com');
    assert.equal(searched[0].subjectLike, '*Rate for Savannah*');
    assert.equal(searched[0].includeBody, false);
    assert.ok(searched[0].daysBack >= 2);
});

test('locateEmail returns null rather than an email that disagrees on any field', async () => {
    const {outlook} = setup({
        getAccounts: () => ['me@example.com'],
        searchInbox: () => [match({
            subject: 'RE: Offer',
            senderName: 'Amy',
            senderEmail: 'amy@x.com',
            receivedTime: '2026-09-01 10:00'
        })],
    });
    assert.equal(await outlook.locateEmail({subject: 'Offer', sender: 'jo@x.com'}), null);
    assert.equal(await outlook.locateEmail({subject: 'Offer', receivedTime: '2026-09-02'}), null);
    const byName = await outlook.locateEmail({sender: 'amy', receivedTime: '2026-09-01 10:00'});
    assert.equal(byName.senderEmail, 'amy@x.com');
});

test('locateEmail skips a mailbox it cannot read, and fails only when none could be', async () => {
    const {outlook} = setup({
        getAccounts: () => ['broken@example.com', 'me@example.com'],
        searchInbox: request => {
            if (request.account === 'broken@example.com') throw new Error('store offline');
            return [match({entryId: 'OK', subject: 'Offer', senderEmail: 'jo@x.com'})];
        },
    });
    assert.equal((await outlook.locateEmail({subject: 'Offer', sender: 'jo@x.com'})).entryId, 'OK');
    await assert.rejects(outlook.locateEmail({
        subject: 'Offer',
        sender: 'jo@x.com',
        emailAccount: 'broken@example.com'
    }), /store offline/);
});

// ── Sending ──────────────────────────────────────────────────────────────

test('sendEmail splits recipients, keeping display names whole', async () => {
    const {outlook, last} = setup();
    await outlook.sendEmail(ACCOUNT, {
        to: '"Doe, Jo" <jo@example.com>; b@example.com, c@example.com',
        cc: ['d@example.com', 'e@example.com;f@example.com'],
        subject: 'Hi',
        htmlBody: '<p>x</p>',
    });
    const [request] = last('sendEmail').args;
    assert.deepEqual(request.to, ['"Doe, Jo" <jo@example.com>', 'b@example.com', 'c@example.com']);
    assert.deepEqual(request.cc, ['d@example.com', 'e@example.com', 'f@example.com']);
    assert.deepEqual(request.bcc, []);
    assert.equal(request.as, 'window', 'left open for review by default');
});

test('what becomes of an email is one choice of three, and never a guess', async () => {
    const {outlook, last, calls} = setup();
    const compose = {
        sendEmail: as => outlook.sendEmail(ACCOUNT, {to: 'a@example.com', subject: 's', htmlBody: 'b', as}),
        replyToEmail: as => outlook.replyToEmail(ACCOUNT, {entryId: 'E1'}, {htmlBody: 'b', as}),
    };
    for (const [name, run] of Object.entries(compose)) {
        for (const as of ['window', 'draft', 'send']) {
            await run(as);
            assert.equal(last(name).args[0].as, as, name);
        }
        await run(undefined);
        assert.equal(last(name).args[0].as, 'window', `${name}: nothing is sent unless asked for`);
        const before = calls.length;
        for (const wrong of ['sent', 'SEND', true]) await rejectsWith(run(wrong), 'INVALID_REQUEST');
        assert.equal(calls.length, before, `${name}: refused before anything is composed`);
    }
});

test("sendEmail hands back the backend's draft id", async () => {
    const {outlook} = setup({
        sendEmail: request => ({draftEntryId: request.as === 'draft' ? 'D1' : ''}),
    });
    const base = {to: 'a@example.com', subject: 's', htmlBody: 'b'};
    assert.deepEqual(await outlook.sendEmail(ACCOUNT, {...base, as: 'draft'}), {draftEntryId: 'D1'});
    assert.deepEqual(await outlook.sendEmail(ACCOUNT, base), {draftEntryId: ''});
});

test('sendEmail resolves attachments to absolute paths and refuses missing ones', async () => {
    const {outlook, last} = setup();
    const file = tempFileWith('report.pdf');
    const relative = path.relative(process.cwd(), file);
    await outlook.sendEmail(ACCOUNT, {
        to: 'a@example.com',
        subject: 's',
        htmlBody: 'b',
        attachments: [relative]
    });
    assert.deepEqual(last('sendEmail').args[0].attachments, [file]);
    await rejectsWith(
        outlook.sendEmail(ACCOUNT, {
            to: 'a@example.com',
            subject: 's',
            htmlBody: 'b',
            attachments: ['/no/such/file.pdf']
        }),
        'NOT_FOUND',
    );
});

test('an email sent immediately needs a recipient; a draft does not', async () => {
    const {outlook} = setup();
    await rejectsWith(outlook.sendEmail(ACCOUNT, {
        subject: 's',
        htmlBody: 'b',
        as: 'send'
    }), 'INVALID_REQUEST');
    await outlook.sendEmail(ACCOUNT, {subject: 's', htmlBody: 'b'});
});

const SIGNATURE_FILE = '<html><head><style>p{}</style></head><body><b>Jo</b></body></html>';

test('sendEmail signs inside a whole document, never after it', async () => {
    const {outlook, last} = setup({readSignatureHtml: () => SIGNATURE_FILE});
    await outlook.sendEmail(ACCOUNT, {
        subject: 's',
        htmlBody: '<html><body><p>Hello</p></body></html>',
        signatureName: 'Work',
    });
    assert.equal(last('sendEmail').args[0].htmlBody, '<html><body><p>Hello</p><br><b>Jo</b></body></html>');
});

test('sendEmail puts the signature in its placeholder, or after a fragment', async () => {
    const {outlook, last} = setup({readSignatureHtml: () => SIGNATURE_FILE});
    const base = {subject: 's', signatureName: 'Work'};
    await outlook.sendEmail(ACCOUNT, {...base, htmlBody: '<p>Hi</p><p>{{<span>SIGNATURE</span>}}</p><p>PS</p>'});
    assert.equal(last('sendEmail').args[0].htmlBody, '<p>Hi</p><p><b>Jo</b></p><p>PS</p>');
    await outlook.sendEmail(ACCOUNT, {...base, htmlBody: '<p>Hi</p>'});
    assert.equal(last('sendEmail').args[0].htmlBody, '<p>Hi</p><br><b>Jo</b>');
});

test('sendEmail checks the request before reading a signature, and names the ones there are', async () => {
    const {outlook, calls} = setup({readSignatureHtml: () => '', listSignatures: () => ['Home']});
    await rejectsWith(outlook.sendEmail(ACCOUNT, {
        subject: 's', htmlBody: 'b', as: 'send', signatureName: 'Work',
    }), 'INVALID_REQUEST');
    assert.equal(calls.length, 0);
    await assert.rejects(
        outlook.sendEmail(ACCOUNT, {subject: 's', htmlBody: 'b', signatureName: 'Work'}),
        error => error.code === 'NOT_FOUND' && error.kind === 'signature' && /Home/.test(error.message),
    );
    assert.ok(!calls.some(call => call.name === 'sendEmail'), 'nothing is sent unsigned');
});

const SECTIONED_TEMPLATE = [
    '<html><head><style>p{margin:0}</style></head><body>',
    '<p>Hello,</p>',
    '<p>[[YES]]Accepted.[[/YES]]</p>',
    '<p>[[NO]]Declined.[[/NO]]</p>',
    '<p>{{NOTE}}</p>',
    '<p>{{SIGNATURE}}</p>',
    '</body></html>',
].join('');

const templateFolder = (htmlBody, placeholders) => request => ({
    folderFound: true,
    folderPath: '\\\\me\\Templates',
    templates: [{
        entryId: 'T1',
        subject: 'Notice',
        htmlBody,
        bodyPreview: '',
        sections: ['YES', 'NO'],
        placeholders,
        lastModified: ''
    }],
    availableFolders: [],
    request,
});

test('sendEmail writes a new email from a template, keeping its whole document', async () => {
    const {outlook, last, calls} = setup({
        readTemplateEmails: templateFolder(SECTIONED_TEMPLATE, ['NOTE', 'SIGNATURE']),
        readSignatureHtml: () => SIGNATURE_FILE,
    });
    await outlook.sendEmail(ACCOUNT, {
        to: 'ops@example.com',
        subject: 'B/L 123 received',
        templateSubject: 'Notice',
        templateSection: 'yes',
        templatePlaceholders: {NOTE: 'ETA 5-Oct.'},
        signatureName: 'Work',
        as: 'draft',
    });
    assert.deepEqual(calls.find(call => call.name === 'readTemplateEmails').args[0], {
        account: ACCOUNT,
        folder: 'Templates',
        limit: 50,
        includeBody: true,
        subject: 'Notice',
    });
    const [request] = last('sendEmail').args;
    assert.equal(request.subject, 'B/L 123 received', 'the email keeps its own subject, not the template’s');
    assert.match(request.htmlBody, /^<html><head><style>p\{margin:0\}<\/style><\/head><body>/);
    assert.match(request.htmlBody, /Accepted\./);
    assert.match(request.htmlBody, /ETA 5-Oct\./);
    assert.match(request.htmlBody, /<p><b>Jo<\/b><\/p><\/body><\/html>$/);
    assert.doesNotMatch(request.htmlBody, /Declined|\[\[|\{\{/);
    assert.equal(request.as, 'draft');
});

test('a template with no signature placeholder is signed inside its document', async () => {
    const {outlook, last} = setup({
        readTemplateEmails: templateFolder('<html><body><p>Hello</p></body></html>', []),
        readSignatureHtml: () => SIGNATURE_FILE,
    });
    await outlook.sendEmail(ACCOUNT, {
        subject: 's',
        templateSubject: 'Notice',
        signatureName: 'Work'
    });
    assert.equal(last('sendEmail').args[0].htmlBody, '<html><body><p>Hello</p><br><b>Jo</b></body></html>');
});

test('sendEmail refuses a template it cannot fill, sending nothing', async () => {
    const {outlook, calls} = setup({readTemplateEmails: templateFolder(SECTIONED_TEMPLATE, ['NOTE', 'SIGNATURE'])});
    await rejectsWith(outlook.sendEmail(ACCOUNT, {
        subject: 's', templateSubject: 'Notice', templateSection: 'YES',
    }), 'INVALID_REQUEST');
    assert.ok(!calls.some(call => call.name === 'sendEmail'));
});

test('sendEmail needs a body or a template, and checks the request before reading either', async () => {
    const {outlook, calls} = setup();
    await rejectsWith(outlook.sendEmail(ACCOUNT, {subject: 's'}), 'INVALID_REQUEST');
    await rejectsWith(outlook.sendEmail(ACCOUNT, {
        subject: 's', templateSubject: 'Notice', as: 'send',
    }), 'INVALID_REQUEST');
    // Placeholders with nothing to fill them in: refused as an email, not a reply.
    await assert.rejects(outlook.sendEmail(ACCOUNT, {
        subject: 's', htmlBody: '', templatePlaceholders: {NOTE: 'x'},
    }), error => error.code === 'INVALID_REQUEST' && /email/.test(error.message) && !/reply/i.test(error.message));
    assert.equal(calls.length, 0);
});

test('a body of its own with nothing to fill keeps a {{…}} it holds as text', async () => {
    const {outlook, last} = setup();
    await outlook.sendEmail(ACCOUNT, {subject: 's', htmlBody: '<p>Use {{name}} here</p>'});
    assert.equal(last('sendEmail').args[0].htmlBody, '<p>Use {{name}} here</p>');
});

test('replyToEmail puts a signature with no placeholder below the new text', async () => {
    const {outlook, last} = setup({readSignatureHtml: () => SIGNATURE_FILE});
    await outlook.replyToEmail(ACCOUNT, {entryId: 'E1'}, {
        htmlBody: '<html><body><p>Thanks.</p></body></html>',
        signatureName: 'Work',
    });
    assert.equal(last('replyToEmail').args[0].html, '<p>Thanks.</p><br><b>Jo</b>');
});

test('replyToEmail composes a template section, placeholders and signature before the backend sees it', async () => {
    const template = [
        '<html><body>',
        '<p>Hello,</p>',
        '<p>[[YES]]Accepted.[[/YES]]</p>',
        '<p>[[NO]]Declined.[[/NO]]</p>',
        '<p>{{NOTE}}</p>',
        '<p>{{SIGNATURE}}</p>',
        '</body></html>',
    ].join('');
    const {outlook, last, calls} = setup({
        readTemplateEmails: request => ({
            folderFound: true,
            folderPath: '\\\\me\\Templates',
            templates: [{
                entryId: 'T1',
                subject: 'Reply',
                htmlBody: template,
                bodyPreview: '',
                sections: ['YES', 'NO'],
                placeholders: ['NOTE', 'SIGNATURE'],
                lastModified: ''
            }],
            availableFolders: [],
            request,
        }),
        readSignatureHtml: () => '<html><body><b>Jo</b></body></html>',
    });
    await outlook.replyToEmail(ACCOUNT, {entryId: 'E1'}, {
        templateSubject: 'Reply',
        templateSection: 'yes',
        templatePlaceholders: {NOTE: 'See you.'},
        signatureName: 'Work',
        replyAll: true,
        as: 'draft',
    });
    const templateRead = calls.find(call => call.name === 'readTemplateEmails').args[0];
    assert.deepEqual(templateRead, {
        account: ACCOUNT,
        folder: 'Templates',
        limit: 50,
        includeBody: true,
        subject: 'Reply'
    });
    const [request] = last('replyToEmail').args;
    assert.match(request.html, /Accepted\./);
    assert.doesNotMatch(request.html, /Declined|\[\[|\{\{|<html|<body/);
    assert.match(request.html, /See you\./);
    assert.match(request.html, /<b>Jo<\/b>/);
    assert.equal(request.replyAll, true);
    assert.equal(request.as, 'draft');
});

test('replyToEmail names the signatures there are when one is missing', async () => {
    const {outlook} = setup({
        readSignatureHtml: () => '',
        listSignatures: () => ['Home', 'Work'],
    });
    await assert.rejects(
        outlook.replyToEmail(ACCOUNT, {entryId: 'E1'}, {
            htmlBody: '<p>{{SIGNATURE}}</p>',
            signatureName: 'Nope'
        }),
        error => error.code === 'NOT_FOUND' && error.kind === 'signature' && /Home, Work/.test(error.message),
    );
});

test("replyToEmail hands back the backend's draft id", async () => {
    const {outlook} = setup({
        replyToEmail: request => ({
            to: 'jo@x.com', subject: 'RE: s', repliedToSender: 'jo@x.com',
            draftEntryId: request.as === 'draft' ? 'D1' : '',
        }),
    });
    const base = {htmlBody: '<p>b</p>'};
    assert.equal((await outlook.replyToEmail(ACCOUNT, {entryId: 'E1'}, {...base, as: 'draft'})).draftEntryId, 'D1');
    assert.equal((await outlook.replyToEmail(ACCOUNT, {entryId: 'E1'}, {...base, as: 'send'})).draftEntryId, '');
});

test('replyToEmail needs a body or a template', async () => {
    const {outlook, calls} = setup();
    await rejectsWith(outlook.replyToEmail(ACCOUNT, {entryId: 'E1'}, {}), 'INVALID_REQUEST');
    assert.equal(calls.length, 0);
});

// ── Batches ──────────────────────────────────────────────────────────────

test('batch operations deduplicate ids and skip the backend for an empty batch', async () => {
    const {outlook, last, calls} = setup();
    await outlook.sendDrafts(ACCOUNT, ['a', ' b ', 'a']);
    assert.deepEqual(last('sendDrafts').args[0].entryIds, ['a', 'b']);
    const before = calls.length;
    assert.deepEqual(await outlook.deleteDrafts(ACCOUNT, []), {deleted: 0, failed: []});
    assert.deepEqual(await outlook.moveEmails(ACCOUNT, [], 'Archive'), {
        folderPath: '',
        folderCreated: false,
        movedEmails: [],
        failed: []
    });
    assert.deepEqual(await outlook.deleteEmails(ACCOUNT, []), {emails: [], failed: []});
    assert.equal(calls.length, before);
});

test('readBounceReport lists each sent message a recipient bounced from, and what no send explains', async () => {
    const {outlook, last} = setup({
        listBounces: () => [['Gone@a.com', 'dead@b.com'], [], ['alias@c.com', 'gone@a.com']].map(failedRecipients => ({failedRecipients})),
        readSentRecipientGroups: () => [
            {entryId: 'OLD', subject: 'Offer', sentOn: '2026-08-01 09:00', recipients: ['dead@b.com']},
            {entryId: 'NEW', subject: 'Offer', sentOn: '2026-08-10 09:00', recipients: ['GONE@a.com', 'ok@a.com']},
            {entryId: 'FINE', subject: 'Hello', sentOn: '2026-08-05 09:00', recipients: ['ok@a.com']},
        ],
    });
    const report = await outlook.readBounceReport(ACCOUNT, {daysBack: 14});
    assert.deepEqual(last('listBounces').args[0], {
        account: ACCOUNT,
        daysBack: 14,
        includeDeletedItems: true
    });
    assert.equal(last('readSentRecipientGroups').args[0].daysBack, 14);
    assert.deepEqual(report.bouncedAddresses, ['gone@a.com', 'dead@b.com', 'alias@c.com']);
    assert.deepEqual(report.sends.map(send => [send.entryId, send.failedRecipients, send.allFailed]), [
        ['NEW', ['gone@a.com'], false],
        ['OLD', ['dead@b.com'], true],
    ]);
    assert.deepEqual(report.sends[0].recipients, ['gone@a.com', 'ok@a.com']);
    assert.deepEqual(report.unmatchedAddresses, ['alias@c.com']);
});

test('listBounces looks in the Inbox only; the report counts those already deleted too', async () => {
    const {outlook, last} = setup();
    await outlook.listBounces(ACCOUNT, {daysBack: 7});
    assert.deepEqual(last('listBounces').args[0], {account: ACCOUNT, daysBack: 7, includeDeletedItems: false});
    await outlook.readBounceReport(ACCOUNT);
    assert.deepEqual(last('listBounces').args[0], {account: ACCOUNT, daysBack: 30, includeDeletedItems: true});
});

test('deleteEmails deletes for real only when asked', async () => {
    const {outlook, last} = setup();
    await outlook.deleteEmails(ACCOUNT, ['a']);
    assert.deepEqual(last('deleteEmails').args[0], {
        account: ACCOUNT,
        entryIds: ['a'],
        dryRun: false
    });
});

test('listDrafts asks for every draft, whole, unless told otherwise', async () => {
    const {outlook, last} = setup();
    await outlook.listDrafts(ACCOUNT);
    assert.deepEqual(last('listDrafts').args[0], {account: ACCOUNT, limit: undefined, includeBody: true});
    await outlook.listDrafts(ACCOUNT, {limit: 5, includeBody: false});
    assert.deepEqual(last('listDrafts').args[0], {account: ACCOUNT, limit: 5, includeBody: false});
});

// ── Attachments ──────────────────────────────────────────────────────────

test('saveEmailAttachments saves into a private directory by default', async () => {
    const {outlook, last} = setup();
    const [saved] = await outlook.saveEmailAttachments({entryId: 'E1', storeId: 'S1'}, ['invoice.pdf']);
    const [request] = last('saveEmailAttachments').args;
    assert.deepEqual(request.email, {entryId: 'E1', storeId: 'S1'});
    assert.deepEqual(request.fileNames, ['invoice.pdf']);
    assert.ok(fs.statSync(request.destDir).isDirectory());
    assert.equal(saved.fileName, 'invoice.pdf');
    fs.rmSync(request.destDir, {recursive: true, force: true});
});

test('a failed save removes the private directory it created', async () => {
    let destDir;
    const {outlook} = setup({
        saveEmailAttachments: request => {
            destDir = request.destDir;
            const {OutlookError} = require('../dist/errors.js');
            throw new OutlookError('NOT_FOUND', 'nope', {kind: 'attachment'});
        },
    });
    await rejectsWith(outlook.saveEmailAttachments({entryId: 'E1'}, ['x.pdf']), 'NOT_FOUND');
    assert.equal(fs.existsSync(destDir), false);
});

test('a named destination is created and resolved to an absolute path', async () => {
    const {outlook, last} = setup();
    const base = fs.mkdtempSync(path.join(os.tmpdir(), 'ob-dest-'));
    const relative = path.relative(process.cwd(), path.join(base, 'nested', 'dir'));
    await outlook.saveEmailAttachments({entryId: 'E1'}, ['a.pdf'], {destDir: relative});
    assert.equal(last('saveEmailAttachments').args[0].destDir, path.join(base, 'nested', 'dir'));
    assert.ok(fs.statSync(path.join(base, 'nested', 'dir')).isDirectory());
    fs.rmSync(base, {recursive: true, force: true});
});

// ── Templates ────────────────────────────────────────────────────────────

test('template operations apply their defaults', async () => {
    const {outlook, last} = setup();
    await outlook.readTemplateEmails(ACCOUNT);
    assert.deepEqual(last('readTemplateEmails').args[0], {
        account: ACCOUNT,
        folder: 'Templates',
        limit: 20,
        includeBody: true,
        subject: undefined
    });
    await outlook.saveTemplateEmail(ACCOUNT, {subject: ' Reply ', htmlBody: '<p>x</p>'});
    assert.deepEqual(last('saveTemplateEmail').args[0], {
        account: ACCOUNT,
        folder: 'Templates',
        subject: 'Reply',
        htmlBody: '<p>x</p>'
    });
});
