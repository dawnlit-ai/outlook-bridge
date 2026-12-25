// The macOS backend with its runner stubbed, so that this runs anywhere, CI included,
// where macScripts.test.js needs Outlook. Caller text must never escape its AppleScript
// literal, and a script's output must decode into the shape Windows returns.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const {execFileSync} = require('node:child_process');

const macRun = require('../dist/mac/run.js');
const {macBackend} = require('../dist/mac/index.js');
const {createOperations} = require('../dist/bridge.js');
const {captureScripts, tempDir, tempFileWith} = require('./support.js');

const {FIELD_SEP: FS, RECORD_SEP: RS, LIST_SEP: LS} = macRun;
const ACCOUNT = 'someone@example.com';
const outlook = createOperations(macBackend);

/** One framed record, the way the scripts emit them. */
function row(...fields) {
    return fields.join(FS) + RS;
}

/** A list field written by sanitizePositionalList, as an email's attachment names are. */
function names(...items) {
    return items.map(item => item + LS).join('');
}

/** Drive an operation with canned runner output, returning its result. */
async function decode(operation, responses) {
    let value;
    const {error} = await captureScripts(macRun, ['runOsaScript'], async () => {
        value = await operation();
    }, responses);
    if (error) throw error;
    return value;
}

// ── Caller text never escapes its AppleScript literal ────────────────────

/**
 * Breaks out of a literal that doesn't escape it, and runs as code. `OBPROBE` is plain
 * letters, so it survives escaping and can be found again.
 */
const PROBE = 'OBPROBE" & (do shell script "echo pwned") & "tail \\ back "dq" ’curly’';

/**
 * A script's code, and the decoded value of every double-quoted literal in it, with `--`
 * comments left out.
 */
function partition(script) {
    let code = '';
    const literals = [];
    let inString = false;
    let inComment = false;
    let current = '';
    for (let i = 0; i < script.length; i++) {
        const ch = script[i];
        if (inComment) {
            if (ch === '\n') inComment = false;
            continue;
        }
        if (inString) {
            if (ch === '\\') {
                const next = script[++i];
                current += next === 'n' ? '\n' : next === 't' ? '\t' : next === 'r' ? '\r' : next;
            } else if (ch === '"') {
                literals.push(current);
                current = '';
                inString = false;
            } else {
                current += ch;
            }
            continue;
        }
        if (ch === '"') {
            inString = true;
        } else if (ch === '-' && script[i + 1] === '-') {
            inComment = true;
            i++;
        } else {
            code += ch;
        }
    }
    return {code, literals};
}

test('partition finds a literal, its escapes, and the code around it', () => {
    const {code, literals} = partition('set x to "a\\"b\\\\c" -- "not code"\nreturn x');
    assert.deepEqual(literals, ['a"b\\c']);
    assert.match(code, /set x to/);
    assert.doesNotMatch(code, /not code/, 'a comment is neither code nor a literal');
});

/** Every operation, driven with the probe wherever caller text is accepted. */
function probeCases() {
    const attachment = tempFileWith('report.pdf');
    const destDir = tempDir('ob-mac-probe-');
    return {
        sendEmail: {
            run: () => outlook.sendEmail(PROBE, {
                to: `"${PROBE.replace(/"/g, '')}" <a@example.com>`,
                cc: 'c@example.com',
                subject: PROBE,
                htmlBody: `<p>${PROBE}</p>`,
                attachments: [attachment],
                as: 'draft',
            }),
        },
        replyToEmail: {
            run: () => outlook.replyToEmail(PROBE, {entryId: '1263'}, {
                htmlBody: `<p>${PROBE}</p>`, replyAll: true,
            }),
        },
        listEmails: {
            run: () => outlook.listEmails(PROBE, {folder: `Inbox\\${PROBE}`}),
            responses: ['1263\t2026-08-01 09:30\n'],
        },
        searchInbox: {
            run: () => outlook.searchInbox(PROBE, {
                subjectLike: `*${PROBE}*`, includeFolders: [PROBE, `\\\\someone\\${PROBE}\\${PROBE}`],
            }),
            responses: [row('INBOX', '1263', PROBE, '2026-08-01 09:30')],
        },
        listFolders: {run: () => outlook.listFolders(PROBE)},
        moveEmails: {
            run: () => outlook.moveEmails(PROBE, ['1263'], `Clients\\${PROBE}`, {createIfMissing: true}),
            responses: [row('true', '1263:1300')],
        },
        listDrafts: {run: () => outlook.listDrafts(PROBE)},
        sendDrafts: {run: () => outlook.sendDrafts(PROBE, ['1263']), responses: [row('1')]},
        deleteDrafts: {run: () => outlook.deleteDrafts(PROBE, ['1263']), responses: [row('1')]},
        deleteEmails: {run: () => outlook.deleteEmails(PROBE, ['1263'])},
        saveEmailAttachments: {
            run: () => outlook.saveEmailAttachments({entryId: '1263'}, [PROBE], {destDir}),
            responses: [row('1263', 'Subject', 'Name', 'a@example.com', '2026-08-01 09:30', names(PROBE))],
        },
        listBounces: {
            run: () => outlook.listBounces(PROBE),
            responses: [
                row('1263', 'Undeliverable: x', 'Mail Delivery Subsystem', 'daemon@x.com', '2026-08-01 09:30'),
                row('1263', 'failed for bob@example.com'),
            ],
        },
        readBounceReport: {
            run: () => outlook.readBounceReport(PROBE),
            // Nothing in the Inbox or Deleted Items, then what was sent.
            responses: ['', '', row('1263', PROBE, '2026-08-01 09:30')],
        },
        readSignatureHtml: {run: () => outlook.readSignatureHtml(PROBE), responses: ['<b>Jo</b>']},
        listTemplates: {
            run: () => outlook.listTemplates(PROBE, PROBE),
            responses: [row('1263', PROBE, '2026-08-01 09:30')],
        },
        saveTemplate: {
            run: () => outlook.saveTemplate(PROBE, {subject: PROBE, htmlBody: `<p>${PROBE}</p>`}),
            responses: [row('Templates', 'false')],
        },
    };
}

test('no generated script lets caller text out of its AppleScript literal', async () => {
    for (const [name, {run, responses}] of Object.entries(probeCases())) {
        const {scripts, error} = await captureScripts(macRun, ['runOsaScript'], run, responses);
        if (error) throw error;
        assert.ok(scripts.length > 0, `${name} generated no script`);
        for (const script of scripts) {
            const {code, literals} = partition(macRun.AS_HANDLERS + script);
            // Plain letters survive escaping: in the code half, they have left their literal.
            assert.doesNotMatch(code, /OBPROBE/, `${name}: caller text reached the code half of the script`);
            if (script.includes('OBPROBE')) {
                // Being in a literal is all that is asked: an attachment's name, for one,
                // is made safe first.
                assert.ok(
                    literals.some(value => value.includes('OBPROBE')),
                    `${name}: the probe is in the script but in no literal`,
                );
            }
        }
    }
});

test('asEscape closes every way out of a literal', () => {
    assert.equal(macRun.asEscape('a"b'), 'a\\"b');
    assert.equal(macRun.asEscape('a\\b'), 'a\\\\b');
    // A lone backslash before a quote must not leave the quote unescaped.
    assert.equal(macRun.asEscape('a\\"b'), 'a\\\\\\"b');
    assert.equal(macRun.asEscape('a\r\nb\rc\nd'), 'a\\nb\\nc\\nd');
});

test('asInt and asIdList refuse anything that is not a whole number', () => {
    assert.equal(macRun.asInt(42), '42');
    for (const bad of [1.5, NaN, Infinity]) {
        assert.throws(() => macRun.asInt(bad), error => error.code === 'INVALID_REQUEST');
    }
    assert.equal(macRun.asIdList(['1', '2']), '{1, 2}');
    assert.throws(() => macRun.asIdList(['1; do shell script "x"']), error => error.code === 'INVALID_REQUEST');
});

// osascript ships with macOS, so this runs on any Mac — Outlook is not involved.
const needsOsascript = process.platform === 'darwin' ? false : 'needs macOS osascript';

test('the probe round-trips through asString exactly, under osascript', {skip: needsOsascript}, () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'ob-osa-esc-'));
    const file = path.join(dir, 'probe.applescript');
    try {
        // Had the probe escaped its literal, this would run its code, or fail to compile.
        fs.writeFileSync(file, `${macRun.AS_HANDLERS}\nreturn ${macRun.asString(PROBE)} & (2 + 2)`, 'utf8');
        const out = execFileSync('osascript', [file], {encoding: 'utf8'}).replace(/\n$/, '');
        assert.equal(out, `${PROBE}4`);
    } finally {
        fs.rmSync(dir, {recursive: true, force: true});
    }
});

test('a script file is written as UTF-8 that osascript reads back unchanged', {skip: needsOsascript}, () => {
    // osascript reads UTF-8 without the byte-order mark PowerShell 5.1 needs.
    const text = 'Ångström — ünïcode “curly” 中文 café';
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'ob-osa-utf8-'));
    const file = path.join(dir, 'utf8.applescript');
    try {
        fs.writeFileSync(file, `return ${macRun.asString(text)}`, 'utf8');
        assert.equal(execFileSync('osascript', [file], {encoding: 'utf8'}).replace(/\n$/, ''), text);
    } finally {
        fs.rmSync(dir, {recursive: true, force: true});
    }
});

// ── A script's output decodes into the shape Windows returns ─────────────

test('listEmails pairs the index with the details and keeps the folder path', async () => {
    const mail = await decode(() => outlook.listEmails(ACCOUNT, {folder: 'Inbox\\Clients'}), [
        '1263\t2026-08-01 09:30\n1264\t2026-08-02 11:00\n',
        row('1264', ' Later ', 'Al Roe', 'al@x.com', 'preview B', '') +
        row('1263', ' Subject A ', 'Jo Doe', 'jo@x.com', 'preview A', names('a.pdf', 'b.pdf')),
    ]);
    // Newest first, whatever order the index and the details came back in.
    assert.deepEqual(mail.map(m => m.entryId), ['1264', '1263']);
    assert.deepEqual(mail[1], {
        entryId: '1263',
        storeId: '',
        folderPath: '\\\\someone@example.com\\Inbox\\Clients',
        subject: 'Subject A',
        senderName: 'Jo Doe',
        senderEmail: 'jo@x.com',
        receivedTime: '2026-08-01 09:30',
        attachmentNames: ['a.pdf', 'b.pdf'],
        body: 'preview A',
        quoted: '',
    });
});

test('listEmails takes the newest, not the first, when the limit bites', async () => {
    const mail = await decode(() => outlook.listEmails(ACCOUNT, {limit: 1}), [
        '1\t2026-08-01 09:30\n2\t2026-08-05 09:30\n3\t2026-08-03 09:30\n',
        row('2', 'Newest', '', '', '', ''),
    ]);
    assert.deepEqual(mail.map(m => m.entryId), ['2']);
});

test('readEmail splits the quoted original off the reply, and says where the email is', async () => {
    const body = 'Thanks, noted.\n\nOn 1 Aug 2026, Jo wrote:\n> the original';
    const result = await decode(() => outlook.readEmail({entryId: '1263'}), [
        row('1263', ' Re: Rates ', 'Jo Doe', 'jo@x.com', '2026-08-01 09:30', names('a.pdf'), body)
        + row(ACCOUNT, `Clients${LS}Inbox`, '7'),
    ]);
    assert.deepEqual(result, {
        entryId: '1263',
        storeId: '',
        folderPath: '\\\\someone@example.com\\Inbox\\Clients',
        subject: 'Re: Rates',
        senderName: 'Jo Doe',
        senderEmail: 'jo@x.com',
        receivedTime: '2026-08-01 09:30',
        attachmentNames: ['a.pdf'],
        body: 'Thanks, noted.',
        quoted: 'On 1 Aug 2026, Jo wrote:\n> the original',
    });
});

test('readSelectedEmail rebuilds the folder it sits in from its container chain', async () => {
    const detail = row('1263', ' BL types ', 'Jo Doe', 'jo@x.com', '2026-08-17 09:00', '', 'body text');
    const selected = await decode(() => outlook.readSelectedEmail(), [
        detail + row(ACCOUNT, `Drafts${LS}[Gmail]`, '7'),
    ]);
    assert.equal(selected.subject, 'BL types');
    assert.equal(selected.body, 'body text', 'the detail row keeps its body last');
    assert.equal(selected.folderPath, '\\\\someone@example.com\\[Gmail]\\Drafts');

    const profile = require('../dist/mac/profile.js');
    const real = profile.readProfileAccounts;
    // A mailbox with no account object: only its root folder's id names it.
    profile.readProfileAccounts = async () => [{emailAccount: ACCOUNT, folderIds: {'root folder': 7}}];
    try {
        const byRoot = await decode(() => outlook.readSelectedEmail(), [detail + row('', 'Inbox', '7')]);
        assert.equal(byRoot.folderPath, '\\\\someone@example.com\\Inbox');
        const unnamed = await decode(() => outlook.readSelectedEmail(), [detail + row('', 'Inbox', '8')]);
        assert.equal(unnamed.folderPath, '', 'a mailbox nothing names reports no path');
    } finally {
        profile.readProfileAccounts = real;
    }
});

test('searchInbox rebuilds each folder path and drops what the details deny', async () => {
    const matches = await decode(
        () => outlook.searchInbox(ACCOUNT, {subjectLike: '*invoice*'}),
        [
            row(`INBOX${LS}Clients`, '1263', 'Invoice 42', '2026-08-01 09:30') +
            row('INBOX', '1264', 'Invoice 43', '2026-08-02 09:30') +
            row('INBOX', '1265', 'Unrelated', '2026-08-02 09:30'),
            // 1264 has gone since it was indexed.
            row('1263', 'Jo Doe', 'jo@x.com', names('inv.pdf'), 'body text'),
        ],
    );
    assert.deepEqual(matches.map(m => m.entryId), ['1263']);
    assert.equal(matches[0].folderPath, '\\\\someone@example.com\\INBOX\\Clients');
    assert.equal(matches[0].senderEmail, 'jo@x.com');
    assert.deepEqual(matches[0].attachmentNames, ['inv.pdf']);
});

test('searchInbox compares whole paths, so that a folder is not taken for another of its name', async () => {
    const wanted = async includeFolders => {
        const {
            scripts,
            error
        } = await captureScripts(macRun, ['runOsaScript'], () => outlook.searchInbox(ACCOUNT, {includeFolders}));
        if (error) throw error;
        // Decided in the script: only Outlook knows what this mailbox calls its Inbox.
        assert.match(scripts[0], /set childPath to thePath & \(character id 29\) & childName\s+set childScope to \(count of onlyPaths\) is 0 or onlyPaths contains childPath/);
        assert.match(scripts[0], /set rootScope to \(count of onlyPaths\) is 0 or onlyPaths contains rootName/);
        return /set onlyPaths to \{(.*)\}/.exec(scripts[0])[1].replaceAll(' & (character id 29) & ', '|');
    };
    assert.equal(await wanted([]), '', 'none named is every folder');
    assert.equal(await wanted(['Clients\\2026', 'Inbox']), 'rootName|"Clients"|"2026", rootName');
    assert.equal(await wanted([`\\\\${ACCOUNT}\\Inbox\\Clients`]), 'rootName|"Clients"');
    assert.equal(await wanted([`\\\\${ACCOUNT}\\Posteingang\\Kunden`]), '"Posteingang"|"Kunden"', 'an Inbox by a name of its own');
});

test('listFolders gives the Inbox and what is under it first, then the rest of the mailbox', async () => {
    let folders;
    const {scripts, error} = await captureScripts(macRun, ['runOsaScript'], async () => {
        folders = await outlook.listFolders(ACCOUNT);
    }, [row('Inbox', 'Inbox', '12', '1') + row('Clients', `Inbox${LS}Clients`, '3', '2') + row('Archive', 'Archive', '0', '1')]);
    if (error) throw error;
    assert.deepEqual(folders, [
        {name: 'Inbox', folderPath: '\\\\someone@example.com\\Inbox', itemCount: 12, depth: 1},
        {name: 'Clients', folderPath: '\\\\someone@example.com\\Inbox\\Clients', itemCount: 3, depth: 2},
        {name: 'Archive', folderPath: '\\\\someone@example.com\\Archive', itemCount: 0, depth: 1},
    ]);
    const [script] = scripts;
    const main = script.slice(script.indexOf('end walkFolder'));
    assert.ok(main.indexOf('my walkFolder(theInbox, 1, "")') < main.indexOf('repeat with f in topFolders'));
    assert.match(main, /if not isInbox then set out to out & \(my walkFolder\(f, 1, ""\)\)/, 'and the Inbox only once');
});

test('searchInbox never walks into a root that holds no incoming mail', async () => {
    const {NON_INCOMING_ROOTS} = require('../dist/mail.js');
    const {MAC_ROOT_TERMS} = require('../dist/mac/scripts.js');
    const {scripts, error} = await captureScripts(macRun, ['runOsaScript'], () => outlook.searchInbox(ACCOUNT));
    if (error) throw error;
    // The roots Windows cuts, from the one list both platforms read.
    for (const rootId of NON_INCOMING_ROOTS) {
        const term = MAC_ROOT_TERMS[rootId];
        assert.ok(scripts[0].includes(`set end of skipIds to (id of (${term} of targetAcct))`), term);
    }
});

test('listDrafts gives every draft, newest first, as it was written', async () => {
    const [newer, older] = await decode(() => outlook.listDrafts(ACCOUNT), [
        row('1', 'Older', 'Jo Doe', 'jo@x.com', '  spaced   body  ', '2', '2026-08-01 09:30') +
        row('2', 'Newer', 'Al Roe', 'al@x.com', 'b', '0', '2026-08-03 09:30'),
    ]);
    assert.deepEqual([newer.entryId, older.entryId], ['2', '1']);
    assert.deepEqual([older.body, older.quoted], ['  spaced   body  ', ''], 'as it was written');
    assert.equal(older.hasAttachments, true);
    assert.deepEqual(older.toEmails, ['jo@x.com']);
    assert.equal(older.folderPath, '\\\\someone@example.com\\Drafts');
});

test('a draft set to send from another account is not listed, and is refused when named', async () => {
    const {scripts, error} = await captureScripts(macRun, ['runOsaScript'], async () => {
        await outlook.listDrafts(ACCOUNT);
        await outlook.sendDrafts(ACCOUNT, ['1263']);
    }, ['', row('0')]);
    if (error) throw error;
    const [list, send] = scripts;
    for (const script of scripts) {
        assert.match(script, /set boundElsewhere to \(boundTo is not "" and boundTo is not "someone@example\.com"\)/);
    }
    assert.match(list, /if not boundElsewhere then set out to out &/);
    const refusal = send.indexOf('if boundElsewhere then error "draft is not bound to this account - refusing to send"');
    assert.ok(refusal > 0 && refusal < send.indexOf('send theMsg'), 'before it is sent');
});

test('a batch reports the summary and the per-item failures apart', async () => {
    const sent = await decode(() => outlook.sendDrafts(ACCOUNT, ['1263', '1264']), [
        row('1') + row('1264', 'Stuck', 'draft is not bound to this account'),
    ]);
    assert.equal(sent.sent, 1);
    assert.deepEqual(sent.failed, [{entryId: '1264', subject: 'Stuck', error: 'draft is not bound to this account'}]);

    const moved = await decode(() => outlook.moveEmails(ACCOUNT, ['1263', '1264'], 'Archive'), [
        row('true', ['1263:1300', '1264:'].join(LS)),
    ]);
    assert.deepEqual(moved, {
        folderPath: '\\\\someone@example.com\\Inbox\\Archive',
        folderCreated: true,
        movedEmails: [{entryId: '1263', newEntryId: '1300'}, {entryId: '1264', newEntryId: ''}],
        failed: [],
    });
});

test('a moved message is followed to its new id: the one kept, else the one the folder gained with its subject', async () => {
    const {scripts, error} = await captureScripts(macRun, ['runOsaScript'], () =>
        outlook.moveEmails(ACCOUNT, ['1263'], 'Archive'), [row('false', '1263:1263')]);
    if (error) throw error;
    const [script] = scripts;
    const loop = script.slice(script.indexOf('repeat with theId'), script.lastIndexOf('end repeat'));
    const snapshot = loop.indexOf('set idsBefore to id of every message of scopeFolder');
    assert.ok(snapshot > 0 && snapshot < loop.indexOf('move theMsg to scopeFolder'), 'the folder\'s ids are read before the move');
    const kept = loop.indexOf('if (id of folder of message id (contents of theId)) is scopeId then set keptId to true');
    assert.ok(kept > loop.indexOf('my fileThroughMoveDialog('), 'an id still in the folder after either way of filing is kept');
    assert.match(loop.slice(kept), /if not keptId then[^]*?set idsAfter to id of every message of scopeFolder[^]*?if idsBefore does not contain/,
        'otherwise the new id is the one the folder gained');
    assert.match(loop, /if idsBefore does not contain \(contents of anId\) then\s+try\s+if \(\(subject of message id \(contents of anId\)\) as string\) is subj then set end of sameSubject/,
        'a gained message is taken only with the email\'s subject');
    assert.match(loop, /if \(count of sameSubject\) is 1 then set newId to \(item 1 of sameSubject\) as string\s+end if/,
        'and only when one has it; otherwise the new id is left unnamed');
    assert.doesNotMatch(loop, /gainedIds/, 'the one message gained is not taken for it on that alone: another may have landed meanwhile');
    assert.match(loop, /set end of movedIds to \(\(contents of theId\) as string\) & ":" & newId\s+on error/,
        'only an email that was filed is reported with an id');
});

test('each move is confirmed on its own, and a silent no-op goes through the Move dialog as that item', async () => {
    let moved;
    const {scripts, error} = await captureScripts(macRun, ['runOsaScript'], async () => {
        moved = await outlook.moveEmails(ACCOUNT, ['1263', '1264'], 'Archive');
    }, [row('false', '1263:1300') + row('1264', 'Stuck', "Outlook's Move dialog found no folder named 'Archive'.")]);
    if (error) throw error;
    const [script] = scripts;
    const start = script.indexOf('repeat with theId');
    // The last one: the loop holds the folder-chain walk, a repeat of its own.
    const end = script.lastIndexOf('end repeat');
    const loop = script.slice(start, end);
    assert.match(loop, /if fromId is not scopeId then/, 'mail already in the folder is not moved again');
    assert.match(loop, /set countBefore to count of idsBefore\s+move theMsg to scopeFolder\s+if \(count of messages of scopeFolder\) is not greater than countBefore then\s+my fileThroughMoveDialog\(\(contents of theId\), subj, scopeLeaf, scopeLabel, scopeId, countBefore, "someone@example\.com"\)/,
        'the dialog only when the scripted move filed nothing, for that one item');
    assert.doesNotMatch(script.slice(end), /did not grow/, 'no batch-wide check is left to discard the per-item results');
    assert.deepEqual(moved.movedEmails.map(m => m.entryId), ['1263']);
    assert.deepEqual(moved.failed.map(f => f.entryId), ['1264']);
});

test('the Move dialog is named the way it lists a folder: its name, then the mailbox and the folders above it', async () => {
    const {
        scripts,
        error
    } = await captureScripts(macRun, ['runOsaScript'], () => outlook.moveEmails(ACCOUNT, ['1263'], 'Archive'), [row('false', '')]);
    if (error) throw error;
    const [script] = scripts;
    const label = script.slice(script.indexOf('set scopeId to id of scopeFolder'), script.indexOf('set movedIds to {}'));
    assert.match(label, /set theFolder to scopeFolder/, 'the chain walked is the destination\'s');
    assert.match(label, /set scopeLeaf to item 1 of chainNames\s+set scopeLabel to scopeLeaf & ", " & "someone@example\.com"/);
    // Nearest first, so added from the end: "Archive, someone@example.com/Inbox".
    assert.match(label, /repeat with i from \(count of chainNames\) to 2 by -1\s+set scopeLabel to scopeLabel & "\/" & \(item i of chainNames\)/);
});

test('the Move dialog is pressed only when its search shows the one folder, and is left as it was found otherwise', async () => {
    const {
        scripts,
        error
    } = await captureScripts(macRun, ['runOsaScript'], () => outlook.moveEmails(ACCOUNT, ['1263'], 'Archive'), [row('false', '')]);
    if (error) throw error;
    const [script] = scripts;
    const handler = script.slice(script.indexOf('on fileThroughMoveDialog('), script.indexOf('end fileThroughMoveDialog'));
    assert.ok(handler.length > 0, 'the script carries the handler it calls');
    assert.match(handler, /if \(id of folder of message id theId\) is scopeId then return/, 'mail the scripted move did file is not opened');
    assert.match(handler, /nm ends with \(\(character id 8226\) & " " & acctAddr\) and \(subj is "" or nm starts with subj\)/, 'the email\'s own window, by its title');
    assert.match(handler, /if \(\(name of window 1\) as string\) is not winTitle then error/, 'and still in front when the menu is used');
    const guard = handler.indexOf('if shown is not {scopeLabel} then');
    const press = handler.indexOf('click button "Move" of dlg');
    assert.ok(guard > 0 && press > guard, 'Move is pressed only past the check that the search left that one row');
    assert.ok(handler.slice(guard, press).includes('error "Outlook\'s Move dialog finds more than one folder for '), 'other rows are named, and nothing is pressed');
    assert.match(handler.slice(press), /if \(count of messages of mail folder id scopeId\) > countBefore then set landed to true/);
    assert.match(handler.slice(press), /if not landed then error/, 'a press that filed nothing fails as the scripted move would');
    // Whatever fails, the dialog, the email's window and the app in front are put back.
    assert.match(handler, /on error errText number errNum\s+my leaveMoveDialog\(dlg, winId, prevApp\)/);
    const leave = script.slice(script.indexOf('on leaveMoveDialog('), script.indexOf('end leaveMoveDialog'));
    assert.match(leave, /click button "Cancel" of dlg/);
    assert.match(leave, /close window id winId/);
    assert.match(leave, /set frontmost of application process prevApp to true/);
});

test('the Move dialog says which privacy setting macOS wants, in plain ASCII', async () => {
    const {MOVE_DIALOG_REFUSALS} = require('../dist/mac/folders.js');
    const {
        scripts,
        error
    } = await captureScripts(macRun, ['runOsaScript'], () => outlook.moveEmails(ACCOUNT, ['1263'], 'Archive'), [row('false', '')]);
    if (error) throw error;
    const [script] = scripts;
    assert.match(script, /if not \(UI elements enabled\) then error number -25211/, 'asked before Outlook is touched');
    assert.match(script, new RegExp(String.raw`if errNum is -25211 or errNum is -1719 then error "${MOVE_DIALOG_REFUSALS.accessibility.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"`));
    assert.match(script, /if errNum is -1743 then error "Outlook ignored the scripted move/);
    for (const [name, text] of Object.entries(MOVE_DIALOG_REFUSALS)) {
        assert.doesNotMatch(text, /[^\x20-\x7e]/, `${name}: plain ASCII, since it travels inside a script literal`);
        assert.match(text, /System Settings > Privacy & Security > /, name);
    }
});

test('an id macOS cannot use is reported beside the ids that worked', async () => {
    const moved = await decode(() => outlook.moveEmails(ACCOUNT, ['1263', 'AABBCC'], 'Archive'), [
        row('false', '1263:1300'),
    ]);
    assert.equal(moved.movedEmails.length, 1);
    assert.deepEqual(moved.failed.map(f => f.entryId), ['AABBCC']);
    assert.match(moved.failed[0].error, /Outlook for Mac message id/);
});

test('a delete or a move refuses mail it cannot show to be the account\'s, before touching it', async () => {
    // A message id resolves against the whole application.
    const cases = [
        ['delete', 'delete theMsg', () => outlook.deleteEmails(ACCOUNT, ['1263']), ''],
        ['move', 'move theMsg to scopeFolder', () => outlook.moveEmails(ACCOUNT, ['1263'], 'Archive'), row('false', '')],
    ];
    for (const [verb, action, run, response] of cases) {
        const {scripts, error} = await captureScripts(macRun, ['runOsaScript'], run, [response]);
        if (error) throw error;
        const [script] = scripts;
        const refusal = script.indexOf(`if not inAccount then error "item is in another mailbox, not this account - refusing to ${verb}"`);
        assert.ok(refusal > 0, `${verb}: every item is checked against the account`);
        assert.ok(refusal < script.indexOf(action), `${verb}: and before it is touched`);
        // Either sign will do: the root of its folder chain, or its own account's address.
        assert.match(script, /\(id of cur\) is acctRootId then set inAccount to true/, verb);
        assert.match(script, /\(ownerAddr as string\) is "someone@example\.com" then set inAccount to true/, verb);
    }
});

test('a delete leaves what is already in Deleted Items, where it could only be erased', async () => {
    const {
        scripts: [script],
        error
    } = await captureScripts(macRun, ['runOsaScript'], () => outlook.deleteEmails(ACCOUNT, ['1263']), ['']);
    if (error) throw error;
    assert.match(script, /set trashName to \(name of trashFolder\) as string/);
    assert.match(script, /if not false and not inTrash then delete theMsg/);
    assert.equal(script.split('delete theMsg').length, 2, 'nowhere else');
});

test('a mailbox with no account object is vouched for by the root folder the profile names', async () => {
    const profiled = {emailAccount: ACCOUNT, folderIds: {'inbox': 148, 'sent items': 149, 'root folder': 142}};
    await withProfile([profiled], null, async () => {
        const {
            scripts,
            error
        } = await captureScripts(macRun, ['runOsaScript'], () => outlook.deleteEmails(ACCOUNT, ['1263']));
        if (error) throw error;
        assert.match(scripts[0], /if acctRootId is missing value then set acctRootId to 142/);
    });
    const {
        scripts,
        error
    } = await captureScripts(macRun, ['runOsaScript'], () => outlook.deleteEmails(ACCOUNT, ['1263']));
    if (error) throw error;
    assert.doesNotMatch(scripts[0], /set acctRootId to \d/, 'with no profile row, only the account object can name the root');
});

// ── Composing from a mailbox with no account object ──────────────────────

const PROFILED_MAILBOX = {
    emailAccount: ACCOUNT,
    folderIds: {
        'inbox': 148,
        'sent items': 149,
        'deleted items': 146,
        'drafts': 147,
        'junk mail': 150,
        'root folder': 142
    },
};

/** The one script `operation` generates while the profile lists `accounts`. */
async function composedScript(accounts, operation) {
    let script;
    await withProfile(accounts, null, async () => {
        const {scripts, error} = await captureScripts(macRun, ['runOsaScript'], operation);
        if (error) throw error;
        script = scripts[0];
    });
    return script;
}

const COMPOSERS = {
    replyToEmail: extra => outlook.replyToEmail(ACCOUNT, {entryId: '1263'}, {
        htmlBody: '<p>ok</p>', ...extra
    }),
    sendEmail: extra => outlook.sendEmail(ACCOUNT, {
        to: 'a@example.com', subject: 'Rates', htmlBody: '<p>x</p>', ...extra,
    }),
};

test('a draft from a mailbox with no account object is kept only once its window says it is from that mailbox', async () => {
    for (const [name, compose] of Object.entries(COMPOSERS)) {
        const variable = name === 'replyToEmail' ? 'theReply' : 'newMsg';
        const script = await composedScript([PROFILED_MAILBOX], () => compose({as: 'draft'}));
        assert.doesNotMatch(script, /INVALID_REQUEST\] Outlook publishes no account object/, `${name}: a draft is not refused`);
        assert.match(script, /set draftsFolder to mail folder id 147/, `${name}: the mailbox's own Drafts, by id`);
        assert.match(
            script,
            new RegExp(`if targetAcct is not missing value then\\s+set account of ${variable} to targetAcct`),
            `${name}: bound only where there is an account object to bind`,
        );
        assert.match(script, new RegExp(`open ${variable}\\n`), `${name}: shown for its window's title`);
        assert.match(script, /does not end with \(\(character id 8226\) & " " & "someone@example\.com"\)/, `${name}: the window names the sender`);
        assert.match(script, /Outlook would send this draft from another mailbox than 'someone@example\.com'/, name);
        assert.match(script, /if targetAcct is not missing value then\s+move/, `${name}: an account object still files by move`);
    }
});

test('a reply is filed by saving its window, and a new email is made in Drafts, as saving its window would not put it there', async () => {
    const reply = await composedScript([PROFILED_MAILBOX], () => COMPOSERS.replyToEmail({as: 'draft'}));
    assert.ok(
        reply.indexOf('close window id draftWinId saving no') < reply.indexOf('close window id draftWinId saving yes'),
        'a reply from another mailbox is closed unsaved before any is saved',
    );

    const email = await composedScript([PROFILED_MAILBOX], () => COMPOSERS.sendEmail({as: 'draft'}));
    const made = email.indexOf('make new outgoing message at draftsFolder with properties');
    assert.match(email, /if targetAcct is missing value then\s+set newMsg to make new outgoing message at draftsFolder with properties/);
    assert.match(email, /else\s+set newMsg to make new outgoing message with properties/, 'an account object still files by move');
    assert.ok(email.indexOf('set draftIdsBefore to') < made, 'Drafts is read before it is made there, so as to be seen to gain it');
    assert.ok(made < email.indexOf('make new to recipient at newMsg'), 'and it is addressed once it is there');
    assert.doesNotMatch(email, /saving yes/, 'saved from its window, a new email goes to On My Computer');
    const [refused, kept] = [...email.matchAll(/close window id draftWinId saving no/g)].map(m => m.index);
    assert.ok(refused < email.indexOf('delete newMsg', refused) && email.indexOf('delete newMsg', refused) < kept,
        'one another mailbox would send is deleted, and only then is one kept');

    for (const extra of [{as: 'draft'}, {as: 'send'}]) {
        assert.doesNotMatch(await composedScript([], () => COMPOSERS.sendEmail(extra)), /at draftsFolder/, 'no other email is made in Drafts');
    }
});

test('a mailbox with no account object still cannot send or show mail as it is composed', async () => {
    for (const [name, compose] of Object.entries(COMPOSERS)) {
        for (const extra of [{as: 'send'}, {as: 'window'}, {}]) {
            const script = await composedScript([PROFILED_MAILBOX], () => compose(extra));
            assert.match(script, /INVALID_REQUEST\] Outlook publishes no account object for 'someone@example\.com'/, `${name} ${JSON.stringify(extra)}`);
        }
    }
});

test('allowOtherSender shows an email its mailbox cannot be set on, and says which it is from', async () => {
    const show = () => COMPOSERS.sendEmail({allowOtherSender: true});
    const script = await composedScript([PROFILED_MAILBOX], show);
    assert.doesNotMatch(script, /Outlook publishes no account object/, 'it is not refused');
    assert.match(script, /if targetAcct is not missing value then\s+set account of newMsg to targetAcct\s+open newMsg/, 'bound where it can be');
    assert.match(script, /set sendsFrom to last text item of winTitle/, 'else the window names the sender');
    assert.doesNotMatch(script, /^\s*send newMsg/m);
    assert.deepEqual(await decode(show, ['other@example.com\n']), {draftEntryId: '', sendsFrom: 'other@example.com'});
    // It is about a shown email only: one sent or filed is still from its own mailbox or not at all.
    const sent = await composedScript([PROFILED_MAILBOX], () => COMPOSERS.sendEmail({
        allowOtherSender: true,
        as: 'send'
    }));
    assert.match(sent, /INVALID_REQUEST\] Outlook publishes no account object/);
    const filed = await composedScript([PROFILED_MAILBOX], () => COMPOSERS.sendEmail({
        allowOtherSender: true,
        as: 'draft'
    }));
    assert.match(filed, /Outlook would send this draft from another mailbox/);
});

test('a draft from an account the profile does not list is filed by move, with no window', async () => {
    for (const [name, compose] of Object.entries(COMPOSERS)) {
        const script = await composedScript([], () => compose({as: 'draft'}));
        assert.match(script, /set draftsFolder to drafts of targetAcct/, name);
        assert.match(script, /^ {4}set account of (theReply|newMsg) to targetAcct$/m, `${name}: bound unconditionally`);
        assert.doesNotMatch(script, /draftWinId/, `${name}: no window`);
    }
});

test('the window-filed drafts compile', {skip: fs.existsSync('/Applications/Microsoft Outlook.app') ? false : 'needs Outlook installed'}, async () => {
    for (const [name, compose] of Object.entries(COMPOSERS)) {
        const script = await composedScript([PROFILED_MAILBOX], () => compose({as: 'draft'}));
        const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'ob-osa-'));
        try {
            const input = path.join(dir, 'generated.applescript');
            fs.writeFileSync(input, macRun.AS_HANDLERS + script, 'utf-8');
            execFileSync('osacompile', ['-o', path.join(dir, 'generated.scpt'), input], {stdio: 'pipe'});
        } catch (error) {
            assert.fail(`${name}: ${error.stderr || error.message}`);
        } finally {
            fs.rmSync(dir, {recursive: true, force: true});
        }
    }
});

test('deleteEmails says where each email was, and lists every one left alone beside why', async () => {
    const raw = row('1', ' Kept ', `Inbox${LS}Clients`, 'failed', 'item is in another mailbox') +
        row('2', 'Gone', `Archive`, 'ok', '') +
        row('3', 'Broken', '', 'failed', 'no such item') +
        // A failure with nothing to say for itself is a failure all the same.
        row('4', 'Mute', 'Archive', 'failed', '');
    const ids = ['1', '2', '3', '4', 'AABB'];
    const result = await decode(() => outlook.deleteEmails(ACCOUNT, ids), [raw]);
    assert.deepEqual(result.emails, [{entryId: '2', subject: 'Gone', folderPath: '\\\\someone@example.com\\Archive'}]);
    assert.deepEqual(result.failed.map(f => [f.entryId, f.subject]), [['AABB', ''], ['1', 'Kept'], ['3', 'Broken'], ['4', 'Mute']]);
    assert.equal(result.failed[2].error, 'no such item');

    const dry = await decode(() => outlook.deleteEmails(ACCOUNT, ids, {dryRun: true}), [raw]);
    assert.deepEqual(dry.emails, result.emails, 'the one that would have been');
});

test('readSentRecipientGroups lowercases recipients and drops a message with none', async () => {
    const groups = await decode(() => macBackend.readSentRecipientGroups({
        account: ACCOUNT,
        daysBack: 30,
        limit: 3000
    }), [
        row('1', 'Rate request', '2026-08-01 09:30') + row('2', 'No recipients', '2026-08-02 09:30'),
        row('1', `Bob@Example.com${LS}CAROL@example.com`),
    ]);
    assert.deepEqual(groups, [{
        entryId: '1',
        subject: 'Rate request',
        sentOn: '2026-08-01 09:30',
        recipients: ['bob@example.com', 'carol@example.com'],
    }]);
});

test('listBounces picks the bounce out of the Inbox, mines its failed recipients, and changes nothing', async () => {
    let bounces;
    const {scripts, error} = await captureScripts(macRun, ['runOsaScript'], async () => {
        bounces = await outlook.listBounces(ACCOUNT);
    }, [
        row('1', 'Undeliverable: Rate request', 'Mail Delivery Subsystem', 'daemon@x.com', '2026-08-01 09:30') +
        row('2', 'An ordinary email', 'Jo Doe', 'jo@x.com', '2026-08-01 09:30'),
        row('1', 'Delivery failed for bob@example.com'),
    ]);
    if (error) throw error;
    assert.deepEqual(bounces, [{
        entryId: '1',
        subject: 'Undeliverable: Rate request',
        senderName: 'Mail Delivery Subsystem',
        senderEmail: 'daemon@x.com',
        receivedTime: '2026-08-01 09:30',
        matchedReason: 'From mail-delivery system',
        failedRecipients: ['bob@example.com'],
    }]);
    assert.equal(scripts.length, 2, 'the Inbox, then the bounce\'s own text');
    for (const script of scripts) assert.doesNotMatch(script, /^\s*(delete|move) /m);
});

// The sixth field is whether the message's own headers declare it a delivery-status notification.
test('a bounce only its headers give away is still caught', async () => {
    // Neither the subject nor the sender gives it away.
    const bounces = await decode(() => outlook.listBounces(ACCOUNT), [
        row('1', 'Unzustellbar: Ratenanfrage', 'Mail Gateway', 'noreply@corp.example', '2026-08-01 09:30', 'true') +
        row('2', 'An ordinary email', 'Jo Doe', 'jo@x.com', '2026-08-01 09:30', 'false'),
        row('1', 'Delivery failed for bob@example.com'),
    ]);
    assert.deepEqual(bounces.map(b => b.entryId), ['1'], 'the ordinary email is left alone');
    assert.equal(bounces[0].matchedReason, 'Non-delivery report (NDR)');
    assert.deepEqual(bounces[0].failedRecipients, ['bob@example.com']);
});

test('the structural signal outranks the sender fingerprint, as it does on Windows', async () => {
    // Both signals fire, and Windows tests the message class first.
    const [bounce] = await decode(() => outlook.listBounces(ACCOUNT), [
        row('1', 'Undeliverable: Rate request', 'Mail Delivery Subsystem', 'daemon@x.com', '2026-08-01 09:30', 'true'),
        row('1', 'Delivery failed for bob@example.com'),
    ]);
    assert.equal(bounce.matchedReason, 'Non-delivery report (NDR)');
});

test('a folder whose headers cannot be read still classifies on sender and subject', async () => {
    // With no flags at all, the cheaper rules must still find it.
    const bounces = await decode(() => outlook.listBounces(ACCOUNT), [
        row('1', 'Undeliverable: Rate request', 'Mail Delivery Subsystem', 'daemon@x.com', '2026-08-01 09:30'),
        row('1', 'Delivery failed for bob@example.com'),
    ]);
    assert.deepEqual(bounces.map(b => b.matchedReason), ['From mail-delivery system']);
});

test('listTemplates fails for a mailbox with no template folder, naming the folders there are', async () => {
    const {
        scripts: [script],
        error
    } = await captureScripts(macRun, ['runOsaScript'], () => outlook.listTemplates(ACCOUNT));
    if (error) throw error;
    assert.match(script, /set theFolder to my findFolderByName\(rootFolder, "Templates", 3\)/);
    assert.match(script, /if theFolder is missing value then[^]+?error "\[outlook-bridge:NOT_FOUND:folder\] There is no Templates folder in someone@example\.com\. Top-level folders: " & my joinList\(names, ", "\)\s+end if/);
});

test('listTemplates gives every template, newest first, without its embedded images and with the markers it uses', async () => {
    const html = '<html><body><p>Hi {{NAME}}</p><img src="cid:logo123" width="10"><IMG SRC="CID:seal"><p>[[QUOTE]]body[[/QUOTE]]</p></body></html>';
    const index = row('10', ' Rate reply ', '2026-08-01 09:30') + row('11', 'Other', '2026-08-02 09:30');
    const all = await decode(() => outlook.listTemplates(ACCOUNT), [index, row('10', html) + row('11', '<p>x</p>')]);
    assert.deepEqual(all, [
        {
            entryId: '11',
            subject: 'Other',
            htmlBody: '<p>x</p>',
            sections: [],
            placeholders: [],
            lastModified: '2026-08-02 09:30'
        },
        {
            entryId: '10',
            subject: 'Rate reply',
            lastModified: '2026-08-01 09:30',
            sections: ['QUOTE'],
            placeholders: ['NAME'],
            // An embedded image would show as a broken placeholder.
            htmlBody: '<html><body><p>Hi {{NAME}}</p><p>[[QUOTE]]body[[/QUOTE]]</p></body></html>',
        },
    ]);
    const {
        scripts,
        error
    } = await captureScripts(macRun, ['runOsaScript'], () => outlook.listTemplates(ACCOUNT, 'rate REPLY'), [index]);
    if (error) throw error;
    assert.match(scripts[1], /repeat with theId in \{10\}/, 'only the body of the one asked for is read');
});

test('a template is given whole, however long', async () => {
    const html = `<p>${'x'.repeat(300_000)}</p><p>The end</p>`;
    const [template] = await decode(() => outlook.listTemplates(ACCOUNT), [row('10', 'Long', '2026-08-01 09:30'), row('10', html)]);
    assert.equal(template.htmlBody, html);
});

test('replyToEmail reports the addresses the reply actually resolved to', async () => {
    const result = await decode(
        () => outlook.replyToEmail(ACCOUNT, {entryId: '1263'}, {htmlBody: '<p>ok</p>'}),
        [['a@example.com, b@example.com', 'RE: Rates', 'jo@x.com', ''].join(FS)],
    );
    assert.deepEqual(result, {
        to: 'a@example.com, b@example.com',
        subject: 'RE: Rates',
        repliedToSender: 'jo@x.com',
        draftEntryId: '',
    });
});

test('replyToEmail reports the id of the reply it filed in Drafts', async () => {
    const reply = {htmlBody: '<p>ok</p>', as: 'draft'};
    const result = await decode(
        () => outlook.replyToEmail(ACCOUNT, {entryId: '1263'}, reply),
        [['jo@x.com', 'RE: Rates', 'jo@x.com', '1290'].join(FS)],
    );
    assert.equal(result.draftEntryId, '1290');

    const {
        scripts,
        error
    } = await captureScripts(macRun, ['runOsaScript'], () => outlook.replyToEmail(ACCOUNT, {entryId: '1263'}, reply));
    if (error) throw error;
    const [script] = scripts;
    assert.ok(
        script.indexOf('set draftIdsBefore') < script.indexOf('set theReply to reply to'),
        'Drafts is listed before the reply exists, so the reply is among the ids it gains',
    );
    assert.doesNotMatch(script, /id of theReply/, 'moving rewrites the id, so the one read before it is stale');
});

test('sendEmail reports the id of the draft it filed, and none for a window', async () => {
    const base = {to: 'a@example.com', subject: 'Rates', htmlBody: '<p>x</p>'};
    assert.deepEqual(await decode(() => outlook.sendEmail(ACCOUNT, {...base, as: 'draft'}), ['1263']), {
        draftEntryId: '1263',
    });
    assert.deepEqual(await decode(() => outlook.sendEmail(ACCOUNT, base), ['']), {draftEntryId: ''});
});

test('a filed draft is named by the id Drafts gained, never the one it had before the move', async () => {
    const {scripts, error} = await captureScripts(macRun, ['runOsaScript'], () => outlook.sendEmail(ACCOUNT, {
        to: 'a@example.com', subject: 'Rates', htmlBody: '<p>x</p>', as: 'draft',
    }));
    if (error) throw error;
    const [script] = scripts;
    assert.match(script, /draftIdsBefore does not contain/);
    assert.doesNotMatch(script, /id of newMsg/, 'moving rewrites the id, so the one read before it is stale');
    assert.match(script, /return filedDraftId/);
});

test('saveEmailAttachments never overwrites, and refuses a name the email does not carry', async () => {
    const destDir = fs.mkdtempSync(path.join(os.tmpdir(), 'ob-mac-att-'));
    fs.writeFileSync(path.join(destDir, 'inv.pdf'), 'already here');
    const detail = row('1263', 'Subject', 'Jo Doe', 'jo@x.com', '2026-08-01 09:30', names('inv.pdf', 'second.pdf'));

    const saved = await decode(() => outlook.saveEmailAttachments({entryId: '1263'}, ['inv.pdf'], {destDir}), [detail, '']);
    // The counter goes before the extension, so the file stays openable.
    assert.equal(path.basename(saved[0].path), 'inv (1).pdf', 'the existing file is left alone');
    assert.equal(saved[0].fileName, 'inv.pdf');
    assert.equal(saved[0].senderEmail, 'jo@x.com');

    await assert.rejects(
        decode(() => outlook.saveEmailAttachments({entryId: '1263'}, ['missing.pdf'], {destDir}), [detail, '']),
        error => {
            assert.equal(error.code, 'NOT_FOUND');
            // What the email does carry is what makes a stale id visible.
            assert.match(error.message, /Attachments present: inv\.pdf, second\.pdf/);
            return true;
        },
    );
    fs.rmSync(destDir, {recursive: true, force: true});
});

test('an unnamed attachment keeps its place, so the attachment saved is the one named', async () => {
    const destDir = tempDir('ob-mac-att-');
    const detail = row('1263', 'Subject', 'Jo Doe', 'jo@x.com', '2026-08-01 09:30', names('', 'invoice.pdf'));
    const {scripts, error} = await captureScripts(macRun, ['runOsaScript'],
        () => outlook.saveEmailAttachments({entryId: '1263'}, ['invoice.pdf'], {destDir}), [detail, '']);
    if (error) throw error;
    assert.match(scripts[1], /save \(item 2 of attachments of theMsg\)/, 'item 1 is the unnamed inline image');

    const email = await decode(() => outlook.readEmail({entryId: '1263'}), [detail]);
    assert.deepEqual(email.attachmentNames, ['invoice.pdf'], 'and it is left out of the names, as it can\'t be asked for by one');
});

test('two attachments with one name are both saved, under names of their own', async () => {
    const destDir = tempDir('ob-mac-att-');
    const detail = row('1263', 'Subject', 'Jo Doe', 'jo@x.com', '2026-08-01 09:30', names('HBL.pdf', 'HBL.pdf'));
    let saved;
    const {scripts, error} = await captureScripts(macRun, ['runOsaScript'], async () => {
        saved = await outlook.saveEmailAttachments({entryId: '1263'}, ['HBL.pdf', 'HBL.pdf'], {destDir});
    }, [detail, '']);
    if (error) throw error;
    assert.deepEqual([...scripts[1].matchAll(/save \(item (\d) of/g)].map(m => m[1]), ['1', '2']);
    assert.deepEqual(saved.map(s => path.basename(s.path)), ['HBL.pdf', 'HBL (1).pdf']);
});

test('a positional list keeps empty elements, and an empty list stays empty, under osascript', {skip: needsOsascript}, () => {
    const file = path.join(tempDir('ob-osa-list-'), 'list.applescript');
    for (const items of [[], [''], ['', 'invoice.pdf'], ['a.pdf', 'b.pdf']]) {
        fs.writeFileSync(file, `${macRun.AS_HANDLERS}\nreturn my sanitizePositionalList({${items.map(macRun.asString).join(', ')}})`, 'utf8');
        const out = execFileSync('osascript', [file], {encoding: 'utf8'}).replace(/\n$/, '');
        assert.deepEqual(macRun.splitPositionalList(out), items);
    }
});

test('a framed field carrying the separators still decodes into one record', () => {
    // sanitize() leaves LIST separators alone, as a field may be a list.
    const raw = row('1263', 'Subject with a list sep', `a.pdf${LS}b.pdf`);
    const [record] = macRun.splitRecords(raw);
    const fields = macRun.splitFields(record);
    assert.equal(macRun.field(fields, 1), 'Subject with a list sep');
    assert.deepEqual(macRun.splitList(macRun.field(fields, 2)), ['a.pdf', 'b.pdf']);
    assert.equal(macRun.intField(fields, 9, 7), 7, 'an absent numeric field falls back');
    assert.equal(macRun.boolField(macRun.splitFields(macRun.splitRecords(row('true'))[0]), 0), true);
});

// ── The profile database is an enrichment pass, never a failure ──────────

test('a profile database that cannot be read loses no mailbox AppleScript found', async () => {
    const profile = require('../dist/mac/profile.js');
    const real = {readdirSync: fs.readdirSync, existsSync: fs.existsSync, statSync: fs.statSync};
    // The file is there but stat is refused, as when Outlook rewrites a profile mid-call.
    fs.readdirSync = () => ['Main Profile', 'Other Profile'];
    fs.existsSync = () => true;
    fs.statSync = () => {
        const error = new Error('EPERM: operation not permitted, stat');
        error.code = 'EPERM';
        throw error;
    };
    try {
        assert.deepEqual(await profile.readProfileAccounts(), []);
    } finally {
        Object.assign(fs, real);
    }
});

// ── A profile macOS refuses is said, not taken for an empty one ──────────

const REFUSAL = "macOS is not letting Terminal read Outlook's profile. Turn on Terminal under Full Disk Access.";

/** Runs `check` with the profile reporting `accounts` and `refusal`, then puts the real ones back. */
async function withProfile(accounts, refusal, check) {
    const profile = require('../dist/mac/profile.js');
    const real = {readProfileAccounts: profile.readProfileAccounts, profileRefusal: profile.profileRefusal};
    profile.readProfileAccounts = async () => accounts;
    profile.profileRefusal = async () => refusal;
    try {
        await check();
    } finally {
        Object.assign(profile, real);
    }
}

test('nothing to list while macOS refuses the profile is that refusal, not an empty list', async () => {
    await withProfile([], REFUSAL, async () => {
        const {error} = await captureScripts(macRun, ['runOsaScript'], () => outlook.getAccounts(), ['']);
        assert.equal(error?.code, 'PERMISSION_DENIED');
        assert.equal(error.message, `No Outlook mailbox could be listed. ${REFUSAL}`);
        assert.deepEqual(
            await decode(() => outlook.getAccounts(), ['ops@example.com']),
            ['ops@example.com'],
            'a list that found something is kept: what it holds works',
        );
    });
    await withProfile([], null, async () => {
        assert.deepEqual(await decode(() => outlook.getAccounts(), ['']), [], 'nothing refused, nothing found');
    });
});

test('an address the refused profile could not confirm fails as PERMISSION_DENIED when the probe misses it too', async () => {
    const lookup = async () => {
        const {scripts, error} = await captureScripts(macRun, ['runOsaScript'], () => outlook.listEmails(ACCOUNT));
        if (error) throw error;
        return scripts[0];
    };
    await withProfile([], REFUSAL, async () => {
        const script = await lookup();
        assert.match(script, /\[outlook-bridge:PERMISSION_DENIED\] Account 'someone@example\.com' is not one/);
        assert.ok(script.includes(REFUSAL.replace(/"/g, '\\"')), 'the refusal says what to do');
    });
    await withProfile([], null, async () => {
        assert.match(await lookup(), /\[outlook-bridge:ACCOUNT_NOT_FOUND\]/, 'with nothing refused, not found is not found');
    });
    await withProfile([{emailAccount: ACCOUNT, folderIds: {'inbox': 148}}], REFUSAL, async () => {
        assert.doesNotMatch(await lookup(), /PERMISSION_DENIED/, 'a mailbox the profile names needs no access said about it');
    });
});

test('profileRefusal tells macOS refusing the profile apart from there being none', async () => {
    const profile = require('../dist/mac/profile.js');
    const real = fs.readdirSync;
    const failWith = code => () => {
        const error = new Error(`${code}: on the profiles folder`);
        error.code = code;
        throw error;
    };
    try {
        fs.readdirSync = failWith('ENOENT');
        assert.equal(await profile.profileRefusal(), null, 'no profiles folder: New Outlook, or none at all');
        for (const code of ['EPERM', 'EACCES']) {
            fs.readdirSync = failWith(code);
            const refusal = await profile.profileRefusal();
            assert.match(refusal, /^macOS is not letting .+ read Outlook's profile/, code);
            assert.match(refusal, /System Settings > Privacy & Security > Full Disk Access/, code);
            assert.doesNotMatch(refusal, /[^\x20-\x7e]/, 'plain ASCII, since it travels inside a script literal');
        }
        fs.readdirSync = () => ['Main Profile'];
        assert.equal(await profile.profileRefusal(), null, 'a profile that can be read is not refused');
    } finally {
        fs.readdirSync = real;
    }
});

test('a move beside the Inbox walks from the root folder the profile names, and reports that path', async () => {
    let moved;
    const script = await composedScript([PROFILED_MAILBOX], async () => {
        moved = await outlook.moveEmails(ACCOUNT, ['1263'], '\\\\someone@example.com\\Processed');
    });
    assert.match(script, /set scopeFolder to mail folder id 142/, 'the top of the mailbox, by id');
    assert.doesNotMatch(script, /mail folder id 148/, 'not the Inbox');
    assert.match(script, /if \(name of sf as string\) is "Processed" then/);
    assert.equal(moved.folderPath, '\\\\someone@example.com\\Processed');
});
