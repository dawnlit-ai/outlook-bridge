// Every PowerShell script the Windows backend generates, read by PowerShell's own parser,
// which needs no Outlook and runs nothing. Each operation is given a hostile probe: the
// script must parse, and may hold caller text only in single-quoted literals, since
// PowerShell evaluates `$(...)` in a double-quoted one.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const {execFileSync} = require('node:child_process');

const run = require('../dist/windows/run.js');
const {IGNORE_CASE_PS, stampPs} = require('../dist/windows/scripts.js');
const {windowsBackend} = require('../dist/windows/index.js');
const {createOperations} = require('../dist/bridge.js');
const {captureScripts, tempDir, tempFileWith} = require('./support.js');

const skip = process.platform === 'win32' ? false : 'needs Windows PowerShell';

/** Caller text built to break out of any literal that doesn't escape it properly. */
const PROBE = 'PROBE\u2019 $(Write-Output INJECTED) "dq" \u201Cdq\u201D \'sq\' `tick';
const EMAIL = {entryId: PROBE, storeId: PROBE};

function probeCases() {
    const attachment = tempFileWith('report.pdf');
    const destDir = tempDir("ob-probe-\u2019$(x)'-");
    const outlook = createOperations(windowsBackend);
    return {
        getAccounts: () => outlook.getAccounts(),
        sendEmail: () => outlook.sendEmail(PROBE, {
            to: [`"${PROBE.replace(/"/g, '')}" <a@example.com>`, 'b@example.com'],
            cc: PROBE,
            bcc: 'c@example.com',
            subject: PROBE,
            htmlBody: `<p>${PROBE}</p>`,
            attachments: [attachment],
            as: 'draft',
        }),
        replyToEmail: () => outlook.replyToEmail(PROBE, EMAIL, {
            htmlBody: `<p>${PROBE}</p>`, replyAll: true, as: 'send',
        }),
        listEmails: () => outlook.listEmails(PROBE, {
            folder: `Inbox\\${PROBE}`,
            daysBack: 7,
            limit: 5,
        }),
        listEmailsSentItems: () => outlook.listEmails(PROBE, {folder: 'Sent Items', includeBody: false}),
        searchInbox: () => outlook.searchInbox(PROBE, {
            daysBack: 14,
            subjectLike: `*${PROBE}*`,
            includeFolders: [PROBE, `\\\\${PROBE}\\Inbox\\${PROBE}`],
            includeBody: false,
        }),
        readSelectedEmail: () => outlook.readSelectedEmail(),
        readEmail: () => outlook.readEmail(EMAIL),
        openEmail: () => outlook.openEmail(EMAIL),
        listFolders: () => outlook.listFolders(PROBE),
        listInboxFolders: () => outlook.listFolders(PROBE, {inboxOnly: true}),
        moveEmails: () => outlook.moveEmails(PROBE, [PROBE, 'other'], `Clients\\${PROBE}`, {createIfMissing: true}),
        listDrafts: () => outlook.listDrafts(PROBE),
        sendDrafts: () => outlook.sendDrafts(PROBE, [PROBE]),
        deleteDrafts: () => outlook.deleteDrafts(PROBE, [PROBE]),
        deleteEmails: () => outlook.deleteEmails(PROBE, [PROBE]),
        saveEmailAttachments: () => outlook.saveEmailAttachments(EMAIL, [PROBE, 'b.pdf'], {destDir}),
        listBounces: () => outlook.listBounces(PROBE, {daysBack: 10}),
        readBounceReport: () => outlook.readBounceReport(PROBE),
        listTemplates: () => outlook.listTemplates(PROBE, PROBE),
        saveTemplate: () => outlook.saveTemplate(PROBE, {subject: PROBE, htmlBody: '<p>x</p>'}),
    };
}

function runFile(file) {
    return execFileSync('powershell.exe', ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', file], {
        encoding: 'utf8',
        maxBuffer: 64 * 1024 * 1024,
        windowsHide: true,
    });
}

/**
 * Parse every script in one PowerShell process, for its errors, its expandable strings
 * and the values of its single-quoted ones.
 */
function parseScripts(scripts) {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'ob-ps-parse-'));
    try {
        const files = scripts.map((script, index) => {
            const file = path.join(dir, `script-${index}.ps1`);
            fs.writeFileSync(file, '\uFEFF' + script, 'utf8');
            return file;
        });
        const listFile = path.join(dir, 'files.json');
        fs.writeFileSync(listFile, JSON.stringify(files), 'utf8');
        const parser = path.join(dir, 'parse.ps1');
        fs.writeFileSync(parser, '\uFEFF' + `
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$files = [IO.File]::ReadAllText('${run.psEscape(listFile)}', [Text.Encoding]::UTF8) | ConvertFrom-Json
$results = @()
foreach ($file in $files) {
    $tokens = $null
    $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($file, [ref]$tokens, [ref]$errors)
    $expandable = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.ExpandableStringExpressionAst] }, $true) | ForEach-Object { $_.Extent.Text })
    $literals = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $n.StringConstantType -eq 'SingleQuoted' }, $true) | ForEach-Object { $_.Value })
    $results += [PSCustomObject]@{
        errors     = @($errors | ForEach-Object { "$($_.Message) (line $($_.Extent.StartLineNumber))" })
        expandable = $expandable
        literals   = $literals
    }
}
ConvertTo-Json -Depth 4 -Compress -InputObject @($results)
`, 'utf8');
        return JSON.parse(runFile(parser));
    } finally {
        fs.rmSync(dir, {recursive: true, force: true});
    }
}

test('every Windows script parses, and caller text never reaches an expandable string', {skip}, async () => {
    const generated = [];
    for (const [name, operation] of Object.entries(probeCases())) {
        const {scripts, error} = await captureScripts(run, ['runPowerShell', 'runPowerShellJson'], operation);
        if (error) throw error;
        assert.ok(scripts.length > 0, `${name} generated no script`);
        for (const body of scripts) generated.push({name, script: run.buildScript(body)});
    }

    const parsed = parseScripts(generated.map(g => g.script));
    parsed.forEach((result, index) => {
        const {name, script} = generated[index];
        assert.deepEqual(result.errors, [], `${name} does not parse`);
        const leaked = (result.expandable ?? []).filter(text => text.includes('PROBE'));
        assert.deepEqual(leaked, [], `${name} put caller text in an expandable string`);
        if (script.includes('PROBE')) {
            assert.ok(
                (result.literals ?? []).some(value => value.includes(PROBE)),
                `${name}: the probe did not survive its single-quoted literal intact`,
            );
        }
    });
});

test('the probe round-trips through psString exactly', {skip}, () => {
    const [result] = parseScripts([`$value = ${run.psString(PROBE)}`]);
    assert.deepEqual(result.errors, []);
    assert.deepEqual(result.literals, [PROBE]);
});

test('a time is written and a subject matched the same, whatever the machine\'s regional settings', {skip}, () => {
    // Finland writes 14.05, Thailand counts from another year, and Turkish has a dotless i.
    const file = path.join(tempDir(), 'cultures.ps1');
    fs.writeFileSync(file, `foreach ($name in 'en-US', 'fi-FI', 'th-TH', 'tr-TR') {
    [Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]::GetCultureInfo($name)
    $at = [DateTime]'2026-12-25T14:05:00'
    ${stampPs('$at')} + ' ' + [regex]::IsMatch('INVOICE 42', '^invoice.*$', ${IGNORE_CASE_PS})
}`);
    assert.deepEqual(runFile(file).trim().split(/\r?\n/), Array(4).fill('2026-12-25 14:05 True'));
});

// Nothing below needs PowerShell, so it runs everywhere.

test('no script goes by the machine\'s regional settings, but to filter by date as Outlook reads one', async () => {
    const outlook = createOperations(windowsBackend);
    const all = await captureScripts(run, ['runPowerShellJson'], async () => {
        await outlook.searchInbox('me@x.com', {subjectLike: '*invoice*'});
        await outlook.listEmails('me@x.com');
        await outlook.listTemplates('me@x.com');
        await outlook.readBounceReport('me@x.com');
    });
    if (all.error) throw all.error;
    for (const script of all.scripts) {
        assert.doesNotMatch(script, /\.ToString\('yyyy[^']*'\)|\.ToLower\(\)|\$subject -notmatch/);
    }
});

test('a filed draft reports the EntryID Save() gave it; a sent or shown email reports none', async () => {
    const outlook = createOperations(windowsBackend);
    const base = {to: 'a@example.com', subject: 'Rates', htmlBody: '<p>x</p>'};
    let result;
    const filed = await captureScripts(run, ['runPowerShellJson'], async () => {
        result = await outlook.sendEmail('someone@example.com', {...base, as: 'draft'});
    }, [{draftEntryId: '00000000ABCDEF'}]);
    if (filed.error) throw filed.error;
    assert.deepEqual(result, {draftEntryId: '00000000ABCDEF'});
    const [script] = filed.scripts;
    assert.ok(
        script.indexOf('$mail.Save()') < script.indexOf('[string]$mail.EntryID'),
        'the id exists only once the draft is saved',
    );

    for (const how of [{as: 'send'}, {as: 'window'}, {}]) {
        const other = await captureScripts(run, ['runPowerShellJson'], async () => {
            result = await outlook.sendEmail('someone@example.com', {...base, ...how});
        });
        if (other.error) throw other.error;
        assert.deepEqual(result, {draftEntryId: ''});
        // A sent item is gone from under the reference; a shown one isn't saved.
        assert.doesNotMatch(other.scripts[0], /\$mail\.EntryID/);
    }
});

test('a move reports each email\'s new EntryID, read off the item Move() returns', async () => {
    const outlook = createOperations(windowsBackend);
    let result;
    const moved = await captureScripts(run, ['runPowerShellJson'], async () => {
        result = await outlook.moveEmails('someone@example.com', ['OLD1', 'GONE'], 'Archive');
    }, [{
        folderPath: '\\\\someone@example.com\\Inbox\\Archive',
        folderCreated: false,
        movedEmails: [{entryId: 'OLD1', newEntryId: 'NEW1'}],
        failed: [{entryId: 'GONE', subject: '', error: 'not found'}],
    }]);
    if (moved.error) throw moved.error;
    assert.deepEqual(result.movedEmails, [{entryId: 'OLD1', newEntryId: 'NEW1'}]);
    assert.deepEqual(result.failed.map(f => f.entryId), ['GONE']);
    const [script] = moved.scripts;
    assert.match(script, /\$filed = \$it\.Move\(\$scope\)/, 'the moved item is kept, not discarded');
    assert.ok(
        script.indexOf('$filed = $it.Move($scope)') < script.indexOf('[string]$filed.EntryID'),
        'the new id is read off the item Move() returned',
    );
    assert.doesNotMatch(script, /\$it\.EntryID/, 'not off the item it was asked for by, whose id is stale');
});

test('an email already in the folder is left there, with its id', async () => {
    const {scripts: [script]} = await decode(o => o.moveEmails('me@x.com', ['E1'], 'Archive'), [{}]);
    assert.match(script, /\$newId = \$id\s+if \(-not \$parentId -or \$parentId -ne \$scopeId\) \{\s+\$filed = \$it\.Move\(\$scope\)/);
});

test('a draft batch reads back the count its script reports, for either verb', async () => {
    const outlook = createOperations(windowsBackend);
    const failed = [{entryId: 'E2', subject: 'Stuck', error: 'draft is not bound to someone@example.com'}];
    const verbs = [['sendDrafts', 'Send', 'sent'], ['deleteDrafts', 'Delete', 'deleted']];
    for (const [operation, method, key] of verbs) {
        let result;
        const {scripts, error} = await captureScripts(run, ['runPowerShellJson'], async () => {
            result = await outlook[operation]('someone@example.com', ['E1', 'E2']);
        }, [{done: 1, failed}]);
        if (error) throw error;
        assert.match(scripts[0], new RegExp(`\\$draft\\.${method}\\(\\)`), operation);
        assert.match(scripts[0], /@\{ done = \$done; failed = @\(\$failed\) \}/, `${operation}: the key it is read by`);
        assert.deepEqual(result, {[key]: 1, failed}, operation);
    }
});

test('a filed reply reports the EntryID Save() gave it; a sent or shown reply reports none', async () => {
    const outlook = createOperations(windowsBackend);
    const base = {htmlBody: '<p>x</p>'};
    let result;
    const filed = await captureScripts(run, ['runPowerShellJson'], async () => {
        result = await outlook.replyToEmail('someone@example.com', {entryId: '00000000E1'}, {...base, as: 'draft'});
    }, [{to: 'Jo', subject: 'RE: Rates', repliedToSender: 'jo@x.com', draftEntryId: '00000000ABCDEF'}]);
    if (filed.error) throw filed.error;
    assert.equal(result.draftEntryId, '00000000ABCDEF');
    const [script] = filed.scripts;
    assert.ok(
        script.indexOf('$reply.Save()') < script.indexOf('[string]$reply.EntryID'),
        'the id exists only once the reply is saved',
    );

    for (const how of [{as: 'send'}, {as: 'window'}, {}]) {
        const other = await captureScripts(run, ['runPowerShellJson'], async () => {
            result = await outlook.replyToEmail('someone@example.com', {entryId: '00000000E1'}, {...base, ...how});
        }, [{to: 'Jo', subject: 'RE: Rates', repliedToSender: 'jo@x.com', draftEntryId: ''}]);
        if (other.error) throw other.error;
        assert.equal(result.draftEntryId, '');
        assert.doesNotMatch(other.scripts[0], /\$reply\.EntryID/);
    }
});

/** Run an operation on canned output, returning its result and the scripts it generated. */
async function decode(operation, responses) {
    let result;
    const {scripts, error} = await captureScripts(run, ['runPowerShellJson'], async () => {
        result = await operation(createOperations(windowsBackend));
    }, responses);
    if (error) throw error;
    return {result, scripts};
}

const b64 = text => Buffer.from(text, 'utf8').toString('base64');

test('every reader decodes the same row into the same email', async () => {
    const row = {
        entryId: 'E1', storeId: 'S1', folderPath: '\\\\me@x.com\\Inbox', subject: 'Rates', senderName: 'Jo Doe',
        senderEmail: 'jo@x.com', receivedTime: '2026-08-01 09:30', attachmentNames: ['a.pdf', ''],
        body: b64('Agréé – “ok”.\r\n\r\n-----Original Message-----\r\nFrom: us'),
    };
    const email = {
        ...row, attachmentNames: ['a.pdf'], body: 'Agréé – “ok”.', quoted: '-----Original Message-----\nFrom: us',
    };
    // ConvertTo-Json unwraps a list of one, so the listings are given it that way.
    for (const read of [o => o.listEmails('me@x.com'), o => o.searchInbox('me@x.com')]) {
        assert.deepEqual((await decode(read, [row])).result, [email]);
    }
    for (const read of [o => o.readEmail({entryId: 'E1', storeId: 'S1'}), o => o.readSelectedEmail()]) {
        const {result, scripts} = await decode(read, [row]);
        assert.deepEqual(result, email);
        assert.match(scripts[0], /\$storeId = \[string\]\$item\.Parent\.Store\.StoreID/, 'the store it is in, not one it was asked for by');
    }
});

test('a listing asked for no text reads none', async () => {
    const {result, scripts} = await decode(o => o.listEmails('me@x.com', {includeBody: false}), [{
        entryId: 'E1',
        body: ''
    }]);
    assert.match(scripts[0], /\$includeBody = \$false\n/);
    assert.match(scripts[0], /if \(\$includeBody\) \{ try \{ \$bodyRaw = \[string\]\$item\.Body \} catch \{\} \}/);
    assert.deepEqual([result[0].body, result[0].quoted], ['', '']);
});

test('a draft is listed with its own text apart from the thread it answers, as an email is', async () => {
    const row = {
        entryId: 'D1', subject: 'RE: Rates', to: 'Jo Doe', toEmails: 'jo@x.com', hasAttachments: false,
        lastModified: '2026-08-01 09:30', folderPath: '\\\\me@x.com\\Drafts',
        body: b64('Agréé – “ok”.\r\n\r\n-----Original Message-----\r\nFrom: Jo'),
    };
    const {result, scripts} = await decode(o => o.listDrafts('me@x.com'), [row]);
    assert.deepEqual(result, [{
        ...row, toEmails: ['jo@x.com'], body: 'Agréé – “ok”.', quoted: '-----Original Message-----\nFrom: Jo',
    }]);
    assert.match(scripts[0], /\$includeBody = \$true\n/);
});

test('a listing gives a colleague\'s address, as a search does, and outgoing mail who it went to', async () => {
    const incoming = await decode(o => o.listEmails('me@x.com'), [[]]);
    const search = await decode(o => o.searchInbox('me@x.com'), [[]]);
    for (const {scripts: [script]} of [incoming, search]) {
        assert.match(script, /\$item\.Sender\.GetExchangeUser\(\)\.PrimarySmtpAddress/);
    }
    const {scripts: [sent]} = await decode(o => o.listEmails('me@x.com', {folder: 'Sent Items'}), [[]]);
    assert.match(sent, /\$who = \[string\]\$item\.To/);
    assert.doesNotMatch(sent, /SenderName|GetExchangeUser/);
});

test('listing the Inbox alone never walks the rest of the mailbox', async () => {
    const script = async options => (await decode(o => o.listFolders('me@x.com', options), [[]])).scripts[0];
    assert.match(await script(), /GetRootFolder\(\)\.Folders/);
    const inbox = await script({inboxOnly: true});
    assert.doesNotMatch(inbox, /GetRootFolder/);
    // Outside any try: an Inbox that can't be reached is an error, not an empty list.
    assert.match(inbox, /\nAdd-Folder \(\$store\.GetDefaultFolder\(6\)\) 1\n/);
});

test('a search compares whole folder paths, from the Inbox or from the top of the mailbox', async () => {
    const paths = async includeFolders => {
        const {scripts: [script]} = await decode(o => o.searchInbox('me@x.com', {includeFolders}), [[]]);
        assert.match(script, /\[void\]\$inScope\.Add\(\$everyFolder -or \(\$onlyPaths -contains \(Get-FolderPath \$sub\)\)\)/);
        return [/\$everyFolder = (\S+)/.exec(script)[1], /\$onlyPaths = (.*)/.exec(script)[1]];
    };
    assert.deepEqual(await paths([]), ['$true', '@()']);
    assert.deepEqual(await paths(['Clients\\2026', 'Inbox', '\\\\me@x.com\\Posteingang\\Kunden']), ['$false',
        "@(($inboxPath + '\\Clients' + '\\2026'), ($inboxPath), ($topPath + '\\Posteingang' + '\\Kunden'))"]);
});

test('a template is read with the markers in it, and a missing folder names the ones there are', async () => {
    const row = {
        entryId: 'T1',
        subject: 'Reply',
        htmlBody: '<p>[[YES]]Ok {{NOTE}}[[/YES]]</p>',
        lastModified: '2026-08-01 09:30'
    };
    const {result, scripts: [script]} = await decode(o => o.listTemplates('me@x.com', 'reply'), [row]);
    assert.deepEqual(result, [{...row, sections: ['YES'], placeholders: ['NOTE']}]);
    assert.match(script, /\$folder = Find-FolderByName \$root 'Templates' 3/);
    assert.match(script, /throw "\[outlook-bridge:NOT_FOUND:folder\] There is no Templates folder in \$target\. Top-level folders: \$\(\$names -join ', '\)"/);
});

test('a delete reports what went, or in a dry run would, and each failure beside why', async () => {
    const output = {
        emails: [{entryId: 'E1', subject: 'Old', folderPath: '\\\\me@x.com\\Archive'}],
        failed: {
            entryId: 'E2',
            subject: 'Kept',
            error: 'item is in another mailbox, not this account - refusing to delete'
        },
    };
    const {result} = await decode(o => o.deleteEmails('me@x.com', ['E1', 'E2']), [output]);
    assert.deepEqual(result, {emails: output.emails, failed: [output.failed]});
    const dry = await decode(o => o.deleteEmails('me@x.com', ['E1', 'E2'], {dryRun: true}), [output]);
    assert.deepEqual(dry.result, result);
});

test('bounces are listed from the Inbox alone, and for the report from Deleted Items too', async () => {
    const bounce = {
        entryId: 'B1', subject: 'Undeliverable: x', senderName: 'postmaster', senderEmail: 'postmaster@x.com',
        receivedTime: '2026-08-02 10:00', matchedReason: 'Non-delivery report (NDR)', failedRecipients: 'gone@a.com',
    };
    const listed = await decode(o => o.listBounces('me@x.com'), [bounce]);
    assert.deepEqual(listed.result, [{...bounce, failedRecipients: ['gone@a.com']}]);
    assert.match(listed.scripts[0], /\$scanFolders \+= \$store\.GetDefaultFolder\(6\)/);
    assert.doesNotMatch(listed.scripts[0], /GetDefaultFolder\(3\)/);
    assert.doesNotMatch(listed.scripts[0], /\.Delete\(\)|\.Move\(/, 'nothing is changed');

    const {result, scripts} = await decode(o => o.readBounceReport('me@x.com'), [
        [bounce], [{entryId: 'S1', subject: 'x', sentOn: '2026-08-02 09:59', recipients: ['gone@a.com', 'ok@a.com']}],
    ]);
    assert.match(scripts[0], /try \{ \$scanFolders \+= \$store\.GetDefaultFolder\(3\) \} catch \{\}/);
    assert.deepEqual(result.sends.map(send => [send.entryId, send.failedRecipients, send.allFailed]), [['S1', ['gone@a.com'], false]]);
});
