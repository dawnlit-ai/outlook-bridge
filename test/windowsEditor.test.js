// The Windows template editor's script, run against a stand-in for Outlook.
//
// What the editor returns turns on what happened to a window and to Drafts while
// a person worked, which no canned output shows. So the script it generates is
// run whole, in real PowerShell, with the commands it reaches Outlook and the
// clock through replaced: `New-Object` hands it the stand-in below, `Get-Process`
// knows whether that is running, and `Start-Sleep` moves a clock on and does what
// the person is down to do by then, instead of waiting.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const {execFile, spawnSync} = require('node:child_process');

const run = require('../dist/windows/run.js');
const {windowsBackend} = require('../dist/windows/index.js');
const {createOperations} = require('../dist/bridge.js');
const {tempDir} = require('./support.js');

const POWERSHELL = process.platform === 'win32' ? 'powershell.exe' : 'pwsh';
const skip = spawnSync(POWERSHELL, ['-NoProfile', '-Command', 'exit 0'], {windowsHide: true}).status === 0
    ? false
    : 'needs PowerShell';

const START = '<p>Hello</p>';
const TITLE = label => `${label} - Save (Ctrl+S) and close when done`;

/** Outlook, as far as the editor uses it, and what a person does in it. */
const STAND_IN = `
$fake = @{
    clock = 0; events = $null; running = $true; opened = 1; busy = $false; refusesMark = $false
    windows = @(); window = $null; shown = $null; saved = $null; ids = 100
}
function New-FakeDrafts([string]$store) {
    $folder = [PSCustomObject]@{ StoreID = $store; EntryID = 'drafts of ' + $store; rows = @() }
    $folder | Add-Member ScriptProperty Items {
        $items = [PSCustomObject]@{ rows = @($this.rows) }
        $items | Add-Member ScriptMethod Sort { param($by, $descending) $this.rows = @($this.rows | Sort-Object -Property LastModificationTime -Descending:$descending) }
        $items | Add-Member ScriptProperty Count { $this.rows.Count }
        $items | Add-Member ScriptMethod Item { param($i) $this.rows[$i - 1] }
        $items
    }
    $folder
}
$home1 = New-FakeDrafts 'home'
$other = New-FakeDrafts 'other'
function Add-Draft($folder, $subject, $html, $mark, $minutes) {
    $fake.ids++
    $draft = [PSCustomObject]@{
        EntryID = [string]$fake.ids; Subject = $subject; HTMLBody = $html; BillingInformation = $mark; folder = $folder
        LastModificationTime = ([DateTime]'2026-01-01').AddMinutes($minutes)
    }
    $draft | Add-Member ScriptMethod Delete { $id = $this.EntryID; $this.folder.rows = @($this.folder.rows | Where-Object { $_.EntryID -ne $id }) }
    $folder.rows += $draft
    $draft
}
function Open-Window($item, [bool]$silent) {
    $fake.ids++
    $window = [PSCustomObject]@{ id = $fake.ids; item = $item; silent = $silent }
    $window | Add-Member ScriptProperty CurrentItem { if ($this.silent) { throw 'It would not say.' }; $this.item }
    $fake.windows += $window
    $window
}

# What the person does with the compose window.
function Write-Edit([string]$html) { $fake.shown.HTMLBody = $html }
function Save-Edit($folder = $home1) {
    if ($fake.saved -eq $null) {
        $fake.saved = Add-Draft $folder $fake.shown.Subject '' $fake.shown.BillingInformation 60
    }
    $fake.saved.Subject = $fake.shown.Subject
    $fake.saved.HTMLBody = $fake.shown.HTMLBody
}
function Close-Edit { $fake.windows = @($fake.windows | Where-Object { $_.id -ne $fake.window.id }) }
function Stop-Outlook { $fake.running = $false; $fake.windows = @() }

$fakeSession = [PSCustomObject]@{}
$fakeSession | Add-Member ScriptMethod Logon { }
$fakeSession | Add-Member ScriptMethod GetDefaultFolder {
    param($id)
    if (-not $fake.running) { throw 'The RPC server is unavailable.' }
    if ($id -ne 16) { throw 'not the Drafts folder' }
    $home1
}
$fakeSession | Add-Member ScriptProperty Accounts {
    foreach ($drafts in @($home1, $other)) {
        $store = [PSCustomObject]@{ drafts = $drafts }
        $store | Add-Member ScriptMethod GetDefaultFolder { param($id) $this.drafts }
        [PSCustomObject]@{ DeliveryStore = $store }
    }
}
$fakeOutlook = [PSCustomObject]@{}
$fakeOutlook | Add-Member ScriptMethod GetNamespace { param($name) $fakeSession }
$fakeOutlook | Add-Member ScriptProperty Inspectors {
    # A property that throws is $null to its reader, for a COM object as for this one.
    if (-not $fake.running) { throw 'The RPC server is unavailable.' }
    if ($fake.busy) { throw 'Call was rejected by callee.' }
    , @($fake.windows)
}
$fakeOutlook | Add-Member ScriptMethod CreateItem {
    param($kind)
    $mail = [PSCustomObject]@{ Class = 43; Subject = ''; HTMLBody = ''; mark = '' }
    $mail | Add-Member ScriptProperty BillingInformation { $this.mark } {
        param($value)
        if ($fake.refusesMark) { throw 'It would not take that.' }
        $this.mark = $value
    }
    $mail | Add-Member ScriptMethod Display { $fake.shown = $this; $fake.window = Open-Window $this $false }
    $mail
}
function New-Object {
    [CmdletBinding()] param([string]$ComObject)
    if ($ComObject -ne 'Outlook.Application') { throw 'only Outlook is stood in for' }
    if (-not $fake.running) { $fake.running = $true; $fake.opened++ }
    $fakeOutlook
}
function Get-Process {
    [CmdletBinding()] param([int]$Id, [string]$Name)
    $process = [PSCustomObject]@{ SessionId = 1; opened = $fake.opened }
    $process | Add-Member ScriptProperty HasExited { -not $fake.running -or $fake.opened -ne $this.opened }
    $process
}
function Start-Sleep {
    [CmdletBinding()] param([int]$Seconds, [int]$Milliseconds)
    $fake.clock += 1000 * $Seconds + $Milliseconds
    if ($fake.clock -gt 600000) { throw 'The editor went on waiting.' }
    while ($fake.events.Count -gt 0 -and $fake.events[0].at -le $fake.clock) {
        $due = $fake.events[0]
        $fake.events.RemoveAt(0)
        [void](& $due.do)
    }
}
`;

/** What is left in Drafts afterwards, and how often Outlook was opened. */
const REPORT = `
[string[]]$left = @(@($home1.rows) + @($other.rows) | ForEach-Object { $_.HTMLBody })
[Console]::Out.WriteLine((ConvertTo-Json -Compress -InputObject ([PSCustomObject]@{ left = $left; opened = $fake.opened; clock = $fake.clock })))
`;

/** The scenario each editor under test runs in, by its label. */
const scenarios = new Map();

run.runPowerShell = async body => {
    const label = [...scenarios.keys()].find(name => body.includes(`'${TITLE(name)}'`));
    const scenario = scenarios.get(label);
    const events = scenario.events.map(([at, action]) => `[PSCustomObject]@{ at = ${at}; do = { ${action} } }`);
    const script = `${STAND_IN}
$fake.events = [System.Collections.ArrayList]@(${events.join(', ')})
${scenario.before ?? ''}
${run.buildScript(body)}
${REPORT}`;
    const file = path.join(tempDir('ob-editor-'), 'edit.ps1');
    fs.writeFileSync(file, '\uFEFF' + script, 'utf8');
    const args = ['-NoProfile', '-NonInteractive', ...(process.platform === 'win32' ? ['-ExecutionPolicy', 'Bypass'] : []), '-File', file];
    scenario.report = JSON.parse(await new Promise((resolve, reject) => {
        execFile(POWERSHELL, args, {encoding: 'utf8', windowsHide: true}, (error, stdout, stderr) =>
            error ? reject(new Error(stderr || error.message)) : resolve(stdout));
    }));
    return '';
};

const outlook = createOperations(windowsBackend);

/** Edit `START` as `events` ([ms, what the person does] each) have it, and say what came of it. */
async function edit(label, events, before) {
    const scenario = {events, before};
    scenarios.set(label, scenario);
    let html = null;
    try {
        html = await outlook.editEmailTemplate(label, START);
    } catch (error) {
        if (error.code !== 'NOT_FOUND') throw error;
    }
    return {html, ...scenario.report};
}

const NOTHING_SAVED = null;

test('the Windows editor returns what was saved, and only that', {skip, concurrency: true}, async t => {
    const cases = {
        'an edit saved with Ctrl+S': async label => {
            const {
                html,
                left
            } = await edit(label, [[4000, `Write-Edit '<p>Hi Jo</p>'; Save-Edit`], [6000, 'Close-Edit']]);
            assert.equal(html, '<p>Hi Jo</p>');
            assert.deepEqual(left, [], 'the editor\'s draft is removed');
        },
        'an edit closed without saving is dropped': async label => {
            const {html} = await edit(label, [[4000, `Write-Edit '<p>Half a thought</p>'`], [6000, 'Close-Edit']]);
            assert.equal(html, NOTHING_SAVED);
        },
        'what was typed after the last save is dropped': async label => {
            const {html, left} = await edit(label, [
                [4000, `Write-Edit '<p>Kept</p>'; Save-Edit`],
                [6000, `Write-Edit '<p>Kept, then not</p>'`],
                [8000, 'Close-Edit'],
            ]);
            assert.equal(html, '<p>Kept</p>');
            assert.deepEqual(left, []);
        },
        'a draft that reaches Drafts after the window closes': async label => {
            const {html} = await edit(label, [[4000, `Write-Edit '<p>Slow</p>'; Close-Edit`], [6500, 'Save-Edit']]);
            assert.equal(html, '<p>Slow</p>');
        },
        'a save with nothing changed is no edit': async label => {
            const {html, left} = await edit(label, [[4000, 'Save-Edit'], [6000, 'Close-Edit']]);
            assert.equal(html, NOTHING_SAVED);
            assert.deepEqual(left, []);
        },
        'a change of capitals alone is an edit': async label => {
            const {html} = await edit(label, [[4000, `Write-Edit '<p>HELLO</p>'; Save-Edit`], [6000, 'Close-Edit']]);
            assert.equal(html, '<p>HELLO</p>');
        },
        'typing over the subject does not end it': async label => {
            const {html, left} = await edit(label, [
                [4000, `$fake.shown.Subject = 'Arrival notice'`],
                [9000, `Write-Edit '<p>Still going</p>'; Save-Edit`],
                [12000, 'Close-Edit'],
            ]);
            assert.equal(html, '<p>Still going</p>');
            assert.deepEqual(left, []);
        },
        'a draft saved in another account\'s Drafts': async label => {
            const {
                html,
                left
            } = await edit(label, [[4000, `Write-Edit '<p>Hi Jo</p>'; Save-Edit $other`], [6000, 'Close-Edit']]);
            assert.equal(html, '<p>Hi Jo</p>');
            assert.deepEqual(left, []);
        },
        'a draft an earlier edit left is neither returned nor removed': async label => {
            const before = `[void](Add-Draft $home1 '${TITLE(label)}' '<p>Left over</p>' '' 0)`;
            const dropped = await edit(label, [[4000, 'Close-Edit']], before);
            assert.equal(dropped.html, NOTHING_SAVED);
            assert.deepEqual(dropped.left, ['<p>Left over</p>']);
            const saved = await edit(label, [[4000, `Write-Edit '<p>New</p>'; Save-Edit`], [6000, 'Close-Edit']], before);
            assert.equal(saved.html, '<p>New</p>');
            assert.deepEqual(saved.left, ['<p>Left over</p>']);
        },
        'a window an earlier edit left open does not hold it up': async label => {
            const {
                html,
                clock
            } = await edit(label, [[4000, `Write-Edit '<p>Hi Jo</p>'; Save-Edit`], [6000, 'Close-Edit']],
                `[void](Open-Window ([PSCustomObject]@{ Class = 43; Subject = '${TITLE(label)}'; BillingInformation = 'outlook-bridge another' }) $false)`);
            assert.equal(html, '<p>Hi Jo</p>');
            assert.ok(clock < 10_000, `took ${clock} ms`);
        },
        'Outlook asking whether to save is not the window closing': async label => {
            const {html} = await edit(label, [
                [4000, `Write-Edit '<p>Asked</p>'; $fake.busy = $true`],
                [60_000, '$fake.busy = $false; Save-Edit; Close-Edit'],
            ]);
            assert.equal(html, '<p>Asked</p>');
        },
        'nor is the window not saying what it shows': async label => {
            const {html} = await edit(label, [
                [4000, `Write-Edit '<p>Asked</p>'; $fake.window.silent = $true`],
                [60_000, 'Save-Edit; Close-Edit'],
            ]);
            assert.equal(html, '<p>Asked</p>');
        },
        'another window that never says does not hold it up': async label => {
            const {
                html,
                clock
            } = await edit(label, [[4000, `Write-Edit '<p>Hi Jo</p>'; Save-Edit`], [6000, 'Close-Edit']],
                '[void](Open-Window ([PSCustomObject]@{ Class = 43 }) $true)');
            assert.equal(html, '<p>Hi Jo</p>');
            assert.ok(clock < 10_000, `took ${clock} ms`);
        },
        'Outlook quitting with its window leaves what was saved to be read': async label => {
            const {
                html,
                opened,
                left
            } = await edit(label, [[4000, `Write-Edit '<p>Hi Jo</p>'; Save-Edit`], [6000, 'Stop-Outlook']]);
            assert.equal(html, '<p>Hi Jo</p>');
            assert.equal(opened, 2, 'it is opened again to be asked');
            assert.deepEqual(left, []);
        },
        'a save Outlook will not hand over is an error, and stays in Drafts': async label => {
            const unreadable = `$fake.saved.PSObject.Properties.Remove('HTMLBody')
                $fake.saved | Add-Member ScriptProperty HTMLBody { throw 'It would not say.' }`;
            await assert.rejects(
                edit(label, [[4000, `Write-Edit '<p>Hi Jo</p>'; Save-Edit; ${unreadable}`], [6000, 'Close-Edit']]),
                /still in Drafts/,
            );
        },
        'a message that takes no mark is known by its subject': async label => {
            const {
                html,
                left
            } = await edit(label, [[4000, `Write-Edit '<p>Hi Jo</p>'; Save-Edit`], [6000, 'Close-Edit']],
                '$fake.refusesMark = $true');
            assert.equal(html, '<p>Hi Jo</p>');
            assert.deepEqual(left, []);
        },
    };
    await Promise.all(Object.entries(cases).map(([name, check], i) => t.test(name, () => check(`Editor ${i}`))));
});
