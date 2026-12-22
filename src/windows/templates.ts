// Template emails: ordinary mail items kept in a mailbox folder and reused as
// email bodies, plus the compose-window editor for one.
import { psBool, psInt, psString, readScriptOutput, runPowerShell, runPowerShellJson, scriptInput } from './run';
import { accountScript, DELIVERY_STORE_PS, FIND_FOLDER_PS, SESSION_PS, stampPs } from './scripts';
import { bool, record, str, toArray } from './json';
import {
    EMBEDDED_IMAGE_SOURCE,
    MAX_TEMPLATE_HTML,
    TEMPLATE_PREVIEW_CHARS,
    TEMPLATE_SEARCH_DEPTH,
} from '../shared/templateLimits';
import { findTemplateMarkers, MARKER_TOKEN_SOURCE } from '../templateBody';
import { FolderId } from '../mail';
import { NotFoundError } from '../errors';
import { tempFile } from '../runtime';
import type { EditTemplateRequest, ReadTemplatesRequest, SaveTemplateRequest } from '../backend';
import type { SaveTemplateResult, TemplateFolderResult } from '../types';

/**
 * The template emails in a mailbox folder, newest first. A missing folder is
 * reported as folderFound:false with the mailbox's top-level folder names
 * rather than thrown, so a caller can offer to create it.
 */
export async function readTemplateEmails(request: ReadTemplatesRequest): Promise<TemplateFolderResult> {
    const output = await runPowerShellJson(`${accountScript(request.account)}
${DELIVERY_STORE_PS}
$root = $store.GetRootFolder()
${FIND_FOLDER_PS}
$folder = Find-FolderByName $root ${psString(request.folder)} ${psInt(TEMPLATE_SEARCH_DEPTH)}
if ($folder -eq $null) {
    $names = @()
    foreach ($f in $root.Folders) { $names += [string]$f.Name }
    ConvertTo-Json -Compress -Depth 3 -InputObject ([PSCustomObject]@{ folderFound = $false; folderPath = ''; templates = @(); availableFolders = @($names) })
    exit 0
}
$includeBody = ${psBool(request.includeBody)}
$wanted = ${psString(request.subject ?? '')}
$limit = ${psInt(request.limit)}
$maxHtml = ${psInt(MAX_TEMPLATE_HTML)}
$previewChars = ${psInt(TEMPLATE_PREVIEW_CHARS)}
$items = $folder.Items
$items.Sort('[LastModificationTime]', $true)
$rows = @()
$count = $items.Count
# Without a subject the sort does the capping, newest first. With one, the whole
# folder is scanned — the template wanted need not be among the newest.
for ($i = 1; $i -le $count -and $rows.Count -lt $limit; $i++) {
    $item = $null
    try { $item = $items.Item($i) } catch { continue }
    if ($item -eq $null) { continue }
    $class = 0
    try { $class = [int]$item.Class } catch {}
    if ($class -ne 43) { continue }
    $subject = ''
    try { $subject = ([string]$item.Subject).Trim() } catch {}
    if ($wanted -and $subject -ine $wanted) { continue }
    $html = ''
    $preview = ''
    $markers = ''
    if ($includeBody) {
        try { $html = [string]$item.HTMLBody } catch {}
        # Embedded (cid:) images are attachments of the TEMPLATE item, so they
        # would show as broken placeholders anywhere else.
        $html = [regex]::Replace($html, ${psString(EMBEDDED_IMAGE_SOURCE)}, '', [Text.RegularExpressions.RegexOptions]::IgnoreCase)
        if ($html.Length -gt $maxHtml) { $html = $html.Substring(0, $maxHtml) }
    } else {
        # No body asked for: a short preview, plus the section and placeholder
        # markers scanned here from the full plain text — so a caller can confirm
        # a template is intact without its body crossing stdout. Word can split a
        # marker across tags in the HTML but not in the plain text.
        $plain = ''
        try { $plain = [string]$item.Body } catch {}
        $found = @()
        foreach ($m in [regex]::Matches($plain, ${psString(MARKER_TOKEN_SOURCE)})) {
            $token = $m.Value -replace '\\s', ''
            if ($found -notcontains $token) { $found += $token }
        }
        $markers = $found -join ' '
        $preview = $plain.Trim()
        if ($preview.Length -gt $previewChars) { $preview = $preview.Substring(0, $previewChars) }
    }
    $modified = ''
    try { $modified = ${stampPs('$item.LastModificationTime')} } catch {}
    $rows += [PSCustomObject]@{
        entryId      = [string]$item.EntryID
        subject      = $subject
        htmlBody     = $html
        bodyPreview  = $preview
        markers      = $markers
        lastModified = $modified
    }
}
ConvertTo-Json -Depth 4 -InputObject ([PSCustomObject]@{
    folderFound      = $true
    folderPath       = [string]$folder.FolderPath
    templates        = @($rows)
    availableFolders = @()
})
`, 'standard');
    const e = record(output);
    return {
        folderFound: bool(e.folderFound),
        folderPath: str(e.folderPath),
        templates: toArray(e.templates).map(row => {
            const t = record(row);
            const html = str(t.htmlBody);
            // With the HTML in hand it is authoritative (markers survive Word
            // splitting them across tags); without it, the markers the script
            // scanned out of the plain text stand in.
            const markers = findTemplateMarkers(request.includeBody ? html : str(t.markers));
            return {
                entryId: str(t.entryId),
                subject: str(t.subject),
                htmlBody: html,
                bodyPreview: str(t.bodyPreview),
                sections: markers.sections,
                placeholders: markers.placeholders,
                lastModified: str(t.lastModified),
            };
        }),
        availableFolders: toArray(e.availableFolders).map(str),
    };
}

/**
 * Save a new template email into a folder, creating the folder at the mailbox
 * root when absent. Always adds a new item — never overwrites one.
 */
export async function saveTemplateEmail(request: SaveTemplateRequest): Promise<SaveTemplateResult> {
    const body = scriptInput('template-body', request.htmlBody);
    try {
        const output = await runPowerShellJson(`${accountScript(request.account)}
${DELIVERY_STORE_PS}
$root = $store.GetRootFolder()
${FIND_FOLDER_PS}
$folderName = ${psString(request.folder)}
$folder = Find-FolderByName $root $folderName ${psInt(TEMPLATE_SEARCH_DEPTH)}
$folderCreated = $false
if ($folder -eq $null) {
    $folder = $root.Folders.Add($folderName)
    $folderCreated = $true
}
$mail = $outlook.CreateItem(0)
$mail.Subject = ${psString(request.subject)}
$mail.HTMLBody = [IO.File]::ReadAllText(${psString(body.path)}, [Text.Encoding]::UTF8)
$mail.Save()
[void]$mail.Move($folder)
ConvertTo-Json -Compress -InputObject ([PSCustomObject]@{ folderPath = [string]$folder.FolderPath; folderCreated = $folderCreated })
`, 'standard');
        const e = record(output);
        return { folderPath: str(e.folderPath), folderCreated: bool(e.folderCreated) };
    } finally {
        body.cleanup();
    }
}

/** How many of a Drafts folder's newest items are looked at for the edit: one saved just now is among them. */
const NEWEST_DRAFTS = 50;

/**
 * What the editor below asks of Outlook, for the message it opens.
 *
 * The message is known by `$mark`, kept in its billing information, which no
 * window shows: its subject is on screen to be typed over, and another message
 * can have the same one. The subject stands in where the mark didn't take.
 *
 * Outlook can turn a question away while it asks one of its own, as it does when
 * an unsaved message is closed. PowerShell then answers $null for a property
 * rather than failing, so no answer is never taken for "no".
 */
const EDITOR_PS = `
function Test-OutlookRuns { return @($outlookProcesses | Where-Object { -not $_.HasExited }).Count -gt 0 }
function Test-IsEdit($item) {
    if ($byMark) { return [string]$item.BillingInformation -eq $mark }
    return [string]$item.Subject -eq $subject
}
# A window that won't say what it shows is taken for the compose window, unless as
# many wouldn't before it was opened. So is every window while Outlook, still
# running, won't say which there are.
function Test-EditOpen {
    $inspectors = $outlook.Inspectors
    if ($null -eq $inspectors) { return Test-OutlookRuns }
    $silent = 0
    foreach ($inspector in $inspectors) {
        $item = $inspector.CurrentItem
        if ($null -eq $item -or $null -eq $item.Class) { $silent++ } elseif (Test-IsEdit $item) { return $true }
    }
    return $silent -gt $silentBefore
}
# The edit is saved in the default mailbox's Drafts, or in those of the account it
# was written from. One there before under the same subject isn't it.
function Get-EditDrafts {
    $folders = @([PSCustomObject]@{ folder = $ns.GetDefaultFolder(${psInt(FolderId.Drafts)}) })
    foreach ($a in $ns.Accounts) {
        try { $folders += [PSCustomObject]@{ folder = $a.DeliveryStore.GetDefaultFolder(${psInt(FolderId.Drafts)}) } } catch {}
    }
    $seen = @{}
    foreach ($entry in $folders) {
        try {
            $key = "$($entry.folder.StoreID)|$($entry.folder.EntryID)"
            if ($seen.ContainsKey($key)) { continue }
            $seen[$key] = $true
            $items = $entry.folder.Items
            $items.Sort('[LastModificationTime]', $true)
            $last = [Math]::Min([int]$items.Count, ${psInt(NEWEST_DRAFTS)})
        } catch { continue }
        for ($i = 1; $i -le $last; $i++) {
            try {
                $draft = $items.Item($i)
                $id = [string]$draft.EntryID
                $itsMark = [string]$draft.BillingInformation
                $isEdit = $itsMark -eq $mark
                if (-not $itsMark -and [string]$draft.Subject -eq $subject) { $isEdit = $knownIds -notcontains $id }
                if ($isEdit) { [PSCustomObject]@{ id = $id; item = $draft; modified = $draft.LastModificationTime } }
            } catch {}
        }
    }
}
`;

/**
 * Open a compose window pre-filled with the HTML, wait for it to close, and
 * return the saved draft's HTML: saved with Ctrl+S, or by answering Outlook's own
 * "save changes?" prompt on close.
 *
 * Only what was saved is read. A body that wasn't is one its writer chose not to
 * keep, so it is never taken off the screen instead: backing out of an edit has
 * to leave the template as it was. Nor is a draft saved with nothing changed an
 * edit. The editor's drafts are removed, so none pile up.
 */
export async function editEmailTemplate(request: EditTemplateRequest): Promise<string> {
    const input = scriptInput('template-input', request.html);
    const outputFile = tempFile('template-output', 'html');
    try {
        await runPowerShell(`${SESSION_PS}
$subject = ${psString(`${request.label} - Save (Ctrl+S) and close when done`)}
$outputPath = ${psString(outputFile)}
$mark = 'outlook-bridge ' + [Guid]::NewGuid().ToString()
$knownIds = @()
${EDITOR_PS}
$knownIds = @(Get-EditDrafts | ForEach-Object { $_.id })
$silentBefore = 0
foreach ($inspector in $outlook.Inspectors) {
    if ($null -eq $inspector.CurrentItem.Class) { $silentBefore++ }
}
$mail = $outlook.CreateItem(0)
$mail.Subject = $subject
try { $mail.BillingInformation = $mark } catch {}
$mail.HTMLBody = [IO.File]::ReadAllText(${psString(input.path)}, [Text.Encoding]::UTF8)
# As Outlook has it before anything is typed, to tell an edit from a save of the same.
$startBodies = @([string]$mail.HTMLBody)
$mail.Display()
$startBodies += [string]$mail.HTMLBody
$session = (Get-Process -Id $PID).SessionId
$outlookProcesses = @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $session })
Start-Sleep -Seconds 2
$byMark = $true
try { $byMark = Test-EditOpen } catch {}
# Poll until the compose window closes, or Outlook does.
while ($true) {
    Start-Sleep -Milliseconds 700
    try { $open = Test-EditOpen } catch { $open = Test-OutlookRuns }
    if (-not $open) { break }
}
# Saving is not instant, so Drafts is watched for a few seconds. An Outlook that was
# opened only for this quits with its last window, so it may have to be opened
# again to be asked what was saved.
$drafts = @()
for ($look = 0; $look -lt 20 -and $drafts.Count -eq 0; $look++) {
    if ($look -gt 0) { Start-Sleep -Milliseconds 250 }
    try {
        $drafts = @(Get-EditDrafts)
    } catch {
        Start-Sleep -Seconds 1
        try {${SESSION_PS}} catch {}
    }
}
if ($drafts.Count -gt 0) {
    # The newest is the last save.
    $savedBody = @($drafts | Sort-Object -Property modified -Descending)[0].item.HTMLBody
    if ($null -eq $savedBody) { throw 'Outlook would not hand over the template that was saved. It is still in Drafts.' }
    foreach ($draft in $drafts) { try { $draft.item.Delete() } catch {} }
    # A change of capitals alone is a change.
    if ($startBodies -cnotcontains $savedBody) { [IO.File]::WriteAllText($outputPath, [string]$savedBody, [Text.Encoding]::UTF8) }
}
`, 'interactive');
    } finally {
        input.cleanup();
    }
    const saved = readScriptOutput(outputFile);
    if (!saved) {
        throw new NotFoundError('template', 'No template was saved. Save (Ctrl+S) before closing the window.');
    }
    return saved;
}
