import { psBool, psInt, psString, runPowerShell, runPowerShellJson } from './run';
import {
    accountScript,
    BODY_B64_PS,
    cutoffScript,
    IGNORE_CASE_PS,
    itemLookupScript,
    itemsSinceScript,
    mailScopeScript,
    NAMED_STORE_PS,
    SENDER_SMTP_PS,
    SESSION_PS,
    stampPs,
} from './scripts';
import { base64Text, record, str, toArray } from './json';
import { FolderId, isOutgoingRoot, MAILBOX_ROOT, NON_INCOMING_ROOTS, subjectGlobSource } from '../mail';
import { failureTag } from '../errors';
import type { ListEmailsRequest, MailFolderRef, RawEmail, SearchRequest } from '../backend';
import type { EmailRef } from '../types';

/**
 * Sent Items and Drafts have no ReceivedTime: filtering them on it returns nothing, as if
 * the folder were empty.
 */
function dateProperty(rootId: number): string {
    if (rootId === FolderId.Drafts) return 'LastModificationTime';
    return isOutgoingRoot(rootId) ? 'SentOn' : 'ReceivedTime';
}

/** `$item`'s attachment names. An embedded object can throw when asked for its own, which must not cost the rest. */
const ATTACHMENT_NAMES_PS = `$attachmentNames = @()
try { foreach ($att in $item.Attachments) { try { $attachmentNames += [string]$att.FileName } catch {} } } catch {}`;

function emailRow(value: unknown): RawEmail {
    const row = record(value);
    return {
        entryId: str(row.entryId),
        storeId: str(row.storeId),
        folderPath: str(row.folderPath),
        subject: str(row.subject),
        senderName: str(row.senderName),
        senderEmail: str(row.senderEmail),
        receivedTime: str(row.receivedTime),
        attachmentNames: toArray(row.attachmentNames).map(str),
        body: base64Text(row.body),
    };
}

/** Outgoing mail reports who it went TO; "from" is always the mailbox itself. */
const WHO_PS = {
    outgoing: `try { $who = [string]$item.To } catch {}
    $whoEmail = $who`,
    incoming: `try { $who = [string]$item.SenderName } catch {}
${SENDER_SMTP_PS}
    $whoEmail = $senderSmtp`,
} as const;

export async function listEmails(request: ListEmailsRequest): Promise<RawEmail[]> {
    const dateProp = dateProperty(request.folder.rootId);
    const output = await runPowerShellJson(`${accountScript(request.account)}
${NAMED_STORE_PS}
${mailScopeScript(request.folder, request.folderLabel)}
$scopePath = [string]$scope.FolderPath
${cutoffScript(request.daysBack)}
${itemsSinceScript('scope', dateProp)}
$filtered.Sort('[${dateProp}]', $true)
$limit = ${psInt(request.limit)}
$includeBody = ${psBool(request.includeBody)}
$rows = @()
$count = $filtered.Count
for ($i = 1; $i -le $count -and $rows.Count -lt $limit; $i++) {
    $item = $null
    try { $item = $filtered.Item($i) } catch {}
    if ($item -eq $null) { continue }
    $stamp = $null
    try { $stamp = $item.${dateProp} } catch {}
    # Sorted newest first, so the first item older than the window ends it.
    if ($stamp -ne $null -and $stamp -lt $cutoff) { break }
    $bodyRaw = ''
    if ($includeBody) { try { $bodyRaw = [string]$item.Body } catch {} }
${ATTACHMENT_NAMES_PS}
    $who = ''
    ${WHO_PS[isOutgoingRoot(request.folder.rootId) ? 'outgoing' : 'incoming']}
    $rows += [PSCustomObject]@{
        entryId         = [string]$item.EntryID
        storeId         = $storeId
        folderPath      = $scopePath
        subject         = ([string]$item.Subject).Trim()
        senderName      = $who
        senderEmail     = $whoEmail
        receivedTime    = if ($stamp -ne $null) { ${stampPs('$stamp')} } else { '' }
        body            = ${BODY_B64_PS}
        attachmentNames = @($attachmentNames)
    }
}
ConvertTo-Json -Depth 4 -InputObject @($rows)
`, 'standard');
    return toArray(output).map(emailRow);
}

/**
 * `$item` as one JSON row. `Body`, not `HTMLBody`: markup costs far more for the same
 * sentences. The price is that an HTML table's rows flatten.
 */
const WHOLE_EMAIL_PS = `
${ATTACHMENT_NAMES_PS}
$bodyRaw = ''
try { $bodyRaw = [string]$item.Body } catch {}
$storeId = ''
try { $storeId = [string]$item.Parent.Store.StoreID } catch {}
$folderPath = ''
try { $folderPath = [string]$item.Parent.FolderPath } catch {}
${SENDER_SMTP_PS}
$received = ''
try { $received = ${stampPs('$item.ReceivedTime')} } catch {}
ConvertTo-Json -Compress -Depth 3 -InputObject ([PSCustomObject]@{
    entryId         = [string]$item.EntryID
    storeId         = $storeId
    subject         = ([string]$item.Subject).Trim()
    senderName      = [string]$item.SenderName
    senderEmail     = $senderSmtp
    receivedTime    = $received
    body            = ${BODY_B64_PS}
    attachmentNames = @($attachmentNames)
    folderPath      = $folderPath
})
`;

export async function readEmail(email: EmailRef): Promise<RawEmail> {
    const output = await runPowerShellJson(`${SESSION_PS}
${itemLookupScript(email)}
$class = 0
try { $class = [int]$item.Class } catch {}
# 43 = olMail, 46 = olReport (a non-delivery report is still worth reading).
if ($class -ne 43 -and $class -ne 46) {
    throw "${failureTag('NOT_FOUND', 'email')}The item with entry id '$lookupId' is not an email (class $class)."
}
${WHOLE_EMAIL_PS}`, 'quick');
    const read = emailRow(output);
    return { ...read, entryId: read.entryId || email.entryId };
}

/** Binds `$everyFolder`, and `$onlyPaths` to the `FolderPath` of each folder named. Requires `$inbox`. */
function searchScopeScript(folders: readonly MailFolderRef[]): string {
    if (folders.length === 0) return '$everyFolder = $true\n$onlyPaths = @()';
    const paths = folders.map(({ rootId, segments }) => {
        const root = rootId === MAILBOX_ROOT ? '$topPath' : '$inboxPath';
        return `(${[root, ...segments.map(segment => psString(`\\${segment}`))].join(' + ')})`;
    });
    return `$everyFolder = $false
$inboxPath = Get-FolderPath $inbox
$topPath = Get-FolderPath ($store.GetRootFolder())
$onlyPaths = @(${paths.join(', ')})`;
}

/**
 * The window is checked again on each item, as Restrict is not reliable across stores. So
 * is `subjectLike`, whose query in the store is only an optimization: IMAP stores accept
 * it and match nothing.
 */
export async function searchInbox(request: SearchRequest): Promise<RawEmail[]> {
    // DASL's `like` wildcards are % and _. A literal one in the glob only widens the prefilter.
    const subjectDasl = request.subjectLike ? request.subjectLike.replace(/\*/g, '%').replace(/\?/g, '_') : '';
    const output = await runPowerShellJson(`${accountScript(request.account)}
${NAMED_STORE_PS}
$inbox = $store.GetDefaultFolder(${psInt(FolderId.Inbox)})
$subjectLike = ${psString(request.subjectLike ? subjectGlobSource(request.subjectLike) : '')}
$subjectDasl = ${psString(subjectDasl)}
$includeBody = ${psBool(request.includeBody)}
${cutoffScript(request.daysBack)}
# An IMAP profile nests Sent, Drafts, Deleted and Junk under the Inbox: the walk skips them.
$skipIds = @{}
foreach ($role in @(${NON_INCOMING_ROOTS.map(psInt).join(', ')})) {
    try {
        $roleFolder = $store.GetDefaultFolder($role)
        if ($roleFolder -ne $null) { $skipIds[[string]$roleFolder.EntryID] = $true }
    } catch {}
}
# A '/' in a folder's name reads as a separator in the path it is asked for by, so it does here too.
function Get-FolderPath($folder) {
    try { return ([string]$folder.FolderPath).Replace('/', '\\') } catch { return '' }
}
${searchScopeScript(request.includeFolders)}
# The walk passes through folders nobody named, to reach a nested one somebody did.
$folders = [System.Collections.ArrayList]@($inbox)
$inScope = [System.Collections.ArrayList]@($everyFolder -or ($onlyPaths -contains $inboxPath))
$walked = 0
while ($walked -lt $folders.Count) {
    try {
        foreach ($sub in $folders[$walked].Folders) {
            if ($skipIds.ContainsKey([string]$sub.EntryID)) { continue }
            [void]$folders.Add($sub)
            [void]$inScope.Add($everyFolder -or ($onlyPaths -contains (Get-FolderPath $sub)))
        }
    } catch {}
    $walked++
}
# DASL, as some stores reject Jet's "[Subject] like". The two can't share one filter,
# so this is a second Restrict on top of the date one.
$subjectQuery = '@SQL=' + [char]34 + 'urn:schemas:httpmail:subject' + [char]34 + ' like ' + [char]39 + $subjectDasl.Replace("'", "''") + [char]39
# A list, not an array: += copies the whole array per row, and a wide scan returns thousands.
$rows = New-Object System.Collections.ArrayList
$seen = @{}
for ($fx = 0; $fx -lt $folders.Count; $fx++) {
    if (-not $inScope[$fx]) { continue }
    $folder = $folders[$fx]
    ${itemsSinceScript('folder', 'ReceivedTime').trim()}
    if ($subjectDasl) {
        try {
            $candidate = $filtered.Restrict($subjectQuery)
            if ($candidate.Count -gt 0) { $filtered = $candidate }
        } catch {}
    }
    $folderPath = ''
    try { $folderPath = [string]$folder.FolderPath } catch {}
    $count = $filtered.Count
    for ($i = 1; $i -le $count; $i++) {
        $item = $null
        try { $item = $filtered.Item($i) } catch {}
        # A restricted collection can hand back nothing for an index.
        if ($item -eq $null) { continue }
        $entryId = [string]$item.EntryID
        if (-not $entryId -or $seen.ContainsKey($entryId)) { continue }
        $seen[$entryId] = $true
        $subject = ''
        try { $subject = ([string]$item.Subject).Trim() } catch {}
        if ($subjectLike -and (-not $subject -or -not [regex]::IsMatch($subject, $subjectLike, ${IGNORE_CASE_PS}))) { continue }
        $received = $null
        try { $received = $item.ReceivedTime } catch {}
        if ($received -ne $null -and $received -lt $cutoff) { continue }
${ATTACHMENT_NAMES_PS}
        $bodyRaw = ''
        if ($includeBody) { try { $bodyRaw = [string]$item.Body } catch {} }
${SENDER_SMTP_PS}
        [void]$rows.Add([PSCustomObject]@{
            entryId         = $entryId
            storeId         = $storeId
            subject         = $subject
            senderName      = [string]$item.SenderName
            senderEmail     = $senderSmtp
            receivedTime    = if ($received -ne $null) { ${stampPs('$received')} } else { '' }
            body            = ${BODY_B64_PS}
            attachmentNames = @($attachmentNames)
            folderPath      = $folderPath
        })
    }
}
ConvertTo-Json -Depth 4 -InputObject @($rows)
`, 'scan');
    return toArray(output).map(emailRow);
}

export async function readSelectedEmail(): Promise<RawEmail> {
    const output = await runPowerShellJson(`
$outlook = New-Object -ComObject Outlook.Application
$item = $null
try {
    $explorer = $outlook.ActiveExplorer()
    if ($explorer -ne $null -and $explorer.Selection.Count -ge 1) { $item = $explorer.Selection.Item(1) }
} catch {}
if ($item -eq $null) {
    try {
        $inspector = $outlook.ActiveInspector()
        if ($inspector -ne $null) { $item = $inspector.CurrentItem }
    } catch {}
}
if ($item -eq $null) {
    throw "${failureTag('NOT_FOUND', 'email')}No email is selected in Outlook. Select or open an email, then try again."
}
if ([string]$item.MessageClass -notlike 'IPM.Note*') {
    throw "${failureTag('INVALID_REQUEST')}The item selected in Outlook is not an email."
}
${WHOLE_EMAIL_PS}`, 'quick');
    return emailRow(output);
}

export async function openEmail(email: EmailRef): Promise<void> {
    await runPowerShell(`${SESSION_PS}
${itemLookupScript(email)}
$item.Display()
`, 'quick');
}
