// Drafts: which ones belong to an account, and listing, sending or deleting them.
import { psArray, psBool, psInt, runPowerShellJson } from './run';
import { accountScript, BODY_B64_PS, DELIVERY_STORE_PS, stampPs } from './scripts';
import { base64Text, bool, ITEM_FAILURE_PS, itemFailures, num, record, str, strList, toArray } from './json';
import { FolderId } from '../mail';
import type { EntryIdsRequest, ListDraftsRequest, RawDraft } from '../backend';
import type { DeleteDraftsResult, ItemFailure, SendDraftsResult } from '../types';

/**
 * Resolve the Drafts folders belonging to one account into `$scan`, and define
 * `Test-DraftMatches` over them. Emitted into every drafts script, so listing,
 * sending and deleting can never disagree about which drafts are this account's.
 *
 * Two Drafts folders can hold one account's drafts, so both are scanned:
 *  - the account's OWN store's Drafts, where a draft composed in that mailbox
 *    lands. A draft there with no explicit sending account still belongs to it.
 *  - the DEFAULT store's Drafts, where a program's `Save()` files a draft
 *    whatever account it sends from. Only drafts stamped with this account
 *    match there; an unstamped one belongs to the default account.
 * When the two are the same folder it is scanned once, under the first rule.
 *
 * Non-mail items (meeting requests, reports) never match.
 */
const DRAFTS_SCAN_PS = `
$scan = @()
$seenFolders = @{}
$homeDrafts = $null
try { $homeDrafts = $store.GetDefaultFolder(${psInt(FolderId.Drafts)}) } catch {}
if ($homeDrafts -ne $null) {
    $seenFolders["$($homeDrafts.StoreID)|$($homeDrafts.EntryID)"] = $true
    $scan += [PSCustomObject]@{ folder = $homeDrafts; includeUnstamped = $true }
}
$defaultDrafts = $null
try { $defaultDrafts = $ns.GetDefaultFolder(${psInt(FolderId.Drafts)}) } catch {}
if ($defaultDrafts -ne $null -and -not $seenFolders.ContainsKey("$($defaultDrafts.StoreID)|$($defaultDrafts.EntryID)")) {
    $scan += [PSCustomObject]@{ folder = $defaultDrafts; includeUnstamped = $false }
}
function Test-DraftMatches($item, [bool]$includeUnstamped) {
    if ($item.Class -ne 43) { return $false }  # olMail only
    $sender = $null
    try { $sender = $item.SendUsingAccount } catch {}
    if ($sender -eq $null) { return $includeUnstamped }
    return ([string]$sender.SmtpAddress -ieq $target)
}
# An id is acted on only once it is PROVED to be one of this account's drafts:
# resolved in one of the scanned folders' stores, sitting in that folder, and
# bound to this account (or unbound, in its own store).
$draftFolderRules = @{}
foreach ($entry in $scan) { $draftFolderRules[[string]$entry.folder.EntryID] = $entry.includeUnstamped }
function Resolve-OwnDraft([string]$id, [string]$verb) {
    $draft = $null
    foreach ($entry in $scan) {
        try { $draft = $ns.GetItemFromID($id, $entry.folder.StoreID) } catch { $draft = $null }
        if ($draft -ne $null) { break }
    }
    if ($draft -eq $null) { throw "no such item in this account's Drafts folders" }
    $parentId = ''
    try { $parentId = [string]$draft.Parent.EntryID } catch {}
    if (-not $draftFolderRules.ContainsKey($parentId)) { throw "item is not in this account's Drafts folder - refusing to $verb" }
    if (-not (Test-DraftMatches $draft $draftFolderRules[$parentId])) { throw "draft is not bound to $target - refusing to $verb" }
    return $draft
}
`;

function draftsScript(account: string): string {
    return accountScript(account) + DELIVERY_STORE_PS + DRAFTS_SCAN_PS;
}

/** The account's drafts, newest first. */
export async function listDrafts(request: ListDraftsRequest): Promise<RawDraft[]> {
    const output = await runPowerShellJson(`${draftsScript(request.account)}
$includeBody = ${psBool(request.includeBody)}
$rows = @()
foreach ($entry in $scan) {
    $folderPath = ''
    try { $folderPath = [string]$entry.folder.FolderPath } catch {}
    foreach ($it in $entry.folder.Items) {
        if (-not (Test-DraftMatches $it $entry.includeUnstamped)) { continue }
        $addresses = @()
        try {
            foreach ($r in $it.Recipients) {
                $address = ''
                try { $address = [string]$r.Address } catch {}
                # An unresolved Exchange entry has a DN for an address; its name reads better.
                if ($address.StartsWith('/')) { try { $address = [string]$r.Name } catch {} }
                if ($address) { $addresses += $address }
            }
        } catch {}
        $bodyRaw = ''
        if ($includeBody) { try { $bodyRaw = [string]$it.Body } catch {} }
        $modified = ''
        try { $modified = ${stampPs('$it.LastModificationTime')} } catch {}
        $hasAttachments = $false
        try { $hasAttachments = ($it.Attachments.Count -gt 0) } catch {}
        $rows += [PSCustomObject]@{
            entryId        = [string]$it.EntryID
            subject        = [string]$it.Subject
            to             = [string]$it.To
            toEmails       = @($addresses)
            body           = ${BODY_B64_PS}
            hasAttachments = $hasAttachments
            lastModified   = $modified
            folderPath     = $folderPath
        }
    }
}
ConvertTo-Json -Depth 4 -InputObject @($rows | Sort-Object -Property lastModified -Descending)
`, 'scan');
    return toArray(output).slice(0, request.limit).map(row => {
        const d = record(row);
        return {
            entryId: str(d.entryId),
            subject: str(d.subject),
            to: str(d.to),
            toEmails: strList(d.toEmails),
            body: base64Text(d.body),
            hasAttachments: bool(d.hasAttachments),
            lastModified: str(d.lastModified),
            folderPath: str(d.folderPath),
        };
    });
}

/** Run `verb` over the named drafts of the account, each proved to be its own first. */
async function actOnDrafts(
    request: EntryIdsRequest,
    verb: 'send' | 'delete',
): Promise<{ done: number; failed: ItemFailure[] }> {
    const output = await runPowerShellJson(`${draftsScript(request.account)}
$done = 0
$failed = @()
foreach ($id in ${psArray(request.entryIds)}) {
    $subject = ''
    try {
        $draft = Resolve-OwnDraft $id '${verb}'
        try { $subject = [string]$draft.Subject } catch {}
        $draft.${verb === 'send' ? 'Send' : 'Delete'}()
        $done++
    } catch {
        ${ITEM_FAILURE_PS}
    }
}
ConvertTo-Json -Compress -Depth 3 -InputObject ([PSCustomObject]@{ done = $done; failed = @($failed) })
`, 'scan');
    const e = record(output);
    return { done: num(e.done), failed: itemFailures(e.failed) };
}

/** Send the named drafts. */
export async function sendDrafts(request: EntryIdsRequest): Promise<SendDraftsResult> {
    const { done, failed } = await actOnDrafts(request, 'send');
    return { sent: done, failed };
}

/**
 * Delete the named drafts. Outlook's Delete() moves an item to Deleted Items,
 * so a mistake stays recoverable. Without the proof that each is this
 * account's draft, this would be a general "delete any email by id" call,
 * which is not what it is for.
 */
export async function deleteDrafts(request: EntryIdsRequest): Promise<DeleteDraftsResult> {
    const { done, failed } = await actOnDrafts(request, 'delete');
    return { deleted: done, failed };
}
