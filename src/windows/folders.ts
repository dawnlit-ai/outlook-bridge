import { psArray, psInt, runPowerShellJson } from './run';
import { accountScript, DELIVERY_STORE_PS, mailScopeScript } from './scripts';
import { bool, ITEM_FAILURE_PS, itemFailures, num, record, str, toArray } from './json';
import { FolderId } from '../mail';
import { FOLDER_DEPTH, type ListFoldersRequest, type MoveRequest } from '../backend';
import type { MailFolder, MoveEmailsResult } from '../types';

/**
 * Only the mail folders a person sees: a mailbox also holds calendars, contacts, tasks,
 * and hidden folders of Outlook's own.
 */
export async function listFolders(request: ListFoldersRequest): Promise<MailFolder[]> {
    const output = await runPowerShellJson(`${accountScript(request.account)}
${DELIVERY_STORE_PS}
$maxDepth = ${psInt(FOLDER_DEPTH)}
$rows = New-Object System.Collections.ArrayList
function Add-Folder($folder, [int]$level) {
    $itemType = 0
    try { $itemType = [int]$folder.DefaultItemType } catch {}
    if ($itemType -ne 0) { return }
    $hidden = $false
    try { $hidden = [bool]$folder.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x10F4000B') } catch {}
    if ($hidden) { return }
    $itemCount = 0
    try { $itemCount = [int]$folder.Items.Count } catch {}
    [void]$rows.Add([PSCustomObject]@{
        name       = [string]$folder.Name
        folderPath = [string]$folder.FolderPath
        itemCount  = $itemCount
        depth      = $level
    })
    if ($level -lt $maxDepth) { foreach ($f in $folder.Folders) { Add-Folder $f ($level + 1) } }
}
${request.inboxOnly ? `Add-Folder ($store.GetDefaultFolder(${psInt(FolderId.Inbox)})) 1` : `# A store need not have an Inbox.
$inbox = $null
try { $inbox = $store.GetDefaultFolder(${psInt(FolderId.Inbox)}) } catch {}
$inboxId = ''
if ($inbox -ne $null) {
    $inboxId = [string]$inbox.EntryID
    Add-Folder $inbox 1
}
foreach ($f in $store.GetRootFolder().Folders) {
    if ([string]$f.EntryID -ne $inboxId) { Add-Folder $f 1 }
}`}
ConvertTo-Json -Depth 3 -InputObject @($rows)
`, 'scan');
    return toArray(output).map(row => {
        const e = record(row);
        return {
            name: str(e.name),
            folderPath: str(e.folderPath),
            itemCount: num(e.itemCount),
            depth: num(e.depth) || 1,
        };
    });
}

/**
 * Moving rewrites an item's entry id: the new one is on the item Move() returns. One already
 * in the folder isn't moved, and keeps its id.
 */
export async function moveEmails(request: MoveRequest): Promise<MoveEmailsResult> {
    const output = await runPowerShellJson(`${accountScript(request.account)}
${DELIVERY_STORE_PS}
${mailScopeScript(request.folder, request.folderLabel, request.createIfMissing)}
$scopeId = [string]$scope.EntryID
$movedEmails = @()
$failed = @()
foreach ($id in ${psArray(request.entryIds)}) {
    $subject = ''
    try {
        $it = $ns.GetItemFromID($id, $store.StoreID)
        try { $subject = [string]$it.Subject } catch {}
        $parentId = ''
        try { $parentId = [string]$it.Parent.EntryID } catch {}
        $newId = $id
        if (-not $parentId -or $parentId -ne $scopeId) {
            $filed = $it.Move($scope)
            $newId = ''
            try { $newId = [string]$filed.EntryID } catch {}
        }
        $movedEmails += [PSCustomObject]@{ entryId = $id; newEntryId = $newId }
    } catch {
        ${ITEM_FAILURE_PS}
    }
}
ConvertTo-Json -Depth 3 -InputObject ([PSCustomObject]@{
    folderPath    = [string]$scope.FolderPath
    folderCreated = $scopeCreated
    movedEmails   = @($movedEmails)
    failed        = @($failed)
})
`, 'scan');
    const e = record(output);
    return {
        folderPath: str(e.folderPath),
        folderCreated: bool(e.folderCreated),
        movedEmails: toArray(e.movedEmails).map(row => {
            const m = record(row);
            return { entryId: str(m.entryId), newEntryId: str(m.newEntryId) };
        }),
        failed: itemFailures(e.failed),
    };
}
