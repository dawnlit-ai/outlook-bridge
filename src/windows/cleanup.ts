// Deleting mail.
import { psArray, psBool, psInt, runPowerShellJson } from './run';
import { accountScript, DELIVERY_STORE_PS } from './scripts';
import { ITEM_FAILURE_PS, itemFailures, record, str, toArray } from './json';
import { PROTECTED_ROOTS, protectedMailMessage } from '../mail';
import type { DeleteEmailsRequest } from '../backend';
import type { DeleteEmailsResult } from '../types';

/**
 * Delete mail by entry id from anywhere in the account. Delete() moves each item
 * to Deleted Items, so this is recoverable.
 *
 * This is the one operation that can reach received mail, and an entry id is an
 * unsafe key for it: a stale or wrong id can resolve to a DIFFERENT message.
 * Four things hold the line:
 *  - An id that resolves outside this account's store is refused. The bare
 *    lookup falls back to the default store, and the Inbox/Sent check below
 *    only knows this account's folders, so another mailbox's received mail
 *    would otherwise pass it.
 *  - Inbox and Sent Items are refused, INCLUDING their subfolders (a filed
 *    folder is still received mail), unless `allowProtected`.
 *  - `dryRun` resolves and reports without deleting, so the exact subjects and
 *    folders can be checked before anything happens.
 *  - Every email deleted is reported with the subject and folder of the item
 *    actually resolved, and a refusal names the folder too.
 */
export async function deleteEmails(request: DeleteEmailsRequest): Promise<DeleteEmailsResult> {
    const output = await runPowerShellJson(`${accountScript(request.account)}
${DELIVERY_STORE_PS}
$allowProtected = ${psBool(request.allowProtected)}
$dryRun = ${psBool(request.dryRun)}
$protectedIds = @{}
foreach ($role in @(${PROTECTED_ROOTS.map(psInt).join(', ')})) {
    try { $protectedIds[[string]$store.GetDefaultFolder($role).EntryID] = $true } catch {}
}
function Test-UnderProtectedFolder($folder) {
    $current = $folder
    for ($guard = 0; $current -ne $null -and $guard -lt 25; $guard++) {
        $folderId = $null
        try { $folderId = [string]$current.EntryID } catch {}
        if (-not $folderId) { return $false }
        if ($protectedIds.ContainsKey($folderId)) { return $true }
        $parent = $null
        try { $parent = $current.Parent } catch {}
        $current = $parent
    }
    return $false
}
function Test-InAccountStore($folder) {
    $folderStoreId = $null
    try { $folderStoreId = [string]$folder.StoreID } catch {}
    if (-not $folderStoreId) { return $false }
    if ($folderStoreId -ieq $storeId) { return $true }
    # One store can be named by two id strings; MAPI decides whether they match.
    try { return [bool]$ns.CompareEntryIDs($folderStoreId, $storeId) } catch { return $false }
}
$emails = @()
$failed = @()
foreach ($id in ${psArray(request.entryIds)}) {
    $subject = ''
    $folderPath = ''
    try {
        $it = $null
        try { $it = $ns.GetItemFromID($id, $store.StoreID) } catch { $it = $null }
        if ($it -eq $null) { try { $it = $ns.GetItemFromID($id) } catch { $it = $null } }
        if ($it -eq $null) { throw "no item with that entry id in this account" }
        try { $subject = [string]$it.Subject } catch {}
        $parent = $null
        try { $parent = $it.Parent } catch {}
        if ($parent -eq $null) { throw "item has no parent folder - refusing to delete" }
        try { $folderPath = [string]$parent.FolderPath } catch {}
        if (-not (Test-InAccountStore $parent)) { throw "item is in another mailbox, not this account - refusing to delete" }
        if ((Test-UnderProtectedFolder $parent) -and -not $allowProtected) { throw "${protectedMailMessage('$folderPath')}" }
        if (-not $dryRun) { $it.Delete() }
        $emails += [PSCustomObject]@{ entryId = $id; subject = $subject; folderPath = $folderPath }
    } catch {
        ${ITEM_FAILURE_PS}
    }
}
ConvertTo-Json -Depth 3 -InputObject ([PSCustomObject]@{ emails = @($emails); failed = @($failed) })
`, 'scan');
    const e = record(output);
    const emails = toArray(e.emails).map(row => {
        const email = record(row);
        return { entryId: str(email.entryId), subject: str(email.subject), folderPath: str(email.folderPath) };
    });
    return { deleted: request.dryRun ? 0 : emails.length, emails, failed: itemFailures(e.failed) };
}
