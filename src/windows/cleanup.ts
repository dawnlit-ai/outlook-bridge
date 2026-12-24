// Deleting mail.
import { psArray, psBool, runPowerShellJson } from './run';
import { accountScript, DELIVERY_STORE_PS } from './scripts';
import { ITEM_FAILURE_PS, itemFailures, record, str, toArray } from './json';
import type { DeleteEmailsRequest } from '../backend';
import type { DeleteEmailsResult } from '../types';

/**
 * Delete mail by entry id from anywhere in the account. Delete() moves each item
 * to Deleted Items, so this is recoverable.
 *
 * An entry id is an unsafe key: a stale or wrong one can resolve to a DIFFERENT
 * message. So an id that resolves outside this account's store is refused,
 * `dryRun` reports without deleting, and every email deleted is reported with
 * the subject and folder of the item actually resolved.
 */
export async function deleteEmails(request: DeleteEmailsRequest): Promise<DeleteEmailsResult> {
    const output = await runPowerShellJson(`${accountScript(request.account)}
${DELIVERY_STORE_PS}
$dryRun = ${psBool(request.dryRun)}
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
    return { emails, failed: itemFailures(e.failed) };
}
