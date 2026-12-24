// The PowerShell fragments more than one operation is built from.
import { psArray, psBool, psInt, psString } from './run';
import { failureTag } from '../errors';
import { MAILBOX_ROOT } from '../mail';
import type { MailFolderRef } from '../backend';
import type { EmailRef } from '../types';

/**
 * Binds `$outlook` and `$ns`. `Logon()` starts an Outlook that isn't running, and does
 * nothing to one that is.
 */
export const SESSION_PS = `
$outlook = New-Object -ComObject Outlook.Application
$ns = $outlook.GetNamespace('MAPI')
$ns.Logon()
`;

/**
 * Binds `$target`, `$account` and `$storeFolder` for an address, or fails: a bad address
 * must not silently read or send from the default mailbox.
 *
 * A shared mailbox, or one added since Outlook started, has a store but no Account. So
 * `$account` can be null, and sending checks for that. The store is matched on the
 * address BEFORE the account's display name, as the two can differ.
 */
export function accountScript(emailAccount: string): string {
    return `${SESSION_PS}
$target = ${psString(emailAccount)}
$account = $null
foreach ($a in $ns.Accounts) {
    if ($a.SmtpAddress -ieq $target) { $account = $a; break }
}
$storeFolder = $null
foreach ($f in $ns.Folders) {
    if ($f.Name -ieq $target) { $storeFolder = $f; break }
}
if ($storeFolder -eq $null -and $account -ne $null) {
    foreach ($f in $ns.Folders) {
        if ($f.Name -ieq $account.DisplayName) { $storeFolder = $f; break }
    }
}
if ($account -eq $null -and $storeFolder -eq $null) {
    throw "${failureTag('ACCOUNT_NOT_FOUND')}Account '$target' not found in this Outlook profile."
}
`;
}

/**
 * Binds `$store` and `$storeId` through the account's delivery store, or for a mailbox
 * with no account its store folder. Requires `accountScript`.
 */
export const DELIVERY_STORE_PS = `
$store = if ($account -ne $null) { $account.DeliveryStore } else { $storeFolder.Store }
$storeId = $store.StoreID
`;

/**
 * Binds `$store` and `$storeId` through the mailbox's top-level folder. Where a mailbox
 * is open under another display name, this and DELIVERY_STORE_PS select different
 * folders, so each operation keeps the one it was verified against. Requires
 * `accountScript`.
 */
export const NAMED_STORE_PS = `
if ($storeFolder -eq $null) {
    throw "${failureTag('ACCOUNT_NOT_FOUND')}Account '$target' has no mailbox open in this Outlook profile."
}
$store = $storeFolder.Store
$storeId = $store.StoreID
`;

/**
 * Binds `$item`, or fails as NOT_FOUND. An id resolves in any mounted mailbox with its
 * StoreID; without one, or with a stale one, only in the default store.
 */
export function itemLookupScript(email: EmailRef): string {
    const byStore = email.storeId
        ? `try { $item = $ns.GetItemFromID($lookupId, ${psString(email.storeId)}) } catch { $item = $null }`
        : '';
    return `
$lookupId = ${psString(email.entryId)}
$item = $null
${byStore}
if ($item -eq $null) { try { $item = $ns.GetItemFromID($lookupId) } catch { $item = $null } }
if ($item -eq $null) {
    throw "${failureTag('NOT_FOUND', 'email')}No email found for entry id '$lookupId'. It may have been moved or deleted - list the mail again for a current id."
}
`;
}

/**
 * Binds `$senderSmtp`. An Exchange sender's SenderEmailAddress is an X.500 name, not an
 * address. Requires `$item`.
 */
export const SENDER_SMTP_PS = `
$senderSmtp = ''
try {
    if ($item.SenderEmailType -eq 'EX') { $senderSmtp = [string]$item.Sender.GetExchangeUser().PrimarySmtpAddress }
} catch {}
if (-not $senderSmtp) { try { $senderSmtp = [string]$item.SenderEmailAddress } catch {} }
`;

/** `$bodyRaw` in base64, so that quotes, control characters and non-ASCII arrive intact. */
export const BODY_B64_PS = '[Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes([string]$bodyRaw))';

/** A date as every result carries it, the same as macOS's `isoDate`. */
export function stampPs(dateExpression: string): string {
    return `${dateExpression}.ToString('yyyy-MM-dd HH:mm')`;
}

/** Recursive, case-insensitive folder search by name, depth-capped so a huge tree can't hang it. */
export const FIND_FOLDER_PS = `
function Find-FolderByName($root, [string]$name, [int]$depth) {
    foreach ($f in $root.Folders) {
        if ($f.Name -ieq $name) { return $f }
    }
    if ($depth -le 1) { return $null }
    foreach ($f in $root.Folders) {
        $hit = Find-FolderByName $f $name ($depth - 1)
        if ($hit -ne $null) { return $hit }
    }
    return $null
}
`;

/**
 * Binds `$cutoff`, `daysBack` days ago, and `$cutoffFilter`, the same for
 * `Items.Restrict`. That reads dates in the machine's own format, so a fixed one would be
 * another day on a day-first locale. Readers check each item against `$cutoff` too, as
 * some stores read the filter loosely.
 */
export function cutoffScript(daysBack: number): string {
    return `
$cutoff = (Get-Date).AddDays(-${psInt(daysBack)})
$cutoffFilter = $cutoff.ToString('g').Replace("'", "''")
`;
}

/**
 * Binds `$filtered` to the folder's items since `$cutoff`, or to all of them on a store
 * that rejects the filter. Requires `cutoffScript`.
 */
export function itemsSinceScript(folderVariable: string, property: string): string {
    return `
$filtered = $null
try { $filtered = $${folderVariable}.Items.Restrict("[${property}] >= '$cutoffFilter'") } catch { $filtered = $${folderVariable}.Items }
`;
}

/**
 * Binds `$scope` to the folder a reference names, and `$scopeCreated`. Requires `$store`.
 *
 * A bare name that isn't directly under a well-known root is searched for below it. From
 * the top of the mailbox it isn't, as that would reach into Sent Items and Deleted Items.
 * A missing folder fails as NOT_FOUND, naming what the deepest one reached does hold, or
 * with `createMissing` is made.
 */
export function mailScopeScript(ref: MailFolderRef, folderLabel: string, createMissing = false): string {
    const top = ref.rootId === MAILBOX_ROOT;
    const root = top ? '$store.GetRootFolder()' : `$store.GetDefaultFolder(${psInt(ref.rootId)})`;
    if (ref.segments.length === 0) return `$scope = ${root}\n$scopeCreated = $false`;
    const search = top ? '' : `
if ($scope -eq $null -and $segments.Count -eq 1) {
    $scope = Find-FolderByName $scopeRoot $segments[0] 3
}`;
    return `
${top ? '' : FIND_FOLDER_PS}
$folderLabel = ${psString(folderLabel)}
$segments = ${psArray(ref.segments)}
$scopeRoot = ${root}
$scope = $scopeRoot
$deepest = $scopeRoot
$scopeCreated = $false
foreach ($seg in $segments) {
    $next = $null
    foreach ($f in $scope.Folders) { if ($f.Name -ieq $seg) { $next = $f; break } }
    if ($next -eq $null) { $deepest = $scope; $scope = $null; break }
    $scope = $next
}${search}
if ($scope -eq $null -and ${psBool(createMissing)}) {
    # Rebuild the chain from the root, creating only what is genuinely absent.
    $scope = $scopeRoot
    foreach ($seg in $segments) {
        $next = $null
        foreach ($f in $scope.Folders) { if ($f.Name -ieq $seg) { $next = $f; break } }
        if ($next -eq $null) { $next = $scope.Folders.Add($seg); $scopeCreated = $true }
        $scope = $next
    }
}
if ($scope -eq $null) {
    $names = @()
    foreach ($f in $deepest.Folders) { $names += $f.Name }
    throw "${failureTag('NOT_FOUND', 'folder')}Folder '$folderLabel' not found. Folders under '$($deepest.Name)': $($names -join ', ')"
}`;
}
