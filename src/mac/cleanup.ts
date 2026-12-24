// Deleting mail.
import { asBool, asIdList, asRow, field, runOsaScript, splitFields, splitList, splitRecords } from './run';
import {
    accountLookupSnippet,
    accountRootIdSnippet,
    folderChainSnippet,
    MAC_ROOT_TERMS,
    macFolderPath,
    messageByIdSnippet,
    ownMailGuardSnippet,
    partitionMessageIds,
    resolveMacAccount,
    rootFolderSnippet,
} from './scripts';
import { PROTECTED_ROOTS, protectedMailMessage } from '../mail';
import type { DeleteEmailsRequest } from '../backend';
import type { DeletedEmail, DeleteEmailsResult } from '../types';

/**
 * Delete mail by message id from anywhere in the account, into Deleted Items.
 * The same four things hold the line as on Windows:
 *  - An id that resolves outside this account is refused, whatever
 *    `allowProtected` says. A message id resolves against the whole
 *    application, and the Inbox/Sent check below only knows this account's
 *    folders by name, so another mailbox's mail would otherwise pass it.
 *  - Inbox and Sent Items (and their subfolders) are refused unless
 *    `allowProtected`.
 *  - `dryRun` reports without deleting.
 *  - Every email deleted is reported with the subject and folder of the item
 *    that actually resolved, and a refusal names the folder too — but only once
 *    the item is known to be this account's, since the path is built from this
 *    account's address.
 */
export async function deleteEmails(request: DeleteEmailsRequest): Promise<DeleteEmailsResult> {
    const { valid, invalid: failed } = partitionMessageIds(request.entryIds);
    const emails: DeletedEmail[] = [];
    if (valid.length > 0) {
        const acct = await resolveMacAccount(request.account);
        // The protected roots' names, read off this account: the roots are the
        // ones Windows protects, from the one list both read.
        const readProtectedNames = PROTECTED_ROOTS
            .map(rootId => `${rootFolderSnippet(acct, MAC_ROOT_TERMS[rootId], 'protectedFolder')}
    set end of protectedNames to (name of protectedFolder) as string`)
            .join('\n');
        const raw = await runOsaScript(`tell application "Microsoft Outlook"
${accountLookupSnippet(acct)}
${accountRootIdSnippet(acct)}
    set protectedNames to {}
${readProtectedNames}
    set out to ""
    repeat with theId in ${asIdList(valid)}
        set subj to ""
        set pathText to ""
        try
${messageByIdSnippet('            ')}
            if theMsg is missing value then error "no item with that message id in this Outlook"
            try
                set subj to (subject of theMsg) as string
            end try
            set theFolder to missing value
            try
                set theFolder to folder of theMsg
            end try
            if theFolder is missing value then error "item has no parent folder - refusing to delete"
${folderChainSnippet('            ')}
${ownMailGuardSnippet(request.account, 'delete', '            ')}
            set pathText to my sanitizeList(my reverseList(chainNames))
            -- The chain's top is what extends the refusal to Inbox and Sent Items SUBFOLDERS.
            set rootName to item (count of chainNames) of chainNames
            set isProtected to (protectedNames contains rootName)
            if isProtected and not ${asBool(request.allowProtected)} then
                set out to out & ${asRow(['(theId as string)', 'subj', 'pathText', '"refused"', '""'])}
            else
                if not ${asBool(request.dryRun)} then delete theMsg
                set out to out & ${asRow(['(theId as string)', 'subj', 'pathText', '"ok"', '""'])}
            end if
        on error errText
            set out to out & ${asRow(['(theId as string)', 'subj', 'pathText', '"failed"', 'errText'])}
        end try
    end repeat
    return out
end tell

on reverseList(lst)
    set out to {}
    repeat with i from (count of lst) to 1 by -1
        set end of out to item i of lst
    end repeat
    return out
end reverseList`, 'scan');

        for (const record of splitRecords(raw)) {
            const parts = splitFields(record);
            const segments = splitList(field(parts, 2));
            const folderPath = segments.length ? macFolderPath(request.account, segments[0], segments.slice(1)) : '';
            const email = { entryId: field(parts, 0), subject: field(parts, 1).trim() };
            const outcome = field(parts, 3);
            // Anything but a plain 'ok' is a failure.
            if (outcome === 'ok') emails.push({ ...email, folderPath });
            else failed.push({
                ...email,
                error: outcome === 'refused' ? protectedMailMessage(folderPath) : field(parts, 4)
            });
        }
    }
    return { deleted: request.dryRun ? 0 : emails.length, emails, failed };
}
