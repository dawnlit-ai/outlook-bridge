import { asBool, asIdList, asRow, field, runOsaScript, splitFields, splitList, splitRecords } from './run';
import {
    accountLookupSnippet,
    accountRootIdSnippet,
    folderChainSnippet,
    macFolderPath,
    messageByIdSnippet,
    ownMailGuardSnippet,
    partitionMessageIds,
    resolveMacAccount,
    rootFolderSnippet,
} from './scripts';
import type { DeleteEmailsRequest } from '../backend';
import type { DeletedEmail, DeleteEmailsResult } from '../types';

/**
 * A message id resolves against the whole application, so one that leads outside this
 * account is refused. What is in Deleted Items already is left there: deleting it again
 * could only erase it.
 */
export async function deleteEmails(request: DeleteEmailsRequest): Promise<DeleteEmailsResult> {
    const { valid, invalid: failed } = partitionMessageIds(request.entryIds);
    const emails: DeletedEmail[] = [];
    if (valid.length > 0) {
        const acct = await resolveMacAccount(request.account);
        const raw = await runOsaScript(`tell application "Microsoft Outlook"
${accountLookupSnippet(acct)}
${accountRootIdSnippet(acct)}
    set trashName to missing value
    try
${rootFolderSnippet(acct, 'deleted items', 'trashFolder')}
        set trashName to (name of trashFolder) as string
    end try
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
            set inTrash to (chainNames is not {} and item -1 of chainNames is trashName)
            if not ${asBool(request.dryRun)} and not inTrash then delete theMsg
            set out to out & ${asRow(['(theId as string)', 'subj', 'pathText', '"ok"', '""'])}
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
            const email = { entryId: field(parts, 0), subject: field(parts, 1).trim() };
            if (field(parts, 3) !== 'ok') failed.push({ ...email, error: field(parts, 4) });
            else emails.push({
                ...email,
                folderPath: segments.length ? macFolderPath(request.account, segments[0], segments.slice(1)) : '',
            });
        }
    }
    return { emails, failed };
}
