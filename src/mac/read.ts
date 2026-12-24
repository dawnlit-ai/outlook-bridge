// Every reader is two passes. The first indexes a folder with bulk property reads, one
// Apple event each; the second fetches the expensive fields (body, attachments, sender)
// for the messages kept. An event per property of every message is unusably slow on a
// real mailbox.
import {
    AS_LIST_SEP,
    asIdList,
    asInt,
    asRow,
    asString,
    field,
    runOsaScript,
    splitFields,
    splitList,
    splitPositionalList,
    splitRecords,
} from './run';
import { readProfileAccounts } from './profile';
import {
    accountLookupSnippet,
    bodyTextSnippet,
    dateProperty,
    firstRecipientSnippet,
    folderChainSnippet,
    MAC_ROOT_TERMS,
    macFolderPath,
    macMessageId,
    macRefPath,
    mailScopeSnippet,
    messageByIdSnippet,
    messageDetailFields,
    messageDetailSnippet,
    messageLookupSnippet,
    parseMessageDetail,
    resolveMacAccount,
    rootFolderSnippet,
    senderSnippet,
} from './scripts';
import { failureTag, OutlookError } from '../errors';
import { folderLeafName, isOutgoingRoot, NON_INCOMING_ROOTS, subjectGlobSource } from '../mail';
import type { ListEmailsRequest, RawEmail, SearchRequest } from '../backend';
import type { EmailRef } from '../types';

export async function listEmails(request: ListEmailsRequest): Promise<RawEmail[]> {
    const acct = await resolveMacAccount(request.account);
    const folderPath = macRefPath(request.account, request.folder);
    const outgoing = isOutgoingRoot(request.folder.rootId);

    // Pass 1. The folder's order isn't documented, so it is sorted here.
    const index = (await runOsaScript(`tell application "Microsoft Outlook"
${accountLookupSnippet(acct)}
${mailScopeSnippet(acct, request.folder, request.folderLabel)}
    set cutoff to (current date) - (${asInt(request.daysBack)} * days)
    set idList to id of every message of scopeFolder
    try
        set timeList to ${dateProperty(request.folder.rootId)} of every message of scopeFolder
    on error
        set timeList to {}
    end try
    set hasTimes to ((count of timeList) is (count of idList))
    set out to ""
    repeat with i from 1 to (count of idList)
        set d to missing value
        if hasTimes then set d to item i of timeList
        -- One with no timestamp (an unsent draft) is skipped, as on Windows.
        if d is not missing value and d is greater than or equal to cutoff then
            set out to out & (item i of idList as string) & tab & my isoDate(d) & linefeed
        end if
    end repeat
    return out
end tell`, 'standard'))
        .split('\n')
        .map(line => line.trim())
        .filter(Boolean)
        .map(line => {
            const [id, receivedTime] = line.split('\t');
            return { id, receivedTime: receivedTime || '' };
        });
    index.sort((a, b) => b.receivedTime.localeCompare(a.receivedTime));
    const chosen = index.slice(0, request.limit);
    if (chosen.length === 0) return [];

    // Pass 2, for the messages kept.
    const raw = await runOsaScript(`tell application "Microsoft Outlook"
    set out to ""
    repeat with theId in ${asIdList(chosen.map(c => c.id))}
${messageByIdSnippet('        ')}
        if theMsg is not missing value then
            set subj to ""
            try
                set subj to (subject of theMsg) as string
            end try
${outgoing ? firstRecipientSnippet('            ') : senderSnippet('            ')}
${bodyTextSnippet('            ', request.includeBody)}
            set attNames to {}
            try
                set attNames to name of every attachment of theMsg
            end try
            set out to out & ${asRow(['(id of theMsg as string)', 'subj', 'sndName', 'sndAddr', 'bodyText', 'my sanitizePositionalList(attNames)'])}
        end if
    end repeat
    return out
end tell`, 'standard');

    const receivedById = new Map(chosen.map(c => [c.id, c.receivedTime]));
    return splitRecords(raw).map(record => {
        const parts = splitFields(record);
        const id = field(parts, 0);
        return {
            entryId: id,
            storeId: '',
            folderPath,
            subject: field(parts, 1).trim(),
            senderName: field(parts, 2),
            senderEmail: field(parts, 3),
            receivedTime: receivedById.get(id) || '',
            attachmentNames: splitPositionalList(field(parts, 5)),
            body: field(parts, 4),
        };
    });
}

/**
 * The email that `bindMessage` binds to `theMsg`, read whole. Where it sits comes as a
 * second record, which keeps the body last in the first. A mailbox with no account object
 * is looked up in the profile, by its root folder's id.
 */
async function readMessage(bindMessage: string): Promise<RawEmail> {
    const [detail, whereabouts = ''] = splitRecords(await runOsaScript(`tell application "Microsoft Outlook"
${bindMessage}
${messageDetailSnippet(true)}
    set acctAddr to ""
    try
        set rawAddr to email address of (account of theMsg)
        if rawAddr is not missing value then set acctAddr to rawAddr as string
    end try
    set chainNames to {}
    set rootId to ""
    set theFolder to missing value
    try
        set theFolder to folder of theMsg
    end try
    if theFolder is not missing value then
${folderChainSnippet('        ')}
        try
            set rootId to (id of cur) as string
        end try
    end if
    return ${asRow(messageDetailFields(true))} & ${asRow(['acctAddr', 'my sanitizeList(chainNames)', 'rootId'])}
end tell`, 'quick'));
    if (detail === undefined) throw new OutlookError('NOT_FOUND', 'Outlook reported nothing about the email.', { kind: 'email' });
    const where = splitFields(whereabouts);
    const chain = splitList(field(where, 1)).reverse();
    const account = field(where, 0) || (chain.length ? await accountByRootFolder(field(where, 2)) : '');
    return {
        ...parseMessageDetail(splitFields(detail)),
        storeId: '',
        folderPath: account && chain.length ? macFolderPath(account, chain[0], chain.slice(1)) : '',
    };
}

async function accountByRootFolder(rootId: string): Promise<string> {
    if (!/^\d+$/.test(rootId)) return '';
    const id = Number(rootId);
    return (await readProfileAccounts()).find(a => a.folderIds['root folder'] === id)?.emailAccount ?? '';
}

/** `storeId` means nothing here: `message id N` resolves wherever the message sits. */
export async function readEmail(email: EmailRef): Promise<RawEmail> {
    return readMessage(messageLookupSnippet(macMessageId(email.entryId)));
}

/** `current messages` covers an open email as well as a selected one. */
export async function readSelectedEmail(): Promise<RawEmail> {
    return readMessage(`    set sel to {}
    try
        set sel to current messages
    end try
    if (count of sel) is 0 then error ${asString(`${failureTag('NOT_FOUND', 'email')}No email is selected in Outlook. Select or open an email, then try again.`)}
    set theMsg to item 1 of sel`);
}

/**
 * AppleScript has nothing like `Items.Restrict`, so the tests run here, on each folder's
 * index. The results match Windows; a wide window over a big tree is slower.
 */
export async function searchInbox(request: SearchRequest): Promise<RawEmail[]> {
    const acct = await resolveMacAccount(request.account);
    // AppleScript reaches a child folder by name, so a path entry narrows to its leaf.
    const onlyNames = `{${request.includeFolders.map(folderLeafName).filter(Boolean).map(asString).join(', ')}}`;
    // An IMAP profile nests Sent, Drafts, Deleted and Junk UNDER the Inbox. The walk
    // skips them, by the profile's id where there is one, else through the account.
    const skipIds = NON_INCOMING_ROOTS
        .map(rootId => MAC_ROOT_TERMS[rootId])
        .map(term => {
            const id = acct.folderIds?.[term];
            return id !== undefined
                ? `    set end of skipIds to ${id}`
                : `    try
        set end of skipIds to (id of (${term} of targetAcct))
    end try`;
        })
        .join('\n');

    // Pass 1: path, id, subject and time, for every folder under the Inbox.
    const indexed = splitRecords(await runOsaScript(`on scanFolder(theFolder, prefix, cutoff, skipIds, onlyNames, inScope)
    set out to ""
    set idList to {}
    set subjList to {}
    set timeList to {}
    -- A folder the walk only passes through is never read.
    if inScope then
        tell application "Microsoft Outlook"
            set idList to id of every message of theFolder
            set subjList to subject of every message of theFolder
            try
                set timeList to time received of every message of theFolder
            on error
                set timeList to {}
            end try
        end tell
    end if
    tell application "Microsoft Outlook"
        set subs to mail folders of theFolder
    end tell
    set hasTimes to ((count of timeList) is (count of idList))
    repeat with i from 1 to (count of idList)
        set d to missing value
        if hasTimes then set d to item i of timeList
        -- One with no readable time is kept, or a folder of them would look empty.
        if d is missing value or d is not less than cutoff then
            set out to out & ${asRow(['prefix', '(item i of idList as string)', '(item i of subjList)', 'my isoDate(d)'])}
        end if
    end repeat
    repeat with f in subs
        set skipThis to false
        try
            if skipIds contains (id of f) then set skipThis to true
        end try
        if not skipThis then
            set childName to ""
            try
                set childName to (name of f) as string
            end try
            set childScope to (count of onlyNames) is 0
            try
                if onlyNames contains childName then set childScope to true
            end try
            set out to out & my scanFolder(f, prefix & ${AS_LIST_SEP} & childName, cutoff, skipIds, onlyNames, childScope)
        end if
    end repeat
    return out
end scanFolder

tell application "Microsoft Outlook"
${accountLookupSnippet(acct)}
${rootFolderSnippet(acct, 'inbox', 'rootInbox')}
    set rootName to (name of rootInbox) as string
    set skipIds to {}
${skipIds}
    set onlyNames to ${onlyNames}
end tell
-- The Inbox itself is read when no folder is named, or when it is.
set rootScope to (count of onlyNames) is 0
try
    if onlyNames contains rootName then set rootScope to true
end try
set cutoff to (current date) - (${asInt(request.daysBack)} * days)
return my scanFolder(rootInbox, rootName, cutoff, skipIds, onlyNames, rootScope)`, 'scan'));

    const likeRe = request.subjectLike ? new RegExp(subjectGlobSource(request.subjectLike), 'i') : null;
    const candidates = indexed
        .map(record => {
            const parts = splitFields(record);
            const segments = splitList(field(parts, 0));
            return {
                folderPath: macFolderPath(request.account, segments[0] || 'Inbox', segments.slice(1)),
                id: field(parts, 1),
                subject: field(parts, 2).trim(),
                receivedTime: field(parts, 3),
            };
        })
        .filter(({ subject }) => !likeRe || (subject !== '' && likeRe.test(subject)));
    if (candidates.length === 0) return [];

    // Pass 2, for the matches.
    const raw = await runOsaScript(`tell application "Microsoft Outlook"
    set out to ""
    repeat with theId in ${asIdList(candidates.map(c => c.id))}
${messageByIdSnippet('        ')}
        if theMsg is not missing value then
${senderSnippet('            ')}
            set attNames to {}
            try
                set attNames to name of every attachment of theMsg
            end try
${bodyTextSnippet('            ', request.includeBody)}
            set out to out & ${asRow(['(id of theMsg as string)', 'sndName', 'sndAddr', 'my sanitizePositionalList(attNames)', 'bodyText'])}
        end if
    end repeat
    return out
end tell`, 'scan');
    const details = new Map(splitRecords(raw).map(record => {
        const parts = splitFields(record);
        const detail = {
            senderName: field(parts, 1),
            senderEmail: field(parts, 2),
            attachmentNames: splitPositionalList(field(parts, 3)),
            body: field(parts, 4),
        };
        return [field(parts, 0), detail] as const;
    }));

    const matches: RawEmail[] = [];
    for (const candidate of candidates) {
        const detail = details.get(candidate.id);
        if (!detail) continue;
        matches.push({
            entryId: candidate.id,
            storeId: '',
            folderPath: candidate.folderPath,
            subject: candidate.subject,
            receivedTime: candidate.receivedTime,
            ...detail,
        });
    }
    return matches;
}

export async function openEmail(email: EmailRef): Promise<void> {
    const id = macMessageId(email.entryId);
    await runOsaScript(`
tell application "Microsoft Outlook"
${messageLookupSnippet(id)}
    open theMsg
    activate
end tell`, 'quick');
}
