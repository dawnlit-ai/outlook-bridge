// Bounce-backs: finding them, and mining them for the addresses that failed.
//
// Windows classifies inside PowerShell, after Restrict has narrowed the set.
// AppleScript has no Restrict, so a folder is indexed with bulk property reads
// and the SAME rules (shared/bounceRules) run here in TypeScript. Only matches
// have their bodies read, which keeps either version affordable.
import {
    asIdList,
    asInt,
    asRow,
    asString,
    boolField,
    field,
    runOsaScript,
    splitFields,
    splitList,
    splitRecords,
} from './run';
import {
    accountLookupSnippet,
    allRecipientsSnippet,
    bodyTextSnippet,
    messageByIdSnippet,
    resolveMacAccount,
    rootFolderSnippet,
} from './scripts';
import { bounceReason, DSN_HEADER_MARKERS, failedRecipients } from '../shared/bounceRules';
import type { ListBouncesRequest, SentGroupsRequest, SentRecipientGroup } from '../backend';
import type { Bounce } from '../types';

interface IndexedMessage {
    id: string;
    subject: string;
    senderName: string;
    senderEmail: string;
    receivedTime: string;
    /** Whether the message's own headers declare it a delivery-status notification. */
    isNonDeliveryReport: boolean;
}

/**
 * Index one well-known folder's messages within the window: everything the
 * classifier needs, in bulk reads — `sender of every message` hands back a list
 * of records AppleScript reads locally, so the whole index is five Apple events.
 *
 * The fifth is the header block, which carries the structural bounce signal (see
 * DSN_HEADER_MARKERS). Headers are bulkier than the other properties, so they
 * are tested in AppleScript and cross the boundary as one flag per message
 * rather than as text.
 */
async function indexFolder(emailAccount: string, folderTerm: string, daysBack: number): Promise<IndexedMessage[]> {
    const acct = await resolveMacAccount(emailAccount);
    const raw = await runOsaScript(`tell application "Microsoft Outlook"
${accountLookupSnippet(acct)}
${rootFolderSnippet(acct, folderTerm, 'scanFolder')}
    set idList to id of every message of scanFolder
    set subjList to subject of every message of scanFolder
    try
        set timeList to time received of every message of scanFolder
    on error
        set timeList to {}
    end try
    try
        set sndList to sender of every message of scanFolder
    on error
        set sndList to {}
    end try
    -- Outlook for Mac publishes no MessageClass, so the delivery-status headers
    -- the report arrived with are the structural signal instead. A folder whose
    -- headers can't be read leaves the list empty and every flag false, which
    -- classifies on the sender and subject rules alone — the behaviour before
    -- this read existed, never an error.
    try
        set hdrList to headers of every message of scanFolder
    on error
        set hdrList to {}
    end try
    set hasHeaders to ((count of hdrList) is (count of idList))
    set hasTimes to ((count of timeList) is (count of idList))
    set hasSenders to ((count of sndList) is (count of idList))
    set cutoff to (current date) - (${asInt(daysBack)} * days)
    set out to ""
    repeat with i from 1 to (count of idList)
        set stamp to missing value
        if hasTimes then set stamp to item i of timeList
        if stamp is missing value or stamp is greater than or equal to cutoff then
            set sndName to ""
            set sndAddr to ""
            if hasSenders then
                set snd to item i of sndList
                try
                    set sndAddr to (address of snd) as string
                end try
                try
                    set sndName to (name of snd) as string
                end try
            end if
            set isNdr to false
            if hasHeaders then
                try
                    set hdrText to (item i of hdrList) as string
                    if ${DSN_HEADER_MARKERS.map(marker => `hdrText contains ${asString(marker)}`).join(' and ')} then set isNdr to true
                end try
            end if
            set out to out & ${asRow(['(item i of idList as string)', '(item i of subjList)', 'sndName', 'sndAddr', 'my isoDate(stamp)', '(isNdr as string)'])}
        end if
    end repeat
    return out
end tell`, 'scan');
    return splitRecords(raw).map(record => {
        const parts = splitFields(record);
        return {
            id: field(parts, 0),
            subject: field(parts, 1).trim(),
            senderName: field(parts, 2),
            senderEmail: field(parts, 3),
            receivedTime: field(parts, 4),
            isNonDeliveryReport: boolField(parts, 5),
        };
    });
}

/** The plain-text bodies of the given messages, by id. */
async function readBodies(ids: readonly string[]): Promise<Map<string, string>> {
    const bodies = new Map<string, string>();
    if (ids.length === 0) return bodies;
    const raw = await runOsaScript(`tell application "Microsoft Outlook"
    set out to ""
    repeat with theId in ${asIdList(ids)}
${messageByIdSnippet('        ')}
        if theMsg is not missing value then
${bodyTextSnippet('            ')}
            set out to out & ${asRow(['(theId as string)', 'bodyText'])}
        end if
    end repeat
    return out
end tell`, 'scan');
    for (const record of splitRecords(raw)) {
        const parts = splitFields(record);
        bodies.set(field(parts, 0), field(parts, 1));
    }
    return bodies;
}

/** Classify an index, then fill each match's failed recipients from its body. */
async function collectBounces(indexed: readonly IndexedMessage[], accountAddress: string): Promise<Bounce[]> {
    const matched = indexed
        .map(message => ({ message, reason: bounceReason(message) }))
        .filter(entry => entry.reason !== '');
    if (matched.length === 0) return [];
    const bodies = await readBodies(matched.map(entry => entry.message.id));
    return matched.map(({ message, reason }) => ({
        entryId: message.id,
        subject: message.subject,
        senderName: message.senderName,
        senderEmail: message.senderEmail,
        receivedTime: message.receivedTime,
        matchedReason: reason,
        failedRecipients: failedRecipients(bodies.get(message.id) || '', accountAddress),
    }));
}

/**
 * The bounce-backs in the Inbox and, when asked, Deleted Items. The same three
 * signals Windows uses apply, in the same order: a report that declares itself
 * one in its headers, then the sender fingerprint, then the subject phrases.
 */
export async function listBounces(request: ListBouncesRequest): Promise<Bounce[]> {
    const terms = request.includeDeletedItems ? ['inbox', 'deleted items'] : ['inbox'];
    const bounces: Bounce[] = [];
    for (const term of terms) {
        bounces.push(...await collectBounces(await indexFolder(request.account, term, request.daysBack), request.account));
    }
    return bounces;
}

/**
 * Sent Items within the window, each message with every address it went to,
 * newest first. Indexed on `time sent` — outgoing mail's own stamp; indexing on
 * `time received` yields an empty set that looks exactly like an empty folder.
 */
export async function readSentRecipientGroups(request: SentGroupsRequest): Promise<SentRecipientGroup[]> {
    const acct = await resolveMacAccount(request.account);
    const indexed = splitRecords(await runOsaScript(`tell application "Microsoft Outlook"
${accountLookupSnippet(acct)}
${rootFolderSnippet(acct, 'sent items', 'sentFolder')}
    set idList to id of every message of sentFolder
    try
        set timeList to time sent of every message of sentFolder
    on error
        set timeList to {}
    end try
    set subjList to subject of every message of sentFolder
    set hasTimes to ((count of timeList) is (count of idList))
    set cutoff to (current date) - (${asInt(request.daysBack)} * days)
    set out to ""
    repeat with i from 1 to (count of idList)
        set stamp to missing value
        if hasTimes then set stamp to item i of timeList
        if stamp is missing value or stamp is greater than or equal to cutoff then
            set out to out & ${asRow(['(item i of idList as string)', '(item i of subjList)', 'my isoDate(stamp)'])}
        end if
    end repeat
    return out
end tell`, 'scan')).map(record => {
        const parts = splitFields(record);
        return { id: field(parts, 0), subject: field(parts, 1).trim(), sentOn: field(parts, 2) };
    });
    indexed.sort((a, b) => b.sentOn.localeCompare(a.sentOn));
    const chosen = indexed.slice(0, request.limit);
    if (chosen.length === 0) return [];

    // Pass 2 — recipients, which can only be read message by message.
    const recipientsById = new Map<string, string[]>();
    const raw = await runOsaScript(`tell application "Microsoft Outlook"
    set out to ""
    repeat with theId in ${asIdList(chosen.map(row => row.id))}
${messageByIdSnippet('        ')}
        if theMsg is not missing value then
${allRecipientsSnippet('            ')}
            set out to out & ${asRow(['(theId as string)', 'my sanitizeList(addrList)'])}
        end if
    end repeat
    return out
end tell`, 'scan');
    for (const record of splitRecords(raw)) {
        const parts = splitFields(record);
        recipientsById.set(field(parts, 0), splitList(field(parts, 1)).map(address => address.toLowerCase()));
    }
    return chosen
        .map(row => ({
            entryId: row.id,
            subject: row.subject,
            sentOn: row.sentOn,
            recipients: recipientsById.get(row.id) ?? [],
        }))
        .filter(group => group.recipients.length > 0);
}
