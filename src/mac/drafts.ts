import {
    asIdList,
    asRow,
    asString,
    field,
    intField,
    ITEM_FAILURE_ROW,
    runOsaScript,
    splitBatch,
    splitFields,
    splitList,
    splitRecords,
} from './run';
import {
    accountLookupSnippet,
    bodyTextSnippet,
    macFolderPath,
    messageByIdSnippet,
    partitionMessageIds,
    resolveMacAccount,
    rootFolderSnippet,
} from './scripts';
import type { EntryIdsRequest, ListDraftsRequest, RawDraft } from '../backend';
import type { DeleteDraftsResult, ItemFailure, SendDraftsResult } from '../types';

export async function listDrafts(request: ListDraftsRequest): Promise<RawDraft[]> {
    const acct = await resolveMacAccount(request.account);
    const raw = await runOsaScript(`tell application "Microsoft Outlook"
${accountLookupSnippet(acct)}
${rootFolderSnippet(acct, 'drafts', 'draftsFolder')}
    set out to ""
    repeat with theMsg in (messages of draftsFolder)
        set subj to ""
        try
            set subj to (subject of theMsg) as string
        end try
        set toNames to {}
        set toAddrs to {}
        try
            repeat with r in (every to recipient of theMsg)
                try
                    set ea to email address of r
                    set oneAddr to ""
                    set oneName to ""
                    try
                        set oneAddr to (address of ea) as string
                    end try
                    try
                        set oneName to (name of ea) as string
                    end try
                    if oneName is "" then set oneName to oneAddr
                    if oneName is not "" then set end of toNames to oneName
                    if oneAddr is not "" then set end of toAddrs to oneAddr
                end try
            end repeat
        end try
${bodyTextSnippet('        ', request.includeBody)}
        set attCount to 0
        try
            set attCount to count of attachments of theMsg
        end try
        set modAt to ""
        try
            set modAt to my isoDate(modification date of theMsg)
        end try
${boundElsewhereSnippet(request.account, '        ')}
        if not boundElsewhere then set out to out & ${asRow(['(id of theMsg as string)', 'subj', 'my joinList(toNames, ", ")', 'my sanitizeList(toAddrs)', 'bodyText', '(attCount as string)', 'modAt'])}
    end repeat
    return out
end tell`, 'standard');

    const folderPath = macFolderPath(request.account, 'Drafts', []);
    const drafts = splitRecords(raw).map(record => {
        const parts = splitFields(record);
        return {
            entryId: field(parts, 0),
            subject: field(parts, 1),
            to: field(parts, 2),
            toEmails: splitList(field(parts, 3)),
            body: field(parts, 4),
            hasAttachments: intField(parts, 5) > 0,
            lastModified: field(parts, 6),
            folderPath,
        };
    });
    drafts.sort((a, b) => b.lastModified.localeCompare(a.lastModified));
    return drafts.slice(0, request.limit);
}

/**
 * Binds `boundElsewhere`: whether `theMsg`, found in the account's Drafts folder, is set
 * to send from another account. Compared with the address itself, as there may be no
 * account object to ask (see profile.ts).
 */
function boundElsewhereSnippet(emailAccount: string, indent: string): string {
    return `${indent}set boundTo to ""
${indent}try
${indent}    set boundTo to (email address of (account of theMsg)) as string
${indent}end try
${indent}set boundElsewhere to (boundTo is not "" and boundTo is not ${asString(emailAccount)})`;
}

/** Fails unless `theMsg` is one of this account's drafts, before `verb` happens to it. */
function ownDraftGuard(emailAccount: string, verb: 'send' | 'delete'): string {
    return `            set inFolder to ""
            try
                set inFolder to (name of (folder of theMsg)) as string
            end try
            if inFolder is not draftsName or draftIds does not contain (id of theMsg) then error "item is not in this account's Drafts folder - refusing to ${verb}"
${boundElsewhereSnippet(emailAccount, '            ')}
            if boundElsewhere then error "draft is not bound to this account - refusing to ${verb}"`;
}

/** Run `verb` over the named drafts, each proved to be the account's own first. */
async function actOnDrafts(
    request: EntryIdsRequest,
    verb: 'send' | 'delete',
): Promise<{ done: number; failed: ItemFailure[] }> {
    const { valid, invalid } = partitionMessageIds(request.entryIds);
    if (valid.length === 0) return { done: 0, failed: invalid };
    const acct = await resolveMacAccount(request.account);
    const raw = await runOsaScript(`tell application "Microsoft Outlook"
${accountLookupSnippet(acct)}
${rootFolderSnippet(acct, 'drafts', 'draftsFolder')}
    set draftsName to (name of draftsFolder) as string
    set draftIds to id of every message of draftsFolder
    set doneCount to 0
    set out to ""
    repeat with theId in ${asIdList(valid)}
        set subj to ""
        try
${messageByIdSnippet('            ')}
            if theMsg is missing value then error "no such item in this account's Drafts folder"
            try
                set subj to (subject of theMsg) as string
            end try
${ownDraftGuard(request.account, verb)}
            ${verb} theMsg
            set doneCount to doneCount + 1
        on error errText
            set out to out & ${ITEM_FAILURE_ROW}
        end try
    end repeat
    return ${asRow(['(doneCount as string)'])} & out
end tell`, 'scan');
    const { summary, failed } = splitBatch(raw);
    return { done: intField(summary, 0), failed: [...invalid, ...failed] };
}

export async function sendDrafts(request: EntryIdsRequest): Promise<SendDraftsResult> {
    const { done, failed } = await actOnDrafts(request, 'send');
    return { sent: done, failed };
}

/** `delete` files a draft in Deleted Items, so a mistake stays recoverable. */
export async function deleteDrafts(request: EntryIdsRequest): Promise<DeleteDraftsResult> {
    const { done, failed } = await actOnDrafts(request, 'delete');
    return { deleted: done, failed };
}
