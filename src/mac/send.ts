import { asRow, asString, field, runOsaScript, summaryFields } from './run';
import {
    accountLookupSnippet,
    type MacAccount,
    macMessageId,
    messageLookupSnippet,
    openWindowSnippet,
    resolveMacAccount,
    rootFolderSnippet,
} from './scripts';
import { failureTag } from '../errors';
import { parseRecipient } from '../shared/args';
import type { ReplyRequest, SendRequest } from '../backend';
import type { ComposeAs, ReplyEmailResult, SendEmailResult } from '../types';

/**
 * What to do with a composed message. `bind` sets the account it is sent from, and a
 * filed draft's id is left in `filedDraftId`.
 *
 * A new message lands in Temporary Items, so a draft is moved into Drafts, which is then
 * checked: `move` reports success even where it silently does nothing.
 *
 * A mailbox with no account object (see profile.ts) can't be bound, and `move` does
 * nothing into its Drafts. A reply is filed there as a person files one: by closing its
 * compose window with saving. A new email closed that way goes to On My Computer's
 * Drafts, so it is `madeInDrafts` of the mailbox to begin with, and only shown. Either
 * way the window comes first, as only its title, which ends `• <address>`, names the
 * mailbox Outlook will send from. A draft another mailbox would send is deleted and
 * refused.
 *
 * Filing rewrites the id, so the draft's is the one Drafts gained. When it gained
 * several, the subject tells them apart; a tie is left unnamed, since a caller may later
 * send by the id.
 */
function dispose(variable: string, as: ComposeAs, acct: MacAccount, madeInDrafts = false): {
    prelude: string;
    bind: string;
    action: string;
} {
    const bind = `    set account of ${variable} to targetAcct`;
    switch (as) {
        case 'send':
            return { prelude: '    set filedDraftId to ""', bind, action: `    send ${variable}` };
        case 'window':
            return { prelude: '    set filedDraftId to ""', bind, action: `    open ${variable}` };
        case 'draft':
            return {
                prelude: `    set filedDraftId to ""
${rootFolderSnippet(acct, 'drafts', 'draftsFolder')}
    set draftIdsBefore to id of every message of draftsFolder`,
                bind: acct.folderIds ? `    if targetAcct is not missing value then\n    ${bind}\n    end if` : bind,
                action: `    set filedSubject to ""
    try
        set filedSubject to (subject of ${variable}) as string
    end try
${acct.folderIds ? fileThroughWindow(variable, acct.emailAccount, madeInDrafts) : `    move ${variable} to draftsFolder`}
    -- Bound first, so that the loop doesn't ask Outlook for each item.
    set draftIdsAfter to id of every message of draftsFolder
    set newIds to {}
    repeat with anId in draftIdsAfter
        if draftIdsBefore does not contain (contents of anId) then set end of newIds to (contents of anId)
    end repeat
    if (count of newIds) is 0 then error "Outlook did not file the draft in the Drafts folder."
    if (count of newIds) is 1 then
        set filedDraftId to (item 1 of newIds) as string
    else
        set sameSubject to {}
        repeat with anId in newIds
            try
                if ((subject of message id (contents of anId)) as string) is filedSubject then set end of sameSubject to (contents of anId)
            end try
        end repeat
        if (count of sameSubject) is 1 then set filedDraftId to (item 1 of sameSubject) as string
    end if`,
            };
    }
}

/**
 * Files `variable` into `draftsFolder` through its compose window when there is no
 * account object, and by `move` otherwise (see `dispose`). Saving is not instant, so
 * Drafts is watched for a few seconds. A draft that can't be filed is deleted, so that it
 * can't be sent by hand from the wrong mailbox later.
 */
function fileThroughWindow(variable: string, emailAccount: string, madeInDrafts: boolean): string {
    const notFrom = `${failureTag('INVALID_REQUEST')}Outlook would send this draft from another mailbox than `
        + `'${emailAccount}', so it was not filed. Its compose window read: `;
    return `    if targetAcct is not missing value then
        move ${variable} to draftsFolder
    else
${openWindowSnippet(variable, '        ')}
        if draftWinId is missing value then
            try
                delete ${variable}
            end try
            error "Outlook opened no compose window for the draft, so it could not be filed. It was deleted."
        end if
        set winTitle to (name of window id draftWinId) as string
        if winTitle does not end with ((character id 8226) & " " & ${asString(emailAccount)}) then
            close window id draftWinId saving no
            try
                delete ${variable}
            end try
            error ${asString(notFrom)} & winTitle
        end if
        close window id draftWinId saving ${madeInDrafts ? 'no' : 'yes'}
        repeat 20 times
            if (id of every message of draftsFolder) is not draftIdsBefore then exit repeat
            delay 0.25
        end repeat
        if (id of every message of draftsFolder) is draftIdsBefore then
            try
                delete ${variable}
            end try
        end if
    end if`;
}

function recipientLines(kind: 'to' | 'cc' | 'bcc', entries: readonly string[]): string[] {
    return entries.map(entry => {
        const { name, address } = parseRecipient(entry);
        const emailAddress = name
            ? `{name:${asString(name)}, address:${asString(address)}}`
            : `{address:${asString(address)}}`;
        return `    make new ${kind} recipient at newMsg with properties {email address:${emailAddress}}`;
    });
}

/**
 * Shows `newMsg` from whichever mailbox Outlook picks when there is no account object to
 * set it by. `sendsFrom` is then read off the window's title (see `dispose`).
 */
function showFromAnyMailbox(emailAccount: string): string {
    return `    set sendsFrom to ""
    if targetAcct is not missing value then
        set account of newMsg to targetAcct
        open newMsg
        set sendsFrom to ${asString(emailAccount)}
    else
${openWindowSnippet('newMsg', '        ')}
        if draftWinId is not missing value then
            set winTitle to (name of window id draftWinId) as string
            set mark to (character id 8226) & " "
            if winTitle contains mark then
                set AppleScript's text item delimiters to mark
                set sendsFrom to last text item of winTitle
                set AppleScript's text item delimiters to ""
            end if
        end if
    end if
    activate`;
}

export async function sendEmail(request: SendRequest): Promise<SendEmailResult> {
    const acct = await resolveMacAccount(request.account);
    const anyMailbox = request.as === 'window' && request.allowOtherSender;
    const { prelude, bind, action } = dispose('newMsg', request.as, acct, true);
    const properties = `{subject:${asString(request.subject)}, content:${asString(request.htmlBody)}}`;
    const lines = [
        ...recipientLines('to', request.to),
        ...recipientLines('cc', request.cc),
        ...recipientLines('bcc', request.bcc),
        ...request.attachments.map(file => `    make new attachment at newMsg with properties {file:POSIX file ${asString(file)}}`),
    ];
    const raw = await runOsaScript(`
tell application "Microsoft Outlook"
${accountLookupSnippet(acct, request.as !== 'draft' && !anyMailbox)}
${prelude}
${request.as === 'draft' && acct.folderIds ? `    set written to ${properties}
    if targetAcct is missing value then
        set newMsg to make new outgoing message at draftsFolder with properties written
    else
        set newMsg to make new outgoing message with properties written
    end if` : `    set newMsg to make new outgoing message with properties ${properties}`}
${lines.join('\n')}
${anyMailbox ? showFromAnyMailbox(acct.emailAccount) : `${bind}\n${action}`}
    return ${anyMailbox ? 'sendsFrom' : 'filedDraftId'}
end tell`, 'standard');
    return anyMailbox ? { draftEntryId: '', sendsFrom: raw.trim() } : { draftEntryId: raw.trim() };
}

export async function replyToEmail(request: ReplyRequest): Promise<ReplyEmailResult> {
    const id = macMessageId(request.email.entryId);
    const acct = await resolveMacAccount(request.account);
    const { prelude, bind, action } = dispose('theReply', request.as, acct);
    const raw = await runOsaScript(`tell application "Microsoft Outlook"
${accountLookupSnippet(acct, request.as !== 'draft')}
${messageLookupSnippet(id)}
    set repliedTo to ""
    try
        -- Bound first: 'address of (sender of theMsg)' does not coerce.
        set origSender to sender of theMsg
        set repliedTo to (address of origSender) as string
    end try
${prelude}
    set theReply to reply to theMsg opening window false ${request.replyAll ? 'reply to all true' : 'without reply to all'}
    -- Neither is in a try: a failure swallowed here would send from the default mailbox,
    -- or file a reply missing its text.
${bind}
    set content of theReply to my insertAboveQuoted(content of theReply, ${asString(request.html)})
    -- Read BEFORE acting: once it is sent, the reference can't be read.
    set toList to {}
    try
        repeat with r in (every to recipient of theReply)
            try
                set ea to email address of r
                set end of toList to (address of ea) as string
            end try
        end repeat
    end try
    set toLine to my joinList(toList, ", ")
    set subj to ""
    try
        set subj to (subject of theReply) as string
    end try
${action}
    return ${asRow(['toLine', 'subj', 'repliedTo', 'filedDraftId'])}
end tell`, 'standard');
    const parts = summaryFields(raw);
    return {
        to: field(parts, 0),
        subject: field(parts, 1),
        repliedToSender: field(parts, 2),
        draftEntryId: field(parts, 3),
    };
}
