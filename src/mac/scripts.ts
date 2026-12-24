// The AppleScript fragments more than one operation is built from.
import { asInt, asString, field, splitPositionalList } from './run';
import { profileRefusal, readProfileAccounts } from './profile';
import { failureTag, OutlookError } from '../errors';
import { FolderId, isOutgoingRoot, MAILBOX_ROOT } from '../mail';
import type { MailFolderRef, RawEmail } from '../backend';
import type { ItemFailure } from '../types';

/**
 * An account as a script reaches it: through its account object or, when the dictionary
 * has none (see profile.ts), by the ids of its folders. The script chooses at run time.
 */
export interface MacAccount {
    readonly emailAccount: string;
    readonly folderIds?: Readonly<Record<string, number>>;
    /**
     * Set when macOS refused the profile: what to fail with if AppleScript can't find the
     * account either.
     */
    readonly profileRefusal?: string;
}

export async function resolveMacAccount(emailAccount: string): Promise<MacAccount> {
    const wanted = emailAccount.trim().toLowerCase();
    const found = (await readProfileAccounts())
        .find(account => account.emailAccount.trim().toLowerCase() === wanted);
    if (found) return { emailAccount, folderIds: found.folderIds };
    // The script still looks for an account object first, so a classic account works without access.
    const refusal = await profileRefusal();
    return refusal ? { emailAccount, profileRefusal: refusal } : { emailAccount };
}

/**
 * Binds `targetAcct`. Each account class is walked, as `every account` errors even in
 * legacy mode, and a `whose email address is …` filter takes `email address` for the
 * class of that name.
 *
 * It is left `missing value` for a mailbox with no account object, whose folders are
 * reached by id. `needsAccountObject` fails instead, for mail sent or shown as it is
 * composed: only the object can set the mailbox it is from.
 */
export function accountLookupSnippet(acct: MacAccount, needsAccountObject = false): string {
    const probe = `    set targetAcct to missing value
    try
        repeat with a in (exchange accounts & imap accounts & pop accounts)
            if (email address of a as string) is ${asString(acct.emailAccount)} then
                set targetAcct to a
                exit repeat
            end if
        end repeat
    end try`;
    if (acct.folderIds && !needsAccountObject) return probe;
    let complaint: string;
    if (acct.folderIds) {
        complaint = `${failureTag('INVALID_REQUEST')}Outlook publishes no account object for '${acct.emailAccount}', `
            + 'so the account a message is sent from cannot be set. Mail from it can be filed as a draft, but not sent or shown as it is composed.';
    } else if (acct.profileRefusal) {
        complaint = `${failureTag('PERMISSION_DENIED')}Account '${acct.emailAccount}' is not one Outlook's scripting `
            + `can see. ${acct.profileRefusal}`;
    } else {
        complaint = `${failureTag('ACCOUNT_NOT_FOUND')}Account '${acct.emailAccount}' not found in Outlook.`;
    }
    return `${probe}
    if targetAcct is missing value then error ${asString(complaint)}`;
}

/**
 * Binds `variable` to a well-known folder: through the account object, else by its id, as
 * `mail folder id N` resolves against the application.
 */
export function rootFolderSnippet(acct: MacAccount, term: string, variable: string): string {
    const viaAccount = `    set ${variable} to ${term} of targetAcct`;
    const id = acct.folderIds?.[term];
    if (id !== undefined) {
        return `    if targetAcct is missing value then
        set ${variable} to mail folder id ${id}
    else
${viaAccount}
    end if`;
    }
    // In the profile, but without this root: name the folder rather than let
    // `<term> of missing value` say it.
    if (acct.folderIds) {
        const complaint = `${failureTag('NOT_FOUND', 'folder')}Account '${acct.emailAccount}' has no ${term} folder AppleScript can reach.`;
        return `    if targetAcct is missing value then error ${asString(complaint)}
${viaAccount}`;
    }
    return viaAccount;
}

/**
 * Outlook for Mac's term for each root, verified against the running app: `sent mail` and
 * `junk email` don't compile, and one bad term fails the whole script.
 */
export const MAC_ROOT_TERMS: Readonly<Record<number, string>> = {
    [FolderId.Inbox]: 'inbox',
    [FolderId.SentMail]: 'sent items',
    [FolderId.Drafts]: 'drafts',
    [FolderId.DeletedItems]: 'deleted items',
    [FolderId.Outbox]: 'outbox',
    [FolderId.Junk]: 'junk mail',
    [MAILBOX_ROOT]: 'root folder',
};

export function dateProperty(rootId: number): string {
    return isOutgoingRoot(rootId) ? 'time sent' : 'time received';
}

/** A path in the shape Windows gives it: `\\mailbox\Inbox\Invoices`. */
export function macFolderPath(emailAccount: string, rootLabel: string, segments: readonly string[]): string {
    return ['\\\\' + emailAccount, rootLabel, ...segments].join('\\');
}

/** A folder at the top of the mailbox has no root to name before it. */
export function macRefPath(emailAccount: string, ref: MailFolderRef): string {
    if (ref.rootId === MAILBOX_ROOT) return ['\\\\' + emailAccount, ...ref.segments].join('\\');
    return macFolderPath(emailAccount, ref.rootLabel, ref.segments);
}

/**
 * Walks from `theFolder` up through each `container`, binding `chainNames`, nearest
 * first. Leaves `cur` on the folder it stopped at: the account's nameless root, when it
 * got that far.
 */
export function folderChainSnippet(indent: string): string {
    return `${indent}set chainNames to {}
${indent}set cur to theFolder
${indent}set guard to 0
${indent}repeat while cur is not missing value and guard < 25
${indent}    -- The root folder's name is missing value, which coerces to that very STRING.
${indent}    set rawName to missing value
${indent}    try
${indent}        set rawName to name of cur
${indent}    end try
${indent}    if rawName is missing value then exit repeat
${indent}    set nm to rawName as string
${indent}    if nm is "" then exit repeat
${indent}    set end of chainNames to nm
${indent}    set nextUp to missing value
${indent}    try
${indent}        set nextUp to container of cur
${indent}    end try
${indent}    set cur to nextUp
${indent}    set guard to guard + 1
${indent}end repeat`;
}

/**
 * Binds `acctRootId` to the id of the account's root folder, or to `missing value` when
 * nothing gives it. Requires `accountLookupSnippet`.
 */
export function accountRootIdSnippet(acct: MacAccount): string {
    const profiled = acct.folderIds?.['root folder'];
    return `    set acctRootId to missing value
    try
        if targetAcct is not missing value then set acctRootId to id of (root folder of targetAcct)
    end try` + (profiled === undefined ? '' : `
    if acctRootId is missing value then set acctRootId to ${asInt(profiled)}`);
}

/**
 * Fails unless `theMsg` is the account's own mail: `message id N` resolves against the
 * whole application, so a stale id can name mail in another mailbox.
 *
 * Either sign is enough, as neither exists for every mailbox: its folder chain ends at
 * the account's root folder, or its own account has the address. Requires
 * `folderChainSnippet` (for `cur`) and `accountRootIdSnippet`.
 */
export function ownMailGuardSnippet(emailAccount: string, verb: 'delete' | 'move', indent: string): string {
    return `${indent}set inAccount to false
${indent}try
${indent}    if acctRootId is not missing value and (id of cur) is acctRootId then set inAccount to true
${indent}end try
${indent}if not inAccount then
${indent}    try
${indent}        set ownerAddr to email address of (account of theMsg)
${indent}        if ownerAddr is not missing value and (ownerAddr as string) is ${asString(emailAccount)} then set inAccount to true
${indent}    end try
${indent}end if
${indent}if not inAccount then error "item is in another mailbox, not this account - refusing to ${verb}"`;
}

function rootTerm(ref: MailFolderRef, folderLabel = ''): string {
    const term = MAC_ROOT_TERMS[ref.rootId];
    if (!term) {
        const asked = folderLabel ? ` (asked for '${folderLabel}')` : '';
        throw new OutlookError(
            'NOT_IMPLEMENTED',
            `Reading the '${ref.rootLabel}' folder${asked} is not implemented for Outlook on macOS, `
            + `whose readable roots are ${Object.values(MAC_ROOT_TERMS).join(', ')}.`,
        );
    }
    return term;
}

/**
 * Binds `scopeFolder` to the folder a reference names, and `scopeCreated`. A missing
 * segment fails as NOT_FOUND, or with `createMissing` is made. `is` ignores case, as
 * Windows does.
 */
export function mailScopeSnippet(acct: MacAccount, ref: MailFolderRef, folderLabel = '', createMissing = false): string {
    const term = rootTerm(ref, folderLabel);
    const walk = ref.segments.map(segment => {
        const complaint = `${failureTag('NOT_FOUND', 'folder')}Folder '${segment}' not found under '${ref.rootLabel}'.`;
        const create = createMissing
            ? `        set foundFolder to (make new mail folder at scopeFolder with properties {name:${asString(segment)}})
        set scopeCreated to true`
            : `        error ${asString(complaint)}`;
        return `
    set foundFolder to missing value
    repeat with sf in (mail folders of scopeFolder)
        if (name of sf as string) is ${asString(segment)} then
            set foundFolder to sf
            exit repeat
        end if
    end repeat
    if foundFolder is missing value then
${create}
    end if
    set scopeFolder to foundFolder`;
    }).join('');
    return `    set scopeCreated to false
${rootFolderSnippet(acct, term, 'scopeFolder')}${walk}`;
}

/**
 * A Windows EntryID is refused up front, as "not found" would mislead a caller who kept
 * one from a Windows run.
 */
export function macMessageId(entryId: string): string {
    const id = String(entryId ?? '').trim();
    if (!/^\d+$/.test(id)) {
        throw new OutlookError('INVALID_REQUEST', `'${entryId}' is not an Outlook for Mac message id. Mac ids are small integers `
            + '(e.g. "1263") listed on this machine; a Windows EntryID cannot be resolved here.',
        );
    }
    return id;
}

/** An unusable id is reported as its own failure, so that the others still go ahead. */
export function partitionMessageIds(entryIds: readonly string[]): { valid: string[]; invalid: ItemFailure[] } {
    const valid: string[] = [];
    const invalid: ItemFailure[] = [];
    for (const entryId of entryIds) {
        try {
            valid.push(macMessageId(entryId));
        } catch (error) {
            invalid.push({ entryId: String(entryId), subject: '', error: (error as Error).message });
        }
    }
    return { valid, invalid };
}

/** Binds `theMsg`, wherever the message sits, or fails as NOT_FOUND. */
export function messageLookupSnippet(id: string): string {
    const complaint = `${failureTag('NOT_FOUND', 'email')}No email found for message id '${id}'. It may have been deleted - list the mail again for a current id.`;
    return `    set theMsg to missing value
    try
        set theMsg to message id ${id}
    end try
    if theMsg is missing value then error ${asString(complaint)}`;
}

/**
 * The same for a loop over `theId`, which goes on: `theMsg` is `missing value` when the
 * id no longer resolves.
 */
export function messageByIdSnippet(indent: string): string {
    return `${indent}set theMsg to missing value
${indent}try
${indent}    set theMsg to message id theId
${indent}end try`;
}

/** Binds `bodyText`, "" when it isn't wanted: it is the one expensive property of a message. */
export function bodyTextSnippet(indent: string, wanted = true): string {
    return `${indent}set bodyText to ""` + (wanted ? `
${indent}try
${indent}    set bodyText to (plain text content of theMsg) as string
${indent}end try` : '');
}

/**
 * Binds `sndName` and `sndAddr`. `address of sender of m` doesn't coerce, so the record
 * is bound first.
 */
export function senderSnippet(indent = '    '): string {
    return `${indent}set sndName to ""
${indent}set sndAddr to ""
${indent}try
${indent}    set snd to sender of theMsg
${indent}    try
${indent}        set sndAddr to (address of snd) as string
${indent}    end try
${indent}    try
${indent}        set sndName to (name of snd) as string
${indent}    end try
${indent}end try`;
}

/**
 * Reads the fields that `messageDetailFields` puts in a row and `parseMessageDetail`
 * takes apart. The body goes last, where a stray separator in it can't shift another
 * field.
 */
export function messageDetailSnippet(withBody = false, indent = '    '): string {
    return `${indent}set subj to ""
${indent}try
${indent}    set subj to (subject of theMsg) as string
${indent}end try
${senderSnippet(indent)}
${indent}set recvd to ""
${indent}try
${indent}    set recvd to my isoDate(time received of theMsg)
${indent}on error
${indent}    try
${indent}        set recvd to my isoDate(time sent of theMsg)
${indent}    end try
${indent}end try
${indent}set attNames to {}
${indent}try
${indent}    set attNames to name of every attachment of theMsg
${indent}end try` + (withBody ? `\n${bodyTextSnippet(indent)}` : '');
}

export function messageDetailFields(withBody = false): string[] {
    const fields = ['(id of theMsg as string)', 'subj', 'sndName', 'sndAddr', 'recvd', 'my sanitizePositionalList(attNames)'];
    if (withBody) fields.push('bodyText');
    return fields;
}

const MessageDetail = {
    id: 0,
    subject: 1,
    senderName: 2,
    senderEmail: 3,
    receivedTime: 4,
    attachmentNames: 5,
    body: 6,
} as const;

export function parseMessageDetail(parts: readonly string[]): Omit<RawEmail, 'storeId' | 'folderPath'> {
    return {
        entryId: field(parts, MessageDetail.id),
        subject: field(parts, MessageDetail.subject).trim(),
        senderName: field(parts, MessageDetail.senderName),
        senderEmail: field(parts, MessageDetail.senderEmail),
        receivedTime: field(parts, MessageDetail.receivedTime),
        body: field(parts, MessageDetail.body),
        attachmentNames: splitPositionalList(field(parts, MessageDetail.attachmentNames)),
    };
}

/** The first recipient as `sndName` and `sndAddr`: what outgoing mail reports in place of a sender. */
export function firstRecipientSnippet(indent = '    '): string {
    return `${indent}set sndName to ""
${indent}set sndAddr to ""
${indent}try
${indent}    set rcps to to recipients of theMsg
${indent}    if (count of rcps) > 0 then
${indent}        set ea to email address of (item 1 of rcps)
${indent}        try
${indent}            set sndAddr to (address of ea) as string
${indent}        end try
${indent}        try
${indent}            set sndName to (name of ea) as string
${indent}        end try
${indent}    end if
${indent}end try`;
}

/** Binds `addrList` to every address it was sent to: To, CC and BCC. */
export function allRecipientsSnippet(indent = '    '): string {
    return `${indent}set addrList to {}
${indent}try
${indent}    repeat with r in (every recipient of theMsg)
${indent}        try
${indent}            -- Bound first: 'address of (email address of r)' fails, and in silence here.
${indent}            set ea to email address of r
${indent}            set oneAddr to (address of ea) as string
${indent}            if oneAddr is not "" then set end of addrList to oneAddr
${indent}        end try
${indent}    end repeat
${indent}end try`;
}

/**
 * Opens the message and binds `draftWinId` to its compose window's id, or `missing value`
 * when none shows within a few seconds. `composedId` is the id the message had when it
 * opened. Compose windows go by id, not index: opening and closing one renumbers the
 * rest.
 */
export function openWindowSnippet(variable: string, indent: string): string {
    return `set composedId to id of ${variable}
open ${variable}
set draftWinId to missing value
repeat 20 times
    repeat with i from 1 to (count of windows)
        try
            if (class of window i) is draft window then
                if (id of (object of window i)) is composedId then set draftWinId to id of window i
            end if
        end try
    end repeat
    if draftWinId is not missing value then exit repeat
    delay 0.25
end repeat`.split('\n').map(line => indent + line).join('\n');
}

/** The macOS counterpart of Windows' Find-FolderByName. */
export const FIND_FOLDER_HANDLER = `
on findFolderByName(startFolder, wantedName, depth)
    tell application "Microsoft Outlook"
        set subs to mail folders of startFolder
    end tell
    repeat with f in subs
        if (name of f as string) is wantedName then return f
    end repeat
    if depth is less than or equal to 1 then return missing value
    repeat with f in subs
        set hit to my findFolderByName(f, wantedName, depth - 1)
        if hit is not missing value then return hit
    end repeat
    return missing value
end findFolderByName
`;

/** Probes each class separately, as legacy Outlook errors on `every account`. */
export const LIST_ACCOUNTS_SNIPPET = `
set acctList to {}
tell application "Microsoft Outlook"
    repeat with acctClass in {"exchange", "imap", "pop"}
        try
            if (acctClass as string) is "exchange" then
                set accts to exchange accounts
            else if (acctClass as string) is "imap" then
                set accts to imap accounts
            else
                set accts to pop accounts
            end if
            repeat with a in accts
                try
                    set end of acctList to (email address of a as string)
                end try
            end repeat
        end try
    end repeat
end tell
`;
