// The public contract: what the package takes and returns.
//
// - Times are local, as 'yyyy-MM-dd HH:mm', which sorts as text.
// - Ids are platform-specific: one from Windows means nothing on a Mac.
// - An operation on several items reports a bad one in `failed`, rather than throwing.

import type { BridgeOptions } from './runtime';

// ── Identifying an email ─────────────────────────────────────────────────
/** An email to act on: an `Email`, or anything else carrying its two ids. */
export interface EmailRef {
    /** Windows: the MAPI EntryID. macOS: Outlook for Mac's integer message id. */
    readonly entryId: string;
    /** Windows: the StoreID it was listed from, so it resolves in any mailbox. Ignored on macOS. */
    readonly storeId?: string;
}

// ── Reading ──────────────────────────────────────────────────────────────
export interface Email extends EmailRef {
    entryId: string;
    storeId: string;
    /** The folder it sits in, as `\\team@example.com\Inbox\Invoices`; '' when that can't be said. */
    folderPath: string;
    subject: string;
    /** In a listing of Sent Items, Outbox or Drafts, this and `senderEmail` are the RECIPIENT's. */
    senderName: string;
    /** An SMTP address, unless an Exchange sender's can't be looked up. */
    senderEmail: string;
    receivedTime: string;
    /** Not saved to disk — pass the ones you want to saveEmailAttachments. One with no name is left out. */
    attachmentNames: string[];
    /** The sender's own text, without the thread it quotes; '' when `includeBody` was false. */
    body: string;
    /** The quoted thread below it; '' when there is none. */
    quoted: string;
}

export interface ListEmailsOptions {
    /**
     * Read this folder instead of the Inbox, without its subfolders: a path under the Inbox
     * ('Invoices', 'Invoices\Paid'), a well-known folder or a path under one ('Sent Items',
     * 'Deleted Items\2026'), or a full path, which reaches one beside the Inbox too
     * ('\\mailbox\Processed').
     */
    folder?: string;
    /** Only mail from the last this-many days. Default 60. */
    daysBack?: number;
    /** Newest-first cap on emails. Default 50. */
    limit?: number;
    /** Read each email's text. Default true; false is lighter. */
    includeBody?: boolean;
}

export interface SearchInboxOptions {
    /** Only mail from the last this-many days. Default 60. */
    daysBack?: number;
    /** Subject glob, ignoring case: `*` is any run, `?` one character, e.g. '*invoice*'. */
    subjectLike?: string;
    /**
     * Scan only these folders, each named as in `ListEmailsOptions.folder`; one that isn't
     * there is passed over. A folder's subfolders, and the Inbox itself, have to be named
     * too. Sent, Drafts, Deleted, Junk and the Outbox are never scanned.
     */
    includeFolders?: readonly string[];
    /** Read each match's text. Default true; false makes a scan much lighter. */
    includeBody?: boolean;
}

/**
 * What was kept about an email, for finding it again once its id no longer resolves:
 * Outlook rewrites the id whenever an email moves. Needs at least two of the three, since
 * a subject alone names a whole thread.
 */
export interface EmailDescription {
    /** Compared without reply and forward prefixes, spacing or case. */
    subject?: string;
    /**
     * An address, a display name, or `Jo Doe <jo@example.com>`, of which only the address
     * is compared.
     */
    sender?: string;
    /** `yyyy-MM-dd HH:mm` as a listing reported it, or just the day. */
    receivedTime?: string;
}

// ── Sending and replying ─────────────────────────────────────────────────
/**
 * One address, a comma- or semicolon-separated list, or an array. Display-name forms such
 * as `"Doe, Jo" <jo@example.com>` are kept whole.
 */
export type Recipients = string | readonly string[];

/**
 * What becomes of a composed email:
 * - `window`: left open for a person to review and send.
 * - `draft`: filed in Drafts, with no window.
 * - `send`: sent now.
 */
export type ComposeAs = 'window' | 'draft' | 'send';

/** What a new email and a reply are both written from: `htmlBody` or a `template`, never both. */
export interface ComposeParams {
    /**
     * The new text, as HTML. A new email keeps the whole document, its `<head>` styles too;
     * a reply takes only what is in `<body>`.
     */
    htmlBody?: string;
    /** A template email saved in the mailbox. A new email still has its own `subject`. */
    template?: {
        /** Its subject, ignoring case. */
        subject: string;
        /** The [[SECTION]] to keep. Required if it has any. */
        section?: string;
        /** `{{PLACEHOLDER}}` → HTML to put there. Required for each it has but `{{SIGNATURE}}`. */
        placeholders?: Readonly<Record<string, string>>;
    };
    /**
     * An Outlook signature, by the name `listSignatures` reports: put in the body's
     * `{{SIGNATURE}}`, or else below the new text. Outlook adds none of its own.
     */
    signatureName?: string;
    /** What becomes of it. Default 'window': nothing is sent unless asked for. */
    as?: ComposeAs;
}

export interface SendEmailParams extends ComposeParams {
    to?: Recipients;
    cc?: Recipients;
    bcc?: Recipients;
    subject: string;
    /** Absolute paths of files to attach. Each has to exist. */
    attachments?: readonly string[];
    /**
     * On macOS, with `as: 'window'`: show the email even when Outlook won't let its
     * mailbox be set, as for a Microsoft 365 one it syncs through Microsoft's cloud. It
     * is then from the mailbox Outlook picks, named in `sendsFrom`, for the person to
     * change. Default false: it is refused, with nothing created.
     */
    allowOtherSender?: boolean;
}

export interface SendEmailResult {
    /**
     * With `as: 'draft'`, the draft's id, as `listDrafts` reports it; otherwise ''. Also
     * '' in the rare case on macOS that another draft landed in the same moment and this
     * one can't be told apart.
     */
    draftEntryId: string;
    /** On macOS with `allowOtherSender`: the mailbox the window sends from; '' when it didn't say. */
    sendsFrom?: string;
}

export interface ReplyEmailParams extends ComposeParams {
    /** Answer every recipient of the original, not only its sender. Default false. */
    replyAll?: boolean;
}

export interface ReplyEmailResult {
    /** Who the reply is addressed to: display names on Windows, addresses on macOS. */
    to: string;
    subject: string;
    /** The original email's sender — check it is who you meant to answer. */
    repliedToSender: string;
    /** As in `SendEmailResult`. */
    draftEntryId: string;
}

// ── Per-item outcomes ────────────────────────────────────────────────────
/** One item a batch operation could not handle, and why. */
export interface ItemFailure {
    entryId: string;
    /** '' when it couldn't be read. */
    subject: string;
    error: string;
}

// ── Folders ──────────────────────────────────────────────────────────────
export interface MailFolder {
    name: string;
    /** E.g. `\\mailbox\Inbox\Invoices`. */
    folderPath: string;
    itemCount: number;
    /** 1 = at the top of the mailbox, as the Inbox is, 2 = below that, … */
    depth: number;
}

export interface MovedEmail {
    entryId: string;
    /** Its id in the new folder, since moving rewrites it; '' when Outlook did not say. */
    newEntryId: string;
}

export interface MoveEmailsResult {
    folderPath: string;
    folderCreated: boolean;
    /** Each email filed. One already in the folder keeps its id. */
    movedEmails: MovedEmail[];
    failed: ItemFailure[];
}

// ── Deleting mail ────────────────────────────────────────────────────────
export interface DeletedEmail {
    entryId: string;
    subject: string;
    /** The folder it was actually in. */
    folderPath: string;
}

export interface DeleteEmailsResult {
    /** Each email deleted or, in a dry run, each that would be. */
    emails: DeletedEmail[];
    failed: ItemFailure[];
}

// ── Drafts ───────────────────────────────────────────────────────────────
export interface OutlookDraft {
    entryId: string;
    subject: string;
    /** The To line as Outlook renders it. */
    to: string;
    /** Recipient addresses; an Exchange entry that doesn't resolve is given by its name. */
    toEmails: string[];
    /** Its own text and the thread it quotes, split as an `Email`'s. */
    body: string;
    quoted: string;
    hasAttachments: boolean;
    lastModified: string;
    /** The Drafts folder it sits in; one account's drafts can span two. */
    folderPath: string;
}

export interface SendDraftsResult {
    sent: number;
    failed: ItemFailure[];
}

export interface DeleteDraftsResult {
    deleted: number;
    failed: ItemFailure[];
}

// ── Attachments ──────────────────────────────────────────────────────────
export interface SavedAttachment {
    /** Where it was written. A name already taken gets a number added; nothing is overwritten. */
    path: string;
    /** The attachment's name as the email carries it. */
    fileName: string;
    /** The email it came from: check it is the one you meant. */
    subject: string;
    senderName: string;
    senderEmail: string;
    receivedTime: string;
}

// ── Bounces ──────────────────────────────────────────────────────────────
export interface Bounce {
    entryId: string;
    subject: string;
    senderName: string;
    senderEmail: string;
    receivedTime: string;
    /** Which rule flagged it: its message class, its sender, or a phrase in its subject. */
    matchedReason: string;
    /** The addresses that failed, best effort, read out of the bounce's text. */
    failedRecipients: string[];
}

/** A sent message that bounced for at least one recipient. */
export interface BouncedSend {
    entryId: string;
    subject: string;
    sentOn: string;
    /** To, CC and BCC, lower-cased and deduplicated. */
    recipients: string[];
    failedRecipients: string[];
    allFailed: boolean;
}

export interface BounceReport {
    /** Every address the bounces reported, lower-cased. */
    bouncedAddresses: string[];
    /** Newest first. */
    sends: BouncedSend[];
    /** Bounced addresses no sent message in the window went to: an alias, or an older send. */
    unmatchedAddresses: string[];
}

// ── Template emails ──────────────────────────────────────────────────────
export interface TemplateEmail {
    entryId: string;
    subject: string;
    /** With embedded (cid:) images removed. */
    htmlBody: string;
    /** Its [[SECTION]] names. */
    sections: string[];
    /** Its `{{PLACEHOLDER}}` names. */
    placeholders: string[];
    lastModified: string;
}

export interface SaveTemplateParams {
    subject: string;
    htmlBody: string;
}

export interface SaveTemplateResult {
    folderPath: string;
    folderCreated: boolean;
}

// ── The contract ─────────────────────────────────────────────────────────
/**
 * Every operation, the same whatever the mailbox. `emailAccount` is the mailbox's SMTP
 * address; one that doesn't resolve is an error, never the default account instead.
 */
export interface OutlookBridge {
    /**
     * This bridge with some settings changed, say for one call:
     * `bridge.withOptions({ signal }).listEmails(...)`. A signal is heeded beside one the
     * bridge already had.
     */
    withOptions(options: BridgeOptions): OutlookBridge;

    /** Every mailbox it can reach, as SMTP addresses. */
    getAccounts(): Promise<string[]>;

    /** Recent mail from the Inbox or one named folder, newest first. */
    listEmails(emailAccount: string, options?: ListEmailsOptions): Promise<Email[]>;

    /** The mail matching `options` in every folder under the Inbox, newest first. */
    searchInbox(emailAccount: string, options?: SearchInboxOptions): Promise<Email[]>;

    /** One email read whole, by id. */
    readEmail(email: EmailRef): Promise<Email>;

    /** The email selected, or open, in Outlook, read whole. Not available on Gmail. */
    readSelectedEmail(): Promise<Email>;

    /** Open an email in Outlook. */
    openEmail(email: EmailRef): Promise<void>;

    /**
     * Find an email again from what was kept about it, in the Inbox and its subfolders.
     * Every field given has to agree: null rather than a guess. Of several that agree
     * equally well, it is the newest. It comes without its text.
     */
    locateEmail(emailAccount: string, description: EmailDescription): Promise<Email | null>;

    /** Write a new email: open it for review, file it as a draft, or send it. */
    sendEmail(emailAccount: string, params: SendEmailParams): Promise<SendEmailResult>;

    /** Reply from `emailAccount`, with the new text above the quoted original. */
    replyToEmail(emailAccount: string, email: EmailRef, params: ReplyEmailParams): Promise<ReplyEmailResult>;

    /**
     * Every mail folder, each before those under it, and the Inbox first of all. Hidden
     * folders, calendars, contacts and tasks are left out.
     */
    listFolders(
        emailAccount: string,
        options?: {
            /** Only the Inbox and what is under it: much faster in a large mailbox. Default false. */
            inboxOnly?: boolean;
        },
    ): Promise<MailFolder[]>;

    /**
     * File emails into a folder, named as in `ListEmailsOptions.folder`. Outlook gives
     * each a new id: see `movedEmails`. Mail in any other mailbox is refused.
     */
    moveEmails(
        emailAccount: string,
        entryIds: readonly string[],
        folder: string,
        options?: {
            /** Create the destination, with any folder missing on the way to it. Default false. */
            createIfMissing?: boolean;
        },
    ): Promise<MoveEmailsResult>;

    /** Delete mail into Deleted Items, where what is already there stays. Mail in any other mailbox is refused. */
    deleteEmails(
        emailAccount: string,
        entryIds: readonly string[],
        options?: {
            /** Report which emails the ids lead to, without deleting anything. Default false. */
            dryRun?: boolean;
        },
    ): Promise<DeleteEmailsResult>;

    /** The account's drafts, newest first. */
    listDrafts(
        emailAccount: string,
        options?: {
            /** Read each draft's text. Default true. */
            includeBody?: boolean;
        },
    ): Promise<OutlookDraft[]>;

    /** Send the named drafts. Each has to be one of this account's. */
    sendDrafts(emailAccount: string, entryIds: readonly string[]): Promise<SendDraftsResult>;

    /** Delete the named drafts into Deleted Items. Each has to be one of this account's. */
    deleteDrafts(emailAccount: string, entryIds: readonly string[]): Promise<DeleteDraftsResult>;

    /**
     * Save attachments from one email to disk, in the order named. Where two share a name,
     * naming it twice saves both.
     */
    saveEmailAttachments(
        email: EmailRef,
        fileNames: readonly string[],
        options?: {
            /** Directory to save into, created if absent. Default: a fresh private one for each call. */
            destDir?: string;
        },
    ): Promise<SavedAttachment[]>;

    /** The bounce-backs in the Inbox. To clear them away, pass their ids to deleteEmails. */
    listBounces(
        emailAccount: string,
        options?: {
            /** How many days back to scan. Default 30. */
            daysBack?: number;
        },
    ): Promise<Bounce[]>;

    /** Which sent messages bounced, and for whom, by the bounces in the Inbox and Deleted Items. */
    readBounceReport(
        emailAccount: string,
        options?: {
            /** How many days back to scan, Sent Items too. Default 30. */
            daysBack?: number;
        },
    ): Promise<BounceReport>;

    /** The names of the Outlook signatures on this machine. */
    listSignatures(): Promise<string[]>;

    /** A signature's HTML. */
    readSignatureHtml(name: string): Promise<string>;

    /**
     * The template emails in the mailbox's Templates folder, newest first, or only those
     * with this subject, ignoring case.
     */
    listTemplates(emailAccount: string, subject?: string): Promise<TemplateEmail[]>;

    /** Save a new template email, making the Templates folder if there is none. Never overwrites. */
    saveTemplate(emailAccount: string, template: SaveTemplateParams): Promise<SaveTemplateResult>;
}
