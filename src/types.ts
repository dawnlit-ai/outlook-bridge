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
    /**
     * An SMTP address, except that `listEmails` on Windows gives a sender in the same
     * Exchange organization by an X.500 name.
     */
    senderEmail: string;
    receivedTime: string;
    /** Not saved to disk — pass the ones you want to saveEmailAttachments. */
    attachmentNames: string[];
    /** The sender's own text, without the thread it quotes; '' when `includeBody` was false. */
    body: string;
    /** The quoted thread below it; '' when there is none. */
    quoted: string;
}

export interface ListEmailsOptions {
    /**
     * Read this folder instead of the Inbox, without its subfolders: one under the Inbox
     * ('Invoices', 'Invoices\Paid'), a well-known one ('Sent Items', 'Drafts', …), or a
     * full path, which reaches one beside the Inbox too ('\\mailbox\Processed').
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
     * Scan only these folders, by full path or bare name, ignoring case; macOS compares
     * only a path's last name. A folder's subfolders, and the Inbox itself, have to be
     * named too. Sent, Drafts, Deleted, Junk and the Outbox are never scanned.
     */
    includeFolders?: readonly string[];
    /** Read each match's text. Default true; false makes a scan much lighter. */
    includeBody?: boolean;
}

/**
 * What was kept about an email, for finding it again once its id no longer resolves:
 * Outlook rewrites the id whenever an email moves. Needs at least two of `subject`,
 * `sender` and `receivedTime`, since a subject alone names a whole thread.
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
    /** The mailbox to search. Default: every account, the one `folderPath` names first. */
    emailAccount?: string;
    /** The folderPath a listing reported. Only decides which mailbox is searched first. */
    folderPath?: string;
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

/** What a new email and a reply are both written from. */
export interface ComposeParams {
    /**
     * The new text, as HTML. Needed unless `templateSubject` is given, and wins over it.
     * A new email keeps the whole document, its `<head>` styles too; a reply takes only
     * what is in `<body>`.
     */
    htmlBody?: string;
    /**
     * Write it from the template email with this subject, saved in the mailbox. A new
     * email still has its own `subject`.
     */
    templateSubject?: string;
    /** Folder holding the template. Default 'Templates'. */
    templateFolder?: string;
    /** The [[SECTION]] of the template to keep. Required if it has any. */
    templateSection?: string;
    /** `{{PLACEHOLDER}}` → HTML substituted into the composed body. */
    templatePlaceholders?: Readonly<Record<string, string>>;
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
export interface ListFoldersOptions {
    /**
     * `inbox` (the default) lists the folders under the Inbox; `mailbox` lists every mail
     * folder, the Inbox and Sent Items among them. Hidden folders, calendars, contacts
     * and tasks are left out.
     */
    from?: 'inbox' | 'mailbox';
}

export interface MailFolder {
    name: string;
    /** E.g. `\\mailbox\Inbox\Invoices`. */
    folderPath: string;
    itemCount: number;
    /** 1 = directly under where the listing starts, 2 = below that, … */
    depth: number;
}

export interface MoveEmailsOptions {
    /** Create the destination, with any folder missing on the way to it. Default false. */
    createIfMissing?: boolean;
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
export interface DeleteEmailsOptions {
    /** Report which emails the ids lead to, without deleting anything. Default false. */
    dryRun?: boolean;
}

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

export interface ListDraftsOptions {
    /** Newest-first cap. Default: all of them. */
    limit?: number;
    /** Read each draft's text. Default true. */
    includeBody?: boolean;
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
export interface SaveAttachmentOptions {
    /** Directory to save into, created if absent. Default: a fresh private one for each call. */
    destDir?: string;
}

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
export interface BounceOptions {
    /** How many days back to scan. Default 30. */
    daysBack?: number;
}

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
export interface ReadTemplatesOptions {
    /** Folder holding the templates, searched for up to 3 levels deep. Default 'Templates'. */
    folder?: string;
    /** Return only the template with this subject, ignoring case. */
    subject?: string;
    /** Return each full HTML body. Default true; false returns previews. */
    includeBody?: boolean;
    /** Newest-first cap, 1–200. Default 20. */
    limit?: number;
}

export interface TemplateEmail {
    entryId: string;
    subject: string;
    /** Full HTML body with embedded (cid:) images removed; '' without includeBody. */
    htmlBody: string;
    /** Short plain-text preview; '' with includeBody. */
    bodyPreview: string;
    /** Its [[SECTION]] names. */
    sections: string[];
    /** Its `{{PLACEHOLDER}}` names. */
    placeholders: string[];
    lastModified: string;
}

export interface TemplateFolderResult {
    folderFound: boolean;
    /** '' when it wasn't found. */
    folderPath: string;
    templates: TemplateEmail[];
    /** When the folder wasn't found: the mailbox's top-level folder names. */
    availableFolders: string[];
}

export interface SaveTemplateParams {
    subject: string;
    htmlBody: string;
    /** Folder to save into, created at the mailbox root if absent. Default 'Templates'. */
    folder?: string;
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
     * Every field given has to agree: null rather than a guess. It comes without its
     * text.
     */
    locateEmail(description: EmailDescription): Promise<Email | null>;

    /** Write a new email: open it for review, file it as a draft, or send it. */
    sendEmail(emailAccount: string, params: SendEmailParams): Promise<SendEmailResult>;

    /** Reply from `emailAccount`, with the new text above the quoted original. */
    replyToEmail(emailAccount: string, email: EmailRef, params: ReplyEmailParams): Promise<ReplyEmailResult>;

    /** The folders under the Inbox, or with `from: 'mailbox'` every mail folder. */
    listFolders(emailAccount: string, options?: ListFoldersOptions): Promise<MailFolder[]>;

    /**
     * File emails into a folder, named as in `ListEmailsOptions.folder`. Outlook gives
     * each a new id: see `movedEmails`. Mail in any other mailbox is refused.
     */
    moveEmails(
        emailAccount: string,
        entryIds: readonly string[],
        folder: string,
        options?: MoveEmailsOptions,
    ): Promise<MoveEmailsResult>;

    /** Delete mail into Deleted Items. Mail in any other mailbox is refused. */
    deleteEmails(
        emailAccount: string,
        entryIds: readonly string[],
        options?: DeleteEmailsOptions,
    ): Promise<DeleteEmailsResult>;

    /** The account's drafts, newest first. */
    listDrafts(emailAccount: string, options?: ListDraftsOptions): Promise<OutlookDraft[]>;

    /** Send the named drafts. Each has to be one of this account's. */
    sendDrafts(emailAccount: string, entryIds: readonly string[]): Promise<SendDraftsResult>;

    /** Delete the named drafts into Deleted Items. Each has to be one of this account's. */
    deleteDrafts(emailAccount: string, entryIds: readonly string[]): Promise<DeleteDraftsResult>;

    /** Save attachments from one email to disk, in the order named. */
    saveEmailAttachments(
        email: EmailRef,
        fileNames: readonly string[],
        options?: SaveAttachmentOptions,
    ): Promise<SavedAttachment[]>;

    /** The bounce-backs in the Inbox. To clear them away, pass their ids to deleteEmails. */
    listBounces(emailAccount: string, options?: BounceOptions): Promise<Bounce[]>;

    /** Which sent messages bounced, and for whom, by the bounces in the Inbox and Deleted Items. */
    readBounceReport(emailAccount: string, options?: BounceOptions): Promise<BounceReport>;

    /** The names of the Outlook signatures on this machine. */
    listSignatures(): Promise<string[]>;

    /** A signature's HTML; '' when there is none by that name. */
    readSignatureHtml(name: string): Promise<string>;

    /** The template emails saved in a mailbox folder. */
    readTemplateEmails(emailAccount: string, options?: ReadTemplatesOptions): Promise<TemplateFolderResult>;

    /** Save a new template email. Always adds; never overwrites. */
    saveTemplateEmail(emailAccount: string, template: SaveTemplateParams): Promise<SaveTemplateResult>;
}
