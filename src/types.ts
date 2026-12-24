// The public contract: what the package returns, what it takes, and the
// OutlookBridge interface every bridge answers to.
//
// Three conventions hold throughout:
//  - Timestamps are local time as 'yyyy-MM-dd HH:mm', which sorts correctly as
//    a plain string and is what both platforms can produce without a timezone
//    table.
//  - Ids are platform-specific (see EmailLocator). Don't persist one and look it
//    up on the other platform.
//  - An operation on several items doesn't throw for one bad item: it reports
//    each in `failed`, a list of ItemFailure, beside what it did.

// ── Identifying an email ─────────────────────────────────────────────────
/**
 * Where an email lives, as a listing reported it.
 *
 * An `Email` carries both fields, so one can be passed straight back in
 * wherever an `EmailRef` is accepted — which is also the reliable way to keep
 * the two ids from different emails apart.
 */
export interface EmailLocator {
    /** Windows: the MAPI EntryID. macOS: Outlook for Mac's integer message id. */
    readonly entryId: string;
    /**
     * Windows: the StoreID the email was listed from, which lets it resolve in
     * any mounted mailbox rather than only the default one. macOS has no
     * equivalent and ignores it.
     */
    readonly storeId?: string;
}

/** An email to act on: its entry id alone, or anything carrying a locator. */
export type EmailRef = string | EmailLocator;

// ── Reading ──────────────────────────────────────────────────────────────
/** An email, whichever operation it came from. */
export interface Email extends EmailLocator {
    entryId: string;
    storeId: string;
    /**
     * The folder it sits in, naming its mailbox (`\\team@example.com\Inbox\Invoices`).
     * '' when that can't be said: an email opened from a file, one on macOS whose
     * mailbox neither AppleScript nor the profile database names, or one in
     * Gmail that is only in All Mail.
     */
    folderPath: string;
    subject: string;
    /**
     * In a listing of an outgoing folder (Sent Items, Outbox, Drafts) this and
     * `senderEmail` carry the RECIPIENT, since a folder of mail "from" its own
     * owner says nothing.
     */
    senderName: string;
    /**
     * The sender's SMTP address. The one exception: on Windows, `listEmails` gives
     * a sender in the same Exchange organization by the X.500 name Outlook keeps,
     * since an address takes a lookup for each email.
     */
    senderEmail: string;
    receivedTime: string;
    /** Not saved to disk — pass the ones you want to saveEmailAttachments. */
    attachmentNames: string[];
    /**
     * The sender's own text, as plain text: everything above the thread it
     * quotes. A listing reads only as much of an email as it is asked to, so
     * there it can be cut short, or ''.
     */
    body: string;
    /** The quoted thread below it; '' when there is none in what was read. */
    quoted: string;
}

export interface ListEmailsOptions {
    /**
     * Read this folder instead of the Inbox root: a folder under the Inbox by
     * name ('Invoices') or path ('Invoices\Paid'), a well-known folder ('Sent
     * Items', 'Drafts', …), or a full folder path, which reaches a folder beside
     * the Inbox too ('\\mailbox\Processed'). Only that folder is read, not its
     * subfolders.
     */
    folder?: string;
    /** Only mail from the last this-many days. Default 60. */
    daysBack?: number;
    /** Newest-first cap on emails. Default 50. */
    limit?: number;
    /** Characters of plain text to read of each email. Default 600; 0 skips reading bodies. */
    previewChars?: number;
}

export interface InboxSearchFilter {
    /** Only mail from the last this-many days. Default 60 — a scan has no
     *  unbounded mode; ask for 365 to reach back a year. */
    daysBack?: number;
    /** Glob-style subject pattern: `*` matches any run, `?` one character,
     *  case-insensitive, e.g. '*invoice*'. */
    subjectLike?: string;
    /**
     * Regular expression tested against each subject, case-insensitively
     * whatever the RegExp's own flags; on macOS a `u` or `v` flag is kept,
     * since it decides how the pattern parses. On Windows the pattern runs in
     * .NET's regex engine, so keep to syntax JavaScript and .NET share.
     */
    subjectPattern?: RegExp;
    /** Drop subjects carrying a reply or forward prefix (RE:, FW:, AW:, 回复:, …). */
    excludeReplies?: boolean;
    /** Only return mail with at least one attachment. */
    requireAttachment?: boolean;
    /**
     * Folders under the Inbox to leave out, by full folder path or bare name,
     * case-insensitively. An excluded folder takes its whole subtree with it.
     * Sent, Drafts, Deleted, Junk and the Outbox are always skipped, even where
     * the profile nests them under the Inbox. macOS matches the leaf name only.
     */
    excludeFolders?: readonly string[];
    /**
     * Scan only these folders, given the same way. Matched exactly: naming a
     * folder does not bring its children, and the Inbox root is included only
     * when named. Exclusion wins where the two overlap.
     */
    includeFolders?: readonly string[];
    /** Read each match's text. Default true; false makes a scan much lighter
     *  when only the metadata is needed. */
    includeBody?: boolean;
}

/**
 * What was kept about an email besides its id, for finding it again once the
 * id no longer resolves: Outlook rewrites an email's id whenever it moves, and
 * an id from one platform means nothing on the other.
 *
 * At least two of `subject`, `sender` and `receivedTime` are needed, since a
 * subject alone names every message in a thread.
 */
export interface EmailDescription {
    /** Compared without reply and forward prefixes, spacing or case. */
    subject?: string;
    /**
     * An address, a display name, or both (`Jo Doe <jo@example.com>`). An
     * address is compared as an address; a bare name only against the
     * sender's display name.
     */
    sender?: string;
    /** `yyyy-MM-dd HH:mm` as a listing reported it, or just the day. */
    receivedTime?: string;
    /** The mailbox to search. Default: every account, the one `folderPath` names first. */
    emailAccount?: string;
    /**
     * The folderPath a listing reported (`\\team@example.com\Inbox\Invoices`).
     * Only decides which mailbox is searched first.
     */
    folderPath?: string;
}

export interface LocateEmailOptions {
    /** How far back to search when the description has no receivedTime. Default 60. */
    daysBack?: number;
}

// ── Sending and replying ─────────────────────────────────────────────────
/**
 * Recipients: one address, a comma- or semicolon-separated list, or an array.
 * Display-name forms such as `"Doe, Jo" <jo@example.com>` are kept whole.
 */
export type Recipients = string | readonly string[];

/**
 * What becomes of a composed email:
 * - `window` — left open in a compose window, for a person to review and send.
 * - `draft` — filed in Drafts with no window: the workable choice for batches.
 * - `send` — sent now.
 */
export type ComposeAs = 'window' | 'draft' | 'send';

/** What a new email and a reply are both written from. */
export interface ComposeParams {
    /**
     * The new text, as HTML. Optional when `templateSubject` is given; when both
     * are, this wins. A new email keeps the whole document, the styles in its
     * `<head>` included; a reply takes only what is in its `<body>`.
     */
    htmlBody?: string;
    /**
     * Write it from a template email saved in the mailbox, found by subject, so
     * the caller never carries a large template's HTML itself. A new email's own
     * `subject` is still the caller's.
     */
    templateSubject?: string;
    /** Folder holding the template. Default 'Templates'. */
    templateFolder?: string;
    /**
     * The [[SECTION]] of the template to keep, when one template holds several
     * variants (see composeTemplateBody). Required if it has sections.
     */
    templateSection?: string;
    /** `{{PLACEHOLDER}}` → HTML substituted into the composed body. */
    templatePlaceholders?: Readonly<Record<string, string>>;
    /**
     * An Outlook signature, by the name listSignatures reports: put in the
     * body's `{{SIGNATURE}}` placeholder when it has one, otherwise below the new
     * text. Outlook adds none of its own to a body set this way, so this is how
     * a composed email gets one.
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
     * For an email shown in a compose window, on macOS: show it even when Outlook
     * won't let the mailbox it is sent from be set, as for a Microsoft 365 mailbox
     * it syncs through Microsoft's cloud. It is then from the mailbox Outlook picks,
     * named in `sendsFrom`, for the person to change in the window. Default false:
     * such an email is refused, with nothing created.
     */
    allowOtherSender?: boolean;
}

export interface SendEmailResult {
    /**
     * With `as: 'draft'`, the draft's entry id — the one `listDrafts` reports for
     * it, so a caller can keep it and later send or delete exactly the drafts it
     * made. '' when the email was sent, or opened in a compose window, which
     * files nothing yet; and on macOS in the rare case Drafts gained another
     * draft with the same subject in the same moment, so this one could not be
     * told apart.
     */
    draftEntryId: string;
    /**
     * On macOS with `allowOtherSender`: the mailbox the compose window sends from,
     * which may not be the one asked for; '' when the window didn't say.
     */
    sendsFrom?: string;
}

export interface ReplyEmailParams extends ComposeParams {
    /**
     * Answer every recipient of the original instead of only its sender.
     * Default false: widening a reply cannot be taken back, so it is opt-in.
     */
    replyAll?: boolean;
}

export interface ReplyEmailResult {
    /** Who the reply is addressed to. Windows reports Outlook's To line
     *  (display names); macOS the resolved addresses. */
    to: string;
    subject: string;
    /** The original email's sender — check it is who you meant to answer. */
    repliedToSender: string;
    /** The draft's entry id, as `SendEmailResult.draftEntryId` reports a new email's. */
    draftEntryId: string;
}

// ── Per-item outcomes ────────────────────────────────────────────────────
/** One item a batch operation could not handle, and why. */
export interface ItemFailure {
    entryId: string;
    /** The item's subject when it could be read, else ''. */
    subject: string;
    error: string;
}

// ── Folders ──────────────────────────────────────────────────────────────
export interface ListFoldersOptions {
    /** How many levels below where the listing starts to list, 1–10. Default 2. */
    maxDepth?: number;
    /**
     * Where the listing starts: `inbox` (the default) lists the folders under the
     * Inbox; `mailbox` lists the mail folders at the top of the mailbox, the Inbox
     * and Sent Items among them, and the folders under each. Hidden folders, and
     * those that hold calendars, contacts or tasks rather than mail, are left out.
     */
    from?: 'inbox' | 'mailbox';
}

export interface InboxFolderInfo {
    name: string;
    /** Outlook folder path, e.g. `\\mailbox\Inbox\Invoices`. */
    folderPath: string;
    itemCount: number;
    /** 1 = directly under where the listing starts (the Inbox, or the top of the mailbox), 2 = below that, … */
    depth: number;
}

export interface MoveEmailsOptions {
    /** Create the destination — the whole missing chain — when absent. Default false. */
    createIfMissing?: boolean;
}

/** An email a move filed: the id it was asked for by, and the id that reaches it now. */
export interface MovedEmail {
    entryId: string;
    /**
     * Its id in the folder it was filed in. Moving rewrites an email's id, so
     * this is what a caller following the email keeps. '' when Outlook did not
     * say which message the email became.
     */
    newEntryId: string;
}

export interface MoveEmailsResult {
    folderPath: string;
    folderCreated: boolean;
    moved: number;
    /** Each email counted in `moved`, with its new id. One already in the folder keeps its id. */
    movedEmails: MovedEmail[];
    failed: ItemFailure[];
}

// ── Deleting mail ────────────────────────────────────────────────────────
export interface DeleteEmailsOptions {
    /** Lift the refusal to touch Inbox and Sent Items (and their subfolders). */
    allowProtected?: boolean;
    /** Resolve and report every id without deleting anything. */
    dryRun?: boolean;
}

/** An email an id led to, and where it was — the audit trail for a wrong id. */
export interface DeletedEmail {
    entryId: string;
    subject: string;
    /** The folder the email was actually in. */
    folderPath: string;
}

export interface DeleteEmailsResult {
    /** How many were deleted; 0 in a dry run. */
    deleted: number;
    /** Each email deleted or, in a dry run, each that would be. */
    emails: DeletedEmail[];
    /** Each one left alone, refused mail included. */
    failed: ItemFailure[];
}

// ── Drafts ───────────────────────────────────────────────────────────────
/** One mail draft belonging to an account. */
export interface OutlookDraft {
    entryId: string;
    subject: string;
    /** The To line as Outlook renders it. */
    to: string;
    /** Recipient addresses, best effort — an unresolved Exchange entry falls back to its name. */
    toEmails: string[];
    /** Short plain-text preview, enough to tell similar drafts apart. */
    bodyPreview: string;
    hasAttachments: boolean;
    lastModified: string;
    /** The Drafts folder it sits in; one account's drafts can span two. */
    folderPath: string;
}

export interface ListDraftsOptions {
    /** Newest-first cap on the drafts returned. Default 100. */
    limit?: number;
    /** Characters of body preview per draft. Default 300; 0 omits it. */
    previewChars?: number;
}

export interface ListDraftsResult {
    account: string;
    /** The Drafts folders scanned, in scan order. */
    foldersScanned: string[];
    /** Matching drafts found, before `limit` was applied. */
    count: number;
    truncated: boolean;
    drafts: OutlookDraft[];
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
    /**
     * Directory to save into, created if absent. Without one, each call saves
     * into a fresh private directory, so two emails that both carry
     * 'invoice.pdf' can never overwrite each other.
     */
    destDir?: string;
}

export interface SavedAttachment {
    /** Where the file was written. A name already taken in the directory gets
     *  a numbered suffix rather than overwriting what is there. */
    path: string;
    /** The attachment's name as the email carries it. */
    fileName: string;
    /** Who the email was from — confirm it is the email you meant. */
    subject: string;
    senderName: string;
    senderEmail: string;
    receivedTime: string;
}

// ── Bounces ──────────────────────────────────────────────────────────────
export interface ListBouncesOptions {
    /** How far back to scan. Default 30. */
    daysBack?: number;
}

/** One bounce-back / non-delivery message found in a mailbox. */
export interface Bounce {
    entryId: string;
    subject: string;
    senderName: string;
    senderEmail: string;
    receivedTime: string;
    /** Which rule flagged it: an NDR message class, a mail-daemon sender, or a bounce subject phrase. */
    matchedReason: string;
    /** Best-effort addresses parsed from the bounce body — the sends that failed. */
    failedRecipients: string[];
}

export interface BounceReportOptions {
    /** How far back to read bounce-backs and Sent Items. Default 30. */
    daysBack?: number;
    /** Count bounces already moved to Deleted Items too. Default true. */
    includeDeletedItems?: boolean;
}

/** A sent message that at least one of its recipients bounced back from. */
export interface BouncedSend {
    entryId: string;
    subject: string;
    sentOn: string;
    /** Every address it went to (To, CC and BCC), lower-cased and deduplicated. */
    recipients: string[];
    /** The recipients a bounce-back reported as failed. */
    failedRecipients: string[];
    /** True when every recipient failed: the message reached nobody. */
    allFailed: boolean;
}

export interface BounceReport {
    account: string;
    scannedDays: number;
    /** Every distinct address the bounce-backs reported, lower-cased. */
    bouncedAddresses: string[];
    /** The sent messages with a bounced recipient, newest first. */
    sends: BouncedSend[];
    /**
     * Bounced addresses no sent message in the window went to: an alias the
     * server expanded, or a send older than the window.
     */
    unmatchedAddresses: string[];
}

// ── Template emails ──────────────────────────────────────────────────────
export interface ReadTemplatesOptions {
    /** Mailbox folder holding the templates, searched up to 3 levels deep. Default 'Templates'. */
    folder?: string;
    /** Return only the template with this subject (case-insensitive). */
    subject?: string;
    /** Return each full HTML body. Default true; false returns previews. */
    includeBody?: boolean;
    /** Newest-first cap on templates, 1–200. Default 20. */
    limit?: number;
}

/** One template email stored in a mailbox folder. */
export interface TemplateEmail {
    entryId: string;
    subject: string;
    /** Full HTML body with embedded (cid:) images removed; '' without includeBody. */
    htmlBody: string;
    /** Short plain-text preview; '' with includeBody. */
    bodyPreview: string;
    /** [[SECTION]] names, returned with or without the body. */
    sections: string[];
    /** `{{PLACEHOLDER}}` names the template expects filled. */
    placeholders: string[];
    lastModified: string;
}

export interface TemplateFolderResult {
    folderFound: boolean;
    /** The folder's path when found. */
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
 * Everything the package does, under one signature per operation whatever the
 * mailbox. `emailAccount` is always the mailbox's SMTP address, and never falls
 * back to the default account: an address that doesn't resolve is an error.
 */
export interface OutlookBridge {
    /** Every mailbox this Outlook profile can reach, as SMTP addresses. */
    getAccounts(): Promise<string[]>;

    /** Recent mail from the Inbox root or one named folder, newest first. */
    listEmails(emailAccount: string, options?: ListEmailsOptions): Promise<Email[]>;

    /** Walk every folder under the Inbox for the mail matching `filter`, newest first. */
    searchInboxByFilter(emailAccount: string, filter?: InboxSearchFilter): Promise<Email[]>;

    /** One email read whole, by id. */
    readEmailBody(email: EmailRef): Promise<Email>;

    /** The email currently selected, or open, in Outlook, read whole. Outlook only: Gmail can't say. */
    readSelectedEmail(): Promise<Email>;

    /** Open an email in Outlook. */
    openEmail(email: EmailRef): Promise<void>;

    /**
     * Find an email again from what was kept about it, when its id no longer
     * resolves. Searches the Inbox and its subfolders, and returns null rather
     * than a guess: every field the description gives has to agree. The email
     * comes without its text.
     */
    locateEmail(description: EmailDescription, options?: LocateEmailOptions): Promise<Email | null>;

    /** Write a new email: open it for review, file it as a draft, or send it. */
    sendEmail(emailAccount: string, params: SendEmailParams): Promise<SendEmailResult>;

    /** Reply to an email from `emailAccount`, with the new text above the quoted original. */
    replyToEmail(emailAccount: string, email: EmailRef, params: ReplyEmailParams): Promise<ReplyEmailResult>;

    /** The folders under an account's Inbox, or with `from: 'mailbox'` every mail folder in its mailbox. */
    listInboxFolders(emailAccount: string, options?: ListFoldersOptions): Promise<InboxFolderInfo[]>;

    /**
     * File emails into a folder, named as `ListEmailsOptions.folder` names one.
     * Moving rewrites each email's entry id; `movedEmails` gives each one's new
     * id. Only the account's own mail is moved: an id that resolves in another
     * mailbox fails as that item.
     */
    moveEmails(
        emailAccount: string,
        entryIds: readonly string[],
        folder: string,
        options?: MoveEmailsOptions,
    ): Promise<MoveEmailsResult>;

    /**
     * Delete mail by id into Deleted Items, refusing received and sent mail
     * unless allowed — and mail in any other mailbox whatever is allowed.
     */
    deleteEmails(
        emailAccount: string,
        entryIds: readonly string[],
        options?: DeleteEmailsOptions,
    ): Promise<DeleteEmailsResult>;

    /** The mail drafts bound to an account, newest first. */
    listDrafts(emailAccount: string, options?: ListDraftsOptions): Promise<ListDraftsResult>;

    /** Send the named drafts — each has to be one of this account's drafts. */
    sendDrafts(emailAccount: string, entryIds: readonly string[]): Promise<SendDraftsResult>;

    /** Delete the named drafts (into Deleted Items) — each has to be one of this account's drafts. */
    deleteDrafts(emailAccount: string, entryIds: readonly string[]): Promise<DeleteDraftsResult>;

    /** Save attachments from one email to disk, in the order named. */
    saveEmailAttachments(
        email: EmailRef,
        fileNames: readonly string[],
        options?: SaveAttachmentOptions,
    ): Promise<SavedAttachment[]>;

    /** The bounce-backs in the Inbox. To clear them away, pass their ids to deleteEmails with `allowProtected`. */
    listBounces(emailAccount: string, options?: ListBouncesOptions): Promise<Bounce[]>;

    /** Which sent messages bounced, and for which of their recipients. */
    readBounceReport(emailAccount: string, options?: BounceReportOptions): Promise<BounceReport>;

    /** The names of the Outlook signatures on this machine. */
    listSignatures(): Promise<string[]>;

    /** A signature's HTML, or '' when there is no signature by that name. */
    readSignatureHtml(name: string): Promise<string>;

    /** The template emails saved in a mailbox folder. */
    readTemplateEmails(emailAccount: string, options?: ReadTemplatesOptions): Promise<TemplateFolderResult>;

    /** Save a new template email. Always adds; never overwrites. */
    saveTemplateEmail(emailAccount: string, template: SaveTemplateParams): Promise<SaveTemplateResult>;
}
