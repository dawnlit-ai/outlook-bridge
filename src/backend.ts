// What a platform implements.
//
// The public operations (bridge.ts) check every argument, apply every default,
// and do all the work that is the same on every platform — composing a reply
// from a template, splitting a body from its quoted thread, choosing where
// attachments go. What reaches a backend is a request in its final shape: counts
// are whole numbers in range, strings are trimmed, folders are parsed, and each
// field the platform's script needs is present. A backend's job is only to turn
// that request into Outlook automation and its output into the result.
import type {
    Bounce,
    ComposeAs,
    DeleteDraftsResult,
    DeleteEmailsResult,
    Email,
    EmailLocator,
    InboxFolderInfo,
    ListDraftsResult,
    MoveEmailsResult,
    ReplyEmailResult,
    SavedAttachment,
    SaveTemplateResult,
    SendDraftsResult,
    SendEmailResult,
    TemplateFolderResult,
} from './types';

export interface AccountRequest {
    /** The mailbox's SMTP address, trimmed. */
    readonly account: string;
}

/** A folder named by a caller, parsed (see `mailFolderRef`). */
export interface MailFolderRef {
    /**
     * olDefaultFolders id of the well-known root the path starts from, or
     * `MAILBOX_ROOT` (0) for the top of the mailbox, beside the Inbox.
     */
    rootId: number;
    /** That root as the caller spelled it, for messages: the mailbox, for the top of one. */
    rootLabel: string;
    /** Path segments below the root. */
    segments: string[];
}

/** An email as a backend reads it: `body` is all the text read, the quoted thread still in it. */
export type RawEmail = Omit<Email, 'quoted'>;

export interface SendRequest extends AccountRequest {
    /** One entry per recipient, each an address or a display-name form. */
    readonly to: readonly string[];
    readonly cc: readonly string[];
    readonly bcc: readonly string[];
    readonly subject: string;
    readonly htmlBody: string;
    /** Absolute paths, each verified to exist. */
    readonly attachments: readonly string[];
    readonly as: ComposeAs;
    /** In a window only: show it even from a mailbox other than `account`, and say which. */
    readonly allowOtherSender: boolean;
}

export interface ReplyRequest extends AccountRequest {
    readonly email: EmailLocator;
    /** The HTML to insert above the quoted original, fully composed. */
    readonly html: string;
    readonly replyAll: boolean;
    readonly as: ComposeAs;
}

export interface ListEmailsRequest extends AccountRequest {
    readonly folder: MailFolderRef;
    /** The folder as the caller wrote it, for messages. */
    readonly folderLabel: string;
    readonly daysBack: number;
    readonly limit: number;
    /** 0 means no body is read at all. */
    readonly previewChars: number;
}

export interface SearchRequest extends AccountRequest {
    readonly daysBack: number;
    readonly subjectLike?: string;
    readonly subjectPattern?: RegExp;
    readonly excludeReplies: boolean;
    readonly requireAttachment: boolean;
    readonly includeFolders: readonly string[];
    readonly excludeFolders: readonly string[];
    readonly includeBody: boolean;
}

export interface ListFoldersRequest extends AccountRequest {
    readonly maxDepth: number;
    /** Below the Inbox, or from the top of the mailbox. */
    readonly from: 'inbox' | 'mailbox';
}

export interface EntryIdsRequest extends AccountRequest {
    /** Non-empty, deduplicated. */
    readonly entryIds: readonly string[];
}

export interface MoveRequest extends EntryIdsRequest {
    readonly folder: MailFolderRef;
    readonly folderLabel: string;
    readonly createIfMissing: boolean;
}

export interface DeleteEmailsRequest extends EntryIdsRequest {
    readonly allowProtected: boolean;
    readonly dryRun: boolean;
}

export interface ListDraftsRequest extends AccountRequest {
    readonly limit: number;
    readonly previewChars: number;
}

export interface SaveAttachmentsRequest {
    readonly email: EmailLocator;
    /** Non-empty; matched exactly first, then ignoring case and whitespace. */
    readonly fileNames: readonly string[];
    /** An existing directory to save into. */
    readonly destDir: string;
}

export interface ListBouncesRequest extends AccountRequest {
    readonly daysBack: number;
    /** Scan Deleted Items too, so bounces already cleaned away still count. */
    readonly includeDeletedItems: boolean;
}

export interface SentGroupsRequest extends AccountRequest {
    readonly daysBack: number;
    readonly limit: number;
}

/** One sent message and every SMTP address it went to (To, CC and BCC). */
export interface SentRecipientGroup {
    entryId: string;
    subject: string;
    sentOn: string;
    recipients: string[];
}

export interface ReadTemplatesRequest extends AccountRequest {
    readonly folder: string;
    readonly limit: number;
    readonly includeBody: boolean;
    /** Only the template with this subject, case-insensitively. */
    readonly subject?: string;
}

export interface SaveTemplateRequest extends AccountRequest {
    readonly folder: string;
    readonly subject: string;
    readonly htmlBody: string;
}

/** One kind of mailbox: Outlook on Windows, Outlook on macOS, or Gmail. */
export interface Backend {
    getAccounts(): Promise<string[]>;

    listEmails(request: ListEmailsRequest): Promise<RawEmail[]>;

    searchInboxByFilter(request: SearchRequest): Promise<RawEmail[]>;

    readEmailBody(email: EmailLocator): Promise<RawEmail>;

    readSelectedEmail(): Promise<RawEmail>;

    openEmail(email: EmailLocator): Promise<void>;

    sendEmail(request: SendRequest): Promise<SendEmailResult>;

    replyToEmail(request: ReplyRequest): Promise<ReplyEmailResult>;

    listInboxFolders(request: ListFoldersRequest): Promise<InboxFolderInfo[]>;

    moveEmails(request: MoveRequest): Promise<MoveEmailsResult>;

    deleteEmails(request: DeleteEmailsRequest): Promise<DeleteEmailsResult>;

    listDrafts(request: ListDraftsRequest): Promise<ListDraftsResult>;

    sendDrafts(request: EntryIdsRequest): Promise<SendDraftsResult>;

    deleteDrafts(request: EntryIdsRequest): Promise<DeleteDraftsResult>;

    saveEmailAttachments(request: SaveAttachmentsRequest): Promise<SavedAttachment[]>;

    listBounces(request: ListBouncesRequest): Promise<Bounce[]>;

    /** What readBounceReport measures the bounces against: Sent Items, newest first. */
    readSentRecipientGroups(request: SentGroupsRequest): Promise<SentRecipientGroup[]>;

    listSignatures(): Promise<string[]>;

    /** '' when there is no signature by that name. */
    readSignatureHtml(name: string): Promise<string>;

    readTemplateEmails(request: ReadTemplatesRequest): Promise<TemplateFolderResult>;

    saveTemplateEmail(request: SaveTemplateRequest): Promise<SaveTemplateResult>;
}
