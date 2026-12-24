// What a platform implements. bridge.ts has checked every argument and applied every
// default, so a request arrives in its final shape: counts in range, strings trimmed,
// folders parsed.
import type {
    Bounce,
    ComposeAs,
    DeleteDraftsResult,
    DeleteEmailsResult,
    Email,
    EmailRef,
    MailFolder,
    MoveEmailsResult,
    OutlookDraft,
    ReplyEmailResult,
    SavedAttachment,
    SaveTemplateResult,
    SendDraftsResult,
    SendEmailResult,
    TemplateFolderResult,
} from './types';

export interface AccountRequest {
    /** The mailbox's SMTP address. */
    readonly account: string;
}

/** A folder named by a caller, parsed (see `mailFolderRef`). */
export interface MailFolderRef {
    /** olDefaultFolders id of the folder the path starts from, or `MAILBOX_ROOT` for the top. */
    rootId: number;
    /** That folder as the caller wrote it, for messages. */
    rootLabel: string;
    segments: string[];
}

/** An email with its quoted thread still in `body`. */
export type RawEmail = Omit<Email, 'quoted'>;

/** A draft, likewise. */
export type RawDraft = Omit<OutlookDraft, 'quoted'>;

export interface SendRequest extends AccountRequest {
    /** One entry per recipient: an address, or a display-name form. */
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
    readonly email: EmailRef;
    /** What to insert above the quoted original. */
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
    readonly includeBody: boolean;
}

export interface SearchRequest extends AccountRequest {
    readonly daysBack: number;
    readonly subjectLike?: string;
    readonly includeFolders: readonly string[];
    readonly includeBody: boolean;
}

export interface ListFoldersRequest extends AccountRequest {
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
    readonly dryRun: boolean;
}

export interface ListDraftsRequest extends AccountRequest {
    /** Undefined for all of them. */
    readonly limit?: number;
    readonly includeBody: boolean;
}

export interface SaveAttachmentsRequest {
    readonly email: EmailRef;
    /** Non-empty; matched exactly first, then ignoring case and whitespace. */
    readonly fileNames: readonly string[];
    /** An existing directory. */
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
    /** Only the template with this subject, ignoring case. */
    readonly subject?: string;
}

export interface SaveTemplateRequest extends AccountRequest {
    readonly folder: string;
    readonly subject: string;
    readonly htmlBody: string;
}

/** How many levels down a folder listing goes: past any real tree, and a stop for a broken one. */
export const FOLDER_DEPTH = 10;

/** One kind of mailbox: Outlook on Windows, Outlook on macOS, or Gmail. */
export interface Backend {
    getAccounts(): Promise<string[]>;

    listEmails(request: ListEmailsRequest): Promise<RawEmail[]>;

    searchInbox(request: SearchRequest): Promise<RawEmail[]>;

    readEmail(email: EmailRef): Promise<RawEmail>;

    readSelectedEmail(): Promise<RawEmail>;

    openEmail(email: EmailRef): Promise<void>;

    sendEmail(request: SendRequest): Promise<SendEmailResult>;

    replyToEmail(request: ReplyRequest): Promise<ReplyEmailResult>;

    listFolders(request: ListFoldersRequest): Promise<MailFolder[]>;

    moveEmails(request: MoveRequest): Promise<MoveEmailsResult>;

    deleteEmails(request: DeleteEmailsRequest): Promise<DeleteEmailsResult>;

    listDrafts(request: ListDraftsRequest): Promise<RawDraft[]>;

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
