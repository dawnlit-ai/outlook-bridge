// Listed one by one, so that only what is meant to be supported is public.

// The way in: every operation is a method of the bridge (see `OutlookBridge`).
export { createGmailBridge, createOutlookBridge } from './bridge';
export type { GmailBridge } from './bridge';
export type { BridgeOptions } from './runtime';

export { parseGoogleClient } from './gmail/signIn';
export type { GmailOptions, GmailSignInRecord, GmailSignInStore, GoogleClient } from './gmail/signIn';

export { OutlookError } from './errors';
export type { NotFoundKind, OutlookErrorCode } from './errors';

// Filling in a template's HTML, with no mailbox involved.
export { findTokens, findUnfilledTokens, removeTokenLine, replaceToken } from './templateBody';

export type {
    OutlookBridge,
    EmailRef,
    Email,
    ListEmailsOptions,
    SearchInboxOptions,
    EmailDescription,
    Recipients,
    ComposeAs,
    ComposeParams,
    SendEmailParams,
    SendEmailResult,
    ReplyEmailParams,
    ReplyEmailResult,
    ItemFailure,
    ListFoldersOptions,
    MailFolder,
    MoveEmailsOptions,
    MoveEmailsResult,
    MovedEmail,
    DeleteEmailsOptions,
    DeleteEmailsResult,
    DeletedEmail,
    ListDraftsOptions,
    OutlookDraft,
    SendDraftsResult,
    DeleteDraftsResult,
    SaveAttachmentOptions,
    SavedAttachment,
    BounceOptions,
    Bounce,
    BounceReport,
    BouncedSend,
    ReadTemplatesOptions,
    TemplateEmail,
    TemplateFolderResult,
    SaveTemplateParams,
    SaveTemplateResult,
} from './types';
