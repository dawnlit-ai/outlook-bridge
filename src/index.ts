// The public API. Listed explicitly rather than `export *`, so the package
// exposes only what it means to support; the `exports` map in package.json
// closes the deep-import path around it.

// The way in: a bridge to this machine's Outlook, or one to Gmail mailboxes.
// Every operation is a method of the bridge (see `OutlookBridge`).
export { createGmailBridge, createOutlookBridge } from './bridge';
export type { GmailBridge } from './bridge';
export type { BridgeOptions } from './runtime';

// What a Gmail bridge signs in through, and where the app keeps its sign-ins.
export { parseGoogleClient } from './gmail/signIn';
export type { GmailOptions, GmailSignInRecord, GmailSignInStore, GoogleClient } from './gmail/signIn';

// Failures carry a stable `code`; the messages beside them are not an API.
export { OutlookError } from './errors';
export type { NotFoundKind, OutlookErrorCode } from './errors';

// Filling in the HTML of a template, with no mailbox involved.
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
