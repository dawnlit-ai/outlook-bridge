// The public API. Listed explicitly rather than `export *`, so the package
// exposes only what it means to support; the `exports` map in package.json
// closes the deep-import path around it.

// The way in: a bridge to this machine's Outlook, or one to Gmail mailboxes.
// Every operation is a method of the bridge (see `OutlookBridge`).
export { createGmailBridge, createOutlookBridge } from './bridge';
export type { OutlookBridgeInstance } from './bridge';
export type { GmailAccess } from './gmail';
export type { BridgeDebugEvent, BridgeOptions, ResolvedConfig } from './runtime';

// Signing in to Google for the Gmail mailboxes, from a desktop app.
export { createGmailSignIn, parseGoogleClient } from './gmail/signIn';
export type {
    GmailSignIn,
    GmailSignInOptions,
    GmailSignInRecord,
    GmailSignInStore,
    GoogleClient,
} from './gmail/signIn';

// Failures carry a stable `code`; the messages beside them are not an API.
export { OutlookError } from './errors';
export type { NotFoundKind, OutlookErrorCode, ScriptRunner } from './errors';

// Filling in the HTML of a template, with no mailbox involved.
export {
    composeTemplateBody,
    findTokens,
    findUnfilledTokens,
    removeTokenLine,
    replaceToken,
} from './templateBody';
export type { ComposeOptions } from './templateBody';

export type {
    OutlookBridge,
    EmailLocator,
    EmailRef,
    Email,
    ListEmailsOptions,
    InboxSearchFilter,
    EmailDescription,
    LocateEmailOptions,
    Recipients,
    ComposeAs,
    ComposeParams,
    SendEmailParams,
    SendEmailResult,
    ReplyEmailParams,
    ReplyEmailResult,
    ItemFailure,
    ListFoldersOptions,
    InboxFolderInfo,
    MoveEmailsOptions,
    MoveEmailsResult,
    MovedEmail,
    DeleteEmailsOptions,
    DeleteEmailsResult,
    DeletedEmail,
    ListDraftsOptions,
    ListDraftsResult,
    OutlookDraft,
    SendDraftsResult,
    DeleteDraftsResult,
    SaveAttachmentOptions,
    SavedAttachment,
    ListBouncesOptions,
    Bounce,
    BounceReportOptions,
    BounceReport,
    BouncedSend,
    ReadTemplatesOptions,
    TemplateEmail,
    TemplateFolderResult,
    SaveTemplateParams,
    SaveTemplateResult,
} from './types';
