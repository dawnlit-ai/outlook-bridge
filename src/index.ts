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
export { removeTokenLine, replaceToken } from './templateBody';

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
    MailFolder,
    MoveEmailsResult,
    MovedEmail,
    DeleteEmailsResult,
    DeletedEmail,
    OutlookDraft,
    SendDraftsResult,
    DeleteDraftsResult,
    SavedAttachment,
    Bounce,
    BounceReport,
    BouncedSend,
    TemplateEmail,
    SaveTemplateParams,
    SaveTemplateResult,
} from './types';
