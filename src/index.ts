// The public API. Listed explicitly rather than `export *`, so the package
// exposes only what it means to support; the `exports` map in package.json
// closes the deep-import path around it.
import { defaultBridge } from './bridge';

// Every operation as a plain function, running under the process-wide settings.
export const {
    getOutlookAccounts,
    sendOutlookEmail,
    replyOutlookEmail,
    readInboxEmails,
    searchInboxByFilter,
    readSelectedEmail,
    readEmailBody,
    openOutlookEmail,
    locateEmail,
    listInboxFolders,
    moveOutlookEmails,
    listOutlookDrafts,
    sendDrafts,
    sendAllDrafts,
    deleteOutlookDrafts,
    deleteOutlookEmails,
    purgeDeletedItems,
    saveEmailAttachment,
    saveEmailAttachments,
    cleanUndeliverableEmails,
    collectBouncedRecipients,
    readSentRecipientGroups,
    readBounceReport,
    listOutlookSignatures,
    readOutlookSignatureHtml,
    readTemplateEmails,
    saveTemplateEmail,
    editEmailTemplate,
} = defaultBridge;

// A bridge with its own settings, and asking what works on this machine.
export { createOutlookBridge, capabilities, supports } from './bridge';
export type { OutlookBridgeInstance } from './bridge';

// The same reading operations over Gmail mailboxes, through Google's API.
export { createGmailBridge } from './bridge';
export type { GmailAccess } from './gmail';

// Signing in to Google for those mailboxes, from a desktop app.
export { createGmailSignIn, GmailSignInError, parseGoogleClient } from './gmail/signIn';
export type {
    GmailSignIn,
    GmailSignInOptions,
    GmailSignInRecord,
    GmailSignInStore,
    GoogleClient,
} from './gmail/signIn';

// Process-wide settings.
export { configure } from './runtime';
export type { BridgeOptions, BridgeDebugEvent, ResolvedConfig } from './runtime';

// Failures carry a stable `code`; the messages beside them are not an API.
export {
    OutlookError,
    UnsupportedPlatformError,
    NotImplementedError,
    AccountNotFoundError,
    NotFoundError,
    InvalidRequestError,
    PermissionDeniedError,
    ScriptError,
    GmailApiError,
    OutputTooLargeError,
    TimeoutError,
    AbortedError,
} from './errors';
export type { OutlookErrorCode, NotFoundKind, ScriptRunner } from './errors';

// Platform-neutral helpers, usable without Outlook.
export {
    hasReplyPrefix, MAILBOX_ROOT, mailFolderRef, splitQuotedOriginal, threadSubject, WELL_KNOWN_FOLDERS
} from './mail';
export {
    composeTemplateBody,
    findTemplateMarkers,
    findTokens,
    findUnfilledTokens,
    removeTokenLine,
    replaceToken,
} from './templateBody';
export type { ComposeOptions, TemplateMarkers } from './templateBody';

export type {
    OutlookBridge,
    BridgeCapability,
    CapabilityMap,
    EmailLocator,
    EmailRef,
    Recipients,
    SendEmailParams,
    SendEmailResult,
    ReplyEmailParams,
    ReplyEmailResult,
    ItemFailure,
    ReadInboxOptions,
    InboxEmail,
    InboxSearchFilter,
    InboxSearchMatch,
    EmailDescription,
    LocateEmailOptions,
    SelectedEmail,
    ReadEmailBodyOptions,
    EmailBodyResult,
    MailFolderRef,
    ListFoldersOptions,
    InboxFolderInfo,
    MoveEmailsOptions,
    MoveEmailsResult,
    MovedEmail,
    ListDraftsOptions,
    ListDraftsResult,
    OutlookDraft,
    SendDraftsResult,
    DeleteDraftsResult,
    DeleteMailOptions,
    DeleteMailOutcome,
    DeleteMailResult,
    PurgeDeletedItemsOptions,
    PurgeDeletedItemsResult,
    SaveAttachmentOptions,
    SavedAttachment,
    CleanUndeliverableOptions,
    CleanUndeliverableResult,
    UndeliverableEmail,
    CollectBouncedRecipientsOptions,
    SentRecipientGroupsOptions,
    SentRecipientGroup,
    BounceReportOptions,
    BounceReport,
    BouncedSend,
    ReadTemplatesOptions,
    TemplateEmail,
    TemplateFolderResult,
    SaveTemplateParams,
    SaveTemplateResult,
} from './types';
