// The macOS backend: Outlook driven through AppleScript. Only legacy Outlook works: New
// Outlook enumerates no accounts, so there every operation fails as ACCOUNT_NOT_FOUND.
//
// The dictionary has three traps:
// - `move`, `delete` and `close` report success even when they do nothing.
// - A new message lands in Temporary Items, and `open` only displays it.
// - One bad term fails the WHOLE script at compile time, not at the offending line.
import { getAccounts } from './accounts';
import { replyToEmail, sendEmail } from './send';
import { listEmails, openEmail, readEmail, readSelectedEmail, searchInbox } from './read';
import { listFolders, moveEmails } from './folders';
import { deleteDrafts, listDrafts, sendDrafts } from './drafts';
import { deleteEmails } from './cleanup';
import { saveEmailAttachments } from './attachments';
import { listBounces, readSentRecipientGroups } from './bounces';
import { listSignatures, readSignatureHtml } from './signatures';
import { readTemplateEmails, saveTemplateEmail } from './templates';
import type { Backend } from '../backend';

export const macBackend: Backend = {
    getAccounts,
    listEmails,
    searchInbox,
    readEmail,
    readSelectedEmail,
    openEmail,
    sendEmail,
    replyToEmail,
    listFolders,
    moveEmails,
    deleteEmails,
    listDrafts,
    sendDrafts,
    deleteDrafts,
    saveEmailAttachments,
    listBounces,
    readSentRecipientGroups,
    listSignatures,
    readSignatureHtml,
    readTemplateEmails,
    saveTemplateEmail,
};
