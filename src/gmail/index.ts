// The Gmail backend: mailboxes reached through Google's API, with labels presented
// as Outlook's folders.
//
// An email's `entryId` is Gmail's message id, which stays the same when the email
// is filed elsewhere, and its `storeId` is the address of the mailbox it is in. A
// draft's is Gmail's draft id. What Outlook shows in a window opens in the browser.
import type { Backend } from '../backend';
import type { BridgeCapability } from '../types';
import { saveEmailAttachments } from './attachments';
import type { GmailAccess } from './client';
import * as file from './file';
import { listInboxFolders, readEmailBody, readInboxEmails, searchInboxByFilter } from './read';
import * as send from './send';

export type { GmailAccess } from './client';

/**
 * What a Gmail mailbox has no counterpart for: there is no selected email to ask a
 * browser for, nor a window to edit HTML in, and destroying mail for good needs a
 * permission the rest doesn't.
 */
type Missing = 'readSelectedEmail' | 'editEmailTemplate' | 'purgeDeletedItems';

type GmailBackend = Omit<Backend, Missing>;

export function gmailBackend(access: GmailAccess): GmailBackend {
    return {
        getOutlookAccounts: async () => [...await access.accounts()],
        readInboxEmails: request => readInboxEmails(access, request),
        searchInboxByFilter: request => searchInboxByFilter(access, request),
        readEmailBody: email => readEmailBody(access, email),
        listInboxFolders: request => listInboxFolders(access, request),
        saveEmailAttachments: request => saveEmailAttachments(access, request),
        openOutlookEmail: email => send.openOutlookEmail(access, email),
        sendOutlookEmail: request => send.sendOutlookEmail(access, request),
        replyOutlookEmail: request => send.replyOutlookEmail(access, request),
        listOutlookDrafts: request => send.listOutlookDrafts(access, request),
        sendDrafts: request => send.sendDrafts(access, request),
        sendAllDrafts: request => send.sendAllDrafts(access, request),
        deleteOutlookDrafts: request => send.deleteOutlookDrafts(access, request),
        moveOutlookEmails: request => file.moveOutlookEmails(access, request),
        deleteOutlookEmails: request => file.deleteOutlookEmails(access, request),
        readTemplateEmails: request => file.readTemplateEmails(access, request),
        saveTemplateEmail: request => file.saveTemplateEmail(access, request),
        listOutlookSignatures: () => file.listOutlookSignatures(access),
        readOutlookSignatureHtml: name => file.readOutlookSignatureHtml(access, name),
        cleanUndeliverableEmails: request => file.cleanUndeliverableEmails(access, request),
        collectBouncedRecipients: request => file.collectBouncedRecipients(access, request),
        readSentRecipientGroups: request => file.readSentRecipientGroups(access, request),
    };
}

const MISSING: readonly BridgeCapability[] = ['readSelectedEmail', 'editEmailTemplate', 'purgeDeletedItems'] satisfies Missing[];

/** Whether an operation works on a Gmail mailbox. */
export const worksOnGmail = (operation: BridgeCapability): boolean => !MISSING.includes(operation);
