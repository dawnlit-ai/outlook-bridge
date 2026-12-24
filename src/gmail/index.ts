// The Gmail backend: mailboxes reached through Google's API, with labels presented
// as Outlook's folders.
//
// An email's `entryId` is Gmail's message id, which stays the same when the email
// is filed elsewhere, and its `storeId` is the address of the mailbox it is in. A
// draft's is Gmail's draft id. What Outlook shows in a window opens in the browser.
import type { Backend } from '../backend';
import { OutlookError } from '../errors';
import { saveEmailAttachments } from './attachments';
import type { GmailAccess } from './client';
import * as file from './file';
import { listEmails, listInboxFolders, readEmailBody, searchInboxByFilter } from './read';
import * as send from './send';

export type { GmailAccess } from './client';

export function gmailBackend(access: GmailAccess): Backend {
    return {
        getAccounts: async () => [...await access.accounts()],
        listEmails: request => listEmails(access, request),
        searchInboxByFilter: request => searchInboxByFilter(access, request),
        readEmailBody: email => readEmailBody(access, email),
        // A browser can't be asked which email it is showing.
        readSelectedEmail: async () => {
            throw new OutlookError('NOT_IMPLEMENTED', 'readSelectedEmail is not available for a Gmail mailbox.');
        },
        openEmail: email => send.openEmail(access, email),
        sendEmail: request => send.sendEmail(access, request),
        replyToEmail: request => send.replyToEmail(access, request),
        listInboxFolders: request => listInboxFolders(access, request),
        moveEmails: request => file.moveEmails(access, request),
        deleteEmails: request => file.deleteEmails(access, request),
        listDrafts: request => send.listDrafts(access, request),
        sendDrafts: request => send.sendDrafts(access, request),
        deleteDrafts: request => send.deleteDrafts(access, request),
        saveEmailAttachments: request => saveEmailAttachments(access, request),
        listBounces: request => file.listBounces(access, request),
        readSentRecipientGroups: request => file.readSentRecipientGroups(access, request),
        listSignatures: () => file.listSignatures(access),
        readSignatureHtml: name => file.readSignatureHtml(access, name),
        readTemplateEmails: request => file.readTemplateEmails(access, request),
        saveTemplateEmail: request => file.saveTemplateEmail(access, request),
    };
}
