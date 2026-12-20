// The Gmail backend: mailboxes read through Google's API, with labels presented
// as Outlook's folders. It only reads.
//
// An email's `entryId` is Gmail's message id, which stays the same when the email
// is filed elsewhere, and its `storeId` is the address of the mailbox it is in.
import type { Backend } from '../backend';
import type { BridgeCapability } from '../types';
import { saveEmailAttachments } from './attachments';
import type { GmailAccess } from './client';
import { listInboxFolders, readEmailBody, readInboxEmails, searchInboxByFilter } from './read';

export type { GmailAccess } from './client';

/** The operations that work on a Gmail mailbox: those the methods below are enough for. */
export const GMAIL_OPERATIONS: readonly BridgeCapability[] = [
    'getOutlookAccounts',
    'readInboxEmails',
    'searchInboxByFilter',
    'readEmailBody',
    'locateEmail',
    'listInboxFolders',
    'saveEmailAttachment',
    'saveEmailAttachments',
];

type GmailBackend = Pick<Backend,
    | 'getOutlookAccounts'
    | 'readInboxEmails'
    | 'searchInboxByFilter'
    | 'readEmailBody'
    | 'listInboxFolders'
    | 'saveEmailAttachments'
>;

export function gmailBackend(access: GmailAccess): GmailBackend {
    return {
        getOutlookAccounts: async () => [...await access.accounts()],
        readInboxEmails: request => readInboxEmails(access, request),
        searchInboxByFilter: request => searchInboxByFilter(access, request),
        readEmailBody: email => readEmailBody(access, email),
        listInboxFolders: request => listInboxFolders(access, request),
        saveEmailAttachments: request => saveEmailAttachments(access, request),
    };
}
