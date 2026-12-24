// The Windows backend: Outlook driven through PowerShell and its COM object model.
//
// Split by feature, since every operation is "generate a script, run it, read
// its output" and the interesting part of each is the script, which reads best
// beside the rules it encodes. `run.ts` owns running and escaping; `scripts.ts`
// holds the fragments several features emit.
import { getAccounts } from './accounts';
import { replyToEmail, sendEmail } from './send';
import { listEmails, openEmail, readEmailBody, readSelectedEmail, searchInboxByFilter } from './read';
import { listInboxFolders, moveEmails } from './folders';
import { deleteDrafts, listDrafts, sendDrafts } from './drafts';
import { deleteEmails } from './cleanup';
import { saveEmailAttachments } from './attachments';
import { listBounces, readSentRecipientGroups } from './bounces';
import { listSignatures, readSignatureHtml } from './signatures';
import { readTemplateEmails, saveTemplateEmail } from './templates';
import type { Backend } from '../backend';

export const windowsBackend: Backend = {
    getAccounts,
    listEmails,
    searchInboxByFilter,
    readEmailBody,
    readSelectedEmail,
    openEmail,
    sendEmail,
    replyToEmail,
    listInboxFolders,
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
