import fs from 'fs';
import { asInt, asRow, asString, runOsaScript, summaryFields } from './run';
import {
    macMessageId,
    messageDetailFields,
    messageDetailSnippet,
    messageLookupSnippet,
    parseMessageDetail,
} from './scripts';
import {
    attachmentNotFoundMessage,
    findAttachmentIndex,
    safeFileName,
    uniqueSavePath,
} from '../shared/attachmentMatch';
import { OutlookError } from '../errors';
import type { SaveAttachmentsRequest } from '../backend';
import type { SavedAttachment } from '../types';

/**
 * Two runs: one reads the names, and one saves the files once every name has matched, so
 * one bad name leaves no files behind.
 */
export async function saveEmailAttachments(request: SaveAttachmentsRequest): Promise<SavedAttachment[]> {
    const id = macMessageId(request.email.entryId);
    const raw = await runOsaScript(`tell application "Microsoft Outlook"
${messageLookupSnippet(id)}
${messageDetailSnippet()}
    return ${asRow(messageDetailFields())}
end tell`, 'quick');
    const { subject, senderName, senderEmail, receivedTime, attachmentNames } = parseMessageDetail(summaryFields(raw));
    const email = { subject, senderName, senderEmail, receivedTime };

    const picks = request.fileNames.map(fileName => {
        const index = findAttachmentIndex(attachmentNames, fileName);
        if (index === -1) {
            throw new OutlookError('NOT_FOUND', attachmentNotFoundMessage({
                fileName,
                ...email,
                present: attachmentNames.join(', ') || '(none)',
            }), { kind: 'attachment' });
        }
        return { index, fileName: attachmentNames[index] };
    });

    // Paths are claimed as they are chosen, so two picks with one name don't collide.
    const claimed = new Set<string>();
    const saves = picks.map(pick => {
        const file = uniqueSavePath(request.destDir, safeFileName(pick.fileName), path => claimed.has(path) || fs.existsSync(path));
        claimed.add(file);
        return { ...pick, path: file };
    });
    await runOsaScript(`tell application "Microsoft Outlook"
${messageLookupSnippet(id)}
${saves.map(save => `    save (item ${asInt(save.index + 1)} of attachments of theMsg) in POSIX file ${asString(save.path)}`).join('\n')}
end tell`, 'standard');
    return saves.map(save => ({ path: save.path, fileName: save.fileName, ...email }));
}
