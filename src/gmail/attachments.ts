// Saving attachments off a Gmail message.
import fs from 'fs';
import {
    attachmentNotFoundMessage,
    findAttachmentIndex,
    safeFileName,
    uniqueSavePath,
} from '../shared/attachmentMatch';
import { OutlookError } from '../errors';
import type { SaveAttachmentsRequest } from '../backend';
import type { SavedAttachment } from '../types';
import { type GmailAccess, QUOTA_COST } from './client';
import { attachmentParts, header, senderOf, stamp } from './message';
import { fetchEmail } from './read';

/**
 * Save the named attachments of one email, in the order named. Every name is
 * matched, and every file fetched, before anything is written, so a failure
 * never leaves half the files behind.
 */
export async function saveEmailAttachments(access: GmailAccess, request: SaveAttachmentsRequest): Promise<SavedAttachment[]> {
    const { session, message } = await fetchEmail(access, request.email, 'standard');
    const email = {
        subject: header(message.payload, 'subject'),
        ...senderOf(message),
        receivedTime: stamp(message),
    };
    const parts = attachmentParts(message);
    const names = parts.map(part => part.filename ?? '');
    const picks = request.fileNames.map(fileName => {
        const index = findAttachmentIndex(names, fileName);
        if (index === -1) {
            throw new OutlookError('NOT_FOUND', attachmentNotFoundMessage({
                fileName,
                ...email,
                present: names.join(', ') || '(none)',
            }), { kind: 'attachment' });
        }
        return { part: parts[index], fileName: names[index] };
    });

    const files = await session.map(picks, async ({ part, fileName }) => {
        // A small one comes with the email; the rest are fetched on their own.
        const data = part.body?.data ?? (part.body?.attachmentId
            ? (await session.get<{ data?: string }>(
                `messages/${message.id}/attachments/${encodeURIComponent(part.body.attachmentId)}`,
                {}, QUOTA_COST.attachment)).data
            : undefined);
        if (data === undefined && part.body?.size) {
            throw new OutlookError('NOT_FOUND', `Gmail gave no content for the attachment '${fileName}'.`, { kind: 'attachment' });
        }
        return { fileName, bytes: Buffer.from(data ?? '', 'base64url') };
    });
    return files.map(({ fileName, bytes }) => {
        const path = uniqueSavePath(request.destDir, safeFileName(fileName), file => fs.existsSync(file));
        // wx: never over a file another program put there in between.
        fs.writeFileSync(path, bytes, { flag: 'wx' });
        return { path, fileName, ...email };
    });
}
