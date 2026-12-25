// Matching attachments by name, and the file name each is saved under.
import path from 'path';
import { OutlookError } from '../errors';

/**
 * So that a trivially reformatted name still matches. `\s` takes in non-breaking spaces,
 * in .NET too.
 */
function normalizeAttachmentName(name: string): string {
    return name.replace(/\s+/g, ' ').trim().toLowerCase();
}

/**
 * Which of an email's attachments each name asked for is, by index: one with exactly that
 * name, else one with it but for case and spacing. Two attachments can share a name, so
 * one already picked is passed over while another matches. A name that matches none is
 * NOT_FOUND.
 */
export function pickAttachments(
    names: readonly string[],
    wanted: readonly string[],
    email: { senderEmail: string; subject: string; receivedTime: string },
): number[] {
    const picked = new Set<number>();
    return wanted.map(fileName => {
        const indexes = (matches: (name: string) => boolean): number[] =>
            names.flatMap((name, index) => matches(name) ? [index] : []);
        const matching = [
            ...indexes(name => name === fileName),
            ...indexes(name => normalizeAttachmentName(name) === normalizeAttachmentName(fileName)),
        ];
        if (matching.length === 0) {
            throw new OutlookError('NOT_FOUND', attachmentNotFoundMessage({
                fileName,
                ...email,
                present: names.filter(Boolean).join(', ') || '(none)',
            }), { kind: 'attachment' });
        }
        const index = matching.find(i => !picked.has(i)) ?? matching[0];
        picked.add(index);
        return index;
    });
}

/**
 * Names the email that resolved, and what it does carry: a stale id can lead to a
 * different email, and a bare "not found" would point at the wrong problem. Fields are
 * strings, so that the Windows script can pass PowerShell variables.
 */
export function attachmentNotFoundMessage(init: {
    fileName: string;
    senderEmail: string;
    subject: string;
    receivedTime: string;
    /** The attachments the email does carry, joined for display. */
    present: string;
}): string {
    return `Attachment '${init.fileName}' not found. `
        + `Resolved email: from=${init.senderEmail}; subject=${init.subject}; received=${init.receivedTime}. `
        + `Attachments present: ${init.present}. `
        + 'If this is not the email you expected, its id is likely wrong or stale - list the mail again for a current one.';
}

/** Characters no file name may carry on Windows (a superset of macOS's). */
export const UNSAFE_FILE_NAME_CHARS = '[<>:"/\\\\|?*\\x00-\\x1F]';

/** Names Windows reserves for devices, with or without an extension. */
export const RESERVED_FILE_NAME = '^(con|prn|aux|nul|com[1-9]|lpt[1-9])(\\..*)?$';

export const MAX_FILE_STEM = 150;

/**
 * A sender's file name made safe to write: `..\..\x.exe` lands inside the destination as
 * `.._.._x.exe`.
 */
export function safeFileName(name: string): string {
    let safe = name.replace(new RegExp(UNSAFE_FILE_NAME_CHARS, 'g'), '_').replace(/[. ]+$/, '');
    if (new RegExp(RESERVED_FILE_NAME, 'i').test(safe)) safe = `_${safe}`;
    const ext = path.extname(safe);
    const stem = safe.slice(0, safe.length - ext.length);
    if (stem.length > MAX_FILE_STEM) safe = stem.slice(0, MAX_FILE_STEM) + ext;
    return safe || 'attachment';
}

/** The first free path in `dir`: `name.ext`, `name (1).ext`, … Nothing is overwritten. */
export function uniqueSavePath(dir: string, name: string, exists: (file: string) => boolean): string {
    const ext = path.extname(name);
    const stem = name.slice(0, name.length - ext.length);
    let candidate = path.join(dir, name);
    for (let n = 1; exists(candidate); n++) {
        candidate = path.join(dir, `${stem} (${n})${ext}`);
    }
    return candidate;
}
