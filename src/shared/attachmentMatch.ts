// Matching an attachment by name, and the file name it is saved under.
import path from 'path';

/**
 * So that a trivially reformatted name still matches. `\s` takes in non-breaking spaces,
 * in .NET too.
 */
function normalizeAttachmentName(name: string): string {
    return name.replace(/\s+/g, ' ').trim();
}

/** Index of the attachment matching `wanted`, or -1: exactly, else ignoring case and spacing. */
export function findAttachmentIndex(names: readonly string[], wanted: string): number {
    const exact = names.indexOf(wanted);
    if (exact !== -1) return exact;
    const normalized = normalizeAttachmentName(wanted).toLowerCase();
    return names.findIndex(name => normalizeAttachmentName(name).toLowerCase() === normalized);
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
