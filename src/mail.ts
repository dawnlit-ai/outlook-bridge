// Folder strings, reply prefixes, and splitting a reply from the thread it quotes, for every backend.
import { OutlookError } from './errors';
import type { MailFolderRef } from './backend';

/** Outlook's olDefaultFolders ids. Folders go by id because their names are localized. */
export const FolderId = Object.freeze({
    DeletedItems: 3,
    Outbox: 4,
    SentMail: 5,
    Inbox: 6,
    Drafts: 16,
    Junk: 23,
});

/**
 * The top of a mailbox, where the Inbox sits, as a folder reference's root. Outlook has
 * no olDefaultFolders id for it, and uses 0 for no other folder.
 */
export const MAILBOX_ROOT = 0;

/**
 * Folders that go by name alone. One wins over a user folder of the same name, which is
 * reached by qualifying it (`Inbox\Drafts`).
 */
export const WELL_KNOWN_FOLDERS: Readonly<Record<string, number>> = Object.freeze({
    'inbox': FolderId.Inbox,
    'sent items': FolderId.SentMail,
    'sent': FolderId.SentMail,
    'sent mail': FolderId.SentMail,
    'drafts': FolderId.Drafts,
    'deleted items': FolderId.DeletedItems,
    'deleted': FolderId.DeletedItems,
    'trash': FolderId.DeletedItems,
    'junk email': FolderId.Junk,
    'junk': FolderId.Junk,
    'outbox': FolderId.Outbox,
});

const INBOX_REF: Readonly<MailFolderRef> = Object.freeze({
    rootId: FolderId.Inbox,
    rootLabel: 'Inbox',
    segments: [],
});

/** Whether a root holds outgoing mail, which has a sent time in place of a received one. */
export function isOutgoingRoot(rootId: number): boolean {
    return rootId === FolderId.SentMail || rootId === FolderId.Outbox || rootId === FolderId.Drafts;
}

/**
 * Roots an Inbox walk must never enter. An IMAP profile nests them UNDER the Inbox, where
 * sent or deleted mail would pass for newly arrived.
 */
export const NON_INCOMING_ROOTS: readonly number[] = Object.freeze([
    FolderId.DeletedItems,
    FolderId.Outbox,
    FolderId.SentMail,
    FolderId.Drafts,
    FolderId.Junk,
]);

/**
 * Subject prefixes that mark a reply or a forward. The escaped ones are Chinese (回复 回覆 答复
 * 答覆 转发 轉發), Japanese (返信 転送) and Korean (답장 전달). REPLY_PREFIX also takes Outlook's
 * counter (`RE[2]:`) and a full-width colon.
 */
const REPLY_PREFIXES: readonly string[] = [
    're', 'fwd?', 'aw', 'wg', 'sv', 'vs', 'vb', 'tr', 'res', 'rv', 'enc', 'odp',
    '\\u56DE\\u590D', '\\u56DE\\u8986', '\\u7B54\\u590D', '\\u7B54\\u8986',
    '\\u8F6C\\u53D1', '\\u8F49\\u767C', '\\u8FD4\\u4FE1', '\\u8EE2\\u9001',
    '\\uB2F5\\uC7A5', '\\uC804\\uB2EC',
];

export const REPLY_PREFIX = new RegExp('^\\s*(?:' + REPLY_PREFIXES.join('|') + ')\\s*(?:\\[\\d+\\])?\\s*[:\\uFF1A]', 'i');

/**
 * The subject every message in a thread shares: `RE: FW: RE[2]: Rate request` is
 * `Rate request`. Case is kept.
 */
export function threadSubject(subject: string): string {
    let rest = subject;
    while (REPLY_PREFIX.test(rest)) rest = rest.replace(REPLY_PREFIX, '');
    return rest.replace(/\s+/g, ' ').trim();
}

/** A subject glob as an anchored regex source, which JavaScript and .NET read identically. */
export function subjectGlobSource(glob: string): string {
    let source = '';
    for (const ch of glob) {
        if (ch === '*') source += '.*';
        else if (ch === '?') source += '.';
        else source += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }
    return `^${source}$`;
}

export function folderLeafName(entry: string): string {
    return entry.trim().split(/[\\/]/).filter(Boolean).pop() ?? '';
}

/** A full Outlook folder path starts with the mailbox: `\\mailbox@example.com\…`. */
const MAILBOX_PREFIX = /^\\\\([^\\/]+)[\\/]/;

function folderSegments(folder: string): string[] {
    return folder.trim().replace(MAILBOX_PREFIX, '').split(/[\\/]+/).map(s => s.trim()).filter(Boolean);
}

/**
 * A folder string as a root plus the segments below it. Takes a name or path under the
 * Inbox (`Invoices\Paid`), a well-known folder or a path under one
 * (`Deleted Items\2026`), or a full path, read from the top of the mailbox
 * (`\\team@example.com\Processed`).
 *
 * The mailbox a full path names is not looked at: the call's account decides, since a
 * Windows store's name need not be its address.
 */
export function mailFolderRef(folder: string): MailFolderRef {
    const segments = folderSegments(folder);
    const head = segments[0]?.toLowerCase();
    if (head !== undefined && Object.prototype.hasOwnProperty.call(WELL_KNOWN_FOLDERS, head)) {
        return { rootId: WELL_KNOWN_FOLDERS[head], rootLabel: segments[0], segments: segments.slice(1) };
    }
    const mailbox = MAILBOX_PREFIX.exec(folder.trim())?.[1]?.trim();
    if (mailbox) return { rootId: MAILBOX_ROOT, rootLabel: mailbox, segments };
    return { rootId: FolderId.Inbox, rootLabel: 'Inbox', segments };
}

/** None given is the Inbox. A string of separators alone is refused, rather than read as the Inbox. */
export function folderOption(folder: string | undefined): { ref: MailFolderRef; label: string } {
    if (folder === undefined || folder.trim() === '') return { ref: INBOX_REF, label: 'Inbox' };
    if (folderSegments(folder).length === 0) {
        throw new OutlookError('INVALID_REQUEST', `Folder '${folder}' does not name a folder.`);
    }
    return { ref: mailFolderRef(folder), label: folder.trim() };
}

/**
 * Split a plain-text reply at the first sign of a quoted thread, so that a figure in the
 * message being answered isn't read back as the sender's own. Nothing is split when that
 * would leave no text, as in a bottom-posted reply.
 */
export function splitQuotedOriginal(text: string): { body: string; quoted: string } {
    const lines = text.split(/\r?\n/);
    const at = lines.findIndex((line, i) => opensQuote(line, lines[i + 1] ?? ''));
    const body = at === -1 ? '' : lines.slice(0, at).join('\n').trimEnd();
    if (!body.trim()) return { body: text, quoted: '' };
    return { body, quoted: lines.slice(at).join('\n').trim() };
}

function opensQuote(line: string, next: string): boolean {
    const text = line.trim();
    return /^-{2,}\s*original message\s*-{2,}$/i.test(text)
        // Outlook's HTML thread rule, directly above the From:/Sent: block.
        || /^_{10,}$/.test(text)
        // "On Tue, Jul 21, 2026 at 9:14 AM Jo Doe <jo@example.com> wrote:"
        || /^on\b.{5,300}\bwrote:$/i.test(text)
        || line.startsWith('>')
        // A bare header block: "From: …" followed by another header line.
        || (/^from:\s*\S/i.test(text) && /^(sent|date|to|subject|cc):/i.test(next.trim()));
}
