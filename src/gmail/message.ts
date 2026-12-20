// Reading a Gmail message: its headers, its text and its attachments, in the
// shapes Outlook's own listings have. Pure functions over what the API returns.
import { parseRecipient, recipientList } from '../shared/args';
import { htmlToText } from './htmlText';

/** One MIME part, as `users.messages.get` returns it. */
export interface GmailPart {
    partId?: string;
    mimeType?: string;
    filename?: string;
    headers?: { name: string; value: string }[];
    body?: { attachmentId?: string; size?: number; data?: string };
    parts?: GmailPart[];
}

/** A message, as `users.messages.get` returns it. */
export interface GmailMessage {
    id: string;
    threadId?: string;
    labelIds?: string[];
    /** When Gmail took the message in, in epoch milliseconds. */
    internalDate?: string;
    payload?: GmailPart;
}

// ── Headers ──────────────────────────────────────────────────────────────

/** An RFC 2047 encoded word: `=?utf-8?B?…?=`. */
const ENCODED_WORD = /=\?([^?\s]+)\?([bq])\?([^?]*)\?=/gi;

function decodeWord(whole: string, charset: string, encoding: string, text: string): string {
    const bytes = encoding.toLowerCase() === 'b'
        ? Buffer.from(text, 'base64')
        : Buffer.from(text.replace(/_/g, ' ').replace(/=([0-9a-f]{2})/gi, (_, hex: string) =>
            String.fromCharCode(parseInt(hex, 16))), 'latin1');
    try {
        // A charset may carry a language: `utf-8*en`.
        return new TextDecoder(charset.replace(/\*.*$/, '')).decode(bytes);
    } catch {
        return whole;
    }
}

function decodeWords(value: string): string {
    return value
        // The space between two encoded words is only there to separate them.
        .replace(/(\?=)\s+(=\?)/g, '$1$2')
        .replace(ENCODED_WORD, decodeWord)
        .replace(/\s+/g, ' ')
        .trim();
}

export function rawHeader(part: GmailPart | undefined, name: string): string {
    return part?.headers?.find(h => h.name.toLowerCase() === name)?.value ?? '';
}

/** A header's value, decoded and on one line; '' when there is none. */
export function header(part: GmailPart | undefined, name: string): string {
    return decodeWords(rawHeader(part, name));
}

/** One address as the header writes it. With no name it goes by the address, as in Outlook. */
function person(entry: string): { name: string; address: string } {
    // Taken apart before it's decoded: a decoded name can hold a comma or a bracket.
    const { name, address } = parseRecipient(entry.replace(/\s+/g, ' ').trim());
    return { name: decodeWords(name.replace(/\\(.)/g, '$1')) || address, address };
}

/** Who a message is from. */
export function senderOf(message: GmailMessage): { senderName: string; senderEmail: string } {
    const { name, address } = person(rawHeader(message.payload, 'from'));
    return { senderName: name, senderEmail: address };
}

/** Who an outgoing message went to, as names and as addresses. */
export function recipientsOf(message: GmailMessage): { names: string; addresses: string } {
    const to = recipientList(rawHeader(message.payload, 'to'), 'to').map(person);
    return { names: to.map(r => r.name).join('; '), addresses: to.map(r => r.address).join('; ') };
}

/** Epoch milliseconds as local `yyyy-MM-dd HH:mm`, as every listing stamps its mail. */
export function stamp(message: GmailMessage): string {
    const ms = Number(message.internalDate);
    if (!ms) return '';
    const d = new Date(ms);
    const two = (n: number): string => String(n).padStart(2, '0');
    return `${d.getFullYear()}-${two(d.getMonth() + 1)}-${two(d.getDate())} ${two(d.getHours())}:${two(d.getMinutes())}`;
}

// ── Attachments ──────────────────────────────────────────────────────────

/** Whether a part is a file, rather than the email's own text or a wrapper round other parts. */
function isAttachment(part: GmailPart): boolean {
    return !!part.filename || part.mimeType === 'message/rfc822' || (!!part.body?.attachmentId && !part.parts);
}

/**
 * The message's attachments, in order, images embedded in the text included, as
 * Outlook lists them. An attached email counts as one attachment: what is
 * attached to IT isn't attached to this message.
 */
export function attachmentParts(message: GmailMessage): GmailPart[] {
    const found: GmailPart[] = [];
    const walk = (part: GmailPart): void => {
        if (isAttachment(part)) found.push(part);
        else part.parts?.forEach(walk);
    };
    if (message.payload) walk(message.payload);
    return found;
}

export function attachmentNames(message: GmailMessage): string[] {
    return attachmentParts(message).map(part => part.filename ?? '');
}

// ── Text ─────────────────────────────────────────────────────────────────

/** A text part's bytes as text. */
function partText(part: GmailPart): string {
    const bytes = Buffer.from(part.body?.data ?? '', 'base64url');
    const charset = /charset="?([^\s";]+)/i.exec(header(part, 'content-type'))?.[1] ?? 'utf-8';
    const decode = (as: string, fatal: boolean): string | null => {
        try {
            return new TextDecoder(as, { fatal }).decode(bytes);
        } catch {
            return null;
        }
    };
    // UTF-8 first whatever the part says: text in another charset is all but
    // never valid UTF-8, while mail labelled wrongly, or converted on the way,
    // is common. ISO-2022 is the exception, being plain ASCII with escapes.
    const declared = /^iso-2022/i.test(charset) ? decode(charset, false) : null;
    return declared ?? decode('utf-8', true) ?? decode(charset, false) ?? bytes.toString('latin1');
}

/** The first part of this type that is the email's own text. */
function findText(part: GmailPart | undefined, mimeType: string): GmailPart | undefined {
    if (!part || isAttachment(part)) return undefined;
    if (part.mimeType === mimeType) return part;
    for (const child of part.parts ?? []) {
        const found = findText(child, mimeType);
        if (found) return found;
    }
    return undefined;
}

/** The message's HTML as its sender wrote it; '' when it has none. */
export function bodyHtml(message: GmailMessage): string {
    const html = findText(message.payload, 'text/html');
    return html ? partText(html) : '';
}

/** The parts with an id the HTML can show them by, and that id. */
export function inlineParts(message: GmailMessage): { part: GmailPart; contentId: string }[] {
    return attachmentParts(message)
        .map(part => ({ part, contentId: rawHeader(part, 'content-id').trim().replace(/^<|>$/g, '') }))
        .filter(({ contentId }) => contentId !== '');
}

/**
 * The message as plain text, made from its HTML when it has any, as Outlook makes
 * it. The plain-text version beside the HTML is the sender's mail program's own
 * idea of the email: it leaves out the rule above a signature, say, which is where a
 * reader of the text would see the email end.
 */
export function bodyText(message: GmailMessage): string {
    const html = bodyHtml(message);
    const fromHtml = html ? htmlToText(html) : '';
    if (fromHtml) return fromHtml;
    const plain = findText(message.payload, 'text/plain');
    return plain ? partText(plain) : '';
}
