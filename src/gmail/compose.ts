// Writing an email as the bytes Gmail sends: its headers, its HTML with a
// plain-text copy beside it, pictures inside the text, and attachments. Pure
// functions, but for reading the files to attach.
import { randomUUID } from 'crypto';
import fs from 'fs';
import path from 'path';
import { OutlookError } from '../errors';
import { parseRecipient } from '../shared/args';
import { htmlToText } from './htmlText';

export interface FilePart {
    fileName: string;
    mimeType: string;
    bytes: Buffer;
    /** For a picture the HTML shows as `cid:…`: the id it goes by, with no brackets. */
    contentId?: string;
}

export interface OutgoingEmail {
    from: string;
    to: readonly string[];
    cc: readonly string[];
    bcc: readonly string[];
    subject: string;
    html: string;
    /** Pictures the HTML shows. */
    inline?: readonly FilePart[];
    attachments?: readonly FilePart[];
    /** The Message-ID answered, and those before it, for a reply. */
    inReplyTo?: string;
    references?: string;
}

const ASCII = /^[\x20-\x7e]*$/;

/** One line, whatever the caller passed: a line break in a header would start another. */
const oneLine = (text: string): string => text.replace(/[\r\n\t\0]+/g, ' ').trim();

/** Text as a header value: as it is when plain ASCII, otherwise in encoded words of at most 75 characters. */
export function encodeHeader(value: string): string {
    const text = oneLine(value);
    if (ASCII.test(text) && !text.includes('=?')) return text;
    const words: string[] = [];
    let chunk = '';
    for (const ch of text) {
        if (Buffer.byteLength(chunk + ch) > 45) {
            words.push(chunk);
            chunk = '';
        }
        chunk += ch;
    }
    words.push(chunk);
    return words.map(word => `=?UTF-8?B?${Buffer.from(word).toString('base64')}?=`).join('\r\n ');
}

/** One recipient as a header writes it. Gmail has no address book to find a bare name in, so it needs an address. */
export function encodeAddress(entry: string): string {
    const { name, address } = parseRecipient(oneLine(entry));
    if (!/^[^\s@<>,;"]+@[^\s@<>,;"]+$/.test(address)) {
        throw new OutlookError('INVALID_REQUEST', `'${entry}' is not an email address.`);
    }
    if (!name) return address;
    return `${ASCII.test(name) ? `"${name.replace(/(["\\])/g, '\\$1')}"` : encodeHeader(name)} <${address}>`;
}

const MIME_TYPES: Readonly<Record<string, string>> = {
    '.pdf': 'application/pdf',
    '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    '.xls': 'application/vnd.ms-excel',
    '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    '.doc': 'application/msword',
    '.png': 'image/png',
    '.jpg': 'image/jpeg',
    '.jpeg': 'image/jpeg',
    '.gif': 'image/gif',
    '.txt': 'text/plain',
    '.csv': 'text/csv',
    '.zip': 'application/zip',
};

/** A file on disk as an attachment. */
export function fileToAttach(file: string): FilePart {
    return {
        fileName: path.basename(file),
        mimeType: MIME_TYPES[path.extname(file).toLowerCase()] ?? 'application/octet-stream',
        bytes: fs.readFileSync(file),
    };
}

const base64Lines = (bytes: Buffer): string => bytes.toString('base64').replace(/.{76}(?=.)/g, '$&\r\n');

const textPart = (type: string, text: string): string =>
    `Content-Type: ${type}; charset=UTF-8\r\nContent-Transfer-Encoding: base64\r\n\r\n${base64Lines(Buffer.from(text))}`;

function filePart({ fileName, mimeType, bytes, contentId }: FilePart): string {
    const name = oneLine(fileName);
    const plain = ASCII.test(name);
    const quoted = `"${name.replace(/(["\\])/g, '\\$1')}"`;
    const encoded = encodeURIComponent(name).replace(/['()*!]/g, c => `%${c.charCodeAt(0).toString(16).toUpperCase()}`);
    return [
        `Content-Type: ${/^[\w.+-]+\/[\w.+-]+$/.test(mimeType) ? mimeType : 'application/octet-stream'}; name=${plain ? quoted : `"${encodeHeader(name)}"`}`,
        `Content-Disposition: ${contentId ? 'inline' : 'attachment'}; filename${plain ? `=${quoted}` : `*=UTF-8''${encoded}`}`,
        'Content-Transfer-Encoding: base64',
        ...(contentId ? [`Content-ID: <${contentId.replace(/[\s<>]/g, '')}>`] : []),
        '',
        base64Lines(bytes),
    ].join('\r\n');
}

/** Parts under one boundary; a part alone needs none. */
function multipart(kind: 'alternative' | 'related' | 'mixed', parts: readonly string[]): string {
    if (parts.length === 1) return parts[0];
    const boundary = `=_${randomUUID()}`;
    return `Content-Type: multipart/${kind}; boundary="${boundary}"\r\n\r\n`
        + parts.map(part => `--${boundary}\r\n${part}\r\n`).join('') + `--${boundary}--\r\n`;
}

/** The whole email. */
export function composeMessage(email: OutgoingEmail): Buffer {
    const people = (name: string, list: readonly string[]): string[] =>
        list.length > 0 ? [`${name}: ${list.map(encodeAddress).join(',\r\n ')}`] : [];
    const body = multipart('alternative', [textPart('text/plain', htmlToText(email.html)), textPart('text/html', email.html)]);
    const shown = multipart('related', [body, ...(email.inline ?? []).map(filePart)]);
    return Buffer.from([
        `From: ${encodeAddress(email.from)}`,
        ...people('To', email.to),
        ...people('Cc', email.cc),
        ...people('Bcc', email.bcc),
        `Subject: ${encodeHeader(email.subject)}`,
        ...(email.inReplyTo ? [`In-Reply-To: ${oneLine(email.inReplyTo)}`] : []),
        ...(email.references ? [`References: ${oneLine(email.references).replace(/ +/g, '\r\n ')}`] : []),
        'MIME-Version: 1.0',
        multipart('mixed', [shown, ...(email.attachments ?? []).map(filePart)]),
    ].join('\r\n'));
}
