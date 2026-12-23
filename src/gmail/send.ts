// Composing mail in Gmail, and the drafts folder.
//
// A draft's `entryId` is Gmail's draft id. It stays the same while the draft is
// edited, where the id of the message inside it doesn't.
import { InvalidRequestError, NotFoundError } from '../errors';
import { FolderId } from '../mail';
import { parseRecipient, recipientList } from '../shared/args';
import { innerBodyHtml } from '../shared/replyBody';
import type {
    AccountRequest,
    Disposition,
    EntryIdsRequest,
    ListDraftsRequest,
    ReplyRequest,
    SendRequest
} from '../backend';
import type {
    DeleteDraftsResult,
    ItemFailure,
    ListDraftsResult,
    OutlookDraft,
    ReplyEmailResult,
    SendDraftsResult,
    SendEmailResult,
} from '../types';
import { type GmailAccess, type GmailSession, isCutOff, QUOTA_COST } from './client';
import { composeMessage, type FilePart, fileToAttach, type OutgoingEmail } from './compose';
import { elements } from './htmlText';
import { readFolders } from './labels';
import {
    attachmentNames,
    bodyHtml,
    bodyText,
    type GmailMessage,
    type GmailPart,
    header,
    inlineParts,
    rawHeader,
    recipientsOf,
    senderOf,
    stamp,
} from './message';
import { fetchEmail, openSession } from './read';

interface GmailDraft {
    id: string;
    message?: GmailMessage;
}

// ── Opening Gmail ────────────────────────────────────────────────────────

const webUrl = (account: string, place: string): string =>
    `https://mail.google.com/mail/?authuser=${encodeURIComponent(account)}#${place}`;

async function openInBrowser(access: GmailAccess, url: string): Promise<void> {
    if (!access.open) throw new InvalidRequestError('This Gmail bridge was given no way to open a browser.');
    await access.open(url);
}

/** Show an email in Gmail, in the browser. */
export async function openOutlookEmail(access: GmailAccess, email: Parameters<typeof fetchEmail>[1]): Promise<void> {
    // Fetched first, so an email that has gone is an error here and not a blank page there.
    const { session, message } = await fetchEmail(access, email, 'quick');
    await openInBrowser(access, webUrl(session.account, `all/${message.id}`));
}

// ── Sending ──────────────────────────────────────────────────────────────

interface SendAs {
    sendAsEmail: string;
    displayName?: string;
    signature?: string;
}

export async function readSendAs(session: GmailSession): Promise<SendAs[]> {
    return (await session.get<{ sendAs?: SendAs[] }>('settings/sendAs', {}, QUOTA_COST.sendAs)).sendAs ?? [];
}

/** The mailbox as a sender: its address, under the name Gmail sends it with. */
async function senderFor(session: GmailSession): Promise<string> {
    const own = (await readSendAs(session)).find(s => s.sendAsEmail.toLowerCase() === session.account.toLowerCase());
    const name = own?.displayName?.replace(/"/g, '').trim();
    return name ? `"${name}" <${session.account}>` : session.account;
}

/** Send the email, or file it as a draft and, to display it, open that. Returns the id of a draft only filed. */
async function dispose(
    access: GmailAccess, session: GmailSession, email: OutgoingEmail, disposition: Disposition, threadId?: string,
): Promise<string> {
    if (disposition === 'display' && !access.open) await openInBrowser(access, '');
    const raw = composeMessage(email);
    const inThread = threadId ? { threadId } : {};
    if (disposition === 'send') {
        await session.upload('messages/send', inThread, raw, QUOTA_COST.send);
        return '';
    }
    const draft = await session.upload<GmailDraft>('drafts', { message: inThread }, raw, QUOTA_COST.draft);
    if (disposition === 'save') return draft.id;
    await openInBrowser(access, webUrl(session.account, `drafts?compose=${draft.message?.id ?? ''}`));
    return '';
}

export async function sendOutlookEmail(access: GmailAccess, request: SendRequest): Promise<SendEmailResult> {
    const session = await openSession(access, request.account, 'standard');
    const draftEntryId = await dispose(access, session, {
        from: await senderFor(session),
        to: request.to,
        cc: request.cc,
        bcc: request.bcc,
        subject: request.subject,
        html: request.htmlBody,
        attachments: request.attachments.map(fileToAttach),
    }, request.disposition);
    return request.disposition === 'display' && request.allowOtherSender
        ? { draftEntryId, sendsFrom: session.account }
        : { draftEntryId };
}

// ── Replying ─────────────────────────────────────────────────────────────

const escapeHtml = (text: string): string =>
    text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** The original below the reply, under the header lines Outlook puts there. */
function quoted(message: GmailMessage): string {
    const lines = [
        ['From', header(message.payload, 'from')],
        ['Sent', stamp(message)],
        ['To', header(message.payload, 'to')],
        ['Cc', header(message.payload, 'cc')],
        ['Subject', header(message.payload, 'subject')],
    ].filter(([, value]) => value).map(([name, value]) => `<b>${name}:</b> ${escapeHtml(value)}`);
    const html = bodyHtml(message);
    // Its style sheet comes too, or the original loses its looks.
    const styles = [...elements(html, 'style')].map(({ start, end }) => html.slice(start, end)).join('');
    const original = innerBodyHtml(html) || escapeHtml(bodyText(message)).replace(/\r?\n/g, '<br>');
    return `<br><div style="border:none;border-top:solid #E1E1E1 1.0pt;padding:3.0pt 0 0 0">${lines.join('<br>')}</div><br>`
        + `${styles}<div>${original}</div>`;
}

/** The pictures the original's text shows, to go with it. */
async function quotedPictures(session: GmailSession, message: GmailMessage): Promise<FilePart[]> {
    const html = bodyHtml(message);
    const shown = inlineParts(message).filter(({ contentId }) => html.includes(`cid:${contentId}`));
    return session.map(shown, async ({ part, contentId }) => ({
        fileName: part.filename || contentId,
        mimeType: part.mimeType ?? 'application/octet-stream',
        bytes: await partBytes(session, message.id, part),
        contentId,
    }));
}

async function partBytes(session: GmailSession, messageId: string, part: GmailPart): Promise<Buffer> {
    const data = part.body?.data ?? (part.body?.attachmentId
        ? (await session.get<{ data?: string }>(
            `messages/${messageId}/attachments/${encodeURIComponent(part.body.attachmentId)}`, {}, QUOTA_COST.attachment)).data
        : undefined);
    return Buffer.from(data ?? '', 'base64url');
}

export async function replyOutlookEmail(access: GmailAccess, request: ReplyRequest): Promise<ReplyEmailResult> {
    const session = await openSession(access, request.account, 'standard');
    const { session: source, message } = await fetchEmail(access, {
        entryId: request.email.entryId,
        storeId: request.email.storeId ?? session.account,
    }, 'standard');
    const people = (name: string): string[] => recipientList(rawHeader(message.payload, name), name);
    const addressOf = (entry: string): string => parseRecipient(entry).address.toLowerCase();
    const self = session.account.toLowerCase();
    const seen = new Set<string>();
    const others = (list: string[]): string[] => list.filter(entry => {
        const address = addressOf(entry);
        return address !== self && !seen.has(address) && !!seen.add(address);
    });

    // An answer to one's own email goes to whoever that went to, as in Gmail.
    const author = people('reply-to').length > 0 ? people('reply-to') : people('from');
    const own = author.every(entry => addressOf(entry) === self);
    let to = others(own ? people('to') : request.replyAll ? [...author, ...people('to')] : author);
    if (to.length === 0) to = author;
    const cc = request.replyAll ? others(people('cc')) : [];

    const original = header(message.payload, 'subject');
    const subject = /^\s*re\s*:/i.test(original) ? original : `RE: ${original}`;
    const messageId = header(message.payload, 'message-id');
    const draftEntryId = await dispose(access, session, {
        from: await senderFor(session),
        to: to.map(decodedEntry),
        cc: cc.map(decodedEntry),
        bcc: [],
        subject,
        html: `<html><body>${request.html}${quoted(message)}</body></html>`,
        inline: await quotedPictures(source, message),
        inReplyTo: messageId,
        references: [header(message.payload, 'references'), messageId].filter(Boolean).join(' '),
        // From another mailbox than the email is in, there's no thread of it to be in.
    }, request.disposition, source.account === session.account ? message.threadId : undefined);
    return {
        to: to.map(entry => parseRecipient(entry).address).join(', '),
        subject,
        repliedToSender: senderOf(message).senderEmail,
        draftEntryId,
    };
}

/** A recipient off a header, its name decoded, to be written into another. */
function decodedEntry(entry: string): string {
    const { name, address } = parseRecipient(entry);
    const decoded = header({
        headers: [{
            name: 'name',
            value: name.replace(/\\(.)/g, '$1')
        }]
    }, 'name').replace(/"/g, '');
    return decoded ? `"${decoded}" <${address}>` : address;
}

// ── Drafts ───────────────────────────────────────────────────────────────

/** Every draft's id and its message's, newest first as Gmail lists them. */
async function listDraftIds(session: GmailSession): Promise<{ id: string; messageId: string }[]> {
    const drafts: { id: string; messageId: string }[] = [];
    let pageToken: string | undefined;
    do {
        const page = await session.get<{ drafts?: GmailDraft[]; nextPageToken?: string }>(
            'drafts', { maxResults: 500, pageToken }, QUOTA_COST.list);
        drafts.push(...(page.drafts ?? []).map(d => ({ id: d.id, messageId: d.message?.id ?? '' })));
        pageToken = page.nextPageToken;
    } while (pageToken);
    return drafts;
}

export async function listOutlookDrafts(access: GmailAccess, request: ListDraftsRequest): Promise<ListDraftsResult> {
    const session = await openSession(access, request.account, 'standard');
    const folderPath = (await readFolders(session)).children.find(f => f.rootId === FolderId.Drafts)!.path;
    const ids = await listDraftIds(session);
    const whole = request.previewChars > 0;
    const rows = await session.map(ids.slice(0, request.limit), async ({ id }): Promise<OutlookDraft | null> => {
        let message: GmailMessage | undefined;
        try {
            ({ message } = await session.get<GmailDraft>(
                `drafts/${encodeURIComponent(id)}`, { format: whole ? 'full' : 'metadata' }, whole ? QUOTA_COST.full : QUOTA_COST.metadata));
        } catch (error) {
            // Sent or deleted since it was listed.
            if (error instanceof NotFoundError) return null;
            throw error;
        }
        if (!message) return null;
        const to = recipientsOf(message);
        return {
            entryId: id,
            subject: header(message.payload, 'subject'),
            to: to.names,
            toEmails: to.addresses.split('; ').filter(Boolean),
            bodyPreview: whole ? bodyText(message).trim().slice(0, request.previewChars) : '',
            // Without the parts, what the email says of itself: one with files is mixed.
            hasAttachments: whole ? attachmentNames(message).length > 0 : message.payload?.mimeType === 'multipart/mixed',
            lastModified: stamp(message),
            folderPath,
        };
    });
    const drafts = rows.filter(row => row !== null);
    return {
        account: request.account,
        foldersScanned: [folderPath],
        count: ids.length - (rows.length - drafts.length),
        truncated: ids.length > request.limit,
        drafts,
    };
}

/** Act on each named draft in turn, reporting what fails. An id may be the draft's, or its message's from a listing of Drafts. */
async function eachDraft(
    session: GmailSession, entryIds: readonly string[], act: (draft: {
        id: string;
        messageId: string
    }) => Promise<unknown>,
): Promise<{ done: number; failed: ItemFailure[] }> {
    const drafts = await listDraftIds(session);
    const failed: ItemFailure[] = [];
    let done = 0;
    for (const entryId of entryIds) {
        const draft = drafts.find(d => d.id === entryId || d.messageId === entryId);
        try {
            if (!draft) throw new NotFoundError('email', `not a draft in ${session.account}`);
            await act(draft);
            done++;
        } catch (error) {
            if (isCutOff(error)) throw error;
            failed.push({ entryId, subject: '', error: error instanceof Error ? error.message : String(error) });
        }
    }
    return { done, failed };
}

const sendDraft = (session: GmailSession) => ({ id }: { id: string }): Promise<unknown> =>
    session.post('drafts/send', { id }, QUOTA_COST.send);

export async function sendDrafts(access: GmailAccess, request: EntryIdsRequest): Promise<SendDraftsResult> {
    const session = await openSession(access, request.account, 'scan');
    const { done, failed } = await eachDraft(session, request.entryIds, sendDraft(session));
    return { sent: done, failed };
}

export async function sendAllDrafts(access: GmailAccess, request: AccountRequest): Promise<SendDraftsResult> {
    const session = await openSession(access, request.account, 'scan');
    const ids = (await listDraftIds(session)).map(d => d.id);
    const { done, failed } = await eachDraft(session, ids, sendDraft(session));
    return { sent: done, failed };
}

/** Into Trash, as Outlook puts them in Deleted Items: Gmail's own draft delete is for good. */
export async function deleteOutlookDrafts(access: GmailAccess, request: EntryIdsRequest): Promise<DeleteDraftsResult> {
    const session = await openSession(access, request.account, 'standard');
    const { done, failed } = await eachDraft(session, request.entryIds, ({ messageId }) =>
        session.post(`messages/${messageId}/trash`, undefined, QUOTA_COST.trash, { repeatable: true }));
    return { deleted: done, failed };
}
