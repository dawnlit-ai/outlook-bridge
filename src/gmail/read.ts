import { hasCode, OutlookError } from '../errors';
import { FolderId, isOutgoingRoot, subjectGlobSource } from '../mail';
import type { RunBudget } from '../runtime';
import {
    FOLDER_DEPTH,
    type ListEmailsRequest,
    type ListFoldersRequest,
    type RawEmail,
    type SearchRequest
} from '../backend';
import type { EmailRef, MailFolder } from '../types';
import { type GmailAccess, GmailSession, QUOTA_COST } from './client';
import { findFolder, folderOf, followRef, type GmailFolder, inboxOf, readFolders } from './labels';
import { attachmentNames, bodyText, type GmailMessage, header, recipientsOf, senderOf, stamp } from './message';

export const DAY_MS = 86_400_000;

/** The most ids Gmail lists at once. */
const PAGE = 500;

// ── Sessions ─────────────────────────────────────────────────────────────

/** A session with one of the signed-in mailboxes, under the address it signed in as. */
export async function openSession(access: GmailAccess, account: string, budget: RunBudget): Promise<GmailSession> {
    const known = (await access.accounts()).find(a => a.toLowerCase() === account.toLowerCase());
    if (!known) throw new OutlookError('ACCOUNT_NOT_FOUND', `'${account}' isn't signed in to Google.`);
    return new GmailSession(known, access, budget);
}

/** A Gmail message id: a 64-bit number in hex. Outlook's are far longer, or a Mac's far shorter. */
export const MESSAGE_ID = /^[0-9a-f]{14,16}$/i;

/**
 * An email in full, and the session that reached it. For an id with no `storeId`, each
 * signed-in mailbox is asked.
 */
export async function fetchEmail(
    access: GmailAccess,
    email: EmailRef,
    budget: RunBudget,
): Promise<{ session: GmailSession; message: GmailMessage }> {
    if (!MESSAGE_ID.test(email.entryId)) {
        throw new OutlookError('INVALID_REQUEST', `'${email.entryId}' is not a Gmail message id. Ids from Outlook don't work here: list the mail again.`);
    }
    const accounts = await access.accounts();
    const named = accounts.filter(a => a.toLowerCase() === email.storeId?.toLowerCase());
    let missed: unknown = new OutlookError('ACCOUNT_NOT_FOUND', 'No mailbox is signed in to Google.');
    for (const account of named.length > 0 ? named : accounts) {
        const session = await openSession(access, account, budget);
        try {
            return { session, message: await getFull(session, email.entryId) };
        } catch (error) {
            if (!hasCode(error, 'NOT_FOUND')) throw error;
            missed = error;
        }
    }
    throw missed;
}

// ── Fetching ─────────────────────────────────────────────────────────────

export function getFull(session: GmailSession, id: string): Promise<GmailMessage> {
    return session.get<GmailMessage>(`messages/${id}`, { format: 'full' }, QUOTA_COST.full);
}

/**
 * What was last read of each email, which never changes under its id. Only for an id just
 * listed, as one that has been deleted is still here.
 */
class AlreadyRead<T> {
    private readonly emails = new Map<string, T>();

    /** Of more than `max`, the one used longest ago is forgotten. */
    constructor(private readonly max: number) {
    }

    get(session: GmailSession, id: string): T | undefined {
        return this.emails.get(this.key(session, id));
    }

    /** What is known of an email, or else what `read` finds. */
    async getOr(session: GmailSession, id: string, read: () => Promise<T>): Promise<T> {
        const key = this.key(session, id);
        const known = this.emails.get(key) ?? await read();
        this.emails.delete(key);
        this.emails.set(key, known);
        if (this.emails.size > this.max) this.emails.delete(this.emails.keys().next().value!);
        return known;
    }

    private key(session: GmailSession, id: string): string {
        return `${session.account.toLowerCase()}/${id}`;
    }
}

/** An email as listings give it. Only the text made from its HTML is kept, a fraction of the size. */
interface WholeEmail {
    subject: string;
    from: { senderName: string; senderEmail: string };
    to: { names: string; addresses: string };
    /** In epoch milliseconds. */
    receivedAt: number;
    receivedTime: string;
    attachmentNames: readonly string[];
    body: string;
}

/** So looking at a folder again costs only its list. */
const wholeEmails = new AlreadyRead<WholeEmail>(2_000);

/** So a search made again, even one that ran out of time, reads only the subjects it hasn't had. */
const subjects = new AlreadyRead<string>(50_000);

function readWhole(session: GmailSession, id: string): Promise<WholeEmail> {
    return wholeEmails.getOr(session, id, async () => {
        const message = await getFull(session, id);
        return {
            subject: header(message.payload, 'subject'),
            from: senderOf(message),
            to: recipientsOf(message),
            receivedAt: Number(message.internalDate),
            receivedTime: stamp(message),
            attachmentNames: attachmentNames(message),
            body: bodyText(message),
        };
    });
}

/** A third of the cost of the whole email. */
async function readSubject(session: GmailSession, id: string): Promise<string> {
    return wholeEmails.get(session, id)?.subject ?? subjects.getOr(session, id, async () => {
        const { payload } = await session.get<GmailMessage>(
            `messages/${id}`, { format: 'metadata', metadataHeaders: 'Subject' }, QUOTA_COST.metadata);
        return header(payload, 'subject');
    });
}

/** The ids of a folder's mail since `cutoff` (0 for all of it), newest first. */
export async function listIds(session: GmailSession, folder: GmailFolder, cutoff: number, limit = Infinity): Promise<string[]> {
    if (!folder.labelId) return [];
    const ids: string[] = [];
    let pageToken: string | undefined;
    do {
        const page = await session.get<{ messages?: { id: string }[]; nextPageToken?: string }>('messages', {
            labelIds: folder.labelId,
            q: cutoff > 0 ? `after:${Math.floor(cutoff / 1000)}` : undefined,
            maxResults: Math.min(PAGE, limit - ids.length),
            // Left out otherwise, even when the label asked for is one of them.
            includeSpamTrash: folder.rootId === FolderId.DeletedItems || folder.rootId === FolderId.Junk || undefined,
            pageToken,
        }, QUOTA_COST.list);
        ids.push(...(page.messages ?? []).map(m => m.id));
        pageToken = page.nextPageToken;
    } while (pageToken && ids.length < limit);
    return ids;
}

/** Fetch each one, leaving out any deleted since it was listed. */
export async function fetchAll<T, M>(
    session: GmailSession,
    items: readonly T[],
    fetchOne: (item: T) => Promise<M>,
): Promise<{ item: T; message: M }[]> {
    const found = await session.map(items, async item => {
        try {
            return { item, message: await fetchOne(item) };
        } catch (error) {
            if (hasCode(error, 'NOT_FOUND')) return null;
            throw error;
        }
    });
    return found.filter(f => f !== null);
}

// ── Operations ───────────────────────────────────────────────────────────

export async function listFolders(access: GmailAccess, request: ListFoldersRequest): Promise<MailFolder[]> {
    const session = await openSession(access, request.account, 'scan');
    const rows: { folder: GmailFolder; depth: number }[] = [];
    const walk = (folders: readonly GmailFolder[], depth: number): void => {
        for (const folder of folders) {
            rows.push({ folder, depth });
            if (depth < FOLDER_DEPTH) walk(folder.children, depth + 1);
        }
    };
    const top = await readFolders(session);
    walk(request.inboxOnly ? [inboxOf(top)] : top.children, 1);
    return session.map(rows, async ({ folder, depth }) => {
        // A label's count isn't in the list of labels: each has to be asked for.
        const { messagesTotal = 0 } = folder.labelId
            ? await session.get<{
                messagesTotal?: number
            }>(`labels/${encodeURIComponent(folder.labelId)}`, {}, QUOTA_COST.labels)
            : {};
        // Gmail can go on saying 0 for a label that has mail, so that is counted here.
        const itemCount = messagesTotal || (await listIds(session, folder, 0, PAGE)).length;
        return { name: folder.name, folderPath: folder.path, itemCount, depth };
    });
}

export async function listEmails(access: GmailAccess, request: ListEmailsRequest): Promise<RawEmail[]> {
    const session = await openSession(access, request.account, 'standard');
    const folder = findFolder(await readFolders(session), request.folder, request.folderLabel);
    const outgoing = isOutgoingRoot(request.folder.rootId);
    const ids = await listIds(session, folder, Date.now() - request.daysBack * DAY_MS, request.limit);
    const found = await fetchAll(session, ids, id => readWhole(session, id));
    return found.map(({ item: id, message: email }) => ({
        entryId: id,
        storeId: session.account,
        folderPath: folder.path,
        subject: email.subject,
        // Outgoing mail reports who it went TO; "from" is always the mailbox itself.
        senderName: outgoing ? email.to.names : email.from.senderName,
        senderEmail: outgoing ? email.to.addresses : email.from.senderEmail,
        receivedTime: email.receivedTime,
        attachmentNames: [...email.attachmentNames],
        body: request.includeBody ? email.body : '',
    }));
}

/**
 * Gmail's own search matches whole words, where `*alert*` matches part of one, and would
 * leave mail out without saying so. So it is asked only for the date, and every other
 * test is made here.
 */
export async function searchInbox(access: GmailAccess, request: SearchRequest): Promise<RawEmail[]> {
    const session = await openSession(access, request.account, 'scan');
    const cutoff = Date.now() - request.daysBack * DAY_MS;

    // A named folder doesn't bring those above or below it.
    const top = await readFolders(session);
    const named = request.includeFolders.map(ref => followRef(top, ref).folder);
    const folders: GmailFolder[] = [];
    const walk = (folder: GmailFolder): void => {
        if (named.length === 0 || named.includes(folder)) folders.push(folder);
        folder.children.forEach(walk);
    };
    walk(inboxOf(top));

    // An email with two labels is in two folders: the first one walked has it.
    const walkedIn = new Map<string, GmailFolder>();
    const listed = await session.map(folders, folder => listIds(session, folder, cutoff));
    listed.forEach((ids, i) => ids.forEach(id => {
        if (!walkedIn.has(id)) walkedIn.set(id, folders[i]);
    }));

    let ids = [...walkedIn.keys()];
    if (request.subjectLike) {
        const like = new RegExp(subjectGlobSource(request.subjectLike), 'i');
        const read = await fetchAll(session, ids, id => readSubject(session, id));
        ids = read.filter(({ message: subject }) => subject !== '' && like.test(subject)).map(({ item }) => item);
    }

    const matches: RawEmail[] = [];
    for (const { item: id, message: email } of await fetchAll(session, ids, id => readWhole(session, id))) {
        if (email.receivedAt < cutoff) continue;
        matches.push({
            entryId: id,
            storeId: session.account,
            folderPath: walkedIn.get(id)!.path,
            subject: email.subject,
            ...email.from,
            receivedTime: email.receivedTime,
            attachmentNames: [...email.attachmentNames],
            body: request.includeBody ? email.body : '',
        });
    }
    return matches;
}

export async function readEmail(access: GmailAccess, email: EmailRef): Promise<RawEmail> {
    const { session, message } = await fetchEmail(access, email, 'quick');
    return {
        entryId: message.id,
        storeId: session.account,
        // '' for mail that is only in All Mail.
        folderPath: folderOf(await readFolders(session), message.labelIds ?? [])?.path ?? '',
        subject: header(message.payload, 'subject'),
        ...senderOf(message),
        receivedTime: stamp(message),
        attachmentNames: attachmentNames(message),
        body: bodyText(message),
    };
}
