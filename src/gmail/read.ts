// Reading a Gmail mailbox: one folder, one email, or the whole Inbox tree.
import { hasCode, OutlookError } from '../errors';
import { FolderId, isOutgoingRoot, REPLY_PREFIX, subjectGlobSource } from '../mail';
import type { RunBudget } from '../runtime';
import type { ListEmailsRequest, ListFoldersRequest, RawEmail, SearchRequest } from '../backend';
import type { EmailLocator, InboxFolderInfo } from '../types';
import { type GmailAccess, GmailSession, QUOTA_COST } from './client';
import { findFolder, folderOf, type GmailFolder, inboxOf, isNamed, readFolders } from './labels';
import { attachmentNames, bodyText, type GmailMessage, header, recipientsOf, senderOf, stamp } from './message';

export const DAY_MS = 86_400_000;

/** The most ids Gmail lists at once. */
const PAGE = 500;

// ── Sessions ─────────────────────────────────────────────────────────────

/** A session with one of the signed-in mailboxes, under the address it signed in as. */
export async function openSession(access: GmailAccess, account: string, budget: RunBudget): Promise<GmailSession> {
    const known = (await access.accounts()).find(a => a.toLowerCase() === account.toLowerCase());
    if (!known) throw new OutlookError('ACCOUNT_NOT_FOUND', `'${account}' isn't signed in to Google.`, { account });
    return new GmailSession(known, access, budget);
}

/** A Gmail message id: a 64-bit number in hex. Outlook's are far longer, or a Mac's far shorter. */
export const MESSAGE_ID = /^[0-9a-f]{14,16}$/i;

/**
 * An email in full, and the session that reached it. A row's `storeId` is its
 * mailbox's address; for an id on its own, each signed-in mailbox is asked.
 */
export async function fetchEmail(
    access: GmailAccess,
    email: EmailLocator,
    budget: RunBudget,
): Promise<{ session: GmailSession; message: GmailMessage }> {
    if (!MESSAGE_ID.test(email.entryId)) {
        throw new OutlookError('INVALID_REQUEST', `'${email.entryId}' is not a Gmail message id. Ids from Outlook don't work here: list the mail again.`);
    }
    const accounts = await access.accounts();
    const named = accounts.filter(a => a.toLowerCase() === email.storeId?.toLowerCase());
    let missed: unknown = new OutlookError('ACCOUNT_NOT_FOUND', 'No mailbox is signed in to Google.', { account: email.storeId ?? '' });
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
 * What was last read of each email, by mailbox and id. What an email says never changes
 * under its id, so what is known of one isn't asked for again. Never used to find an
 * email by its id alone: one that has been deleted is still here.
 */
class AlreadyRead<T> {
    private readonly emails = new Map<string, T>();

    /** Of more than `max`, the one used longest ago is forgotten. */
    constructor(private readonly max: number) {
    }

    get(session: GmailSession, id: string): T | undefined {
        return this.emails.get(this.key(session, id));
    }

    /** What is known of an email, or else what `read` finds, known from then on. */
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

/** An email as listings give it. Of its HTML, only the text made from it is kept: a fraction of the size. */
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

/** So a folder looked at again and again, as one being watched is, costs only its list. */
const wholeEmails = new AlreadyRead<WholeEmail>(2_000);

/** So a search made again reads only the subjects it hasn't had, as does one that ran out of time. */
const subjects = new AlreadyRead<string>(50_000);

/** An email just listed, in full. */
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

/** The subject of an email just listed, at a third of the cost of all of it. */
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

/** The folders under the Inbox, or from the top of the mailbox, depth-first. */
export async function listInboxFolders(access: GmailAccess, request: ListFoldersRequest): Promise<InboxFolderInfo[]> {
    const session = await openSession(access, request.account, 'standard');
    const top = await readFolders(session);
    const rows: { folder: GmailFolder; depth: number }[] = [];
    const walk = (parent: GmailFolder, depth: number): void => {
        for (const folder of parent.children) {
            rows.push({ folder, depth });
            if (depth < request.maxDepth) walk(folder, depth + 1);
        }
    };
    walk(request.from === 'mailbox' ? top : inboxOf(top), 1);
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

/** Recent mail from the Inbox root or one folder, newest first. */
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
        body: email.body.slice(0, request.previewChars),
    }));
}

/**
 * Walk every folder under the Inbox for the mail matching the request.
 *
 * Gmail's own search could narrow this to fewer emails, but it matches whole
 * words where `*alert*` matches part of one, and has its own idea of what counts
 * as an attachment. It would leave mail out without saying so, so it's asked only
 * for the date, and every other test is made here.
 */
export async function searchInboxByFilter(access: GmailAccess, request: SearchRequest): Promise<RawEmail[]> {
    const session = await openSession(access, request.account, 'scan');
    const cutoff = Date.now() - request.daysBack * DAY_MS;

    // An excluded folder takes its subtree with it; an included one brings only
    // itself, so the walk passes through the folders above it without reading them.
    const folders: GmailFolder[] = [];
    const walk = (folder: GmailFolder): void => {
        if (request.includeFolders.length === 0 || isNamed(folder, request.includeFolders)) folders.push(folder);
        folder.children.filter(child => !isNamed(child, request.excludeFolders)).forEach(walk);
    };
    walk(inboxOf(await readFolders(session)));

    // An email with two labels is in two folders: the first one walked has it.
    const walkedIn = new Map<string, GmailFolder>();
    const listed = await session.map(folders, folder => listIds(session, folder, cutoff));
    listed.forEach((ids, i) => ids.forEach(id => {
        if (!walkedIn.has(id)) walkedIn.set(id, folders[i]);
    }));

    const matchesSubject = subjectTest(request);
    let ids = [...walkedIn.keys()];
    if (matchesSubject) {
        const read = await fetchAll(session, ids, id => readSubject(session, id));
        ids = read.filter(({ message: subject }) => matchesSubject(subject)).map(({ item }) => item);
    }

    const matches: RawEmail[] = [];
    for (const { item: id, message: email } of await fetchAll(session, ids, id => readWhole(session, id))) {
        if (email.receivedAt < cutoff) continue;
        if (request.requireAttachment && email.attachmentNames.length === 0) continue;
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

/** The request's tests on a subject as one, or null when it has none. */
function subjectTest(request: SearchRequest): ((subject: string) => boolean) | null {
    const { subjectLike, subjectPattern, excludeReplies } = request;
    if (!subjectLike && !subjectPattern && !excludeReplies) return null;
    const like = subjectLike ? new RegExp(subjectGlobSource(subjectLike), 'i') : null;
    // Case never counts, whatever the caller's flags; u and v decide how the pattern parses.
    const pattern = subjectPattern
        ? new RegExp(subjectPattern.source, 'i' + subjectPattern.flags.replace(/[^uv]/g, ''))
        : null;
    return subject => subject !== ''
        && (!like || like.test(subject))
        && (!pattern || pattern.test(subject))
        && !(excludeReplies && REPLY_PREFIX.test(subject));
}

/** One email read whole, by id. */
export async function readEmailBody(access: GmailAccess, email: EmailLocator): Promise<RawEmail> {
    const { session, message } = await fetchEmail(access, email, 'quick');
    return {
        entryId: message.id,
        storeId: session.account,
        // Mail in no folder is only in All Mail, which is none of Outlook's.
        folderPath: folderOf(await readFolders(session), message.labelIds ?? [])?.path ?? '',
        subject: header(message.payload, 'subject'),
        ...senderOf(message),
        receivedTime: stamp(message),
        attachmentNames: attachmentNames(message),
        body: bodyText(message),
    };
}
