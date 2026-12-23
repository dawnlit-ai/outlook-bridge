// Changing what is in a Gmail mailbox's folders: filing mail, deleting it, the
// template emails kept in one, and the bounce-backs.
import { InvalidRequestError, NotFoundError } from '../errors';
import { deleteMailResult, FolderId, MAILBOX_ROOT, PROTECTED_MAIL_REASON } from '../mail';
import { bounceReason, DSN_HEADER_MARKERS, failedRecipients } from '../shared/bounceRules';
import { parseRecipient, recipientList } from '../shared/args';
import {
    EMBEDDED_IMAGE_SOURCE,
    MAX_TEMPLATE_HTML,
    TEMPLATE_PREVIEW_CHARS,
    TEMPLATE_SEARCH_DEPTH
} from '../shared/templateLimits';
import { findTemplateMarkers } from '../templateBody';
import type {
    CleanUndeliverableRequest,
    CollectBouncesRequest,
    DeleteEmailsRequest,
    MoveRequest,
    ReadTemplatesRequest,
    SaveTemplateRequest,
    SentGroupsRequest,
} from '../backend';
import type {
    CleanUndeliverableResult,
    DeleteMailOutcome,
    DeleteMailResult,
    ItemFailure,
    MoveEmailsResult,
    SaveTemplateResult,
    SentRecipientGroup,
    TemplateFolderResult,
    UndeliverableEmail,
} from '../types';
import { type GmailAccess, type GmailSession, isCutOff, QUOTA_COST } from './client';
import { composeMessage } from './compose';
import {
    childNamed,
    findFolder,
    folderOf,
    type GmailFolder,
    inboxOf,
    isUnder,
    readFolders,
    searchBelow
} from './labels';
import { bodyHtml, bodyText, type GmailMessage, header, rawHeader, senderOf, stamp } from './message';
import { DAY_MS, fetchAll, getFull, listIds, MESSAGE_ID, openSession } from './read';
import { readSendAs } from './send';

const messageOf = (error: unknown): string => error instanceof Error ? error.message : String(error);

/** An email's labels and the headers named, without its text. */
function getHeaders(session: GmailSession, id: string, headers: readonly string[]): Promise<GmailMessage> {
    if (!MESSAGE_ID.test(id)) throw new InvalidRequestError(`'${id}' is not a Gmail message id.`);
    return session.get<GmailMessage>(`messages/${id}`, {
        format: 'metadata',
        metadataHeaders: headers
    }, QUOTA_COST.metadata);
}

const trash = (session: GmailSession, id: string): Promise<unknown> =>
    session.post(`messages/${id}/trash`, undefined, QUOTA_COST.trash, { repeatable: true });

// ── Labels ───────────────────────────────────────────────────────────────

/** Give a folder the label its mail carries, when it was only there to hold others. */
async function labelFor(session: GmailSession, folder: GmailFolder): Promise<string> {
    if (!folder.labelId) {
        const { id } = await session.post<{ id: string }>('labels', {
            name: folder.labelName, labelListVisibility: 'labelShow', messageListVisibility: 'show',
        }, QUOTA_COST.modify);
        folder.labelId = id;
    }
    return folder.labelId;
}

/** A folder below `parent`, made when it isn't there, with every one on the way to it. */
async function makeFolder(session: GmailSession, parent: GmailFolder, segments: readonly string[]): Promise<{
    folder: GmailFolder;
    created: boolean
}> {
    let folder = parent;
    let created = false;
    for (const name of segments) {
        let child = childNamed(folder, name);
        if (!child) {
            child = {
                name,
                path: `${folder.path}\\${name}`,
                labelName: folder.labelName ? `${folder.labelName}/${name}` : name,
                children: [],
            };
            await labelFor(session, child);
            folder.children.push(child);
            created = true;
        }
        folder = child;
    }
    return { folder, created };
}

// ── Filing ───────────────────────────────────────────────────────────────

/**
 * File emails into a folder: each gains its label and loses that of the folder it
 * was in. Its other labels stay, as an email in two of Outlook's folders stays in
 * the other, and so does its id.
 */
export async function moveOutlookEmails(access: GmailAccess, request: MoveRequest): Promise<MoveEmailsResult> {
    const session = await openSession(access, request.account, 'scan');
    const top = await readFolders(session);
    let folder: GmailFolder;
    let created = false;
    try {
        folder = findFolder(top, request.folder, request.folderLabel);
    } catch (error) {
        if (!request.createIfMissing || !(error instanceof NotFoundError) || request.folder.segments.length === 0) throw error;
        const root = request.folder.rootId === MAILBOX_ROOT ? top : top.children.find(f => f.rootId === request.folder.rootId);
        if (!root || (root !== top && root.rootId !== FolderId.Inbox)) throw error;
        ({ folder, created } = await makeFolder(session, root, request.folder.segments));
    }
    if (folder.rootId === FolderId.SentMail || folder.rootId === FolderId.Drafts) {
        throw new InvalidRequestError(`Gmail doesn't let mail be filed into ${folder.name}.`);
    }
    const labelId = await labelFor(session, folder);

    const failed: ItemFailure[] = [];
    const moved = await session.map(request.entryIds, async entryId => {
        let subject = '';
        try {
            const message = await getHeaders(session, entryId, ['Subject']);
            subject = header(message.payload, 'subject');
            const from = folderOf(top, message.labelIds ?? []);
            if (from === folder) return entryId;
            if (folder.rootId === FolderId.DeletedItems) await trash(session, entryId);
            else {
                // Sent and Drafts are what an email is, not where it was put: Gmail won't take them off.
                const leaves = from?.labelId && from.rootId !== FolderId.SentMail && from.rootId !== FolderId.Drafts;
                await session.post(`messages/${entryId}/modify`, {
                    addLabelIds: [labelId], removeLabelIds: leaves ? [from.labelId] : [],
                }, QUOTA_COST.modify, { repeatable: true });
            }
            return entryId;
        } catch (error) {
            if (isCutOff(error)) throw error;
            failed.push({ entryId, subject, error: messageOf(error) });
            return null;
        }
    });
    const movedEmails = moved.filter(id => id !== null).map(entryId => ({ entryId, newEntryId: entryId }));
    return { folderPath: folder.path, folderCreated: created, moved: movedEmails.length, movedEmails, failed };
}

// ── Deleting ─────────────────────────────────────────────────────────────

/** Into Trash, refusing received and sent mail unless allowed, whatever other label it carries. */
export async function deleteOutlookEmails(access: GmailAccess, request: DeleteEmailsRequest): Promise<DeleteMailResult> {
    const session = await openSession(access, request.account, 'scan');
    const top = await readFolders(session);
    const items = await session.map(request.entryIds, async (entryId): Promise<DeleteMailOutcome> => {
        let subject = '';
        let folderPath = '';
        try {
            const { payload, labelIds = [] } = await getHeaders(session, entryId, ['Subject']);
            subject = header(payload, 'subject');
            folderPath = folderOf(top, labelIds)?.path ?? '';
            const kept = !labelIds.includes('TRASH') && (labelIds.includes('SENT') || isUnder(inboxOf(top), labelIds));
            if (kept && !request.allowProtected) return {
                entryId,
                subject,
                folderPath,
                status: 'refused',
                reason: PROTECTED_MAIL_REASON
            };
            if (request.dryRun) return { entryId, subject, folderPath, status: 'would-delete', reason: '' };
            await trash(session, entryId);
            return { entryId, subject, folderPath, status: 'deleted', reason: '' };
        } catch (error) {
            if (isCutOff(error)) throw error;
            return { entryId, subject, folderPath, status: 'failed', reason: messageOf(error) };
        }
    });
    return deleteMailResult(request.dryRun, items);
}

// ── Templates ────────────────────────────────────────────────────────────

export async function readTemplateEmails(access: GmailAccess, request: ReadTemplatesRequest): Promise<TemplateFolderResult> {
    const session = await openSession(access, request.account, 'standard');
    const top = await readFolders(session);
    const folder = searchBelow(top, request.folder, TEMPLATE_SEARCH_DEPTH);
    if (!folder) return {
        folderFound: false,
        folderPath: '',
        templates: [],
        availableFolders: top.children.map(f => f.name)
    };

    const wanted = request.subject?.trim().toLowerCase();
    const found = (await fetchAll(session, await listIds(session, folder, 0), id => getHeaders(session, id, ['Subject'])))
        .map(({ message }) => message)
        .filter(m => !wanted || header(m.payload, 'subject').toLowerCase() === wanted)
        .sort((a, b) => Number(b.internalDate) - Number(a.internalDate))
        .slice(0, request.limit);
    const templates = (await fetchAll(session, found, m => getFull(session, m.id))).map(({ message }) => {
        const html = bodyHtml(message).replace(new RegExp(EMBEDDED_IMAGE_SOURCE, 'gi'), '').slice(0, MAX_TEMPLATE_HTML);
        const { sections, placeholders } = findTemplateMarkers(html || bodyText(message));
        return {
            entryId: message.id,
            subject: header(message.payload, 'subject'),
            htmlBody: request.includeBody ? html : '',
            bodyPreview: request.includeBody ? '' : bodyText(message).trim().slice(0, TEMPLATE_PREVIEW_CHARS),
            sections,
            placeholders,
            lastModified: stamp(message),
        };
    });
    return { folderFound: true, folderPath: folder.path, templates, availableFolders: [] };
}

/**
 * Who a saved template is from. Gmail files an email added to a mailbox under Sent as
 * well when it's from the mailbox's own address, and as sent mail it would be kept from
 * being deleted when a newer copy takes its place. `.invalid` is no one's, by design.
 */
const TEMPLATE_SENDER = '"Email template" <template@mail.invalid>';

export async function saveTemplateEmail(access: GmailAccess, request: SaveTemplateRequest): Promise<SaveTemplateResult> {
    const session = await openSession(access, request.account, 'standard');
    const top = await readFolders(session);
    const found = searchBelow(top, request.folder, TEMPLATE_SEARCH_DEPTH);
    const { folder, created } = found ? {
        folder: found,
        created: false
    } : await makeFolder(session, top, [request.folder]);
    const raw = composeMessage({
        from: TEMPLATE_SENDER,
        to: [],
        cc: [],
        bcc: [],
        subject: request.subject,
        html: request.htmlBody
    });
    await session.upload('messages', { labelIds: [await labelFor(session, folder)] }, raw, QUOTA_COST.insert);
    return { folderPath: folder.path, folderCreated: created };
}

// ── Signatures ───────────────────────────────────────────────────────────

/** Every signature Gmail has for the mailboxes signed in to, by the address it signs for. */
async function signatures(access: GmailAccess): Promise<Map<string, string>> {
    const all = new Map<string, string>();
    for (const account of await access.accounts()) {
        for (const { sendAsEmail, signature } of await readSendAs(await openSession(access, account, 'quick'))) {
            if (signature?.trim() && !all.has(sendAsEmail)) all.set(sendAsEmail, signature);
        }
    }
    return all;
}

export const listOutlookSignatures = async (access: GmailAccess): Promise<string[]> => [...(await signatures(access)).keys()];

export async function readOutlookSignatureHtml(access: GmailAccess, name: string): Promise<string> {
    const wanted = name.trim().toLowerCase();
    return [...await signatures(access)].find(([address]) => address.toLowerCase() === wanted)?.[1] ?? '';
}

// ── Bounces ──────────────────────────────────────────────────────────────

async function findBounces(session: GmailSession, folder: GmailFolder, daysBack: number): Promise<UndeliverableEmail[]> {
    const ids = await listIds(session, folder, Date.now() - daysBack * DAY_MS);
    const matched = (await fetchAll(session, ids, id => getHeaders(session, id, ['Subject', 'From', 'Content-Type'])))
        .map(({ message }) => {
            const type = rawHeader(message.payload, 'content-type').toLowerCase();
            return {
                id: message.id,
                reason: bounceReason({
                    subject: header(message.payload, 'subject'),
                    ...senderOf(message),
                    isNonDeliveryReport: DSN_HEADER_MARKERS.every(marker => type.includes(marker)),
                }),
            };
        })
        .filter(({ reason }) => reason !== '');
    return (await fetchAll(session, matched, ({ id }) => getFull(session, id))).map(({ item, message }) => ({
        entryId: message.id,
        subject: header(message.payload, 'subject'),
        ...senderOf(message),
        receivedTime: stamp(message),
        matchedReason: item.reason,
        failedRecipients: failedRecipients(bodyText(message), session.account),
    }));
}

export async function cleanUndeliverableEmails(access: GmailAccess, request: CleanUndeliverableRequest): Promise<CleanUndeliverableResult> {
    const session = await openSession(access, request.account, 'scan');
    const matched = await findBounces(session, inboxOf(await readFolders(session)), request.daysBack);
    const failed: ItemFailure[] = [];
    if (!request.dryRun) {
        await session.map(matched, async ({ entryId, subject }) => {
            try {
                await trash(session, entryId);
            } catch (error) {
                if (isCutOff(error)) throw error;
                failed.push({ entryId, subject, error: messageOf(error) });
            }
        });
    }
    return {
        account: request.account,
        scannedDays: request.daysBack,
        dryRun: request.dryRun,
        matchedCount: matched.length,
        deletedCount: request.dryRun ? 0 : matched.length - failed.length,
        matched,
        failed,
    };
}

export async function collectBouncedRecipients(access: GmailAccess, request: CollectBouncesRequest): Promise<string[]> {
    const session = await openSession(access, request.account, 'scan');
    const top = await readFolders(session);
    const roots = request.includeDeletedItems ? [FolderId.Inbox, FolderId.DeletedItems] : [FolderId.Inbox];
    const found = new Set<string>();
    for (const folder of top.children.filter(f => roots.some(id => id === f.rootId))) {
        for (const bounce of await findBounces(session, folder, request.daysBack)) bounce.failedRecipients.forEach(a => found.add(a));
    }
    return [...found];
}

export async function readSentRecipientGroups(access: GmailAccess, request: SentGroupsRequest): Promise<SentRecipientGroup[]> {
    const session = await openSession(access, request.account, 'scan');
    const sent = (await readFolders(session)).children.find(f => f.rootId === FolderId.SentMail)!;
    const ids = await listIds(session, sent, Date.now() - request.daysBack * DAY_MS, request.limit);
    const found = await fetchAll(session, ids, id => getHeaders(session, id, ['Subject', 'To', 'Cc', 'Bcc']));
    return found.map(({ message }) => ({
        entryId: message.id,
        subject: header(message.payload, 'subject'),
        sentOn: stamp(message),
        recipients: [...new Set(['to', 'cc', 'bcc']
            .flatMap(name => recipientList(rawHeader(message.payload, name), name))
            .map(entry => parseRecipient(entry).address.toLowerCase()))],
    })).filter(group => group.recipients.length > 0);
}
