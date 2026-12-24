// Gmail's labels as the folders Outlook shows them as: one named `A/B` is inside `A`, and
// those named `INBOX/…` are under the Inbox, with every other beside it.
import { OutlookError } from '../errors';
import { FolderId, MAILBOX_ROOT } from '../mail';
import type { MailFolderRef } from '../backend';
import { type GmailSession, QUOTA_COST } from './client';

interface GmailLabel {
    id: string;
    name: string;
    type?: 'system' | 'user';
}

export interface GmailFolder {
    name: string;
    /** `\\me@example.com\Inbox\Invoices`, as Outlook writes it. */
    path: string;
    /** Its label's name, `INBOX/Invoices`; '' for the top of the mailbox. */
    labelName: string;
    /** Absent for a folder that is only there to hold others. */
    labelId?: string;
    /** The role it has in Outlook, when it has one. */
    rootId?: number;
    children: GmailFolder[];
}

/** In the order listed. Gmail's other labels (Starred, Unread, the tabs) are marks on mail. */
const SYSTEM_FOLDERS: readonly { labelId: string; name: string; rootId: number }[] = [
    { labelId: 'INBOX', name: 'Inbox', rootId: FolderId.Inbox },
    { labelId: 'DRAFT', name: 'Drafts', rootId: FolderId.Drafts },
    { labelId: 'SENT', name: 'Sent Mail', rootId: FolderId.SentMail },
    { labelId: 'SPAM', name: 'Spam', rootId: FolderId.Junk },
    { labelId: 'TRASH', name: 'Trash', rootId: FolderId.DeletedItems },
];

const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();

/** Exactly, or else ignoring case, as Outlook does. */
export function childNamed(parent: GmailFolder, name: string): GmailFolder | undefined {
    return parent.children.find(f => f.name === name) ?? parent.children.find(f => same(f.name, name));
}

/** The mailbox's folders, below a root that stands for the top of it. */
export async function readFolders(session: GmailSession): Promise<GmailFolder> {
    const { labels = [] } = await session.get<{ labels?: GmailLabel[] }>('labels', {}, QUOTA_COST.labels);
    return folderTree(session.account, labels);
}

export function folderTree(account: string, labels: readonly GmailLabel[]): GmailFolder {
    const top: GmailFolder = {
        name: account,
        path: `\\\\${account}`,
        rootId: MAILBOX_ROOT,
        labelName: '',
        children: []
    };
    const add = (parent: GmailFolder, name: string): GmailFolder => {
        const folder: GmailFolder = {
            name,
            path: `${parent.path}\\${name}`,
            labelName: parent.labelName ? `${parent.labelName}/${name}` : name,
            children: [],
        };
        parent.children.push(folder);
        return folder;
    };
    for (const { labelId, name, rootId } of SYSTEM_FOLDERS) Object.assign(add(top, name), {
        labelId,
        rootId,
        labelName: labelId
    });
    const named = labels
        .filter(label => label.type !== 'system')
        .sort((a, b) => a.name.localeCompare(b.name));
    for (const { id, name } of named) {
        let folder = top;
        // `A/B` with no `A` of its own still sits in one.
        for (const segment of name.split('/').map(s => s.trim()).filter(Boolean)) {
            folder = childNamed(folder, segment) ?? add(folder, segment);
        }
        if (folder !== top) folder.labelId ??= id;
    }
    return top;
}

/** The first folder of this name within `depth` levels below `parent`. */
export function searchBelow(parent: GmailFolder, name: string, depth: number): GmailFolder | undefined {
    const child = childNamed(parent, name);
    if (child || depth <= 1) return child;
    for (const folder of parent.children) {
        const found = searchBelow(folder, name, depth - 1);
        if (found) return found;
    }
    return undefined;
}

/**
 * Found as Outlook's is: each segment in the one before, or a bare name up to three
 * levels below a well-known folder. NOT_FOUND names what the last folder reached does
 * hold.
 */
export function findFolder(top: GmailFolder, ref: MailFolderRef, label: string): GmailFolder {
    const root = ref.rootId === MAILBOX_ROOT ? top : top.children.find(f => f.rootId === ref.rootId);
    let reached = root ?? top;
    let folder = root;
    for (const segment of ref.segments) {
        folder = folder && childNamed(folder, segment);
        if (!folder) break;
        reached = folder;
    }
    if (!folder && root && root !== top && ref.segments.length === 1) folder = searchBelow(root, ref.segments[0], 3);
    if (!folder || folder === top) {
        const names = reached.children.map(f => f.name).join(', ') || '(none)';
        throw new OutlookError('NOT_FOUND', `Folder '${label}' not found in ${top.name}. Folders under '${reached.name}': ${names}`, { kind: 'folder' });
    }
    return folder;
}

export function inboxOf(top: GmailFolder): GmailFolder {
    return top.children.find(f => f.rootId === FolderId.Inbox)!;
}

/**
 * The one folder an email counts as being in: Trash and Spam before any other, then the
 * first a walk from the Inbox reaches. Undefined for mail that is only in All Mail.
 */
export function folderOf(top: GmailFolder, labelIds: readonly string[]): GmailFolder | undefined {
    const first = (folder: GmailFolder): GmailFolder | undefined => {
        if (folder.labelId && labelIds.includes(folder.labelId)) return folder;
        for (const child of folder.children) {
            const found = first(child);
            if (found) return found;
        }
        return undefined;
    };
    const rank = ({ rootId }: GmailFolder): number => {
        if (rootId === FolderId.DeletedItems || rootId === FolderId.Junk) return 0;
        if (rootId === FolderId.Inbox) return 1;
        return rootId === undefined ? 2 : 3;
    };
    for (const folder of [...top.children].sort((a, b) => rank(a) - rank(b))) {
        const found = first(folder);
        if (found) return found;
    }
    return undefined;
}

export function isNamed(folder: GmailFolder, names: readonly string[]): boolean {
    return names.some(name => same(name, folder.name) || same(name, folder.path));
}
