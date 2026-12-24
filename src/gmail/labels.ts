// Gmail's labels as Outlook's folders.
//
// Gmail has no folders: a message carries labels, and a label named `A/B` is
// shown inside `A`. Outlook shows those labels as a folder tree, with the ones
// named `INBOX/…` under the Inbox and every other beside it. This builds the same
// tree, so a folder path means the same mail whichever way it is read.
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
    /** The label its mail carries; absent for a folder that is only there to hold others. */
    labelId?: string;
    /** The role it has in Outlook, when it has one. */
    rootId?: number;
    children: GmailFolder[];
}

/** The labels that are folders in Outlook, in the order listed. Gmail's others (Starred, Unread, the tabs) are marks on mail. */
const SYSTEM_FOLDERS: readonly { labelId: string; name: string; rootId: number }[] = [
    { labelId: 'INBOX', name: 'Inbox', rootId: FolderId.Inbox },
    { labelId: 'DRAFT', name: 'Drafts', rootId: FolderId.Drafts },
    { labelId: 'SENT', name: 'Sent Mail', rootId: FolderId.SentMail },
    { labelId: 'SPAM', name: 'Spam', rootId: FolderId.Junk },
    { labelId: 'TRASH', name: 'Trash', rootId: FolderId.DeletedItems },
];

const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();

/** The child of this name: exactly, or ignoring case, as Outlook does. */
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
 * The folder a reference names, found as Outlook's is: each segment a folder in
 * the one before, or for a bare name under a well-known folder, the first by that
 * name up to three levels down. NOT_FOUND when there is none, naming what the
 * last folder reached does hold.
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

/** The Inbox. */
export function inboxOf(top: GmailFolder): GmailFolder {
    return top.children.find(f => f.rootId === FolderId.Inbox)!;
}

/** Whether an email with these labels is in `folder` or one below it. */
export function isUnder(folder: GmailFolder, labelIds: readonly string[]): boolean {
    return (!!folder.labelId && labelIds.includes(folder.labelId)) || folder.children.some(child => isUnder(child, labelIds));
}

/**
 * The one folder an email with these labels counts as being in: Trash and Spam before
 * any other, then the first a walk from the Inbox reaches, as a search reports it.
 * Undefined for mail in none, which is only in All Mail.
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

/** Whether a list of folders, by full path or bare name, names this one. */
export function isNamed(folder: GmailFolder, names: readonly string[]): boolean {
    return names.some(name => same(name, folder.name) || same(name, folder.path));
}
