// The public operations, once for every kind of mailbox. Each checks its arguments,
// applies its defaults, does the work that is the same everywhere, and hands a backend
// the finished request.
import fs from 'fs';
import path from 'path';
import { windowsBackend } from './windows';
import { macBackend } from './mac';
import { gmailBackend } from './gmail';
import { createGmailSignIn, type GmailOptions, type GmailSignIn } from './gmail/signIn';
import type { Backend, MailFolderRef, RawDraft, RawEmail } from './backend';
import {
    choice,
    count,
    emailRef,
    entryIdList,
    flag,
    nameList,
    optionalContent,
    optionalText,
    optionsObject,
    recipientList,
    requiredContent,
    requiredText,
    requireObject,
    stringRecord,
    textList,
} from './shared/args';
import { composeHtml, readSignature, type ReplyContent } from './shared/replyBody';
import { bestMatch, daysBackFor, requireDescribed, subjectPrefilter } from './shared/locate';
import { buildBounceReport } from './shared/bounceReport';
import { FolderId, folderOption, MAILBOX_ROOT, splitQuotedOriginal } from './mail';
import { OutlookError, unsupportedPlatform } from './errors';
import {
    attachmentDestination,
    type BridgeOptions,
    DEFAULT_CONFIG,
    mergeOptions,
    type ResolvedConfig,
    withConfig,
} from './runtime';
import type { ComposeAs, ComposeParams, Email, OutlookBridge, OutlookDraft } from './types';

const DEFAULTS = {
    daysBack: 60,
    emailsLimit: 50,
    bounceDaysBack: 30,
    sentGroupsLimit: 3000,
} as const;

const MAX_DAYS = 3650;

/** The first is the default, as it sends nothing. */
const COMPOSE_AS: readonly [ComposeAs, ...ComposeAs[]] = ['window', 'draft', 'send'];

/** An attachment with no name is left out, as it can't be asked for by one. */
function toEmail(raw: RawEmail): Email {
    return {
        ...raw,
        attachmentNames: raw.attachmentNames.filter(name => name.trim() !== ''),
        ...splitQuotedOriginal(raw.body),
    };
}

/** For sorting: a backend answers folder by folder. The stamps sort as text. */
const newestFirst = (a: RawEmail, b: RawEmail): number => b.receivedTime.localeCompare(a.receivedTime);

function toDraft(raw: RawDraft): OutlookDraft {
    return { ...raw, ...splitQuotedOriginal(raw.body) };
}

/** The folders a search is kept to, named as any other folder is. */
function searchFolders(value: unknown): MailFolderRef[] {
    return textList(value, 'includeFolders').map(folder => {
        const { ref, label } = folderOption(folder);
        if (ref.rootId !== FolderId.Inbox && ref.rootId !== MAILBOX_ROOT) {
            throw new OutlookError('INVALID_REQUEST', `searchInbox looks only in the Inbox and the folders under it, not in '${label}': use listEmails for that one.`);
        }
        return ref;
    });
}

/** Made absolute because Outlook resolves a relative path against its own directory. */
function attachmentFiles(value: unknown): string[] {
    return textList(value, 'attachments').map(file => {
        const absolute = path.resolve(file);
        let isFile = false;
        try {
            isFile = fs.statSync(absolute).isFile();
        } catch {
            // Reported below.
        }
        if (!isFile) throw new OutlookError('NOT_FOUND', `Attachment file '${absolute}' does not exist.`, { kind: 'file' });
        return absolute;
    });
}

/** A new email may be blank, for a person to write in its window; a reply may not. */
function composeContent(account: string, params: Partial<ComposeParams>, kind: 'reply' | 'email'): ReplyContent {
    const htmlBody = optionalContent(params.htmlBody, 'htmlBody');
    const signatureName = optionalText(params.signatureName, 'signatureName');
    const blank = !htmlBody?.trim();
    if (params.template) {
        if (!blank) throw new OutlookError('INVALID_REQUEST', 'Give either htmlBody or a template, not both.');
        const t = requireObject(params.template, 'template');
        const template = {
            subject: requiredText(t.subject, 'template.subject'),
            section: optionalText(t.section, 'template.section'),
            placeholders: stringRecord(t.placeholders, 'template.placeholders'),
        };
        return { account, htmlBody: '', template, signatureName };
    }
    if (htmlBody === undefined || (blank && kind === 'reply')) {
        throw new OutlookError('INVALID_REQUEST', `${kind === 'reply' ? 'A reply' : 'An email'} needs either htmlBody or a template.`);
    }
    return { account, htmlBody, signatureName };
}

type Operations = Omit<OutlookBridge, 'withOptions'>;

/**
 * With no backend, on a platform without Outlook, every operation rejects with
 * UNSUPPORTED_PLATFORM before looking at its arguments.
 */
export function createOperations(backendOrNull: Backend | null): Operations {
    const backend = (): Backend => {
        if (!backendOrNull) throw unsupportedPlatform();
        return backendOrNull;
    };

    return {
        async getAccounts() {
            return backend().getAccounts();
        },

        async listEmails(emailAccount, options) {
            const platform = backend();
            const o = optionsObject(options);
            const { ref, label } = folderOption(optionalText(o.folder, 'folder'));
            const emails = await platform.listEmails({
                account: requiredText(emailAccount, 'emailAccount'),
                folder: ref,
                folderLabel: label,
                daysBack: count(o.daysBack, 'daysBack', DEFAULTS.daysBack, 1, MAX_DAYS),
                limit: count(o.limit, 'limit', DEFAULTS.emailsLimit, 1, 100_000),
                includeBody: flag(o.includeBody, 'includeBody', true),
            });
            return emails.map(toEmail);
        },

        async searchInbox(emailAccount, options) {
            const platform = backend();
            const o = optionsObject(options);
            const matches = await platform.searchInbox({
                account: requiredText(emailAccount, 'emailAccount'),
                daysBack: count(o.daysBack, 'daysBack', DEFAULTS.daysBack, 1, MAX_DAYS),
                subjectLike: optionalText(o.subjectLike, 'subjectLike'),
                includeFolders: searchFolders(o.includeFolders),
                includeBody: flag(o.includeBody, 'includeBody', true),
            });
            return matches.sort(newestFirst).map(toEmail);
        },

        async readEmail(email) {
            const platform = backend();
            return toEmail(await platform.readEmail(emailRef(email)));
        },

        async readSelectedEmail() {
            return toEmail(await backend().readSelectedEmail());
        },

        async openEmail(email) {
            const platform = backend();
            await platform.openEmail(emailRef(email));
        },

        async locateEmail(emailAccount, description) {
            const platform = backend();
            const account = requiredText(emailAccount, 'emailAccount');
            const d = requireObject(description, 'description');
            const wanted = {
                subject: optionalText(d.subject, 'subject'),
                sender: optionalText(d.sender, 'sender'),
                receivedTime: optionalText(d.receivedTime, 'receivedTime'),
            };
            requireDescribed(wanted);
            const matches = await platform.searchInbox({
                account,
                daysBack: Math.min(MAX_DAYS, daysBackFor(wanted.receivedTime, DEFAULTS.daysBack)),
                subjectLike: subjectPrefilter(wanted.subject),
                includeFolders: [],
                // A match is judged without the text, the heavy part of a scan.
                includeBody: false,
            });
            const found = bestMatch(wanted, matches.sort(newestFirst));
            return found && toEmail(found);
        },

        async sendEmail(emailAccount, params) {
            const platform = backend();
            const account = requiredText(emailAccount, 'emailAccount');
            const p = requireObject(params, 'params');
            const content = composeContent(account, p, 'email');
            const request = {
                account,
                to: recipientList(p.to, 'to'),
                cc: recipientList(p.cc, 'cc'),
                bcc: recipientList(p.bcc, 'bcc'),
                subject: requiredContent(p.subject, 'subject'),
                attachments: attachmentFiles(p.attachments),
                as: choice(p.as, 'as', COMPOSE_AS),
                allowOtherSender: flag(p.allowOtherSender, 'allowOtherSender', false),
            };
            if (request.as === 'send' && request.to.length + request.cc.length + request.bcc.length === 0) {
                throw new OutlookError('INVALID_REQUEST', 'An email sent immediately needs at least one recipient.');
            }
            return platform.sendEmail({ ...request, htmlBody: await composeHtml(content, platform, 'email') });
        },

        async replyToEmail(emailAccount, email, params) {
            const platform = backend();
            const account = requiredText(emailAccount, 'emailAccount');
            const p = requireObject(params, 'params');
            const content = composeContent(account, p, 'reply');
            const request = {
                account,
                email: emailRef(email),
                replyAll: flag(p.replyAll, 'replyAll', false),
                as: choice(p.as, 'as', COMPOSE_AS),
            };
            return platform.replyToEmail({ ...request, html: await composeHtml(content, platform, 'reply') });
        },

        async listFolders(emailAccount, options) {
            const platform = backend();
            return platform.listFolders({
                account: requiredText(emailAccount, 'emailAccount'),
                inboxOnly: flag(optionsObject(options).inboxOnly, 'inboxOnly', false),
            });
        },

        async moveEmails(emailAccount, entryIds, folder, options) {
            const platform = backend();
            const account = requiredText(emailAccount, 'emailAccount');
            const ids = entryIdList(entryIds);
            const { ref, label } = folderOption(requiredText(folder, 'folder'));
            const createIfMissing = flag(optionsObject(options).createIfMissing, 'createIfMissing', false);
            if (ids.length === 0) return { folderPath: '', folderCreated: false, movedEmails: [], failed: [] };
            return platform.moveEmails({
                account,
                entryIds: ids,
                folder: ref,
                folderLabel: label,
                createIfMissing,
            });
        },

        async deleteEmails(emailAccount, entryIds, options) {
            const platform = backend();
            const account = requiredText(emailAccount, 'emailAccount');
            const ids = entryIdList(entryIds);
            const dryRun = flag(optionsObject(options).dryRun, 'dryRun', false);
            if (ids.length === 0) return { emails: [], failed: [] };
            return platform.deleteEmails({ account, entryIds: ids, dryRun });
        },

        async listDrafts(emailAccount, options) {
            const platform = backend();
            const drafts = await platform.listDrafts({
                account: requiredText(emailAccount, 'emailAccount'),
                includeBody: flag(optionsObject(options).includeBody, 'includeBody', true),
            });
            return drafts.map(toDraft);
        },

        async sendDrafts(emailAccount, entryIds) {
            const platform = backend();
            const account = requiredText(emailAccount, 'emailAccount');
            const ids = entryIdList(entryIds);
            if (ids.length === 0) return { sent: 0, failed: [] };
            return platform.sendDrafts({ account, entryIds: ids });
        },

        async deleteDrafts(emailAccount, entryIds) {
            const platform = backend();
            const account = requiredText(emailAccount, 'emailAccount');
            const ids = entryIdList(entryIds);
            if (ids.length === 0) return { deleted: 0, failed: [] };
            return platform.deleteDrafts({ account, entryIds: ids });
        },

        async saveEmailAttachments(email, fileNames, options) {
            const platform = backend();
            const target = emailRef(email);
            const names = nameList(fileNames, 'fileNames');
            const destDir = optionalText(optionsObject(options).destDir, 'destDir');
            if (names.length === 0) return [];
            const destination = attachmentDestination(destDir === undefined ? undefined : path.resolve(destDir));
            try {
                return await platform.saveEmailAttachments({
                    email: target,
                    fileNames: names,
                    destDir: destination.dir
                });
            } catch (error) {
                destination.discardIfUnused();
                throw error;
            }
        },

        async listBounces(emailAccount, options) {
            const platform = backend();
            const o = optionsObject(options);
            return platform.listBounces({
                account: requiredText(emailAccount, 'emailAccount'),
                daysBack: count(o.daysBack, 'daysBack', DEFAULTS.bounceDaysBack, 1, MAX_DAYS),
                includeDeletedItems: false,
            });
        },

        async readBounceReport(emailAccount, options) {
            const platform = backend();
            const account = requiredText(emailAccount, 'emailAccount');
            const daysBack = count(optionsObject(options).daysBack, 'daysBack', DEFAULTS.bounceDaysBack, 1, MAX_DAYS);
            const bounces = await platform.listBounces({ account, daysBack, includeDeletedItems: true });
            const sent = await platform.readSentRecipientGroups({ account, daysBack, limit: DEFAULTS.sentGroupsLimit });
            return buildBounceReport(bounces, sent);
        },

        async listSignatures() {
            return backend().listSignatures();
        },

        async readSignatureHtml(name) {
            const platform = backend();
            return readSignature(platform, requiredText(name, 'name'));
        },

        async listTemplates(emailAccount, subject) {
            const platform = backend();
            return platform.listTemplates({
                account: requiredText(emailAccount, 'emailAccount'),
                subject: optionalText(subject, 'subject'),
            });
        },

        async saveTemplate(emailAccount, template) {
            const platform = backend();
            const account = requiredText(emailAccount, 'emailAccount');
            const t = requireObject(template, 'template');
            return platform.saveTemplate({
                account,
                subject: requiredText(t.subject, 'subject'),
                htmlBody: requiredContent(t.htmlBody, 'htmlBody'),
            });
        },
    };
}

// ── Bridges ──────────────────────────────────────────────────────────────

type AnyOperation = (...args: unknown[]) => Promise<unknown>;

/** A bridge over `backend` whose every call runs with `config` in force (see `withConfig`). */
export function createBridge(backend: Backend | null, config: ResolvedConfig): OutlookBridge {
    const operations = Object.entries(createOperations(backend) as unknown as Record<string, AnyOperation>)
        .map(([name, operation]) => [name, (...args: unknown[]) => withConfig(config, () => operation(...args))]);
    return {
        ...Object.fromEntries(operations) as Operations,
        withOptions: options => createBridge(backend, mergeOptions(config, options)),
    };
}

function platformBackend(): Backend | null {
    switch (process.platform) {
        case 'win32':
            return windowsBackend;
        case 'darwin':
            return macBackend;
        default:
            return null;
    }
}

/** A bridge to the Outlook on this machine, with settings of its own. */
export function createOutlookBridge(options: BridgeOptions = {}): OutlookBridge {
    return createBridge(platformBackend(), mergeOptions(DEFAULT_CONFIG, options));
}

/** A bridge to Gmail mailboxes, and signing in to them and out. */
export interface GmailBridge extends OutlookBridge, GmailSignIn {
    withOptions(options: BridgeOptions): GmailBridge;
}

/**
 * A bridge to Gmail mailboxes through Google's API: the same operations, on any platform,
 * with no Outlook. Labels stand in for folders, and what Outlook opens in a window opens
 * in the browser. `readSelectedEmail` rejects as NOT_IMPLEMENTED.
 */
export function createGmailBridge(options: GmailOptions): GmailBridge {
    const { access, ...signIn } = createGmailSignIn(options);
    const withSignIn = (bridge: OutlookBridge): GmailBridge =>
        ({ ...bridge, ...signIn, withOptions: changed => withSignIn(bridge.withOptions(changed)) });
    return withSignIn(createBridge(gmailBackend(access), mergeOptions(DEFAULT_CONFIG, options)));
}
