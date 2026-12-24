// The public operations, once for every kind of mailbox. Each checks its arguments,
// applies its defaults, does the work that is the same everywhere, and hands a backend
// the finished request.
import fs from 'fs';
import path from 'path';
import { windowsBackend } from './windows';
import { macBackend } from './mac';
import { gmailBackend } from './gmail';
import { createGmailSignIn, type GmailOptions, type GmailSignIn } from './gmail/signIn';
import type { Backend, RawDraft, RawEmail } from './backend';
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
import {
    composeEmailHtml,
    composeReplyHtml,
    placeSignature,
    type ReplyContent,
    resolveSignatureHtml,
} from './shared/replyBody';
import { accountSearchOrder, bestMatch, daysBackFor, requireDescribed, subjectPrefilter } from './shared/locate';
import { buildBounceReport } from './shared/bounceReport';
import { folderOption, splitQuotedOriginal } from './mail';
import { hasCode, OutlookError, unsupportedPlatform } from './errors';
import {
    attachmentDestination,
    type BridgeOptions,
    DEFAULT_CONFIG,
    mergeOptions,
    type ResolvedConfig,
    withConfig,
} from './runtime';
import type { ComposeAs, ComposeParams, OutlookBridge } from './types';

const DEFAULTS = {
    daysBack: 60,
    emailsLimit: 50,
    bounceDaysBack: 30,
    sentGroupsLimit: 3000,
    templateFolder: 'Templates',
    templatesLimit: 20,
} as const;

const MAX_DAYS = 3650;

/** The first is the default, as it sends nothing. */
const COMPOSE_AS: readonly [ComposeAs, ...ComposeAs[]] = ['window', 'draft', 'send'];

function splitText<T extends RawEmail | RawDraft>(raw: T): T & { quoted: string } {
    return { ...raw, ...splitQuotedOriginal(raw.body) };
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

function composeContent(account: string, params: Partial<ComposeParams>): ReplyContent {
    return {
        account,
        htmlBody: optionalContent(params.htmlBody, 'htmlBody'),
        templateSubject: optionalText(params.templateSubject, 'templateSubject'),
        templateFolder: optionalText(params.templateFolder, 'templateFolder') ?? DEFAULTS.templateFolder,
        templateSection: optionalText(params.templateSection, 'templateSection'),
        templatePlaceholders: stringRecord(params.templatePlaceholders, 'templatePlaceholders'),
        signatureName: optionalText(params.signatureName, 'signatureName'),
    };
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
            return emails.map(splitText);
        },

        async searchInbox(emailAccount, options) {
            const platform = backend();
            const o = optionsObject(options);
            const matches = await platform.searchInbox({
                account: requiredText(emailAccount, 'emailAccount'),
                daysBack: count(o.daysBack, 'daysBack', DEFAULTS.daysBack, 1, MAX_DAYS),
                subjectLike: optionalText(o.subjectLike, 'subjectLike'),
                includeFolders: textList(o.includeFolders, 'includeFolders'),
                includeBody: flag(o.includeBody, 'includeBody', true),
            });
            // A backend answers folder by folder; the stamps sort as text.
            return matches.map(splitText).sort((a, b) => b.receivedTime.localeCompare(a.receivedTime));
        },

        async readEmail(email) {
            const platform = backend();
            return splitText(await platform.readEmail(emailRef(email)));
        },

        async readSelectedEmail() {
            return splitText(await backend().readSelectedEmail());
        },

        async openEmail(email) {
            const platform = backend();
            await platform.openEmail(emailRef(email));
        },

        async locateEmail(description) {
            const platform = backend();
            const d = requireObject(description, 'description');
            const wanted = {
                subject: optionalText(d.subject, 'subject'),
                sender: optionalText(d.sender, 'sender'),
                receivedTime: optionalText(d.receivedTime, 'receivedTime'),
            };
            requireDescribed(wanted);
            const emailAccount = optionalText(d.emailAccount, 'emailAccount');
            const folderPath = optionalText(d.folderPath, 'folderPath');
            const search = {
                daysBack: Math.min(MAX_DAYS, daysBackFor(wanted.receivedTime, DEFAULTS.daysBack)),
                subjectLike: subjectPrefilter(wanted.subject),
                includeFolders: [],
                // A match is judged without the text, the heavy part of a scan.
                includeBody: false,
            };
            const accounts = emailAccount
                ? [emailAccount]
                : accountSearchOrder(await platform.getAccounts(), folderPath);

            let searched = 0;
            let firstFailure: unknown;
            for (const account of accounts) {
                let matches;
                try {
                    matches = await platform.searchInbox({ account, ...search });
                } catch (error) {
                    if (hasCode(error, 'ABORTED')) throw error;
                    // It is an error only when every mailbox fails.
                    firstFailure ??= error;
                    continue;
                }
                searched++;
                const found = bestMatch(wanted, matches);
                if (found) return splitText(found);
            }
            if (searched === 0 && firstFailure !== undefined) throw firstFailure;
            return null;
        },

        async sendEmail(emailAccount, params) {
            const platform = backend();
            const account = requiredText(emailAccount, 'emailAccount');
            const p = requireObject(params, 'params');
            const content = composeContent(account, p);
            const { templateSubject, templateSection, templatePlaceholders, signatureName } = content;
            const request = {
                account,
                to: recipientList(p.to, 'to'),
                cc: recipientList(p.cc, 'cc'),
                bcc: recipientList(p.bcc, 'bcc'),
                subject: requiredContent(p.subject, 'subject'),
                // Only a template can stand in for a body.
                htmlBody: templateSubject ? content.htmlBody ?? '' : requiredContent(p.htmlBody, 'htmlBody'),
                attachments: attachmentFiles(p.attachments),
                as: choice(p.as, 'as', COMPOSE_AS),
                allowOtherSender: flag(p.allowOtherSender, 'allowOtherSender', false),
            };
            if (request.as === 'send' && request.to.length + request.cc.length + request.bcc.length === 0) {
                throw new OutlookError('INVALID_REQUEST', 'An email sent immediately needs at least one recipient.');
            }
            // With no template and nothing to fill, a {{…}} in the body is the caller's own text.
            const hasPlaceholders = !!templatePlaceholders && Object.keys(templatePlaceholders).length > 0;
            if (templateSubject || templateSection || hasPlaceholders) {
                request.htmlBody = await composeEmailHtml(content, platform);
            } else if (signatureName) {
                request.htmlBody = placeSignature(request.htmlBody, await resolveSignatureHtml(platform, signatureName));
            }
            return platform.sendEmail(request);
        },

        async replyToEmail(emailAccount, email, params) {
            const platform = backend();
            const account = requiredText(emailAccount, 'emailAccount');
            const p = requireObject(params, 'params');
            const request = {
                account,
                email: emailRef(email),
                replyAll: flag(p.replyAll, 'replyAll', false),
                as: choice(p.as, 'as', COMPOSE_AS),
            };
            const html = await composeReplyHtml(composeContent(account, p), platform);
            return platform.replyToEmail({ ...request, html });
        },

        async listFolders(emailAccount, options) {
            const platform = backend();
            return platform.listFolders({
                account: requiredText(emailAccount, 'emailAccount'),
                from: choice(optionsObject(options).from, 'from', ['inbox', 'mailbox']),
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
            const o = optionsObject(options);
            const drafts = await platform.listDrafts({
                account: requiredText(emailAccount, 'emailAccount'),
                limit: o.limit == null ? undefined : count(o.limit, 'limit', 0, 1, Number.MAX_SAFE_INTEGER),
                includeBody: flag(o.includeBody, 'includeBody', true),
            });
            return drafts.map(splitText);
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
            return platform.readSignatureHtml(requiredText(name, 'name'));
        },

        async readTemplateEmails(emailAccount, options) {
            const platform = backend();
            const o = optionsObject(options);
            return platform.readTemplateEmails({
                account: requiredText(emailAccount, 'emailAccount'),
                folder: optionalText(o.folder, 'folder') ?? DEFAULTS.templateFolder,
                limit: count(o.limit, 'limit', DEFAULTS.templatesLimit, 1, 200),
                includeBody: flag(o.includeBody, 'includeBody', true),
                subject: optionalText(o.subject, 'subject'),
            });
        },

        async saveTemplateEmail(emailAccount, template) {
            const platform = backend();
            const account = requiredText(emailAccount, 'emailAccount');
            const t = requireObject(template, 'template');
            return platform.saveTemplateEmail({
                account,
                folder: optionalText(t.folder, 'folder') ?? DEFAULTS.templateFolder,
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
export function createGmailBridge(gmail: GmailOptions, options: BridgeOptions = {}): GmailBridge {
    const { access, ...signIn } = createGmailSignIn(gmail);
    const withSignIn = (bridge: OutlookBridge): GmailBridge =>
        ({ ...bridge, ...signIn, withOptions: changed => withSignIn(bridge.withOptions(changed)) });
    return withSignIn(createBridge(gmailBackend(access), mergeOptions(DEFAULT_CONFIG, options)));
}
