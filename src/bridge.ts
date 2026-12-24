// The public operations, implemented once for every kind of mailbox, and the
// bridges that carry them.
//
// Each operation checks its arguments, applies its defaults, does whatever work
// is the same everywhere — composing a reply from a template, splitting a body
// from its quoted thread, choosing where attachments go — and hands a finished
// request to a backend. Keeping that here means a default, a range or a
// validation rule can't come to differ between Windows, macOS and Gmail.
import fs from 'fs';
import path from 'path';
import { windowsBackend } from './windows';
import { macBackend } from './mac';
import { type GmailAccess, gmailBackend } from './gmail';
import type { Backend, RawEmail } from './backend';
import {
    choice,
    count,
    emailLocator,
    entryIdList,
    flag,
    nameList,
    optionalContent,
    optionalRegExp,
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
import type { ComposeAs, ComposeParams, Email, OutlookBridge } from './types';

/** Every default, stated once. */
const DEFAULTS = {
    daysBack: 60,
    emailsLimit: 50,
    previewChars: 600,
    folderDepth: 2,
    draftsLimit: 100,
    draftsPreviewChars: 300,
    bounceDaysBack: 30,
    sentGroupsLimit: 3000,
    templateFolder: 'Templates',
    templatesLimit: 20,
} as const;

/** The widest window any scan accepts, in days. */
const MAX_DAYS = 3650;

/** What can become of a composed email; the first is the default, as it sends nothing. */
const COMPOSE_AS: readonly [ComposeAs, ...ComposeAs[]] = ['window', 'draft', 'send'];

/** An email for the caller: the sender's own text apart from the thread it quotes. */
function toEmail(raw: RawEmail): Email {
    return { ...raw, ...splitQuotedOriginal(raw.body) };
}

/** Attachment paths as absolute paths to files that exist — Outlook resolves a relative path against its own directory, not the caller's. */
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

/** What a new email and a reply are both written from, checked. */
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

/**
 * The operations over one backend. A null backend is a platform without Outlook
 * automation: every operation rejects with UNSUPPORTED_PLATFORM before looking
 * at its arguments, since nothing about them could make it work.
 */
export function createOperations(backendOrNull: Backend | null): OutlookBridge {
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
                previewChars: count(o.previewChars, 'previewChars', DEFAULTS.previewChars, 0, 1_000_000),
            });
            return emails.map(toEmail);
        },

        async searchInboxByFilter(emailAccount, filter) {
            const platform = backend();
            const f = optionsObject(filter, 'filter');
            const matches = await platform.searchInboxByFilter({
                account: requiredText(emailAccount, 'emailAccount'),
                daysBack: count(f.daysBack, 'daysBack', DEFAULTS.daysBack, 1, MAX_DAYS),
                subjectLike: optionalText(f.subjectLike, 'subjectLike'),
                subjectPattern: optionalRegExp(f.subjectPattern, 'subjectPattern'),
                excludeReplies: flag(f.excludeReplies, 'excludeReplies', false),
                requireAttachment: flag(f.requireAttachment, 'requireAttachment', false),
                includeFolders: textList(f.includeFolders, 'includeFolders'),
                excludeFolders: textList(f.excludeFolders, 'excludeFolders'),
                includeBody: flag(f.includeBody, 'includeBody', true),
            });
            // A backend answers folder by folder; the stamps sort as text.
            return matches.map(toEmail).sort((a, b) => b.receivedTime.localeCompare(a.receivedTime));
        },

        async readEmailBody(email) {
            const platform = backend();
            return toEmail(await platform.readEmailBody(emailLocator(email)));
        },

        async readSelectedEmail() {
            return toEmail(await backend().readSelectedEmail());
        },

        async openEmail(email) {
            const platform = backend();
            await platform.openEmail(emailLocator(email));
        },

        async locateEmail(description, options) {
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
            const fallbackDays = count(optionsObject(options).daysBack, 'daysBack', DEFAULTS.daysBack, 1, MAX_DAYS);
            const search = {
                daysBack: Math.min(MAX_DAYS, daysBackFor(wanted.receivedTime, fallbackDays)),
                subjectLike: subjectPrefilter(wanted.subject),
                excludeReplies: false,
                requireAttachment: false,
                includeFolders: [],
                excludeFolders: [],
                // Judging a match reads subjects, senders and times, so the bodies
                // (the heavy part of a scan) are left behind.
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
                    matches = await platform.searchInboxByFilter({ account, ...search });
                } catch (error) {
                    if (hasCode(error, 'ABORTED')) throw error;
                    // One mailbox that can't be read shouldn't decide the answer
                    // for the rest; only every one failing is an error.
                    firstFailure ??= error;
                    continue;
                }
                searched++;
                const found = bestMatch(wanted, matches);
                if (found) return toEmail(found);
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
            // Composed as a reply's body is, from a template or with something
            // to fill, but kept whole. A body with neither is left as written:
            // a {{…}} in it is the caller's text, not a placeholder.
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
                email: emailLocator(email),
                replyAll: flag(p.replyAll, 'replyAll', false),
                as: choice(p.as, 'as', COMPOSE_AS),
            };
            const html = await composeReplyHtml(composeContent(account, p), platform);
            return platform.replyToEmail({ ...request, html });
        },

        async listInboxFolders(emailAccount, options) {
            const platform = backend();
            const o = optionsObject(options);
            return platform.listInboxFolders({
                account: requiredText(emailAccount, 'emailAccount'),
                maxDepth: count(o.maxDepth, 'maxDepth', DEFAULTS.folderDepth, 1, 10),
                from: choice(o.from, 'from', ['inbox', 'mailbox']),
            });
        },

        async moveEmails(emailAccount, entryIds, folder, options) {
            const platform = backend();
            const account = requiredText(emailAccount, 'emailAccount');
            const ids = entryIdList(entryIds);
            const { ref, label } = folderOption(requiredText(folder, 'folder'));
            const createIfMissing = flag(optionsObject(options).createIfMissing, 'createIfMissing', false);
            if (ids.length === 0) return {
                folderPath: '',
                folderCreated: false,
                moved: 0,
                movedEmails: [],
                failed: []
            };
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
            const o = optionsObject(options);
            const allowProtected = flag(o.allowProtected, 'allowProtected', false);
            const dryRun = flag(o.dryRun, 'dryRun', false);
            if (ids.length === 0) return { deleted: 0, emails: [], failed: [] };
            return platform.deleteEmails({ account, entryIds: ids, allowProtected, dryRun });
        },

        async listDrafts(emailAccount, options) {
            const platform = backend();
            const o = optionsObject(options);
            return platform.listDrafts({
                account: requiredText(emailAccount, 'emailAccount'),
                limit: count(o.limit, 'limit', DEFAULTS.draftsLimit, 1, 100_000),
                previewChars: count(o.previewChars, 'previewChars', DEFAULTS.draftsPreviewChars, 0, 1_000_000),
            });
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
            const target = emailLocator(email);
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
            const o = optionsObject(options);
            const daysBack = count(o.daysBack, 'daysBack', DEFAULTS.bounceDaysBack, 1, MAX_DAYS);
            const includeDeletedItems = flag(o.includeDeletedItems, 'includeDeletedItems', true);
            const bounces = await platform.listBounces({ account, daysBack, includeDeletedItems });
            const sent = await platform.readSentRecipientGroups({ account, daysBack, limit: DEFAULTS.sentGroupsLimit });
            return buildBounceReport(account, daysBack, bounces, sent);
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

/** The operations, with the settings they run under. */
export interface OutlookBridgeInstance extends OutlookBridge {
    /** The settings this bridge runs with. */
    readonly options: ResolvedConfig;

    /**
     * A bridge like this one with some settings changed — how one call gets its
     * own budget or cancellation: `bridge.withOptions({ signal }).listEmails(...)`.
     */
    withOptions(options: BridgeOptions): OutlookBridgeInstance;
}

type AnyOperation = (...args: unknown[]) => Promise<unknown>;

/**
 * A bridge over `backend` whose every call runs with `config` in force.
 *
 * The platform code reads settings through `getConfig()`, so the config is put
 * in place around each call rather than passed into it: `withConfig` scopes it
 * to the call's whole async subtree, which is why two bridges with different
 * settings can run concurrently without seeing each other's.
 */
export function createBridge(backend: Backend | null, config: ResolvedConfig): OutlookBridgeInstance {
    const operations = Object.entries(createOperations(backend) as unknown as Record<string, AnyOperation>)
        .map(([name, operation]) => [name, (...args: unknown[]) => withConfig(config, () => operation(...args))]);
    return {
        ...Object.fromEntries(operations) as OutlookBridge,
        options: Object.freeze({ ...config }),
        withOptions: options => createBridge(backend, mergeOptions(config, options)),
    };
}

/** This machine's backend, or null where Outlook can't be automated. */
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

/**
 * A bridge to the Outlook on this machine. Its settings are its own: no other
 * bridge sees them.
 *
 * ```ts
 * const outlook = createOutlookBridge({ timeoutMs: 30_000 });
 * const recent = await outlook.listEmails('me@example.com', { daysBack: 7 });
 * ```
 */
export function createOutlookBridge(options: BridgeOptions = {}): OutlookBridgeInstance {
    return createBridge(platformBackend(), mergeOptions(DEFAULT_CONFIG, options));
}

/**
 * A bridge to Gmail mailboxes through Google's API, with no Outlook involved:
 * the same operations, the same results, on any platform. Labels are presented as
 * Outlook's folders, and what Outlook opens in a window opens in the browser.
 * `readSelectedEmail` has no counterpart there and rejects as NOT_IMPLEMENTED.
 *
 * ```ts
 * const gmail = createGmailBridge({
 *     accounts: () => ['me@example.com'],
 *     accessToken: account => tokenFor(account),
 * });
 * const recent = await gmail.listEmails('me@example.com', { daysBack: 7 });
 * ```
 */
export function createGmailBridge(access: GmailAccess, options: BridgeOptions = {}): OutlookBridgeInstance {
    return createBridge(gmailBackend(access), mergeOptions(DEFAULT_CONFIG, options));
}
