// Composing a body before it touches Outlook: a saved template, its section, the
// placeholders and a signature.
import { composeTemplateBody, findTokens, replaceToken } from '../templateBody';
import { OutlookError } from '../errors';
import type { ReadTemplatesRequest } from '../backend';
import type { TemplateFolderResult } from '../types';

export interface ReplyBodyDeps {
    readTemplateEmails(request: ReadTemplatesRequest): Promise<TemplateFolderResult>;

    readSignatureHtml(name: string): Promise<string>;

    listSignatures(): Promise<string[]>;
}

/** A reply's or a new email's content, already checked. */
export interface ReplyContent {
    readonly account: string;
    readonly htmlBody?: string;
    readonly templateSubject?: string;
    readonly templateFolder: string;
    readonly templateSection?: string;
    readonly templatePlaceholders?: Readonly<Record<string, string>>;
    readonly signatureName?: string;
}

/**
 * What is inside an HTML document's `<body>`, or the input when it has none, so that no
 * email gets a whole document nested in it. The two ends are looked for apart: one
 * pattern for both would reread a hostile email at every `<body>` that never ends.
 */
export function innerBodyHtml(html: string): string {
    const opened = html.search(/<body/i);
    const start = opened === -1 ? 0 : html.indexOf('>', opened) + 1;
    let end = -1;
    if (start > 0) for (const closing of html.matchAll(/<\/body>/gi)) end = closing.index;
    return (end >= start ? html.slice(start, end) : html).trim();
}

/**
 * Filtered by subject in the platform's script: every template's full body would
 * otherwise cross stdout, and a folder of Word-sized ones overruns the output limit.
 */
async function resolveTemplateHtml(
    deps: ReplyBodyDeps,
    account: string,
    folder: string,
    subject: string,
): Promise<string> {
    const result = await deps.readTemplateEmails({ account, folder, limit: 50, includeBody: true, subject });
    if (!result.folderFound) {
        const folders = result.availableFolders.join(', ') || '(none)';
        throw new OutlookError('NOT_FOUND', `Template folder '${folder}' not found in ${account}. Top-level folders: ${folders}.`, { kind: 'folder' });
    }
    const wanted = subject.trim().toLowerCase();
    const match = result.templates.find(t => t.subject.trim().toLowerCase() === wanted);
    if (!match) {
        // That read was filtered, so the alternatives take another, without bodies.
        const all = await deps.readTemplateEmails({ account, folder, limit: 200, includeBody: false });
        const names = all.templates.map(t => t.subject).filter(Boolean).join(', ') || '(none)';
        throw new OutlookError('NOT_FOUND', `Template '${subject}' not found in '${folder}'. Templates there: ${names}.`, { kind: 'template' });
    }
    if (match.htmlBody.trim() === '') {
        throw new OutlookError('NOT_FOUND', `Template '${subject}' has an empty HTML body.`, { kind: 'template' });
    }
    return match.htmlBody;
}

const SIGNATURE_TOKEN = '{{SIGNATURE}}';

export async function resolveSignatureHtml(
    deps: Pick<ReplyBodyDeps, 'readSignatureHtml' | 'listSignatures'>,
    name: string,
): Promise<string> {
    const signatureHtml = await deps.readSignatureHtml(name);
    if (signatureHtml.trim() === '') {
        const available = (await deps.listSignatures()).join(', ') || '(none)';
        throw new OutlookError('NOT_FOUND', `Signature '${name}' not found. The ones there are: ${available}.`, { kind: 'signature' });
    }
    return innerBodyHtml(signatureHtml);
}

function asksForSignature(html: string): boolean {
    return findTokens(html, [SIGNATURE_TOKEN]).length > 0;
}

/** Sign a body: in its `{{SIGNATURE}}`, or else at the end, inside `</body>` if there is one. */
export function placeSignature(html: string, signature: string): string {
    if (asksForSignature(html)) return replaceToken(html, SIGNATURE_TOKEN, signature);
    const block = `<br>${signature}`;
    const close = html.toLowerCase().lastIndexOf('</body');
    return close === -1 ? html + block : html.slice(0, close) + block + html.slice(close);
}

/**
 * A new email keeps its whole document, `<head>` styles included; a reply gets only what
 * is inside `<body>`. A template always goes through composition, even with nothing to
 * fill, so that a stray [[SECTION]] marker is caught rather than mailed.
 */
async function composeBody(content: ReplyContent, deps: ReplyBodyDeps, kind: 'reply' | 'email'): Promise<string> {
    let html = content.htmlBody;
    let fromTemplate = false;
    if ((!html || html.trim() === '') && content.templateSubject) {
        html = await resolveTemplateHtml(deps, content.account, content.templateFolder, content.templateSubject);
        fromTemplate = true;
    }
    if (!html || html.trim() === '') {
        // A new email gets here only with a section or placeholders, and no body to use them in.
        throw new OutlookError('INVALID_REQUEST', kind === 'reply'
            ? 'A reply needs either htmlBody or templateSubject.'
            : 'An email with templateSection or templatePlaceholders needs either htmlBody or templateSubject.');
    }

    // In its placeholder, the signature is filled with the others, so that one in a
    // dropped section goes with it.
    let placeholders = content.templatePlaceholders;
    const signature = content.signatureName ? await resolveSignatureHtml(deps, content.signatureName) : '';
    const signatureInPlace = signature !== '' && asksForSignature(html);
    if (signatureInPlace) placeholders = { ...placeholders, SIGNATURE: signature };

    const hasPlaceholders = !!placeholders && Object.keys(placeholders).length > 0;
    if (fromTemplate || content.templateSection || hasPlaceholders) {
        html = composeTemplateBody(html, {
            section: content.templateSection,
            placeholders,
            label: content.templateSubject,
        });
    }
    const body = kind === 'email' ? html : innerBodyHtml(html);
    return signature !== '' && !signatureInPlace ? placeSignature(body, signature) : body;
}

/** To go above the quoted original, so without its document wrapper. */
export function composeReplyHtml(content: ReplyContent, deps: ReplyBodyDeps): Promise<string> {
    return composeBody(content, deps, 'reply');
}

/** A new email's whole document. */
export function composeEmailHtml(content: ReplyContent, deps: ReplyBodyDeps): Promise<string> {
    return composeBody(content, deps, 'email');
}

/**
 * Where new text goes in a reply Outlook built: just after `WordSection1` opens, where a
 * person's cursor would be, or else just inside `<body>`. Each platform inserts in its
 * own language, and both have to use this place.
 */
export const WORD_SECTION_ANCHOR = 'WordSection1>';
