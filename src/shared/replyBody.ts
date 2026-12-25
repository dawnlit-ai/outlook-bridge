// Composing a body before it touches Outlook: a saved template, its section, the
// placeholders and a signature.
import { composeTemplateBody, findTokens, replaceToken } from '../templateBody';
import { OutlookError } from '../errors';
import type { ListTemplatesRequest } from '../backend';
import type { ComposeParams, TemplateEmail } from '../types';
import { TEMPLATE_FOLDER } from './templateLimits';

export interface ReplyBodyDeps {
    listTemplates(request: ListTemplatesRequest): Promise<TemplateEmail[]>;

    readSignatureHtml(name: string): Promise<string>;

    listSignatures(): Promise<string[]>;
}

/** A reply's or a new email's content, already checked: a template, or HTML of the caller's own. */
export interface ReplyContent {
    readonly account: string;
    readonly htmlBody: string;
    /** Used in place of `htmlBody`. */
    readonly template?: ComposeParams['template'];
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

/** The newest, when the mailbox has several with this subject. */
async function resolveTemplateHtml(deps: ReplyBodyDeps, account: string, subject: string): Promise<string> {
    const [template] = await deps.listTemplates({ account, subject });
    if (!template) {
        const names = (await deps.listTemplates({ account })).map(t => t.subject).filter(Boolean).join(', ') || '(none)';
        throw new OutlookError('NOT_FOUND', `Template '${subject}' not found in ${account}'s ${TEMPLATE_FOLDER} folder. Templates there: ${names}.`, { kind: 'template' });
    }
    if (template.htmlBody.trim() === '') {
        throw new OutlookError('NOT_FOUND', `Template '${subject}' has an empty HTML body.`, { kind: 'template' });
    }
    return template.htmlBody;
}

const SIGNATURE_TOKEN = '{{SIGNATURE}}';

/** The signature as it is kept, which can be a whole document. */
export async function readSignature(
    deps: Pick<ReplyBodyDeps, 'readSignatureHtml' | 'listSignatures'>,
    name: string,
): Promise<string> {
    const html = await deps.readSignatureHtml(name);
    if (html.trim() === '') {
        const available = (await deps.listSignatures()).join(', ') || '(none)';
        throw new OutlookError('NOT_FOUND', `Signature '${name}' not found. The ones there are: ${available}.`, { kind: 'signature' });
    }
    return html;
}

function asksForSignature(html: string): boolean {
    return findTokens(html, [SIGNATURE_TOKEN]).length > 0;
}

/** Sign a body: in its `{{SIGNATURE}}`, or else at the end, inside `</body>` if there is one. */
function placeSignature(html: string, signature: string): string {
    if (asksForSignature(html)) return replaceToken(html, SIGNATURE_TOKEN, signature);
    const block = `<br>${signature}`;
    const close = html.toLowerCase().lastIndexOf('</body');
    return close === -1 ? html + block : html.slice(0, close) + block + html.slice(close);
}

/**
 * A new email keeps its whole document, `<head>` styles included; a reply gets only what
 * is inside `<body>`, to go above the quoted original.
 *
 * A template always goes through composition, even with nothing to fill, so that a stray
 * [[SECTION]] marker is caught rather than mailed. In HTML of the caller's own, any `{{…}}`
 * but the signature's is their text.
 */
export async function composeHtml(content: ReplyContent, deps: ReplyBodyDeps, kind: 'reply' | 'email'): Promise<string> {
    const { account, template, signatureName } = content;
    let html = template ? await resolveTemplateHtml(deps, account, template.subject) : content.htmlBody;
    const signature = signatureName ? innerBodyHtml(await readSignature(deps, signatureName)) : '';
    // In a template's placeholder, the signature is filled with the others, so that one in
    // a dropped section goes with it.
    const inTemplate = !!template && signature !== '' && asksForSignature(html);
    if (template) {
        html = composeTemplateBody(html, {
            section: template.section,
            placeholders: inTemplate ? { ...template.placeholders, SIGNATURE: signature } : template.placeholders,
            label: template.subject,
        });
    }
    const body = kind === 'email' ? html : innerBodyHtml(html);
    return signature === '' || inTemplate ? body : placeSignature(body, signature);
}

/**
 * Where new text goes in a reply Outlook built: just after `WordSection1` opens, where a
 * person's cursor would be, or else just inside `<body>`. Each platform inserts in its
 * own language, and both have to use this place.
 */
export const WORD_SECTION_ANCHOR = 'WordSection1>';
