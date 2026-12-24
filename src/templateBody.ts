/**
 * Sections and placeholders in HTML email templates. A template is an ordinary saved
 * email, and one that serves several kinds of reply holds each between markers:
 *
 *     Hello,
 *     [[ACCEPT]]    Thank you — we accept...            [[/ACCEPT]]
 *     [[DECLINE]]   Thank you for letting us know...    [[/DECLINE]]
 *     Best regards, {{SIGNATURE}}
 *
 * This works on the raw HTML string: a parser would rewrite Word's conditional comments
 * and namespaced tags.
 */

import { OutlookError } from './errors';

const NAME = '[A-Za-z0-9_-]{1,40}';

/**
 * What Word may put between two characters of a marker, even mid-word. So a marker is
 * matched character by character with this between, never as a literal string.
 */
const GAP = '(?:<!--[\\s\\S]*?-->|<[^>]*>|&nbsp;|&#160;|\\s)*';

/** Block elements a marker can sit alone inside; the whole block goes when it does. */
const BLOCK_TAGS = ['p', 'div', 'li'];

/**
 * Elements that make up a line of a template, outermost first, for `removeTokenLine`.
 * Word puts a <p> in every table cell, so a token there has to take the <tr>, or the
 * row's label stays behind. <div> is left out: it often wraps the entire body.
 */
const LINE_TAGS = ['tr', 'li', 'p'];

function escapeRe(s: string): string {
    return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/**
 * Matches one token, such as `[[/ACCEPT]]`, whatever Word put inside it. Cached, as each
 * pattern is long and asked for again and again.
 */
const markerRegexCache = new Map<string, RegExp>();

function markerRegex(token: string): RegExp {
    let regex = markerRegexCache.get(token);
    if (!regex) {
        regex = new RegExp(token.split('').map(escapeRe).join(GAP), 'i');
        markerRegexCache.set(token, regex);
    }
    return regex;
}

/** HTML → rough plain text, enough to spot markers and test a block for emptiness. */
function stripToText(html: string): string {
    return html
        .replace(/<!--[\s\S]*?-->/g, '')
        .replace(/<[^>]*>/g, '')
        .replace(/&nbsp;|&#160;/gi, ' ');
}

export interface TemplateMarkers {
    /** Section names with both an opening and a closing marker, in document order. */
    sections: string[];
    placeholders: string[];
}

/** Takes a template's HTML, or the plain text Outlook makes of it. */
export function findTemplateMarkers(body: string): TemplateMarkers {
    const text = stripToText(body || '');
    const opened: string[] = [];
    const closed = new Set<string>();
    const seen = new Set<string>();
    const sectionRe = new RegExp(`\\[\\[\\s*(/?)\\s*(${NAME})\\s*\\]\\]`, 'g');
    let m: RegExpExecArray | null;
    while ((m = sectionRe.exec(text)) !== null) {
        const name = m[2].toUpperCase();
        if (m[1]) {
            closed.add(name);
        } else if (!seen.has(name)) {
            seen.add(name);
            opened.push(name);
        }
    }
    const placeholders: string[] = [];
    const placeholderRe = new RegExp(`\\{\\{\\s*(${NAME})\\s*\\}\\}`, 'g');
    while ((m = placeholderRe.exec(text)) !== null) {
        const name = m[1].toUpperCase();
        if (!placeholders.includes(name)) placeholders.push(name);
    }
    return { sections: opened.filter(n => closed.has(n)), placeholders };
}

/**
 * Any marker or placeholder, paired or not. PowerShell scans with it too, so .NET has to
 * read it the same way.
 */
export const MARKER_TOKEN_SOURCE = `\\[\\[\\s*/?\\s*${NAME}\\s*\\]\\]|\\{\\{\\s*${NAME}\\s*\\}\\}`;

/** Every marker still in a body: the last check, so that a half-deleted one stops the send. */
function markerTokens(body: string): string[] {
    const text = stripToText(body || '');
    const re = new RegExp(MARKER_TOKEN_SOURCE, 'g');
    const found: string[] = [];
    let m: RegExpExecArray | null;
    while ((m = re.exec(text)) !== null) {
        const token = m[0].replace(/\s+/g, '');
        if (!found.includes(token)) found.push(token);
    }
    return found;
}

interface Span {
    start: number;
    end: number;
}

/**
 * The nearest block element around [start, end), or null. Its closing tag is taken to be
 * the first of that name after the marker. Where that guess is wrong, `markerSpan` finds
 * the block not empty and cuts only the marker.
 */
function enclosingBlock(html: string, start: number, end: number, tags: string[] = BLOCK_TAGS): {
    block: Span;
    contentStart: number;
    contentEnd: number;
} | null {
    let best: { idx: number; contentStart: number; tag: string } | null = null;
    for (const tag of tags) {
        const openRe = new RegExp(`<${tag}(?:\\s[^>]*)?>`, 'gi');
        let m: RegExpExecArray | null;
        while ((m = openRe.exec(html)) !== null) {
            if (m.index >= start) break;
            if (!best || m.index > best.idx) {
                best = { idx: m.index, contentStart: m.index + m[0].length, tag };
            }
        }
    }
    if (!best) return null;
    const closeRe = new RegExp(`</${best.tag}\\s*>`, 'gi');
    closeRe.lastIndex = end;
    const close = closeRe.exec(html);
    if (!close) return null;
    return {
        block: { start: best.idx, end: close.index + close[0].length },
        contentStart: best.contentStart,
        contentEnd: close.index,
    };
}

/**
 * What to delete for a marker: its whole paragraph when it is alone in it, so that no
 * blank line is left, else just the marker.
 */
function markerSpan(html: string, start: number, end: number): Span {
    const found = enclosingBlock(html, start, end);
    if (!found || found.contentStart > start || found.contentEnd < end) return { start, end };
    const rest = html.slice(found.contentStart, start) + html.slice(end, found.contentEnd);
    return stripToText(rest).trim() === '' ? found.block : { start, end };
}

function locate(html: string, token: string): Span | null {
    const m = markerRegex(token).exec(html);
    return m ? { start: m.index, end: m.index + m[0].length } : null;
}

// ── Single-token fill ───────────────────────────────────────────────────
//
// For fixed wording with a few details dropped into tokens of the caller's own choosing
// (`{Name}`, `%NAME%`, …).

/** Replace every occurrence of `token` with `value`, which is never rescanned. */
export function replaceToken(html: string, token: string, value: string): string {
    let done = '';
    let rest = html;
    for (; ;) {
        const at = locate(rest, token);
        if (!at) return done + rest;
        done += rest.slice(0, at.start) + value;
        rest = rest.slice(at.end);
    }
}

/**
 * Remove `token` with the table row or paragraph it sits in, label included, or by itself
 * when it is in neither.
 */
export function removeTokenLine(html: string, token: string): string {
    let out = html;
    for (; ;) {
        const at = locate(out, token);
        if (!at) return out;
        const cut = lineSpan(out, at);
        out = out.slice(0, cut.start) + out.slice(cut.end);
    }
}

/**
 * The row or paragraph around a token, or its own span. The nearest opening tag may be
 * closed already, as a table's last `<tr>` is before the paragraph after it: taking that
 * would delete the table.
 */
function lineSpan(html: string, at: Span): Span {
    for (const tag of LINE_TAGS) {
        const found = enclosingBlock(html, at.start, at.end, [tag]);
        if (!found) continue;
        const closedBefore = new RegExp(`</${tag}\\s*>`, 'i').test(html.slice(found.contentStart, at.start));
        if (!closedBefore) return found.block;
    }
    return at;
}

/** Which of `tokens` the template uses. */
export function findTokens(html: string, tokens: readonly string[]): string[] {
    const text = stripToText(html || '');
    return tokens.filter(token => markerRegex(token).test(text));
}

/**
 * `{Token}`s still in the visible text of a filled-in body: misspelled, or never
 * supplied. A leftover `{{TOKEN}}` is reported as `{TOKEN}`.
 */
export function findUnfilledTokens(html: string): string[] {
    const text = stripToText((html || '').replace(/<(style|script)\b[^>]*>[\s\S]*?<\/\1>/gi, ''));
    const found: string[] = [];
    const re = /\{\s*([A-Za-z][A-Za-z0-9 _-]{0,30})\s*\}/g;
    let m: RegExpExecArray | null;
    while ((m = re.exec(text)) !== null) {
        const token = `{${m[1].trim()}}`;
        if (!found.includes(token)) found.push(token);
    }
    return found;
}

export interface ComposeOptions {
    /** Section to keep; the others are dropped. */
    section?: string;
    /** `{{NAME}}` → HTML to substitute. Names match ignoring case. */
    placeholders?: Readonly<Record<string, string>>;
    /** The template's name, for error messages. */
    label?: string;
}

/**
 * Reduce a template to the one email that goes out: keep `section`, drop the rest, fill
 * the placeholders. Throws INVALID_REQUEST rather than send a marker to a recipient.
 */
export function composeTemplateBody(html: string, options: ComposeOptions = {}): string {
    const label = options.label ? `Template '${options.label}'` : 'The template';
    const wanted = (options.section || '').trim().toUpperCase();
    const { sections, placeholders: available } = findTemplateMarkers(html);

    if (wanted && !sections.includes(wanted)) {
        throw new OutlookError('INVALID_REQUEST', sections.length
            ? `${label} has no [[${wanted}]] section. Sections found: ${sections.join(', ')}.`
            : `${label} has no [[${wanted}]]...[[/${wanted}]] markers — it holds a single body, so name no section (or add the markers to the template).`,
        );
    }
    if (!wanted && sections.length) {
        throw new OutlookError('INVALID_REQUEST', `${label} is split into sections (${sections.join(', ')}); name the one to send, `
            + 'otherwise the email would go out with every variant and the markers in it.',
        );
    }

    // Applied right to left, so that each span's offsets still hold.
    const cuts: Span[] = [];
    for (const name of sections) {
        const open = locate(html, `[[${name}]]`);
        const close = locate(html, `[[/${name}]]`);
        if (!open || !close || close.start < open.end) {
            throw new OutlookError('INVALID_REQUEST', `${label} has a malformed [[${name}]] section — expected [[${name}]] ... [[/${name}]] in that order.`);
        }
        const openSpan = markerSpan(html, open.start, open.end);
        const closeSpan = markerSpan(html, close.start, close.end);
        if (name === wanted) {
            cuts.push(openSpan, closeSpan); // keep the content, shed the markers
        } else {
            cuts.push({ start: openSpan.start, end: closeSpan.end });
        }
    }
    let out = html;
    for (const cut of cuts.sort((a, b) => b.start - a.start)) {
        out = out.slice(0, cut.start) + out.slice(cut.end);
    }

    for (const [rawKey, value] of Object.entries(options.placeholders || {})) {
        const key = rawKey.trim().toUpperCase();
        if (!available.includes(key)) {
            throw new OutlookError('INVALID_REQUEST', `${label} has no {{${key}}} placeholder`
                + (available.length ? ` (found: ${available.map(p => `{{${p}}}`).join(', ')}).` : '.')
                + ' It may have been removed when the template was last edited.',
            );
        }
        const m = markerRegex(`{{${key}}}`).exec(out);
        // In the template but not in `out`: it was in a dropped section, which is no error.
        if (m) out = out.slice(0, m.index) + (value ?? '') + out.slice(m.index + m[0].length);
    }

    const leftover = markerTokens(out);
    if (leftover.length) {
        const hint = leftover.every(t => t.startsWith('{{'))
            ? 'Supply a value for each placeholder.'
            : 'Check the template — every [[SECTION]] needs its [[/SECTION]].';
        throw new OutlookError('INVALID_REQUEST', `${label} still contains unresolved markers after composing: ${leftover.join(', ')}. ${hint} Nothing was created.`,
        );
    }
    return out;
}
