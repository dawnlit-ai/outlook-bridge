// An HTML email as plain text, near enough to Outlook's own rendering: a line per
// paragraph and table row, a tab between cells.
//
// The HTML is a stranger's, so the time this takes may grow only with its length. A
// pattern from an opening to its end (`<!--` to `-->`) rereads the rest of the email at
// each opening that has none, and 400 KB of those took 17 seconds. So openings past the
// last end are never tried.

const NAMED: Readonly<Record<string, string>> = {
    amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ', ensp: ' ', emsp: ' ', thinsp: ' ',
    ndash: '–', mdash: '—', lsquo: '‘', rsquo: '’', ldquo: '“', rdquo: '”', bull: '•', middot: '·', hellip: '…',
    copy: '©', reg: '®', trade: '™', deg: '°', euro: '€', pound: '£', yen: '¥', times: '×', frac12: '½',
    zwnj: '', zwj: '', shy: '',
};

function decodeEntities(text: string): string {
    return text.replace(/&(?:#(\d+)|#x([0-9a-f]+)|([a-z][a-z0-9]*));/gi, (whole, dec?: string, hex?: string, name?: string) => {
        if (name) return NAMED[name] ?? NAMED[name.toLowerCase()] ?? whole;
        const code = dec ? Number(dec) : parseInt(hex!, 16);
        if (code === 160) return ' ';
        return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : whole;
    });
}

/** Replace each match of `pattern`, which runs to an `end`, looking no further than the last one. */
function replaceUpTo(end: string, text: string, pattern: RegExp, by: string): string {
    const last = text.lastIndexOf(end);
    if (last === -1) return text;
    const stop = last + end.length;
    return text.slice(0, stop).replace(pattern, by) + text.slice(stop);
}

/**
 * Where each element of these names (`style|script`) starts and ends, in order. One that
 * is never closed isn't found, nor is one inside another.
 */
export function* elements(html: string, names: string): Generator<{ start: number; end: number }> {
    const opening = new RegExp(`<(${names})\\b`, 'gi');
    const unclosed = new Set<string>();
    for (let open = opening.exec(html); open; open = opening.exec(html)) {
        const name = open[1].toLowerCase();
        // With none closed after an earlier one, there is none after this.
        if (unclosed.has(name)) continue;
        const closing = new RegExp(`</${name}\\s*>`, 'gi');
        closing.lastIndex = opening.lastIndex;
        if (!closing.test(html)) {
            unclosed.add(name);
            continue;
        }
        yield { start: open.index, end: closing.lastIndex };
        opening.lastIndex = closing.lastIndex;
    }
}

function withoutElements(html: string, names: string): string {
    let rest = '';
    let from = 0;
    for (const { start, end } of elements(html, names)) {
        rest += html.slice(from, start);
        from = end;
    }
    return rest + html.slice(from);
}

export function htmlToText(html: string): string {
    let text = withoutElements(replaceUpTo('-->', html, /<!--[\s\S]*?-->/g, ''), 'head|style|script|title')
        // The source's own line breaks mean nothing more than a space.
        .replace(/\s+/g, ' ');
    const tags = (pattern: RegExp, by: string): void => {
        text = replaceUpTo('>', text, pattern, by);
    };
    tags(/<br\b[^>]*>/gi, '\n');
    tags(/<hr\b[^>]*>/gi, '\n________________________________\n');
    // Looks past its own end, for the next cell.
    text = text.replace(/<\/t[dh]\s*>\s*(?=<t[dh]\b)/gi, '\t');
    tags(/<\/(p|h[1-6]|ul|ol|table|blockquote)\s*>/gi, '\n\n');
    tags(/<\/(div|tr|li)\s*>/gi, '\n');
    tags(/<(div|p|table|li|h[1-6]|blockquote)\b[^>]*>/gi, '\n');
    tags(/<[^>]*>/g, '');
    return decodeEntities(text)
        .split('\n')
        .map(line => line.replace(/ {2,}/g, ' ').replace(/ ?\t ?/g, '\t').trim())
        .join('\n')
        .replace(/\n{3,}/g, '\n\n')
        .trim();
}
