// An HTML email as plain text, laid out near enough to Outlook's own rendering
// for whatever reads a body by its lines: a line per paragraph and table row,
// a tab between cells.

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

export function htmlToText(html: string): string {
    const text = html
        .replace(/<!--[\s\S]*?-->/g, '')
        .replace(/<(head|style|script|title)\b[\s\S]*?<\/\1\s*>/gi, '')
        // The source's own line breaks mean nothing more than a space.
        .replace(/\s+/g, ' ')
        .replace(/<br\b[^>]*>/gi, '\n')
        .replace(/<hr\b[^>]*>/gi, '\n________________________________\n')
        .replace(/<\/t[dh]\s*>\s*(?=<t[dh]\b)/gi, '\t')
        .replace(/<\/(p|h[1-6]|ul|ol|table|blockquote)\s*>/gi, '\n\n')
        .replace(/<\/(div|tr|li)\s*>/gi, '\n')
        .replace(/<(div|p|table|li|h[1-6]|blockquote)\b[^>]*>/gi, '\n')
        .replace(/<[^>]*>/g, '');
    return decodeEntities(text)
        .split('\n')
        .map(line => line.replace(/ {2,}/g, ' ').replace(/ ?\t ?/g, '\t').trim())
        .join('\n')
        .replace(/\n{3,}/g, '\n\n')
        .trim();
}
