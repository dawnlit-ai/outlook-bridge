// Outlook for Windows keeps each signature as "<name>.htm" under
// %APPDATA%\Microsoft\Signatures, so these read the disk rather than COM.
import fs from 'fs';
import path from 'path';
import { pathToFileURL } from 'url';

function signaturesDir(): string {
    return process.env.APPDATA ? path.join(process.env.APPDATA, 'Microsoft', 'Signatures') : '';
}

export async function listSignatures(): Promise<string[]> {
    const dir = signaturesDir();
    if (!dir) return [];
    try {
        return fs.readdirSync(dir)
            .filter(file => file.toLowerCase().endsWith('.htm'))
            .map(file => file.slice(0, -'.htm'.length))
            .sort((a, b) => a.localeCompare(b));
    } catch {
        return [];
    }
}

/** Image references are made absolute, so that an email built from it embeds the images. */
export async function readSignatureHtml(name: string): Promise<string> {
    const dir = signaturesDir();
    if (!dir) return '';
    // A bare name, never a path, so that a crafted one can't reach outside the folder.
    const file = path.join(dir, `${path.basename(name)}.htm`);
    if (!fs.existsSync(file)) return '';
    // Outlook picks the charset (often windows-1252), so go by the one the file declares.
    const bytes = fs.readFileSync(file);
    const charset = bytes.toString('latin1', 0, 2048).match(/charset=["']?([\w-]+)/i)?.[1] || 'utf-8';
    let html: string;
    try {
        html = new TextDecoder(charset).decode(bytes);
    } catch {
        html = bytes.toString('utf8');
    }
    // Outlook's relative references are encoded already, as pathToFileURL encodes the directory.
    const dirUri = pathToFileURL(dir + path.sep).href;
    return html.replace(/(src|background)=(["'])(?!https?:|cid:|data:|file:|mailto:|#)/gi, `$1=$2${dirUri}`);
}
