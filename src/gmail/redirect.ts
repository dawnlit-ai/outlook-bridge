// Waiting for the browser to come back from a sign-in page: a server on this
// computer's loopback address, as OAuth has a desktop app do it.
import http from 'http';
import type { AddressInfo } from 'net';
import { PermissionDeniedError, TimeoutError } from '../errors';

/** How long the browser has to come back before the sign-in is given up. */
const SIGN_IN_TIMEOUT_MS = 5 * 60_000;

const escapeHtml = (s: string): string =>
    s.replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]!));

const page = (title: string, heading: string, line: string): string => `<!doctype html><meta charset="utf-8">
<title>${escapeHtml(title)}</title>
<body style="font-family:system-ui,sans-serif;max-width:520px;margin:15vh auto;padding:0 16px;color:#1e293b">
<h2>${escapeHtml(heading)}</h2><p style="color:#475569">${escapeHtml(line)}</p></body>`;

/** A sign-in waiting on the browser. */
export interface PendingRedirect {
    port: number;
    /** Settles once, with the authorization code or the reason there's none. */
    code: Promise<string>;
    /** Give the wait up: `code` rejects with `reason`. */
    cancel: (reason: Error) => void;
    close: () => void;
}

/** Listen for the redirect marked `state`, on a port of its own that no other computer reaches. */
export async function listenForRedirect(state: string, appName: string): Promise<PendingRedirect> {
    let resolveCode!: (code: string) => void;
    let rejectCode!: (err: Error) => void;
    const code = new Promise<string>((resolve, reject) => {
        resolveCode = resolve;
        rejectCode = reject;
    });
    // Never left unhandled, though nothing may await it once the sign-in fails elsewhere.
    code.catch(() => undefined);

    const server = http.createServer((req, res) => {
        const url = new URL(req.url ?? '/', 'http://127.0.0.1');
        if (url.pathname !== '/' || url.searchParams.get('state') !== state) {
            // The browser's own requests (a favicon), or a stale tab from an earlier sign-in.
            res.writeHead(404).end();
            return;
        }
        const error = url.searchParams.get('error');
        const got = url.searchParams.get('code');
        res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
        if (got && !error) {
            res.end(page(appName, 'Signed in', `You can close this tab and go back to ${appName}.`));
            resolveCode(got);
        } else {
            const detail = (url.searchParams.get('error_description') ?? error ?? 'no code came back').split(/\r?\n/)[0];
            res.end(page(appName, "Sign-in didn't finish", detail));
            rejectCode(new PermissionDeniedError(`Sign-in didn't finish: ${detail}`));
        }
    });
    await new Promise<void>((resolve, reject) => {
        server.once('error', reject);
        server.listen(0, '127.0.0.1', resolve);
    });

    const timer = setTimeout(() => rejectCode(new TimeoutError({
        runner: 'gmail',
        timeoutMs: SIGN_IN_TIMEOUT_MS,
        script: '',
        message: 'Sign-in timed out: the browser never came back.',
    })), SIGN_IN_TIMEOUT_MS);
    return {
        port: (server.address() as AddressInfo).port,
        code,
        cancel: rejectCode,
        close: () => {
            clearTimeout(timer);
            server.close();
            server.closeAllConnections();
        },
    };
}
