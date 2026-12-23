// Signing in to Google for the mailboxes createGmailBridge reaches.
//
// For a desktop app: the browser shows Google's own page and comes back to this
// computer. The app brings the Google Cloud client to sign in through, and keeps
// what a sign-in gives wherever it keeps secrets; this package writes neither down.
import { createHash, randomBytes, randomUUID } from 'crypto';
import { AbortedError, GmailApiError, InvalidRequestError, PermissionDeniedError } from '../errors';
import { causeOf, type GmailAccess } from './client';
import { listenForRedirect, type PendingRedirect } from './redirect';

// Reading, writing, sending and filing, and Trash, but not deleting for good, which
// Google refuses with this.
const GMAIL_SCOPE = 'https://www.googleapis.com/auth/gmail.modify';
const SCOPES = `openid email ${GMAIL_SCOPE}`;

/** How long Google has to give a token. An operation waiting for one can give up sooner. */
const TOKEN_TIMEOUT_MS = 30_000;

/** A Google Cloud client of type "Desktop app". */
export interface GoogleClient {
    clientId: string;
    /** '' when its file has none. Google doesn't count a desktop app's as secret. */
    clientSecret: string;
}

/** One mailbox's sign-in. Whoever has it can open the mailbox, so keep it as a secret. */
export interface GmailSignInRecord {
    /** New at each sign-in, so a process knows its access token is from this one. */
    id: string;
    refreshToken: string;
    /** The client it was made through: no other can use it. */
    clientId: string;
    email: string;
    /** What it allows. */
    scope?: string;
}

/** Where an app keeps its sign-ins. Read afresh each time, as another process may share it. */
export interface GmailSignInStore {
    load(): readonly GmailSignInRecord[] | Promise<readonly GmailSignInRecord[]>;

    /** Keep one, in place of any for the same address, whatever its case. */
    save(record: GmailSignInRecord): void | Promise<void>;

    /** Forget an address's. Called for a sign-out, and for one Google says is over. */
    remove(email: string): void | Promise<void>;
}

export interface GmailSignInOptions {
    /** The app's name, for the page the browser ends on. */
    appName: string;
    /** What to tell someone signing in while there is no client. */
    noClient?: string;
    store: GmailSignInStore;

    /** The client to sign in through, or null while there is none. */
    client(): GoogleClient | null | Promise<GoogleClient | null>;

    /** Open a page in the browser: Google's sign-in, and what Gmail shows in a window. */
    open(url: string): void | Promise<void>;
}

/** The mailboxes signed in to, as createGmailBridge takes them, and signing in and out of them. */
export interface GmailSignIn extends GmailAccess {
    accounts(): Promise<string[]>;

    accessToken(account: string, rejected?: string): Promise<string>;

    open(url: string): void | Promise<void>;

    /**
     * Sign in to a mailbox in the browser, and answer with its address once that's
     * kept. A sign-in already waiting is given up. With `email`, signing in to any
     * other mailbox is refused and nothing is kept: a browser already signed in to
     * Google is quick to offer the wrong one.
     */
    signIn(email?: string): Promise<string>;

    /** Give up the sign-in waiting on the browser, if there is one. */
    cancelSignIn(): void;

    /** Forget a mailbox's sign-in here. Others signed in to it stay so. */
    signOut(email: string): Promise<void>;
}

/** There's no usable sign-in for a mailbox: someone has to sign in to it again. */
export class GmailSignInError extends PermissionDeniedError {
}

/** The client in the file Google gives for it, client_secret_….json. Throws what's wrong with one that can't be used. */
export function parseGoogleClient(text: string, what = 'The file'): GoogleClient {
    let file: { web?: unknown; installed?: { client_id?: unknown; client_secret?: unknown } } | null;
    try {
        file = JSON.parse(text.replace(/^\uFEFF/, ''));
    } catch {
        throw new InvalidRequestError(`${what} isn't a Google client's file: it isn't JSON.`);
    }
    if (file?.web) {
        throw new InvalidRequestError(`${what} is for a web application. Create a client of type "Desktop app" in Google Cloud and use its file.`);
    }
    const { client_id: id, client_secret: secret } = file?.installed ?? {};
    if (typeof id !== 'string' || !id.trim()) {
        throw new InvalidRequestError(`${what} isn't a Google client's file: it has no client ID.`);
    }
    return { clientId: id.trim(), clientSecret: typeof secret === 'string' ? secret.trim() : '' };
}

interface TokenResponse {
    access_token: string;
    refresh_token?: string;
    expires_in: number;
    id_token?: string;
    /** What was granted: Google lets the user untick a scope on the way. */
    scope?: string;
}

/** An id token's email. Read, not verified: it came straight from Google over TLS. */
function emailIn(idToken: string | undefined): string {
    try {
        return JSON.parse(Buffer.from((idToken ?? '').split('.')[1], 'base64url').toString('utf8')).email ?? '';
    } catch {
        return '';
    }
}

const keyOf = (email: string): string => email.trim().toLowerCase();

export function createGmailSignIn(options: GmailSignInOptions): GmailSignIn {
    const { store } = options;
    /** This process's access tokens, by mailbox, and the sign-in each is from. */
    const held = new Map<string, { token: string; expiresAt: number; signInId: string }>();
    /** The sign-in waiting on the browser, if one is. */
    let pending: PendingRedirect | null = null;

    async function requireClient(): Promise<GoogleClient> {
        const client = await options.client();
        if (!client) throw new InvalidRequestError(options.noClient ?? 'There is no Google client to sign in through yet.');
        return client;
    }

    /** The sign-ins that still work: made through this client, for all the app does. */
    async function usable(): Promise<GmailSignInRecord[]> {
        const client = await options.client();
        if (!client) return [];
        return (await store.load()).filter(r => r.refreshToken && r.clientId === client.clientId && r.scope === GMAIL_SCOPE);
    }

    const find = async (email: string): Promise<GmailSignInRecord | undefined> =>
        (await usable()).find(r => keyOf(r.email) === keyOf(email));

    async function requestToken(params: Record<string, string>): Promise<TokenResponse> {
        const { clientId, clientSecret } = await requireClient();
        const request = 'POST /token';
        let res: Response;
        try {
            res = await fetch('https://oauth2.googleapis.com/token', {
                method: 'POST',
                body: new URLSearchParams({
                    client_id: clientId,
                    ...(clientSecret ? { client_secret: clientSecret } : {}),
                    ...params,
                }),
                signal: AbortSignal.timeout(TOKEN_TIMEOUT_MS),
            });
        } catch (err) {
            throw new GmailApiError({
                status: 0,
                reason: '',
                request,
                message: `Can't reach Google's sign-in: ${causeOf(err)}`,
                cause: err,
            });
        }
        const body = await res.json().catch(() => ({})) as Partial<TokenResponse> & {
            error?: string;
            error_description?: string;
        };
        if (!res.ok || !body.access_token) {
            throw new GmailApiError({
                status: res.status,
                reason: body.error ?? '',
                request,
                message: `Google's sign-in refused: ${body.error_description || body.error || `HTTP ${res.status}`}`,
            });
        }
        return body as TokenResponse;
    }

    function keep(record: GmailSignInRecord, tokens: TokenResponse): string {
        held.set(keyOf(record.email), {
            token: tokens.access_token,
            expiresAt: Date.now() + tokens.expires_in * 1000,
            signInId: record.id,
        });
        return tokens.access_token;
    }

    async function signOut(email: string): Promise<void> {
        held.delete(keyOf(email));
        await store.remove(email);
    }

    const cancelSignIn = (): void => pending?.cancel(new AbortedError('gmail', undefined, 'Sign-in cancelled.'));

    return {
        open: url => options.open(url),
        accounts: async () => (await usable()).map(r => r.email),
        cancelSignIn,
        signOut,

        async accessToken(email, rejected) {
            const record = await find(email);
            if (!record) throw new GmailSignInError(`${email} isn't signed in to Google.`);
            const mine = held.get(keyOf(email));
            if (mine && mine.signInId === record.id && mine.token !== rejected && mine.expiresAt - 60_000 > Date.now()) {
                return mine.token;
            }
            try {
                return keep(record, await requestToken({
                    grant_type: 'refresh_token',
                    refresh_token: record.refreshToken,
                }));
            } catch (err) {
                if (!(err instanceof GmailApiError) || err.reason !== 'invalid_grant') throw err;
                // Revoked, six months unused, or the password changed: no use keeping it.
                if ((await find(email))?.id === record.id) await signOut(email);
                throw new GmailSignInError(`The Google sign-in for ${email} has lapsed. Sign in to it again.`);
            }
        },

        async signIn(email) {
            const { clientId } = await requireClient();
            cancelSignIn();

            const verifier = randomBytes(32).toString('base64url');
            const state = randomBytes(16).toString('base64url');
            const redirect = await listenForRedirect(state, options.appName);
            pending = redirect;
            try {
                const redirectUri = `http://127.0.0.1:${redirect.port}`;
                const url = new URL('https://accounts.google.com/o/oauth2/v2/auth');
                url.search = new URLSearchParams({
                    client_id: clientId,
                    response_type: 'code',
                    redirect_uri: redirectUri,
                    scope: SCOPES,
                    state,
                    code_challenge: createHash('sha256').update(verifier).digest('base64url'),
                    code_challenge_method: 'S256',
                    access_type: 'offline',
                    // `consent` as well, so that signing in again gives a refresh token again.
                    prompt: 'consent select_account',
                    ...(email ? { login_hint: email } : {}),
                }).toString();
                await options.open(url.toString());

                const tokens = await requestToken({
                    grant_type: 'authorization_code',
                    code: await redirect.code,
                    redirect_uri: redirectUri,
                    code_verifier: verifier,
                });
                const signedIn = emailIn(tokens.id_token);
                if (!signedIn) throw new GmailSignInError("Google didn't say which mailbox was signed in to.");
                if (email && keyOf(signedIn) !== keyOf(email)) {
                    throw new GmailSignInError(`You signed in to ${signedIn}, not ${email}. Try again and choose ${email}.`);
                }
                if (!tokens.scope?.split(' ').includes(GMAIL_SCOPE)) {
                    throw new GmailSignInError(`Google didn't let the app use ${signedIn}'s email. Sign in again, and leave the box for Gmail ticked.`);
                }
                if (!tokens.refresh_token) {
                    throw new GmailSignInError("Google's sign-in gave no refresh token, so the app couldn't stay signed in.");
                }
                const record: GmailSignInRecord = {
                    id: randomUUID(),
                    refreshToken: tokens.refresh_token,
                    clientId,
                    email: signedIn,
                    scope: GMAIL_SCOPE,
                };
                await store.save(record);
                keep(record, tokens);
                return signedIn;
            } finally {
                // A sign-in started since has a wait of its own.
                if (pending === redirect) pending = null;
                redirect.close();
            }
        },
    };
}
