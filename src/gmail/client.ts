// Talking to the Gmail API: one request at a time, within Google's quota.
//
// A request that changes the mailbox is sent again only when Google said it didn't
// act on it, or when acting twice comes to the same: an email whose sending ended
// with no answer may have gone, and must not go twice.
import { randomUUID } from 'crypto';
import { setTimeout as sleep } from 'timers/promises';
import {
    AbortedError,
    GmailApiError,
    NotFoundError,
    OutlookError,
    PermissionDeniedError,
    TimeoutError
} from '../errors';
import { getConfig, reportRun, type RunBudget, timeoutFor } from '../runtime';

const API = 'https://gmail.googleapis.com/gmail/v1/users/me/';
const UPLOAD_API = 'https://gmail.googleapis.com/upload/gmail/v1/users/me/';

/**
 * Where the mail comes from: the mailboxes signed in to, and a token for each.
 *
 * Signing in belongs to the caller. This package never sees a password, a
 * refresh token or a client secret, only access tokens as it needs them.
 */
export interface GmailAccess {
    /** The addresses of the mailboxes that can be reached. Asked again on every call. */
    accounts(): readonly string[] | Promise<readonly string[]>;

    /**
     * An access token for one of them, allowed `gmail.modify`; `gmail.readonly` is
     * enough for the reading operations.
     * `rejected` is the token Google has just refused, when there is one, so a
     * cached copy of it isn't handed back.
     */
    accessToken(account: string, rejected?: string): string | Promise<string>;

    /**
     * Open a page in the browser: where Gmail shows an email, or a draft to finish.
     * Without it, whatever would open a window is refused.
     */
    open?(url: string): void | Promise<void>;
}

// ── Quota ────────────────────────────────────────────────────────────────
//
// Google allows a user 6,000 units a minute and refuses what goes over, so
// requests are paced here rather than sent and refused.

/** What each request costs, in Google's quota units. */
export const QUOTA_COST = {
    labels: 1,
    list: 5,
    metadata: 20,
    full: 60,
    attachment: 20,
    sendAs: 1,
    modify: 5,
    trash: 20,
    draft: 10,
    insert: 25,
    send: 100,
} as const;

/** A little under Google's 6,000, which other programs signed in as the user share. */
export const UNITS_PER_MINUTE = 5_400;

const MINUTE_MS = 60_000;

/** A request's units, and when it is to be sent, in epoch milliseconds. */
export interface Booking {
    at: number;
    units: number;
}

/**
 * Book `units` at the earliest time that keeps every minute within the quota,
 * and return that time. `bookings` is in time order and is kept so; those more
 * than a minute old are dropped.
 */
export function book(bookings: Booking[], units: number, now: number): number {
    while (bookings.length > 0 && bookings[0].at <= now - MINUTE_MS) bookings.shift();
    // Never ahead of one already waiting, so requests go out in the order made.
    let at = Math.max(now, bookings.at(-1)?.at ?? 0);
    const counted = bookings.filter(b => b.at > at - MINUTE_MS);
    let spent = counted.reduce((sum, b) => sum + b.units, 0);
    // Then as the oldest pass out of the minute, until enough of them have.
    for (const booking of counted) {
        if (spent + units <= UNITS_PER_MINUTE) break;
        at = booking.at + MINUTE_MS;
        spent -= booking.units;
    }
    bookings.push({ at, units });
    return at;
}

/** Each mailbox's last minute of requests, and those waiting. */
const booked = new Map<string, Booking[]>();

// ── Requests ─────────────────────────────────────────────────────────────

/** How many requests one operation has under way at a time. */
const CONCURRENCY = 8;

/** Tries at a request Google was too busy to answer, the first included. */
const MAX_TRIES = 6;

/** Google's own words for "too many requests", which it sends as a 403 as well as a 429. */
const RATE_REASONS = new Set(['rateLimitExceeded', 'userRateLimitExceeded', 'RATE_LIMIT_EXCEEDED']);

export type Query = Readonly<Record<string, string | number | boolean | readonly string[] | undefined>>;

/** The longest a timer can be set for: about 25 days. */
const MAX_TIMER_MS = 2 ** 31 - 1;

/** Said of a send that ended with no clear answer. */
const MAY_HAVE_GONE = '. It may have gone through all the same: look in Gmail before trying again';

/** What a request that changes the mailbox carries. */
interface Payload {
    body: string | Buffer | undefined;
    contentType: string;
    /** Whether doing it twice comes to the same as once. */
    repeatable: boolean;
}

interface GoogleError {
    message: string;
    reason: string;
}

function googleError(body: unknown, status: number): GoogleError {
    const error = (body as {
        error?: { message?: string; errors?: { reason?: string }[]; details?: { reason?: string }[] };
    } | null)?.error;
    return {
        message: error?.message || `HTTP ${status}`,
        reason: error?.errors?.[0]?.reason ?? error?.details?.find(d => d.reason)?.reason ?? '',
    };
}

/**
 * Whether an operation was ended before its work was, by its caller or by its time
 * running out. A batch stops at that, where one bad item is only reported.
 */
export const isCutOff = (error: unknown): boolean => error instanceof AbortedError || error instanceof TimeoutError;

/** One operation's requests to one mailbox, sharing a time budget. */
export class GmailSession {
    private readonly signal: AbortSignal;
    private readonly timeoutMs: number;
    private readonly outOfTime = new AbortController();
    private timer: NodeJS.Timeout | undefined;
    private token: Promise<string> | undefined;

    constructor(readonly account: string, private readonly access: GmailAccess, budget: RunBudget) {
        const { signal } = getConfig();
        this.timeoutMs = timeoutFor(budget);
        this.signal = AbortSignal.any(signal ? [signal, this.outOfTime.signal] : [this.outOfTime.signal]);
        this.endIn(this.timeoutMs);
    }

    /** GET `path` below the mailbox, as JSON. A 404 is a NOT_FOUND email. */
    async get<T>(path: string, query: Query, units: number): Promise<T> {
        const url = new URL(path, API);
        for (const [name, value] of Object.entries(query)) {
            if (value === undefined) continue;
            for (const item of Array.isArray(value) ? value : [value]) url.searchParams.append(name, String(item));
        }
        return this.run<T>(url, units);
    }

    /** POST `body` to `path` below the mailbox, as JSON. */
    async post<T>(path: string, body: unknown, units: number, { repeatable = false } = {}): Promise<T> {
        return this.run<T>(new URL(path, API), units, {
            body: body === undefined ? undefined : JSON.stringify(body), contentType: 'application/json', repeatable,
        });
    }

    /** POST an email as it will be sent, with what Gmail is to know about it beside it. */
    async upload<T>(path: string, about: object, email: Buffer, units: number): Promise<T> {
        const url = new URL(path, UPLOAD_API);
        url.searchParams.set('uploadType', 'multipart');
        const boundary = `upload_${randomUUID()}`;
        const body = Buffer.concat([
            Buffer.from(`--${boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${JSON.stringify(about)}\r\n`
                + `--${boundary}\r\nContent-Type: message/rfc822\r\n\r\n`),
            email,
            Buffer.from(`\r\n--${boundary}--\r\n`),
        ]);
        return this.run<T>(url, units, {
            body,
            contentType: `multipart/related; boundary=${boundary}`,
            repeatable: false
        });
    }

    /** Run `fn` over `items` a few at a time, keeping their order. The first failure stops the rest. */
    async map<T, R>(items: readonly T[], fn: (item: T) => Promise<R>): Promise<R[]> {
        const results = new Array<R>(items.length);
        let next = 0;
        let failed = false;
        const worker = async (): Promise<void> => {
            while (!failed && next < items.length) {
                const index = next++;
                try {
                    results[index] = await fn(items[index]);
                } catch (error) {
                    failed = true;
                    throw error;
                }
            }
        };
        await Promise.all(Array.from({ length: Math.min(CONCURRENCY, items.length) }, worker));
        return results;
    }

    private async run<T>(url: URL, units: number, payload?: Payload): Promise<T> {
        // What was asked for, without the token or the email: neither belongs in a log.
        const request = `${payload ? 'POST' : 'GET'} ${url.pathname}${url.search}`;
        const startedAt = Date.now();
        try {
            const result = await this.send<T>(url, request, units, payload);
            reportRun({ runner: 'gmail', script: request, durationMs: Date.now() - startedAt });
            return result;
        } catch (caught) {
            // Ended while it waited its turn, or for a token: Google never had it. What was
            // ended after that is an error of the package's own already.
            const error = this.signal.aborted && !(caught instanceof OutlookError) ? this.cutOff(request) : caught;
            reportRun({
                runner: 'gmail',
                script: request,
                durationMs: Date.now() - startedAt,
                error: error instanceof Error ? error.message : String(error),
            });
            throw error;
        }
    }

    private async send<T>(url: URL, request: string, units: number, payload?: Payload): Promise<T> {
        const repeatable = payload?.repeatable ?? true;
        let renewed = false;
        for (let attempt = 1; ; attempt++) {
            await this.afford(units);
            const using = this.token ??= this.freshToken();
            const token = await this.unlessCutOff(using);
            let response: Response;
            let body: unknown;
            try {
                response = await fetch(url, {
                    ...(payload ? { method: 'POST', body: payload.body as RequestInit['body'] } : {}),
                    headers: {
                        Authorization: `Bearer ${token}`, Accept: 'application/json',
                        ...(payload?.body === undefined ? {} : { 'Content-Type': payload.contentType }),
                    },
                    signal: this.signal,
                });
                body = JSON.parse(await response.text() || 'null');
            } catch (error) {
                if (this.signal.aborted) throw this.cutOff(request, repeatable ? '' : MAY_HAVE_GONE);
                if (repeatable && attempt < MAX_TRIES) {
                    await this.backOff(attempt);
                    continue;
                }
                throw new GmailApiError({
                    status: 0,
                    reason: '',
                    request,
                    message: `Can't reach Gmail: ${causeOf(error)}${repeatable ? '' : MAY_HAVE_GONE}`,
                    cause: error,
                });
            }
            if (response.ok) return body as T;

            const { message, reason } = googleError(body, response.status);
            if (response.status === 401 && !renewed) {
                // Expired or revoked since it was got: once more, with a new one.
                // Requests refused together share the one renewal.
                renewed = true;
                if (this.token === using) this.token = this.freshToken(token);
                // Waited for here, before a turn is: a sign-in that has lapsed is heard of now,
                // and not left for no one to catch while the quota has no room.
                await this.unlessCutOff(this.token!);
                continue;
            }
            const busy = response.status === 429 || (response.status >= 500 && repeatable)
                || (response.status === 403 && RATE_REASONS.has(reason));
            if (busy && attempt < MAX_TRIES) {
                await this.backOff(attempt, Number(response.headers.get('retry-after')));
                continue;
            }
            if (response.status === 404) {
                throw new NotFoundError('email', `No email in ${this.account} has that id. It may have been deleted.`);
            }
            if (!busy && (response.status === 401 || response.status === 403)) {
                throw new PermissionDeniedError(`Google refused access to ${this.account}: ${message}`);
            }
            const unsure = !repeatable && response.status >= 500 ? MAY_HAVE_GONE : '';
            throw new GmailApiError({ status: response.status, reason, request, message: message + unsure });
        }
    }

    private async freshToken(rejected?: string): Promise<string> {
        return this.access.accessToken(this.account, rejected);
    }

    /**
     * Wait until the quota has room for `units`.
     *
     * An operation's own budget is there to end a request Google never answers, so it
     * starts again from when each one may go: a search of a busy mailbox waits its turn
     * for minutes with nothing wrong. A ceiling its caller set is never moved.
     */
    private async afford(units: number): Promise<void> {
        const key = this.account.toLowerCase();
        let bookings = booked.get(key);
        if (!bookings) booked.set(key, bookings = []);
        const now = Date.now();
        const wait = book(bookings, units, now) - now;
        if (getConfig().timeoutMs === undefined) this.endIn(wait + this.timeoutMs);
        if (wait > 0) await sleep(wait, undefined, { signal: this.signal });
    }

    /** End the operation `ms` from now, rather than when it was going to. */
    private endIn(ms: number): void {
        if (this.timeoutMs === 0) return;
        clearTimeout(this.timer);
        // Unreferenced, so it never keeps a finished program running.
        this.timer = setTimeout(() => this.outOfTime.abort(), Math.min(ms, MAX_TIMER_MS)).unref();
    }

    /**
     * What `answer` gives, unless the operation ends first. A token comes from the caller's
     * own code, which can't be stopped from here, only no longer waited for.
     */
    private unlessCutOff<T>(answer: Promise<T>): Promise<T> {
        return new Promise((resolve, reject) => {
            const leave = (): void => reject(this.signal.reason);
            if (this.signal.aborted) leave();
            this.signal.addEventListener('abort', leave, { once: true });
            void answer.then(resolve, reject).finally(() => this.signal.removeEventListener('abort', leave));
        });
    }

    private async backOff(attempt: number, retryAfterSeconds = 0): Promise<void> {
        const step = 1_000 * 2 ** (attempt - 1);
        const wait = Math.max(step + Math.random() * step, (retryAfterSeconds || 0) * 1_000);
        await sleep(wait, undefined, { signal: this.signal });
    }

    /** The error for a request the operation ended before the answer to; `after` is what else there is to say. */
    private cutOff(request: string, after = ''): OutlookError {
        const callers = getConfig().signal;
        if (callers?.aborted) {
            return new AbortedError('gmail', callers.reason, `gmail run was aborted by the caller${after}.`);
        }
        return new TimeoutError({
            runner: 'gmail',
            timeoutMs: this.timeoutMs,
            script: request,
            message: `gmail run exceeded its ${this.timeoutMs}ms budget and was killed${after}.`,
        });
    }
}

/** What went wrong on the network: fetch says only "fetch failed", and why in its cause. */
export function causeOf(error: unknown): string {
    if (!(error instanceof Error)) return String(error);
    return error.cause instanceof Error && error.cause.message ? error.cause.message : error.message;
}
