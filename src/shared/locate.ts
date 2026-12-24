// Finding an email again from what was kept about it: how narrow the search can be, and
// which of its results is the email. This never guesses: every field given has to agree,
// and at least two are needed, since a subject alone names a whole thread.
import { threadSubject } from '../mail';
import { OutlookError } from '../errors';
import type { RawEmail } from '../backend';

export interface WantedEmail {
    readonly subject?: string;
    readonly sender?: string;
    readonly receivedTime?: string;
}

/** `yyyy-MM-dd`, optionally followed by ` HH:mm`. */
const STAMP = /^\d{4}-\d{2}-\d{2}([ T]\d{2}:\d{2})?/;

const ADDRESS = /[^\s<>,;"']+@[^\s<>,;"']+/;

const DAY_MS = 86_400_000;

const subjectKey = (subject: string): string => threadSubject(subject).toLowerCase();

/** The stamp as listings write it, or '' for anything else, which then counts as not given. */
function stampOf(receivedTime: string | undefined): string {
    const match = STAMP.exec((receivedTime ?? '').trim());
    return match ? match[0].replace('T', ' ') : '';
}

function recordedCount(wanted: WantedEmail): number {
    return (wanted.subject ? 1 : 0) + (wanted.sender ? 1 : 0) + (stampOf(wanted.receivedTime) ? 1 : 0);
}

export function requireDescribed(wanted: WantedEmail): void {
    if (recordedCount(wanted) < 2) {
        throw new OutlookError('INVALID_REQUEST', 'Describe the email by at least two of subject, sender and receivedTime (as yyyy-MM-dd HH:mm): '
            + 'a subject alone names every message in its thread.',
        );
    }
}

/**
 * A glob to narrow the search: the longest run of plain characters in the subject, as an
 * apostrophe or a `*` could upset a store's query. It only has to be selective, since
 * each result is judged on its whole subject.
 */
export function subjectPrefilter(subject: string | undefined): string | undefined {
    const longest = (threadSubject(subject ?? '').match(/[A-Za-z0-9 ._-]+/g) ?? [])
        .map(run => run.trim())
        .sort((a, b) => b.length - a.length)[0] ?? '';
    return longest.length >= 4 ? `*${longest}*` : undefined;
}

/**
 * How far back to search to cover the day the email arrived. Two days of slack cover any
 * timezone, and a search either side of midnight.
 */
export function daysBackFor(receivedTime: string | undefined, fallback: number, now = Date.now()): number {
    const stamp = stampOf(receivedTime);
    if (!stamp) return fallback;
    const day = Date.parse(`${stamp.slice(0, 10)}T00:00:00Z`);
    if (Number.isNaN(day)) return fallback;
    return Math.max(1, Math.floor((now - day) / DAY_MS) + 2);
}

function senderMatches(wanted: string, match: RawEmail): boolean {
    const want = wanted.toLowerCase();
    const address = ADDRESS.exec(want)?.[0];
    if (address) return address === match.senderEmail.trim().toLowerCase();
    const name = match.senderName.trim().toLowerCase();
    return name !== '' && (want.includes(name) || name.includes(want));
}

/**
 * How well an email answers the description; 0 when any given field disagrees. An exact
 * minute beats the same day, to tell apart two emails from one afternoon.
 */
function matchScore(wanted: WantedEmail, match: RawEmail): number {
    if (recordedCount(wanted) < 2) return 0;

    const wantSubject = wanted.subject ? subjectKey(wanted.subject) : '';
    if (wantSubject && subjectKey(match.subject) !== wantSubject) return 0;
    if (wanted.sender && !senderMatches(wanted.sender, match)) return 0;

    const stamp = stampOf(wanted.receivedTime);
    const found = match.receivedTime.trim();
    const sameDay = stamp !== '' && stamp.slice(0, 10) === found.slice(0, 10);
    const sameMinute = sameDay && stamp.length >= 16 && stamp.slice(0, 16) === found.slice(0, 16);
    if (stamp && !sameDay) return 0;

    return (wantSubject ? 1 : 0) + (wanted.sender ? 2 : 0) + (sameMinute ? 3 : sameDay ? 1 : 0);
}

export function bestMatch(wanted: WantedEmail, matches: readonly RawEmail[]): RawEmail | null {
    let best: RawEmail | null = null;
    let bestScore = 0;
    for (const match of matches) {
        const score = matchScore(wanted, match);
        if (score > bestScore) {
            best = match;
            bestScore = score;
        }
    }
    return best;
}

/** The accounts, with the one `folderPath` names first. */
export function accountSearchOrder(accounts: readonly string[], folderPath: string | undefined): string[] {
    const path = (folderPath ?? '').toLowerCase();
    if (!path) return [...accounts];
    const named = accounts.filter(account => path.includes(account.toLowerCase()));
    return [...named, ...accounts.filter(account => !named.includes(account))];
}
