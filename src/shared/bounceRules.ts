// What counts as a bounce, for every platform. Windows' PowerShell is generated from
// these rules (see windows/bounces.ts); the others apply them here.
//
// The wording is deliberately specific: what matches is often deleted next, so ordinary
// mail that mentions a "delivery" must not.

/** Subject fragments only a mail system writes. */
export const BOUNCE_SUBJECT_PHRASES: readonly string[] = [
    'undeliverable',
    'message blocked',
    'mail delivery failed',
    'delivery status notification (failure)',
    'delivery has failed',
    'failure notice',
    'undelivered mail returned to sender',
    'returned mail',
];

/** Fragments of a mail daemon's ADDRESS. */
export const BOUNCE_DAEMON_ADDRESSES: readonly string[] = [
    'mailer-daemon',
    'mailer_daemon',
    'postmaster@',
    'mail-daemon',
    'maildelivery',
];

/** Fragments of a mail daemon's DISPLAY NAME. */
export const BOUNCE_DAEMON_NAMES: readonly string[] = [
    'mail delivery subsystem',
    'mail delivery system',
    'microsoft outlook',
    'postmaster',
    'mailer-daemon',
    'mail administrator',
    'internet mail delivery',
];

/** MessageClass prefix Exchange stamps on a non-delivery report. */
export const NDR_MESSAGE_CLASS_PREFIX = 'REPORT.IPM.Note.NDR';

/**
 * The same signal for macOS and Gmail, which have no MessageClass: the headers of a
 * delivery-status notification (RFC 3464). Both have to be there, as `multipart/report`
 * alone can be a read receipt.
 */
export const DSN_HEADER_MARKERS: readonly string[] = ['multipart/report', 'delivery-status'];

/** Never reported as a failed recipient: they are the bounce's own author. */
export const DAEMON_SELF_ADDRESSES: readonly string[] = ['mailer-daemon', 'postmaster', 'mail-daemon'];

/** Per bounce: one for a mailing list can name hundreds. */
export const MAX_FAILED_RECIPIENTS = 5;

export const BOUNCE_REASON = {
    ndr: 'Non-delivery report (NDR)',
    daemon: 'From mail-delivery system',
    subjectPhrase: (phrase: string) => `Bounce subject phrase: '${phrase}'`,
} as const;

/** Why this item is a bounce, by the strongest signal that applies, or '' if it isn't. */
export function bounceReason(item: {
    subject?: string;
    senderName?: string;
    senderEmail?: string;
    /** By its MessageClass on Windows, and by its headers elsewhere. */
    isNonDeliveryReport?: boolean;
}): string {
    if (item.isNonDeliveryReport) return BOUNCE_REASON.ndr;

    const senderEmail = (item.senderEmail || '').toLowerCase();
    if (BOUNCE_DAEMON_ADDRESSES.some(fragment => senderEmail.includes(fragment))) return BOUNCE_REASON.daemon;
    const senderName = (item.senderName || '').toLowerCase();
    if (BOUNCE_DAEMON_NAMES.some(fragment => senderName.includes(fragment))) return BOUNCE_REASON.daemon;
    const subject = (item.subject || '').toLowerCase();
    const phrase = BOUNCE_SUBJECT_PHRASES.find(p => subject.includes(p));
    return phrase ? BOUNCE_REASON.subjectPhrase(phrase) : '';
}

export const BODY_ADDRESS_PATTERN = '[A-Za-z0-9._%+\\-]+@[A-Za-z0-9.\\-]+\\.[A-Za-z]{2,}';

/**
 * The addresses a bounce names as failed, best effort. The account's own and the daemon's
 * are in nearly every bounce, so they are dropped.
 */
export function failedRecipients(body: string, accountAddress: string): string[] {
    if (!body) return [];
    const target = (accountAddress || '').toLowerCase();
    const found: string[] = [];
    for (const match of body.matchAll(new RegExp(BODY_ADDRESS_PATTERN, 'g'))) {
        const address = match[0].toLowerCase().replace(/\.+$/, '');
        if (address === target) continue;
        if (DAEMON_SELF_ADDRESSES.some(fragment => address.includes(fragment))) continue;
        if (found.includes(address)) continue;
        found.push(address);
        if (found.length >= MAX_FAILED_RECIPIENTS) break;
    }
    return found;
}
