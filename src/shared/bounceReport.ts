import type { SentRecipientGroup } from '../backend';
import type { Bounce, BouncedSend, BounceReport } from '../types';

function distinctLowerCase(addresses: readonly string[]): string[] {
    return [...new Set(addresses.map(address => address.trim().toLowerCase()).filter(Boolean))];
}

/**
 * The sent messages with a bounced recipient, newest first, and the bounced addresses
 * none of them account for. Kept per message, since what a failure means depends on who
 * else that message reached.
 */
export function buildBounceReport(bounces: readonly Bounce[], sent: readonly SentRecipientGroup[]): BounceReport {
    const bounced = distinctLowerCase(bounces.flatMap(bounce => bounce.failedRecipients));
    const bouncedSet = new Set(bounced);
    const matched = new Set<string>();
    const sends: BouncedSend[] = [];

    const newestFirst = [...sent].sort((a, b) => b.sentOn.localeCompare(a.sentOn));
    for (const message of newestFirst) {
        const recipients = distinctLowerCase(message.recipients);
        const failedRecipients = recipients.filter(address => bouncedSet.has(address));
        if (failedRecipients.length === 0) continue;
        failedRecipients.forEach(address => matched.add(address));
        sends.push({
            entryId: message.entryId,
            subject: message.subject,
            sentOn: message.sentOn,
            recipients,
            failedRecipients,
            allFailed: failedRecipients.length === recipients.length,
        });
    }

    return {
        bouncedAddresses: bounced,
        sends,
        unmatchedAddresses: bounced.filter(address => !matched.has(address)).sort(),
    };
}
