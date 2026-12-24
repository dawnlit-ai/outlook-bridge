import { runOsaScript } from './run';
import { profileRefusal, readProfileAccounts } from './profile';
import { LIST_ACCOUNTS_SNIPPET } from './scripts';
import { OutlookError } from '../errors';

/**
 * The profile is read as well as AppleScript, which can't see every mailbox (see
 * profile.ts). When neither finds one and macOS refused the profile, that refusal is the
 * answer, not an empty list.
 */
export async function getAccounts(): Promise<string[]> {
    const [raw, profile] = await Promise.all([
        runOsaScript(`${LIST_ACCOUNTS_SNIPPET}
set AppleScript's text item delimiters to linefeed
return acctList as string`, 'quick'),
        readProfileAccounts(),
    ]);
    const accounts = raw.split('\n').map(s => s.trim()).filter(Boolean);
    const seen = new Set(accounts.map(a => a.toLowerCase()));
    for (const { emailAccount } of profile) {
        if (seen.has(emailAccount.toLowerCase())) continue;
        seen.add(emailAccount.toLowerCase());
        accounts.push(emailAccount);
    }
    if (accounts.length === 0) {
        const refusal = await profileRefusal();
        if (refusal) throw new OutlookError('PERMISSION_DENIED', `No Outlook mailbox could be listed. ${refusal}`);
    }
    return accounts;
}
