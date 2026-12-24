import { runPowerShellJson } from './run';
import { SESSION_PS } from './scripts';
import { strList } from './json';

/**
 * Walks the top-level stores as well as Accounts, as a mailbox mounted as a secondary
 * store has no Account object. A store counts only when its name is an address: a data
 * file's ("Archive") is no mailbox.
 */
export async function getAccounts(): Promise<string[]> {
    const output = await runPowerShellJson(`${SESSION_PS}
$seen = @{}
$accounts = @()
foreach ($a in $ns.Accounts) {
    $address = [string]$a.SmtpAddress
    if ($address -and -not $seen.ContainsKey($address.ToLower())) { $seen[$address.ToLower()] = $true; $accounts += $address }
}
foreach ($f in $ns.Folders) {
    $name = [string]$f.Name
    if ($name -match '@' -and -not $seen.ContainsKey($name.ToLower())) { $seen[$name.ToLower()] = $true; $accounts += $name }
}
ConvertTo-Json -Compress -InputObject @($accounts)
`, 'quick');
    return strList(output);
}
