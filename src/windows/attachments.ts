import { psArray, psInt, psString, runPowerShellJson } from './run';
import { itemLookupScript, SENDER_SMTP_PS, SESSION_PS, stampPs } from './scripts';
import { record, str, toArray } from './json';
import {
    attachmentNotFoundMessage,
    MAX_FILE_STEM,
    RESERVED_FILE_NAME,
    UNSAFE_FILE_NAME_CHARS,
} from '../shared/attachmentMatch';
import { failureTag } from '../errors';
import type { SaveAttachmentsRequest } from '../backend';
import type { SavedAttachment } from '../types';

/** `safeFileName` and `uniqueSavePath` from shared/attachmentMatch.ts, as PowerShell. */
const SAVE_PATH_PS = `
$unsafeChars = ${psString(UNSAFE_FILE_NAME_CHARS)}
$reservedName = ${psString(RESERVED_FILE_NAME)}
$maxStem = ${psInt(MAX_FILE_STEM)}
function Get-SafeFileName([string]$name) {
    $safe = [regex]::Replace($name, $unsafeChars, '_').TrimEnd([char[]]'. ')
    if ($safe -match $reservedName) { $safe = '_' + $safe }
    $ext = [IO.Path]::GetExtension($safe)
    $stem = $safe.Substring(0, $safe.Length - $ext.Length)
    if ($stem.Length -gt $maxStem) { $safe = $stem.Substring(0, $maxStem) + $ext }
    if (-not $safe) { $safe = 'attachment' }
    return $safe
}
function Get-UniqueSavePath([string]$dir, [string]$name) {
    $ext = [IO.Path]::GetExtension($name)
    $stem = $name.Substring(0, $name.Length - $ext.Length)
    $candidate = [IO.Path]::Combine($dir, $name)
    $n = 1
    while (Test-Path -LiteralPath $candidate) {
        $candidate = [IO.Path]::Combine($dir, "$stem ($n)$ext")
        $n++
    }
    return $candidate
}
`;

/**
 * Every name is matched before anything is written, so one bad name leaves no files
 * behind. Matched as `pickAttachments` does.
 */
export async function saveEmailAttachments(request: SaveAttachmentsRequest): Promise<SavedAttachment[]> {
    const notFound = attachmentNotFoundMessage({
        fileName: '$wanted',
        senderEmail: '$senderSmtp',
        subject: '$subject',
        receivedTime: '$received',
        present: '$present',
    });
    const output = await runPowerShellJson(`${SESSION_PS}
${itemLookupScript(request.email)}
${SENDER_SMTP_PS}
${SAVE_PATH_PS}
$destDir = ${psString(request.destDir)}
$subject = ''
try { $subject = [string]$item.Subject } catch {}
$senderName = ''
try { $senderName = [string]$item.SenderName } catch {}
$received = ''
try { $received = ${stampPs('$item.ReceivedTime')} } catch {}
$attachments = @()
$names = @()
foreach ($att in $item.Attachments) {
    $name = ''
    try { $name = [string]$att.FileName } catch {}
    $attachments += $att
    $names += $name
}
$picks = @()
$picked = @{}
foreach ($wanted in ${psArray(request.fileNames)}) {
    $normalized = ($wanted -replace '\\s+', ' ').Trim()
    $matching = @()
    for ($i = 0; $i -lt $names.Count; $i++) { if ($names[$i] -ceq $wanted) { $matching += $i } }
    for ($i = 0; $i -lt $names.Count; $i++) { if (($names[$i] -replace '\\s+', ' ').Trim() -ieq $normalized) { $matching += $i } }
    if ($matching.Count -eq 0) {
        $present = @($names | Where-Object { $_ }) -join ', '
        if (-not $present) { $present = '(none)' }
        throw "${failureTag('NOT_FOUND', 'attachment')}${notFound}"
    }
    $index = $matching[0]
    foreach ($i in $matching) { if (-not $picked.ContainsKey($i)) { $index = $i; break } }
    $picked[$index] = $true
    $picks += $attachments[$index]
}
$rows = @()
foreach ($att in $picks) {
    $fileName = [string]$att.FileName
    $savePath = Get-UniqueSavePath $destDir (Get-SafeFileName $fileName)
    $att.SaveAsFile($savePath)
    $rows += [PSCustomObject]@{
        path         = $savePath
        fileName     = $fileName
        subject      = $subject.Trim()
        senderName   = $senderName
        senderEmail  = $senderSmtp
        receivedTime = $received
    }
}
ConvertTo-Json -Compress -Depth 3 -InputObject @($rows)
`, 'standard');
    return toArray(output).map(row => {
        const e = record(row);
        return {
            path: str(e.path),
            fileName: str(e.fileName),
            subject: str(e.subject),
            senderName: str(e.senderName),
            senderEmail: str(e.senderEmail),
            receivedTime: str(e.receivedTime),
        };
    });
}
