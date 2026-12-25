import { psInt, psString, runPowerShellJson, scriptInput } from './run';
import { accountScript, DELIVERY_STORE_PS, FIND_FOLDER_PS, stampPs } from './scripts';
import { bool, record, str, toArray } from './json';
import {
    EMBEDDED_IMAGE_SOURCE,
    MAX_TEMPLATE_HTML,
    noTemplateFolder,
    TEMPLATE_FOLDER,
    TEMPLATE_SEARCH_DEPTH,
} from '../shared/templateLimits';
import { failureTag } from '../errors';
import { findTemplateMarkers } from '../templateBody';
import type { ListTemplatesRequest, SaveTemplateRequest } from '../backend';
import type { SaveTemplateResult, TemplateEmail } from '../types';

/** Binds `$root`, and `$folder` to the template folder or null. Requires `$store`. */
const TEMPLATE_FOLDER_PS = `
$root = $store.GetRootFolder()
${FIND_FOLDER_PS}
$folder = Find-FolderByName $root ${psString(TEMPLATE_FOLDER)} ${psInt(TEMPLATE_SEARCH_DEPTH)}
`;

export async function listTemplates(request: ListTemplatesRequest): Promise<TemplateEmail[]> {
    const output = await runPowerShellJson(`${accountScript(request.account)}
${DELIVERY_STORE_PS}
${TEMPLATE_FOLDER_PS}
if ($folder -eq $null) {
    $names = @()
    foreach ($f in $root.Folders) { $names += [string]$f.Name }
    throw "${failureTag('NOT_FOUND', 'folder')}${noTemplateFolder('$target')}$($names -join ', ')"
}
$wanted = ${psString(request.subject ?? '')}
$maxHtml = ${psInt(MAX_TEMPLATE_HTML)}
$items = $folder.Items
$items.Sort('[LastModificationTime]', $true)
$rows = @()
$count = $items.Count
for ($i = 1; $i -le $count; $i++) {
    $item = $null
    try { $item = $items.Item($i) } catch { continue }
    if ($item -eq $null) { continue }
    $class = 0
    try { $class = [int]$item.Class } catch {}
    if ($class -ne 43) { continue }
    $subject = ''
    try { $subject = ([string]$item.Subject).Trim() } catch {}
    if ($wanted -and $subject -ine $wanted) { continue }
    $html = ''
    try { $html = [string]$item.HTMLBody } catch {}
    $html = [regex]::Replace($html, ${psString(EMBEDDED_IMAGE_SOURCE)}, '', [Text.RegularExpressions.RegexOptions]::IgnoreCase)
    if ($html.Length -gt $maxHtml) { $html = $html.Substring(0, $maxHtml) }
    $modified = ''
    try { $modified = ${stampPs('$item.LastModificationTime')} } catch {}
    $rows += [PSCustomObject]@{
        entryId      = [string]$item.EntryID
        subject      = $subject
        htmlBody     = $html
        lastModified = $modified
    }
}
ConvertTo-Json -Depth 3 -InputObject @($rows)
`, 'standard');
    return toArray(output).map(row => {
        const t = record(row);
        const htmlBody = str(t.htmlBody);
        return {
            entryId: str(t.entryId),
            subject: str(t.subject),
            htmlBody,
            ...findTemplateMarkers(htmlBody),
            lastModified: str(t.lastModified),
        };
    });
}

export async function saveTemplate(request: SaveTemplateRequest): Promise<SaveTemplateResult> {
    const body = scriptInput('template-body', request.htmlBody);
    try {
        const output = await runPowerShellJson(`${accountScript(request.account)}
${DELIVERY_STORE_PS}
${TEMPLATE_FOLDER_PS}
$folderCreated = $false
if ($folder -eq $null) {
    $folder = $root.Folders.Add(${psString(TEMPLATE_FOLDER)})
    $folderCreated = $true
}
$mail = $outlook.CreateItem(0)
$mail.Subject = ${psString(request.subject)}
$mail.HTMLBody = [IO.File]::ReadAllText(${psString(body.path)}, [Text.Encoding]::UTF8)
$mail.Save()
[void]$mail.Move($folder)
ConvertTo-Json -Compress -InputObject ([PSCustomObject]@{ folderPath = [string]$folder.FolderPath; folderCreated = $folderCreated })
`, 'standard');
        const e = record(output);
        return { folderPath: str(e.folderPath), folderCreated: bool(e.folderCreated) };
    } finally {
        body.cleanup();
    }
}
