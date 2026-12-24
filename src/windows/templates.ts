import { psBool, psInt, psString, runPowerShellJson, scriptInput } from './run';
import { accountScript, DELIVERY_STORE_PS, FIND_FOLDER_PS, stampPs } from './scripts';
import { bool, record, str, toArray } from './json';
import {
    EMBEDDED_IMAGE_SOURCE,
    MAX_TEMPLATE_HTML,
    TEMPLATE_PREVIEW_CHARS,
    TEMPLATE_SEARCH_DEPTH,
} from '../shared/templateLimits';
import { findTemplateMarkers, MARKER_TOKEN_SOURCE } from '../templateBody';
import type { ReadTemplatesRequest, SaveTemplateRequest } from '../backend';
import type { SaveTemplateResult, TemplateFolderResult } from '../types';

/**
 * A missing folder is reported, with the top-level folder names, rather than thrown, so
 * that a caller can offer to create it.
 */
export async function readTemplateEmails(request: ReadTemplatesRequest): Promise<TemplateFolderResult> {
    const output = await runPowerShellJson(`${accountScript(request.account)}
${DELIVERY_STORE_PS}
$root = $store.GetRootFolder()
${FIND_FOLDER_PS}
$folder = Find-FolderByName $root ${psString(request.folder)} ${psInt(TEMPLATE_SEARCH_DEPTH)}
if ($folder -eq $null) {
    $names = @()
    foreach ($f in $root.Folders) { $names += [string]$f.Name }
    ConvertTo-Json -Compress -Depth 3 -InputObject ([PSCustomObject]@{ folderFound = $false; folderPath = ''; templates = @(); availableFolders = @($names) })
    exit 0
}
$includeBody = ${psBool(request.includeBody)}
$wanted = ${psString(request.subject ?? '')}
$limit = ${psInt(request.limit)}
$maxHtml = ${psInt(MAX_TEMPLATE_HTML)}
$previewChars = ${psInt(TEMPLATE_PREVIEW_CHARS)}
$items = $folder.Items
$items.Sort('[LastModificationTime]', $true)
$rows = @()
$count = $items.Count
# With a subject the whole folder is scanned: the one wanted need not be among the newest.
for ($i = 1; $i -le $count -and $rows.Count -lt $limit; $i++) {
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
    $preview = ''
    $markers = ''
    if ($includeBody) {
        try { $html = [string]$item.HTMLBody } catch {}
        $html = [regex]::Replace($html, ${psString(EMBEDDED_IMAGE_SOURCE)}, '', [Text.RegularExpressions.RegexOptions]::IgnoreCase)
        if ($html.Length -gt $maxHtml) { $html = $html.Substring(0, $maxHtml) }
    } else {
        # A short preview, and the markers, scanned here so that the body needn't cross stdout.
        $plain = ''
        try { $plain = [string]$item.Body } catch {}
        $found = @()
        foreach ($m in [regex]::Matches($plain, ${psString(MARKER_TOKEN_SOURCE)})) {
            $token = $m.Value -replace '\\s', ''
            if ($found -notcontains $token) { $found += $token }
        }
        $markers = $found -join ' '
        $preview = $plain.Trim()
        if ($preview.Length -gt $previewChars) { $preview = $preview.Substring(0, $previewChars) }
    }
    $modified = ''
    try { $modified = ${stampPs('$item.LastModificationTime')} } catch {}
    $rows += [PSCustomObject]@{
        entryId      = [string]$item.EntryID
        subject      = $subject
        htmlBody     = $html
        bodyPreview  = $preview
        markers      = $markers
        lastModified = $modified
    }
}
ConvertTo-Json -Depth 4 -InputObject ([PSCustomObject]@{
    folderFound      = $true
    folderPath       = [string]$folder.FolderPath
    templates        = @($rows)
    availableFolders = @()
})
`, 'standard');
    const e = record(output);
    return {
        folderFound: bool(e.folderFound),
        folderPath: str(e.folderPath),
        templates: toArray(e.templates).map(row => {
            const t = record(row);
            const html = str(t.htmlBody);
            // Without the HTML, the markers the script found in the plain text stand in.
            const markers = findTemplateMarkers(request.includeBody ? html : str(t.markers));
            return {
                entryId: str(t.entryId),
                subject: str(t.subject),
                htmlBody: html,
                bodyPreview: str(t.bodyPreview),
                sections: markers.sections,
                placeholders: markers.placeholders,
                lastModified: str(t.lastModified),
            };
        }),
        availableFolders: toArray(e.availableFolders).map(str),
    };
}

export async function saveTemplateEmail(request: SaveTemplateRequest): Promise<SaveTemplateResult> {
    const body = scriptInput('template-body', request.htmlBody);
    try {
        const output = await runPowerShellJson(`${accountScript(request.account)}
${DELIVERY_STORE_PS}
$root = $store.GetRootFolder()
${FIND_FOLDER_PS}
$folderName = ${psString(request.folder)}
$folder = Find-FolderByName $root $folderName ${psInt(TEMPLATE_SEARCH_DEPTH)}
$folderCreated = $false
if ($folder -eq $null) {
    $folder = $root.Folders.Add($folderName)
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
