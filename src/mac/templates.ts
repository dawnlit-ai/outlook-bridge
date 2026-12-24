// `content` is a message's HTML, as COM's HTMLBody is, which makes templates portable
// between the two platforms.
import {
    asIdList,
    asInt,
    asRow,
    asString,
    boolField,
    field,
    runOsaScript,
    splitFields,
    splitList,
    splitRecords,
    summaryFields,
} from './run';
import {
    accountLookupSnippet,
    FIND_FOLDER_HANDLER,
    folderChainSnippet,
    macFolderPath,
    messageByIdSnippet,
    resolveMacAccount,
    rootFolderSnippet,
} from './scripts';
import {
    EMBEDDED_IMAGE_SOURCE,
    MAX_TEMPLATE_HTML,
    TEMPLATE_PREVIEW_CHARS,
    TEMPLATE_SEARCH_DEPTH,
} from '../shared/templateLimits';
import { findTemplateMarkers } from '../templateBody';
import type { ReadTemplatesRequest, SaveTemplateRequest } from '../backend';
import type { SaveTemplateResult, TemplateEmail, TemplateFolderResult } from '../types';

function stripEmbeddedImages(html: string): string {
    return html.replace(new RegExp(EMBEDDED_IMAGE_SOURCE, 'gi'), '');
}

/**
 * Bodies are read in a second pass, for the chosen templates only: a whole folder of
 * Word-sized ones overruns the output limit.
 */
export async function readTemplateEmails(request: ReadTemplatesRequest): Promise<TemplateFolderResult> {
    const acct = await resolveMacAccount(request.account);
    // Pass 1: find the folder and index it.
    const records = splitRecords(await runOsaScript(`${FIND_FOLDER_HANDLER}
tell application "Microsoft Outlook"
${accountLookupSnippet(acct)}
${rootFolderSnippet(acct, 'root folder', 'rootFolder')}
end tell
set theFolder to my findFolderByName(rootFolder, ${asString(request.folder)}, ${asInt(TEMPLATE_SEARCH_DEPTH)})
tell application "Microsoft Outlook"
    if theFolder is missing value then
        set names to {}
        repeat with f in (mail folders of rootFolder)
            try
                set end of names to (name of f) as string
            end try
        end repeat
        return ${asRow(['"0"', 'my sanitizeList(names)'])}
    end if
    set idList to id of every message of theFolder
    set subjList to subject of every message of theFolder
    try
        set modList to modification date of every message of theFolder
    on error
        set modList to {}
    end try
    set hasMods to ((count of modList) is (count of idList))
    -- The folder may be nested, so its whole chain is reported.
${folderChainSnippet('    ')}
    set out to ${asRow(['"1"', 'my sanitizeList(chainNames)'])}
    repeat with i from 1 to (count of idList)
        set modAt to ""
        if hasMods then set modAt to my isoDate(item i of modList)
        set out to out & ${asRow(['(item i of idList as string)', '(item i of subjList)', 'modAt'])}
    end repeat
    return out
end tell`, 'standard'));

    const header = splitFields(records[0] ?? '');
    if (field(header, 0) !== '1') {
        return { folderFound: false, folderPath: '', templates: [], availableFolders: splitList(field(header, 1)) };
    }
    const chain = splitList(field(header, 1)).reverse();
    const folderPath = chain.length
        ? macFolderPath(request.account, chain[0], chain.slice(1))
        : macFolderPath(request.account, request.folder, []);
    const wanted = (request.subject ?? '').toLowerCase();
    const chosen = records.slice(1)
        .map(record => {
            const parts = splitFields(record);
            return { id: field(parts, 0), subject: field(parts, 1).trim(), lastModified: field(parts, 2) };
        })
        // Newest first, before the cap.
        .sort((a, b) => b.lastModified.localeCompare(a.lastModified))
        .filter(item => !wanted || item.subject.toLowerCase() === wanted)
        .slice(0, request.limit);
    if (chosen.length === 0) return { folderFound: true, folderPath, templates: [], availableFolders: [] };

    // Pass 2: the bodies.
    const bodyProperty = request.includeBody ? 'content' : 'plain text content';
    const bodies = new Map<string, string>();
    const raw = await runOsaScript(`tell application "Microsoft Outlook"
    set out to ""
    repeat with theId in ${asIdList(chosen.map(item => item.id))}
${messageByIdSnippet('        ')}
        if theMsg is not missing value then
            set bodyText to ""
            try
                set bodyText to (${bodyProperty} of theMsg) as string
            end try
            set out to out & ${asRow(['(theId as string)', 'bodyText'])}
        end if
    end repeat
    return out
end tell`, 'standard');
    for (const record of splitRecords(raw)) {
        const parts = splitFields(record);
        bodies.set(field(parts, 0), field(parts, 1));
    }

    const templates: TemplateEmail[] = chosen.map(item => {
        const body = bodies.get(item.id) ?? '';
        const html = request.includeBody ? stripEmbeddedImages(body).slice(0, MAX_TEMPLATE_HTML) : '';
        const markers = findTemplateMarkers(request.includeBody ? html : body);
        return {
            entryId: item.id,
            subject: item.subject,
            htmlBody: html,
            bodyPreview: request.includeBody ? '' : body.trim().slice(0, TEMPLATE_PREVIEW_CHARS),
            sections: markers.sections,
            placeholders: markers.placeholders,
            lastModified: item.lastModified,
        };
    });
    return { folderFound: true, folderPath, templates, availableFolders: [] };
}

/**
 * The template is made in the folder itself. Made without a place, a message goes to the
 * default mailbox's Drafts or, with no account object to set, to On My Computer's, and
 * `move` from there silently does nothing. An Outlook that can't make one in place gets
 * it made, then moved. Either way one that wasn't filed is deleted, not left behind as a
 * stray draft.
 */
export async function saveTemplateEmail(request: SaveTemplateRequest): Promise<SaveTemplateResult> {
    const acct = await resolveMacAccount(request.account);
    const properties = `{subject:${asString(request.subject)}, content:${asString(request.htmlBody)}}`;
    const parts = summaryFields(await runOsaScript(`${FIND_FOLDER_HANDLER}
tell application "Microsoft Outlook"
${accountLookupSnippet(acct)}
${rootFolderSnippet(acct, 'root folder', 'rootFolder')}
end tell
set theFolder to my findFolderByName(rootFolder, ${asString(request.folder)}, ${asInt(TEMPLATE_SEARCH_DEPTH)})
tell application "Microsoft Outlook"
    set wasCreated to false
    if theFolder is missing value then
        set theFolder to (make new mail folder at rootFolder with properties {name:${asString(request.folder)}})
        set wasCreated to true
    end if
    set notFiled to "Outlook did not file the template in '" & (name of theFolder) & "'."
    set countBefore to count of messages of theFolder
    set newMsg to missing value
    try
        set newMsg to make new outgoing message at theFolder with properties ${properties}
    end try
    if newMsg is not missing value then
        set filedIn to missing value
        try
            set filedIn to id of (folder of newMsg)
        end try
        if filedIn is not (id of theFolder) then
            try
                delete newMsg
            end try
            error notFiled
        end if
    else
        set newMsg to make new outgoing message with properties ${properties}
        try
            set account of newMsg to targetAcct
        end try
        -- 'move' reports success even where it silently does nothing.
        move newMsg to theFolder
        if (count of messages of theFolder) is not greater than countBefore then
            try
                delete newMsg
            end try
            error notFiled
        end if
    end if
    return ${asRow(['(name of theFolder as string)', '(wasCreated as string)'])}
end tell`, 'standard'));
    return {
        folderPath: macFolderPath(request.account, field(parts, 0) || request.folder, []),
        folderCreated: boolField(parts, 1),
    };
}
