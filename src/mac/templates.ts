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
    splitRecords,
    summaryFields,
} from './run';
import {
    accountLookupSnippet,
    FIND_FOLDER_HANDLER,
    macFolderPath,
    messageByIdSnippet,
    resolveMacAccount,
    rootFolderSnippet,
} from './scripts';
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

/** `theFolder` as the template folder, or `missing value`. Requires `rootFolder`, and FIND_FOLDER_HANDLER. */
const FIND_TEMPLATE_FOLDER = `set theFolder to my findFolderByName(rootFolder, ${asString(TEMPLATE_FOLDER)}, ${asInt(TEMPLATE_SEARCH_DEPTH)})`;

/** Indexed first, so that only the bodies of the templates wanted are read. */
export async function listTemplates(request: ListTemplatesRequest): Promise<TemplateEmail[]> {
    const acct = await resolveMacAccount(request.account);
    const index = splitRecords(await runOsaScript(`${FIND_FOLDER_HANDLER}
tell application "Microsoft Outlook"
${accountLookupSnippet(acct)}
${rootFolderSnippet(acct, 'root folder', 'rootFolder')}
end tell
${FIND_TEMPLATE_FOLDER}
tell application "Microsoft Outlook"
    if theFolder is missing value then
        set names to {}
        repeat with f in (mail folders of rootFolder)
            try
                set end of names to (name of f) as string
            end try
        end repeat
        error ${asString(failureTag('NOT_FOUND', 'folder') + noTemplateFolder(request.account))} & my joinList(names, ", ")
    end if
    set idList to id of every message of theFolder
    set subjList to subject of every message of theFolder
    try
        set modList to modification date of every message of theFolder
    on error
        set modList to {}
    end try
    set hasMods to ((count of modList) is (count of idList))
    set out to ""
    repeat with i from 1 to (count of idList)
        set modAt to ""
        if hasMods then set modAt to my isoDate(item i of modList)
        set out to out & ${asRow(['(item i of idList as string)', '(item i of subjList)', 'modAt'])}
    end repeat
    return out
end tell`, 'standard'));

    const wanted = request.subject?.toLowerCase();
    const chosen = index
        .map(record => {
            const parts = splitFields(record);
            return { entryId: field(parts, 0), subject: field(parts, 1).trim(), lastModified: field(parts, 2) };
        })
        .filter(({ subject }) => !wanted || subject.toLowerCase() === wanted)
        .sort((a, b) => b.lastModified.localeCompare(a.lastModified));
    if (chosen.length === 0) return [];

    const bodies = new Map(splitRecords(await runOsaScript(`tell application "Microsoft Outlook"
    set out to ""
    repeat with theId in ${asIdList(chosen.map(({ entryId }) => entryId))}
${messageByIdSnippet('        ')}
        if theMsg is not missing value then
            set bodyText to ""
            try
                set bodyText to (content of theMsg) as string
            end try
            set out to out & ${asRow(['(theId as string)', 'bodyText'])}
        end if
    end repeat
    return out
end tell`, 'standard')).map(record => {
        const parts = splitFields(record);
        return [field(parts, 0), field(parts, 1)] as const;
    }));
    return chosen.map(({ entryId, subject, lastModified }) => {
        const htmlBody = (bodies.get(entryId) ?? '')
            .replace(new RegExp(EMBEDDED_IMAGE_SOURCE, 'gi'), '')
            .slice(0, MAX_TEMPLATE_HTML);
        return { entryId, subject, htmlBody, ...findTemplateMarkers(htmlBody), lastModified };
    });
}

/**
 * The template is made in the folder itself. Made without a place, a message goes to the
 * default mailbox's Drafts or, with no account object to set, to On My Computer's, and
 * `move` from there silently does nothing. An Outlook that can't make one in place gets
 * it made, then moved. Either way one that wasn't filed is deleted, not left behind as a
 * stray draft.
 */
export async function saveTemplate(request: SaveTemplateRequest): Promise<SaveTemplateResult> {
    const acct = await resolveMacAccount(request.account);
    const properties = `{subject:${asString(request.subject)}, content:${asString(request.htmlBody)}}`;
    const parts = summaryFields(await runOsaScript(`${FIND_FOLDER_HANDLER}
tell application "Microsoft Outlook"
${accountLookupSnippet(acct)}
${rootFolderSnippet(acct, 'root folder', 'rootFolder')}
end tell
${FIND_TEMPLATE_FOLDER}
tell application "Microsoft Outlook"
    set wasCreated to false
    if theFolder is missing value then
        set theFolder to (make new mail folder at rootFolder with properties {name:${asString(TEMPLATE_FOLDER)}})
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
        folderPath: macFolderPath(request.account, field(parts, 0) || TEMPLATE_FOLDER, []),
        folderCreated: boolField(parts, 1),
    };
}
