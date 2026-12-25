// Shared, so that a template reads the same on every platform.

/** The folder templates are in, made at the top of the mailbox when there is none. */
export const TEMPLATE_FOLDER = 'Templates';

/** How many levels below the top of the mailbox it is searched for. */
export const TEMPLATE_SEARCH_DEPTH = 3;

/** To be followed by the names of those folders. `account` may be a script's variable. */
export function noTemplateFolder(account: string): string {
    return `There is no ${TEMPLATE_FOLDER} folder in ${account}. Top-level folders: `;
}

/** Cap on one template's HTML, so that a runaway one can't sink the call. */
export const MAX_TEMPLATE_HTML = 100_000;

/**
 * An embedded (cid:) image, removed from a template as it is read: it is an attachment of
 * the template item, and would show as broken anywhere else.
 */
export const EMBEDDED_IMAGE_SOURCE = '<img[^>]*src="cid:[^"]*"[^>]*>';
