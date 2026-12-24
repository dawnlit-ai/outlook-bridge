// Shared, so that a template reads the same on every platform.

/** How many levels below the top of the mailbox a template folder is searched for. */
export const TEMPLATE_SEARCH_DEPTH = 3;

/** Cap on one template's HTML, so that a runaway one can't sink the call. */
export const MAX_TEMPLATE_HTML = 100_000;

/** Characters of plain text standing in for a body that wasn't asked for. */
export const TEMPLATE_PREVIEW_CHARS = 200;

/**
 * An embedded (cid:) image, removed from a template as it is read: it is an attachment of
 * the template item, and would show as broken anywhere else.
 */
export const EMBEDDED_IMAGE_SOURCE = '<img[^>]*src="cid:[^"]*"[^>]*>';
