// The package's one error.
//
// Every failure the package raises on purpose is an `OutlookError` carrying a
// stable `code`. The codes are the API; the messages beside them are not — a
// caller branches on `error.code`, never on message text, so a message can be
// reworded without breaking anyone. `err instanceof OutlookError` alone
// separates an expected failure from a bug.

/**
 * Stable discriminants.
 *
 * - `UNSUPPORTED_PLATFORM` — no Outlook automation exists on this OS.
 * - `NOT_IMPLEMENTED` — this kind of mailbox has no counterpart for the operation.
 * - `ACCOUNT_NOT_FOUND` — no mailbox in the Outlook profile matches the address.
 * - `NOT_FOUND` — a folder, email, attachment, template, signature or file didn't resolve.
 * - `INVALID_REQUEST` — the arguments can't produce a call.
 * - `PERMISSION_DENIED` — macOS privacy control, or Google, kept the package from what it needed.
 * - `SCRIPT_FAILED` — the automation script ran and failed.
 * - `API_FAILED` — the Gmail API, or Google's sign-in, refused a request or couldn't be reached.
 * - `TIMEOUT` — the run exceeded its time budget and was killed.
 * - `ABORTED` — the caller's AbortSignal fired.
 */
export type OutlookErrorCode =
    | 'UNSUPPORTED_PLATFORM'
    | 'NOT_IMPLEMENTED'
    | 'ACCOUNT_NOT_FOUND'
    | 'NOT_FOUND'
    | 'INVALID_REQUEST'
    | 'PERMISSION_DENIED'
    | 'SCRIPT_FAILED'
    | 'API_FAILED'
    | 'TIMEOUT'
    | 'ABORTED';

/** The interpreter a script ran under, or `gmail` for a request to the Gmail API. */
export type ScriptRunner = 'powershell' | 'osascript' | 'gmail';

/** What a NOT_FOUND error failed to find. */
export type NotFoundKind = 'folder' | 'email' | 'attachment' | 'template' | 'signature' | 'file';

const NOT_FOUND_KINDS: readonly NotFoundKind[] = ['folder', 'email', 'attachment', 'template', 'signature', 'file'];

/** Every failure this package raises deliberately. What it carries besides its message depends on its `code`. */
export class OutlookError extends Error {
    readonly code: OutlookErrorCode;

    // Declared rather than defined: a class field would give every error each of
    // these as undefined, and an error should have only the ones it can fill in.

    /** `NOT_FOUND`: what didn't resolve. */
    declare readonly kind?: NotFoundKind;
    /**
     * `SCRIPT_FAILED`, `API_FAILED`, `TIMEOUT`: the script exactly as it ran. For
     * Gmail, the request, which never holds the access token.
     */
    declare readonly script?: string;
    /** `SCRIPT_FAILED`: the line of `script` it failed on, when the runner reports one. */
    declare readonly line?: number;
    /** `SCRIPT_FAILED`: everything the run wrote to stderr. */
    declare readonly stderr?: string;
    /** `API_FAILED`: the HTTP status; 0 when no answer came. */
    declare readonly status?: number;
    /** `API_FAILED`: Google's own word for it, such as `rateLimitExceeded`; '' when it gave none. */
    declare readonly reason?: string;
    /** The underlying failure, when there was one. */
    declare readonly cause?: unknown;

    constructor(code: OutlookErrorCode, message: string, details: OutlookErrorDetails = {}) {
        super(message);
        this.name = 'OutlookError';
        this.code = code;
        // Own enumerable fields, `cause` too rather than through `super`: that is
        // what puts them in a JSON dump of the error, which is where someone
        // logging a failure looks for them.
        Object.assign(this, Object.fromEntries(Object.entries(details).filter(([, value]) => value !== undefined)));
    }
}

/** What an error carries besides its code and message. */
export type OutlookErrorDetails = Partial<Omit<OutlookError, 'code' | 'name' | 'message' | 'stack'>>;

/** Whether something caught is this package's own error with this code. */
export function hasCode(error: unknown, code: OutlookErrorCode): error is OutlookError {
    return error instanceof OutlookError && error.code === code;
}

/** This OS has no Outlook automation. */
export function unsupportedPlatform(): OutlookError {
    return new OutlookError(
        'UNSUPPORTED_PLATFORM',
        `Outlook automation is only supported on Windows and macOS (running on '${process.platform}').`,
    );
}

// ── Typed failures from inside a script ─────────────────────────────────
//
// A generated script can only fail by printing a message, so a script that
// knows WHY it failed — the folder isn't there, the id resolves to nothing —
// says so by starting the message with a tag: `[outlook-bridge:NOT_FOUND:folder]`.
// The runner turns a tagged message into an error with that code and strips the
// tag, so a caller can branch on NOT_FOUND without reading the sentence.

/** The codes a script may raise by tagging its failure message. */
type ScriptFailureCode = 'ACCOUNT_NOT_FOUND' | 'NOT_FOUND' | 'INVALID_REQUEST' | 'PERMISSION_DENIED';

/**
 * The tag that opens a typed script failure, ready to be followed by the
 * human-readable message. Plain ASCII with no quote or `$`, so it can sit
 * inside a PowerShell or AppleScript string literal unescaped.
 */
export function failureTag(code: 'ACCOUNT_NOT_FOUND' | 'INVALID_REQUEST' | 'PERMISSION_DENIED'): string;
export function failureTag(code: 'NOT_FOUND', kind: NotFoundKind): string;
export function failureTag(code: ScriptFailureCode, kind?: NotFoundKind): string {
    return `[outlook-bridge:${code}${kind ? `:${kind}` : ''}] `;
}

const FAILURE_TAG = /\[outlook-bridge:(ACCOUNT_NOT_FOUND|NOT_FOUND|INVALID_REQUEST|PERMISSION_DENIED)(?::([a-z]+))?\]\s*/;

/** The error a tagged script message stands for, or null when the message carries no tag. */
export function errorFromTaggedMessage(message: string): OutlookError | null {
    const match = FAILURE_TAG.exec(message);
    if (!match) return null;
    const code = match[1] as ScriptFailureCode;
    const text = (message.slice(0, match.index) + message.slice(match.index + match[0].length)).trim();
    return new OutlookError(code, text, code === 'NOT_FOUND' ? { kind: NOT_FOUND_KINDS.find(k => k === match[2]) ?? 'email' } : {});
}

/**
 * Turn a failed run into the most specific error that can be proven.
 *
 * Order matters. An abort and a timeout both kill the child, so the signal's
 * own state is checked before the kill. Only then is the script's message worth
 * reading — a process killed mid-write may have printed a partial, misleading one.
 */
export function classifyRunFailure(init: {
    runner: ScriptRunner;
    script: string;
    /** Everything the run wrote to stderr. */
    stderr: string;
    /** The script's own failure message, when the runner could isolate one. */
    message?: string;
    /** The script line the failure was raised on, when known. */
    line?: number;
    /** The error `execFile` handed back. */
    nodeError?: (Error & { killed?: boolean; code?: string | number | null }) | null;
    /** The time budget in force, for the TIMEOUT message. */
    timeoutMs?: number;
    signal?: AbortSignal;
}): OutlookError {
    const { runner, script, stderr, nodeError, timeoutMs, signal } = init;

    if (signal?.aborted || nodeError?.name === 'AbortError' || nodeError?.code === 'ABORT_ERR') {
        return new OutlookError('ABORTED', `${runner} run was aborted by the caller.`, { cause: signal?.reason });
    }
    if (nodeError?.code === 'ERR_CHILD_PROCESS_STDIO_MAXBUFFER') {
        return new OutlookError('SCRIPT_FAILED', `${runner} printed too much to take in. Narrow the request.`, { script });
    }
    if (nodeError?.killed && timeoutMs) {
        return new OutlookError('TIMEOUT', `${runner} run exceeded its ${timeoutMs}ms budget and was killed.`, { script });
    }
    const message = (init.message ?? '').trim() || stderr.trim() || nodeError?.message || '';
    return errorFromTaggedMessage(message) ?? new OutlookError(
        'SCRIPT_FAILED',
        message || `${runner} failed with no output.`,
        { script, line: init.line, stderr, cause: nodeError ?? undefined },
    );
}
