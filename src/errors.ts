// The package's one error. Its `code` is the API and its message isn't, so callers branch
// on the code and a message can be reworded.

/**
 * - `UNSUPPORTED_PLATFORM`: there is no Outlook automation on this OS.
 * - `NOT_IMPLEMENTED`: this kind of mailbox has nothing like it.
 * - `ACCOUNT_NOT_FOUND`: no mailbox has that address.
 * - `NOT_FOUND`: a folder, email, attachment, template, signature or file didn't resolve.
 * - `INVALID_REQUEST`: the call can't be made as asked.
 * - `PERMISSION_DENIED`: macOS or Google refused access.
 * - `SCRIPT_FAILED`: the automation script ran and failed.
 * - `API_FAILED`: Google refused a request or couldn't be reached.
 * - `TIMEOUT`: it ran out of time.
 * - `ABORTED`: the caller's AbortSignal fired.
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

/** Every failure this package raises on purpose. What else it carries depends on its `code`. */
export class OutlookError extends Error {
    readonly code: OutlookErrorCode;

    // `declare`, so that an error has only the fields it can fill in, not the rest as undefined.

    /** `NOT_FOUND`: what didn't resolve. */
    declare readonly kind?: NotFoundKind;
    /**
     * `SCRIPT_FAILED`, `API_FAILED`, `TIMEOUT`: the script as it ran, or the Gmail
     * request, without its token.
     */
    declare readonly script?: string;
    /** `SCRIPT_FAILED`: the line of `script` it failed on, when known. */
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
        // Assigned, `cause` too, to be enumerable: that puts them in a JSON dump of the error.
        Object.assign(this, Object.fromEntries(Object.entries(details).filter(([, value]) => value !== undefined)));
    }
}

export type OutlookErrorDetails = Partial<Omit<OutlookError, 'code' | 'name' | 'message' | 'stack'>>;

export function hasCode(error: unknown, code: OutlookErrorCode): error is OutlookError {
    return error instanceof OutlookError && error.code === code;
}

export function unsupportedPlatform(): OutlookError {
    return new OutlookError(
        'UNSUPPORTED_PLATFORM',
        `Outlook automation is only supported on Windows and macOS (running on '${process.platform}').`,
    );
}

// ── Typed failures from inside a script ─────────────────────────────────
//
// A script can only fail by printing a message. One that knows why opens it with a tag,
// `[outlook-bridge:NOT_FOUND:folder]`, which the runner strips and turns into that code.

type ScriptFailureCode = 'ACCOUNT_NOT_FOUND' | 'NOT_FOUND' | 'INVALID_REQUEST' | 'PERMISSION_DENIED';

/** Has no quote or `$`, so it can sit in a PowerShell or AppleScript literal unescaped. */
export function failureTag(code: 'ACCOUNT_NOT_FOUND' | 'INVALID_REQUEST' | 'PERMISSION_DENIED'): string;
export function failureTag(code: 'NOT_FOUND', kind: NotFoundKind): string;
export function failureTag(code: ScriptFailureCode, kind?: NotFoundKind): string {
    return `[outlook-bridge:${code}${kind ? `:${kind}` : ''}] `;
}

const FAILURE_TAG = /\[outlook-bridge:(ACCOUNT_NOT_FOUND|NOT_FOUND|INVALID_REQUEST|PERMISSION_DENIED)(?::([a-z]+))?\]\s*/;

/** The error a tagged message stands for; null when it has no tag. */
export function errorFromTaggedMessage(message: string): OutlookError | null {
    const match = FAILURE_TAG.exec(message);
    if (!match) return null;
    const code = match[1] as ScriptFailureCode;
    const text = (message.slice(0, match.index) + message.slice(match.index + match[0].length)).trim();
    return new OutlookError(code, text, code === 'NOT_FOUND' ? { kind: NOT_FOUND_KINDS.find(k => k === match[2]) ?? 'email' } : {});
}

/**
 * The most specific error a failed run proves. An abort and a timeout are looked for
 * first: they kill the script, which may have printed a partial, misleading message.
 */
export function classifyRunFailure(init: {
    runner: ScriptRunner;
    script: string;
    stderr: string;
    /** The script's own failure message, when the runner could isolate one. */
    message?: string;
    line?: number;
    /** The error `execFile` handed back. */
    nodeError?: (Error & { killed?: boolean; code?: string | number | null }) | null;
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
