// Each bridge's settings, and the scratch files a run needs.
import { AsyncLocalStorage } from 'async_hooks';
import fs from 'fs';
import os from 'os';
import path from 'path';
import { OutlookError, type ScriptRunner } from './errors';

export interface BridgeOptions {
    /**
     * The longest a run may take, in milliseconds; 0 is no limit. Left unset, each
     * operation has a budget for its work, from one minute to five.
     *
     * On Gmail that budget starts again with each request, so waiting for Google's quota
     * never uses it up. A limit set here covers the waiting too.
     */
    timeoutMs?: number;
    /** Cancels what is running: the call rejects with ABORTED. */
    signal?: AbortSignal;
}

export interface ResolvedConfig {
    /** undefined = each operation's own budget. */
    readonly timeoutMs: number | undefined;
    readonly signal: AbortSignal | undefined;
}

export const DEFAULT_CONFIG: ResolvedConfig = Object.freeze({ timeoutMs: undefined, signal: undefined });

/**
 * The settings of the bridge a call was made on. They follow every `await` beneath it, so
 * two bridges can run at once without seeing each other's.
 */
const scoped = new AsyncLocalStorage<ResolvedConfig>();

/** Caller options over a base. A timeout takes the base's place; a signal is heeded beside the base's. */
export function mergeOptions(base: ResolvedConfig, { timeoutMs, signal }: BridgeOptions = {}): ResolvedConfig {
    if (timeoutMs !== undefined && (typeof timeoutMs !== 'number' || Number.isNaN(timeoutMs))) {
        throw new OutlookError('INVALID_REQUEST', `timeoutMs must be a number (got ${String(timeoutMs)}).`);
    }
    return {
        timeoutMs: timeoutMs === undefined ? base.timeoutMs : Math.max(0, Math.floor(timeoutMs)),
        signal: signal && base.signal ? AbortSignal.any([base.signal, signal]) : signal ?? base.signal,
    };
}

export function getConfig(): ResolvedConfig {
    return scoped.getStore() ?? DEFAULT_CONFIG;
}

/** Run `fn` with `config` in force for it and everything it awaits. */
export function withConfig<T>(config: ResolvedConfig, fn: () => T): T {
    return scoped.run(config, fn);
}

/**
 * How long a run may take when no `timeoutMs` is set. Generous on purpose: this guards
 * against a hung interpreter, and the first call may have to start Outlook.
 */
export const RUN_BUDGETS = {
    /** One lookup: accounts, signatures, opening or reading a single email. */
    quick: 60_000,
    /** Composing, filing, saving attachments, or reading one folder. */
    standard: 120_000,
    /** Walking a mailbox tree, or acting on a batch of items. */
    scan: 300_000,
} as const;

export type RunBudget = keyof typeof RUN_BUDGETS;

export function timeoutFor(budget: RunBudget): number {
    return getConfig().timeoutMs ?? RUN_BUDGETS[budget];
}

const envDebug = process.env.OUTLOOK_BRIDGE_DEBUG;
const DEBUG = !!envDebug && envDebug !== '0';

/** Log a finished run to stderr, when OUTLOOK_BRIDGE_DEBUG asks for it. */
export function reportRun(run: { runner: ScriptRunner; script: string; durationMs: number; error?: string }): void {
    if (!DEBUG) return;
    const outcome = run.error ? `FAILED: ${run.error}` : 'ok';
    process.stderr.write(`[outlook-bridge] ${run.runner} ${run.durationMs}ms ${outcome}\n${run.script}\n`);
}

/** The random part keeps two calls in the same millisecond from sharing a file. */
export function tempFile(kind: string, extension: string): string {
    const unique = `${Date.now()}-${Math.random().toString(36).slice(2, 10)}`;
    return path.join(os.tmpdir(), `outlook-bridge-${kind}-${unique}.${extension}`);
}

export function removeTempFile(file: string): void {
    try {
        fs.unlinkSync(file);
    } catch {
        // A leftover scratch file isn't worth failing the run for.
    }
}

export interface AttachmentDestination {
    dir: string;

    /** Remove the directory if this call created it and left it empty. */
    discardIfUnused(): void;
}

/**
 * The caller's directory, created if absent, or a fresh private one: attachments keep the
 * names senders gave them, and two emails can both carry 'invoice.pdf'.
 */
export function attachmentDestination(destDir?: string): AttachmentDestination {
    if (destDir) {
        const existed = fs.existsSync(destDir);
        fs.mkdirSync(destDir, { recursive: true });
        return {
            dir: destDir,
            discardIfUnused() {
                if (!existed) removeIfEmpty(destDir);
            },
        };
    }
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'outlook-bridge-attachments-'));
    return { dir, discardIfUnused: () => removeIfEmpty(dir) };
}

function removeIfEmpty(dir: string): void {
    try {
        if (fs.readdirSync(dir).length === 0) fs.rmdirSync(dir);
    } catch {
        // Nothing to undo if it can't be read.
    }
}
