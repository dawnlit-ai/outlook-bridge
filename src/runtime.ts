// Settings, and the scratch files every run needs.
//
// Each operation generates a script and runs it under an interpreter, which
// leaves a caller two things they cannot otherwise reach: how long a run may
// take, and how to call it off. Those are the settings here, and every bridge
// has its own.
import { AsyncLocalStorage } from 'async_hooks';
import fs from 'fs';
import os from 'os';
import path from 'path';
import { OutlookError, type ScriptRunner } from './errors';

export interface BridgeOptions {
    /**
     * Ceiling on every script run, in milliseconds, replacing each operation's
     * own budget; 0 disables timeouts. Left unset, each operation has a budget
     * sized for its work — a minute for a lookup, up to five for a mailbox walk
     * or a batch.
     *
     * On Gmail an operation's own budget starts again with each request, so waiting for
     * Google's quota never uses it up. A ceiling set here covers that waiting too.
     */
    timeoutMs?: number;
    /**
     * Cancels in-flight runs: the interpreter is killed and the call rejects
     * with ABORTED. Most useful scoped to the calls it should cancel:
     * `bridge.withOptions({ signal }).searchInbox(...)`.
     */
    signal?: AbortSignal;
}

/** The settings a call runs with, every default applied. */
export interface ResolvedConfig {
    /** undefined = each operation's own budget. */
    readonly timeoutMs: number | undefined;
    readonly signal: AbortSignal | undefined;
}

/** The settings a bridge starts from. */
export const DEFAULT_CONFIG: ResolvedConfig = Object.freeze({ timeoutMs: undefined, signal: undefined });

/**
 * A bridge's settings, scoped to an async call tree.
 *
 * The platform code reads its settings through `getConfig()` wherever it needs
 * them rather than having a config threaded through every function. A bridge
 * runs each call inside `withConfig`, and the store follows every
 * `await` beneath it — so two bridges with different timeouts can run at once
 * in one process without seeing each other's.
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

/** The settings in force for the current call: those of the bridge it was made on. */
export function getConfig(): ResolvedConfig {
    return scoped.getStore() ?? DEFAULT_CONFIG;
}

/** Run `fn` with `config` in force for it and everything it awaits. */
export function withConfig<T>(config: ResolvedConfig, fn: () => T): T {
    return scoped.run(config, fn);
}

/**
 * How long each kind of run may take when no `timeoutMs` is set.
 *
 * Generous on purpose: a budget is a guard against a hung interpreter, not a
 * performance target, and the first call against an Outlook that isn't running
 * yet spends much of its budget starting it.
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

/** The timeout one run gets: the configured ceiling if there is one, else its budget. */
export function timeoutFor(budget: RunBudget): number {
    return getConfig().timeoutMs ?? RUN_BUDGETS[budget];
}

const envDebug = process.env.OUTLOOK_BRIDGE_DEBUG;
const DEBUG = !!envDebug && envDebug !== '0';

/** Log one finished run to stderr, when OUTLOOK_BRIDGE_DEBUG asks for it. */
export function reportRun(run: { runner: ScriptRunner; script: string; durationMs: number; error?: string }): void {
    if (!DEBUG) return;
    const outcome = run.error ? `FAILED: ${run.error}` : 'ok';
    process.stderr.write(`[outlook-bridge] ${run.runner} ${run.durationMs}ms ${outcome}\n${run.script}\n`);
}

/**
 * A scratch-file path in the temp directory. The random part
 * matters: two concurrent calls in the same millisecond would otherwise pick the
 * same name and overwrite each other's script mid-run.
 */
export function tempFile(kind: string, extension: string): string {
    const unique = `${Date.now()}-${Math.random().toString(36).slice(2, 10)}`;
    return path.join(os.tmpdir(), `outlook-bridge-${kind}-${unique}.${extension}`);
}

/** Delete a scratch file, ignoring one that is already gone. */
export function removeTempFile(file: string): void {
    try {
        fs.unlinkSync(file);
    } catch {
        // The run is over either way; a leftover scratch file isn't worth failing it.
    }
}

/** A destination for saved attachments, and how to undo creating it. */
export interface AttachmentDestination {
    dir: string;

    /** Remove the directory if this call created it and left it empty. */
    discardIfUnused(): void;
}

/**
 * Where one call saves its attachments: the caller's directory (created if
 * absent), or a fresh private directory of its own.
 *
 * Private by default because attachments keep the names senders gave them, so
 * one shared folder means two emails carrying 'invoice.pdf' overwrite each
 * other — and so do two programs using this package on one machine.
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
