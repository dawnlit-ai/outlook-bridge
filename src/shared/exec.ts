// Running one interpreter process: the part both platforms' runners share.
//
// Each platform decides how its script reaches the interpreter and how a
// failure reads in that interpreter's stderr. Everything else — the settings a
// run takes, telling an abort from a timeout, and reporting the run for
// debugging — happens here, once.
import { execFile } from 'child_process';
import { classifyRunFailure, type ScriptRunner } from '../errors';
import { getConfig, reportRun, type RunBudget, timeoutFor } from '../runtime';

export interface ScriptProcess {
    runner: ScriptRunner;
    command: string;
    args: readonly string[];
    /** The script exactly as it runs, for errors and debugging. */
    script: string;
    budget: RunBudget;

    /** The script's own failure message, and the line it came from, out of stderr. */
    parseFailure(stderr: string): { message: string; line?: number };
}

/** A guard against a runaway script, far above what a wide search with every body prints. */
const MAX_OUTPUT_BYTES = 256 * 1024 * 1024;

/** Run one script to completion and return what it printed, rejecting with the most specific OutlookError on failure. */
export function runScriptProcess(run: ScriptProcess): Promise<string> {
    const { signal } = getConfig();
    const timeout = timeoutFor(run.budget);
    const startedAt = Date.now();
    return new Promise((resolve, reject) => {
        execFile(
            run.command,
            [...run.args],
            // windowsHide keeps a GUI host (an Electron app, say) from flashing a
            // console window on every run.
            { maxBuffer: MAX_OUTPUT_BYTES, timeout, signal, windowsHide: true, encoding: 'utf8' },
            (error, stdout, stderr) => {
                const durationMs = Date.now() - startedAt;
                if (error) {
                    const { message, line } = run.parseFailure(stderr ?? '');
                    const failure = classifyRunFailure({
                        runner: run.runner,
                        script: run.script,
                        stderr: stderr ?? '',
                        message,
                        line,
                        nodeError: error,
                        timeoutMs: timeout,
                        signal,
                    });
                    reportRun({ runner: run.runner, script: run.script, durationMs, error: failure.message });
                    reject(failure);
                    return;
                }
                reportRun({ runner: run.runner, script: run.script, durationMs });
                resolve(stdout);
            },
        );
    });
}
