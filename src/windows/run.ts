// Running a generated script under Windows PowerShell.
import fs from 'fs';
import { OutlookError, unsupportedPlatform } from '../errors';
import { removeTempFile, type RunBudget, tempFile } from '../runtime';
import { runScriptProcess } from '../shared/exec';

const RUNNER = 'powershell' as const;

/** Opens the line a script's catch block writes its failure on. */
const FAILURE_MARKER = '@@outlook-bridge-failure@@';

function requireWindows(): void {
    if (process.platform !== 'win32') throw unsupportedPlatform();
}

// ── Escaping ─────────────────────────────────────────────────────────────
//
// Caller text goes into a script ONLY as a single-quoted literal, built by `psString`:
// - A double-quoted string runs any `$(...)` in it. A message that needs caller text
//   names a variable holding it, as a variable's value is never evaluated again.
// - PowerShell takes the typographic quotes ‘ ’ ‚ ‛ for single quotes too, so all of them
//   are doubled, not only the ASCII one.

export function psEscape(text: string): string {
    return text.replace(/['\u2018\u2019\u201A\u201B]/g, quote => quote + quote);
}

export function psString(text: string): string {
    return `'${psEscape(text)}'`;
}

export function psArray(values: readonly string[]): string {
    return `@(${values.map(psString).join(', ')})`;
}

export function psBool(value: boolean): string {
    return value ? '$true' : '$false';
}

/** Counts are checked already; this makes sure nothing else reaches a script as code. */
export function psInt(value: number): string {
    if (!Number.isSafeInteger(value)) {
        throw new OutlookError('INVALID_REQUEST', `Expected a whole number, got ${String(value)}.`);
    }
    return String(value);
}

// ── Running ──────────────────────────────────────────────────────────────

/**
 * The UTF-8 output matters because PowerShell 5.1 otherwise writes in the console's code
 * page, which turns a curly quote into a straight one and corrupts the JSON. The catch
 * reports a failure as one line of JSON, in place of PowerShell's multi-line error
 * record.
 */
export function buildScript(body: string): string {
    return `[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = 'Stop'
$WarningPreference = 'SilentlyContinue'
$ProgressPreference = 'SilentlyContinue'
try {
${body}
} catch {
    $failure = $_
    $message = [string]$failure.Exception.Message
    if (-not $message) { $message = [string]$failure }
    $line = 0
    try { $line = [int]$failure.InvocationInfo.ScriptLineNumber } catch {}
    [Console]::Error.WriteLine('${FAILURE_MARKER}' + (ConvertTo-Json -Compress @{ message = $message; line = $line }))
    exit 1
}
`;
}

/** The failure a script's catch block reported, or its raw stderr when it never got that far. */
function parseFailure(stderr: string): { message: string; line?: number } {
    const at = stderr.lastIndexOf(FAILURE_MARKER);
    if (at !== -1) {
        const json = stderr.slice(at + FAILURE_MARKER.length).split(/\r?\n/)[0];
        try {
            const parsed = JSON.parse(json) as { message?: unknown; line?: unknown };
            const line = typeof parsed.line === 'number' && parsed.line > 0 ? parsed.line : undefined;
            return { message: String(parsed.message ?? ''), line };
        } catch {
            // Fall through to the raw stderr.
        }
    }
    // A script that fails to PARSE never enters its try block.
    return { message: stderr.trim() };
}

async function execute(body: string, budget: RunBudget): Promise<{ stdout: string; script: string }> {
    requireWindows();
    const script = buildScript(body);
    // From a file, as `-Command` has a length limit and a second layer of quoting. The
    // byte-order mark is what makes PowerShell 5.1 read it as UTF-8.
    const file = tempFile('script', 'ps1');
    fs.writeFileSync(file, '\uFEFF' + script, 'utf8');
    try {
        const stdout = await runScriptProcess({
            runner: RUNNER,
            command: 'powershell.exe',
            args: ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', file],
            script,
            budget,
            parseFailure,
        });
        return { stdout, script };
    } finally {
        removeTempFile(file);
    }
}

export async function runPowerShell(body: string, budget: RunBudget): Promise<string> {
    return (await execute(body, budget)).stdout.trim();
}

/** Run a script that prints JSON; null when it printed nothing. */
export async function runPowerShellJson(body: string, budget: RunBudget): Promise<unknown> {
    const { stdout, script } = await execute(body, budget);
    const output = stdout.trim();
    if (output === '' || output === 'null') return null;
    try {
        return JSON.parse(output);
    } catch (error) {
        throw new OutlookError(
            'SCRIPT_FAILED',
            `PowerShell printed output that is not valid JSON: ${output.slice(0, 200)}`,
            { script, stderr: '', cause: error },
        );
    }
}

/**
 * Write text for a script to read. Large HTML goes this way, as inline it would bloat the
 * script, and every error that carries the script.
 */
export function scriptInput(kind: string, contents: string): { path: string; cleanup(): void } {
    const file = tempFile(kind, 'html');
    fs.writeFileSync(file, contents, 'utf8');
    return { path: file, cleanup: () => removeTempFile(file) };
}
