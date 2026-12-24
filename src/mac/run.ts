// Running a generated AppleScript: the macOS counterpart of windows/run.ts.
import fs from 'fs';
import { removeTempFile, type RunBudget, tempFile } from '../runtime';
import { runScriptProcess } from '../shared/exec';
import { OutlookError } from '../errors';
import { WORD_SECTION_ANCHOR } from '../shared/replyBody';
import type { ItemFailure } from '../types';

const RUNNER = 'osascript' as const;

/**
 * osascript reports "<file>:<start>:<end>: execution error: <message> (<number>)", of
 * which only the message is worth showing. -2700 is the number of any error a script
 * raises itself.
 */
function parseFailure(stderr: string): { message: string } {
    const message = stderr
        .replace(/^(?:.*?:)?\d+:\d+:\s*execution error:\s*/m, '')
        .replace(/\s*\(-2700\)\s*$/, '')
        .trim();
    return { message };
}

/**
 * Prepends `AS_HANDLERS`, as a script missing a handler fails to compile with an error
 * that points nowhere near it.
 */
export async function runOsaScript(source: string, budget: RunBudget): Promise<string> {
    const script = AS_HANDLERS + source;
    const file = tempFile('osa', 'applescript');
    fs.writeFileSync(file, script, 'utf8');
    try {
        const stdout = await runScriptProcess({
            runner: RUNNER,
            command: 'osascript',
            args: [file],
            script,
            budget,
            parseFailure,
        });
        return stdout.replace(/\n$/, '');
    } finally {
        removeTempFile(file);
    }
}

/** AppleScript strings never interpolate, so this is all there is to escape. */
export function asEscape(text: string): string {
    return text
        .replace(/\\/g, '\\\\')
        .replace(/"/g, '\\"')
        .replace(/\r\n|\r|\n/g, '\\n');
}

export function asString(text: string): string {
    return `"${asEscape(text)}"`;
}

export function asBool(value: boolean): string {
    return value ? 'true' : 'false';
}

/** Anything but a whole number is refused before it becomes code. */
export function asInt(value: number): string {
    if (!Number.isSafeInteger(value)) {
        throw new OutlookError('INVALID_REQUEST', `Expected a whole number, got ${String(value)}.`);
    }
    return String(value);
}

export function asIdList(ids: readonly string[]): string {
    return `{${ids.map(id => asInt(Number(id))).join(', ')}}`;
}

// ── Record framing ───────────────────────────────────────────────────────
//
// Subjects and bodies hold tabs, newlines and commas, so control characters separate the
// fields, and every value passes through `sanitize`, which takes those out.
export const FIELD_SEP = '\x1f';
export const RECORD_SEP = '\x1e';
export const LIST_SEP = '\x1d';

/** The same, as AppleScript expressions. */
const AS_FIELD_SEP = '(character id 31)';
const AS_RECORD_SEP = '(character id 30)';
export const AS_LIST_SEP = '(character id 29)';

/**
 * One record. A field holding a LIST must be built with `my sanitizeList(...)`, as
 * `sanitize` leaves the list separator alone.
 */
export function asRow(fields: readonly string[]): string {
    return fields
        .map(f => `my sanitize(${f})`)
        .join(` & ${AS_FIELD_SEP} & `) + ` & ${AS_RECORD_SEP}`;
}

/** The handlers every script relies on, called with `my` from inside a `tell`. */
export const AS_HANDLERS = `
on pad2(n)
    set s to (n as integer) as string
    if (length of s) < 2 then set s to "0" & s
    return s
end pad2

on isoDate(d)
    if d is missing value then return ""
    return (year of d as string) & "-" & pad2(month of d as integer) & "-" & pad2(day of d) & " " & pad2(hours of d) & ":" & pad2(minutes of d)
end isoDate

on joinList(lst, sep)
    set saved to AppleScript's text item delimiters
    set AppleScript's text item delimiters to sep
    set out to lst as string
    set AppleScript's text item delimiters to saved
    return out
end joinList

on replaceText(t, findWhat, replaceWith)
    set saved to AppleScript's text item delimiters
    set AppleScript's text item delimiters to findWhat
    set parts to text items of t
    set AppleScript's text item delimiters to replaceWith
    set out to parts as string
    set AppleScript's text item delimiters to saved
    return out
end replaceText

-- Leaves the LIST separator alone, as a field may BE a list.
on sanitize(v)
    if v is missing value then return ""
    set t to v as string
    repeat with codePoint in {30, 31}
        set marker to (character id (codePoint as integer))
        if t contains marker then set t to my replaceText(t, marker, " ")
    end repeat
    return t
end sanitize

-- A list field, for splitList().
on sanitizeList(lst)
    set cleaned to {}
    repeat with item_ in lst
        set t to my sanitize(item_)
        set marker to (character id 29)
        if t contains marker then set t to my replaceText(t, marker, " ")
        set end of cleaned to t
    end repeat
    return my joinList(cleaned, (character id 29))
end sanitizeList

-- A list whose positions matter, for splitPositionalList(): every element is FOLLOWED
-- by the separator, so an empty one keeps its place.
on sanitizePositionalList(lst)
    if (count of lst) is 0 then return ""
    return my sanitizeList(lst) & (character id 29)
end sanitizePositionalList

on insertAboveQuoted(c, ins)
    if c is missing value then return ins
    set c to c as string
    if (length of c) is 0 then return ins
    -- See WORD_SECTION_ANCHOR. ('at' is reserved, so the cut point can't be called that.)
    set cutPoint to my tagEnd(c, "${WORD_SECTION_ANCHOR}")
    if cutPoint is 0 then set cutPoint to my tagEnd(c, "<body")
    if cutPoint is 0 then return ins & c
    if cutPoint is (length of c) then return c & ins
    return (text 1 thru cutPoint of c) & ins & (text (cutPoint + 1) thru -1 of c)
end insertAboveQuoted

-- 'rest' is an AppleScript term: assigning to it compiles, then fails at run time.
on tagEnd(c, marker)
    set ix to offset of marker in c
    if ix is 0 then return 0
    if marker ends with ">" then return ix + (length of marker) - 1
    set tailText to text ix thru -1 of c
    set gt to offset of ">" in tailText
    if gt is 0 then return 0
    return ix + gt - 1
end tagEnd
`;

export function splitRecords(raw: string): string[] {
    return raw.split(RECORD_SEP).filter(record => record.trim() !== '');
}

export function splitFields(record: string): string[] {
    return record.split(FIELD_SEP);
}

/**
 * Drops empty elements. Where positions matter, use `sanitizePositionalList` and
 * `splitPositionalList`.
 */
export function splitList(value: string | undefined): string[] {
    return (value || '').split(LIST_SEP).filter(Boolean);
}

/** Keeps empty elements, so that index N here is item N+1 of the AppleScript list. */
export function splitPositionalList(value: string | undefined): string[] {
    return value ? value.split(LIST_SEP).slice(0, -1) : [];
}

export function field(fields: readonly string[], index: number): string {
    return fields[index] ?? '';
}

/** The first record: the summary a mutation returns ahead of any per-item rows. */
export function summaryFields(raw: string): string[] {
    return splitFields(splitRecords(raw)[0] ?? '');
}

export function intField(fields: readonly string[], index: number, fallback = 0): number {
    const parsed = Number.parseInt(field(fields, index), 10);
    return Number.isNaN(parsed) ? fallback : parsed;
}

export function boolField(fields: readonly string[], index: number): boolean {
    return field(fields, index).trim() === 'true';
}

// ── Batches ──────────────────────────────────────────────────────────────
//
// A script acting on a list of ids returns a summary record, then one per id that failed.

/** For the `on error errText` of a loop over `theId`, with the subject in `subj`. */
export const ITEM_FAILURE_ROW = asRow(['(theId as string)', 'subj', 'errText']);

export function splitBatch(raw: string): { summary: string[]; failed: ItemFailure[] } {
    const [summary = '', ...failures] = splitRecords(raw);
    return {
        summary: splitFields(summary),
        failed: failures.map(record => {
            const parts = splitFields(record);
            return { entryId: field(parts, 0), subject: field(parts, 1), error: field(parts, 2) };
        }),
    };
}
