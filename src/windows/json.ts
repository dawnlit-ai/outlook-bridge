// Coercing the JSON a PowerShell script prints into the package's types — the
// Windows counterpart of the record framing in mac/run.ts.
//
// ConvertTo-Json has two habits a caller must never see: it unwraps a
// single-element array into a bare object, and it renders an empty one as
// nothing at all. Every list crossing that boundary goes through `toArray`, and
// every scalar through a coercion that survives a missing property.
import type { ItemFailure } from '../types';

/** One value as a list: an array stays, null and undefined become empty, anything else wraps. */
export function toArray(value: unknown): unknown[] {
    return Array.isArray(value) ? value : value == null ? [] : [value];
}

/** A value as a plain object, for reading fields off one row. */
export function record(value: unknown): Record<string, unknown> {
    return value !== null && typeof value === 'object' && !Array.isArray(value)
        ? value as Record<string, unknown>
        : {};
}

export function str(value: unknown): string {
    return value == null ? '' : String(value);
}

export function num(value: unknown): number {
    return typeof value === 'number' && Number.isFinite(value) ? value : 0;
}

export function bool(value: unknown): boolean {
    return value === true;
}

/** A list of non-empty strings. */
export function strList(value: unknown): string[] {
    return toArray(value).map(str).filter(Boolean);
}

/** A base64 field decoded as UTF-8 — how scripts pass bodies that must survive intact. */
export function base64Text(value: unknown): string {
    return Buffer.from(str(value), 'base64').toString('utf8');
}

/**
 * The PowerShell that appends the failure of the item `$id` to `$failed`, inside
 * the `catch` of a per-item loop: the row `itemFailures` reads back, written once
 * so no script can name its fields differently. `$subject` must be reset before
 * each item's `try`, or a failure reports the previous item's subject.
 */
export const ITEM_FAILURE_PS =
    '$failed += [PSCustomObject]@{ entryId = $id; subject = $subject; error = $_.Exception.Message }';

/** A list of per-item failures, as `ITEM_FAILURE_PS` writes them. */
export function itemFailures(value: unknown): ItemFailure[] {
    return toArray(value).map(row => {
        const e = record(row);
        return { entryId: str(e.entryId), subject: str(e.subject), error: str(e.error) };
    });
}
