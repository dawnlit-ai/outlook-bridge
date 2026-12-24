// Coercing the JSON a PowerShell script prints into the package's types. ConvertTo-Json
// unwraps a list of one into a bare object, and prints an empty one as nothing, so every
// list goes through `toArray`.
import type { ItemFailure } from '../types';

export function toArray(value: unknown): unknown[] {
    return Array.isArray(value) ? value : value == null ? [] : [value];
}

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

export function strList(value: unknown): string[] {
    return toArray(value).map(str).filter(Boolean);
}

export function base64Text(value: unknown): string {
    return Buffer.from(str(value), 'base64').toString('utf8');
}

/**
 * For the `catch` of a per-item loop: the row `itemFailures` reads back. `$subject` must
 * be reset before each `try`, or a failure reports the previous item's.
 */
export const ITEM_FAILURE_PS =
    '$failed += [PSCustomObject]@{ entryId = $id; subject = $subject; error = $_.Exception.Message }';

export function itemFailures(value: unknown): ItemFailure[] {
    return toArray(value).map(row => {
        const e = record(row);
        return { entryId: str(e.entryId), subject: str(e.subject), error: str(e.error) };
    });
}
