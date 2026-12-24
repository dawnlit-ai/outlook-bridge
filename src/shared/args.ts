// Checks and normalizes what a caller passes, before any platform sees it. This is a
// security boundary: the values end up inside generated scripts, and TypeScript's types
// are gone at run time.
import { OutlookError } from '../errors';
import type { EmailRef, Recipients } from '../types';

function describe(value: unknown): string {
    if (value === null) return 'null';
    if (Array.isArray(value)) return 'an array';
    return typeof value === 'string' ? `'${value}'` : typeof value;
}

export function requireObject<T extends object>(value: T | undefined | null, name: string): Partial<T> {
    if (value === null || typeof value !== 'object' || Array.isArray(value)) {
        throw new OutlookError('INVALID_REQUEST', `${name} must be an object (got ${describe(value)}).`);
    }
    return value;
}

export function optionsObject<T extends object>(value: T | undefined | null, name = 'options'): Partial<T> {
    if (value === undefined || value === null) return {};
    return requireObject(value, name);
}

/** A required string, trimmed. Blank is an error. */
export function requiredText(value: unknown, name: string): string {
    if (typeof value !== 'string' || value.trim() === '') {
        throw new OutlookError('INVALID_REQUEST', `${name} is required and must be a non-empty string (got ${describe(value)}).`);
    }
    return value.trim();
}

/** A required string, exactly as given. May be empty. */
export function requiredContent(value: unknown, name: string): string {
    if (typeof value !== 'string') {
        throw new OutlookError('INVALID_REQUEST', `${name} must be a string (got ${describe(value)}).`);
    }
    return value;
}

export function optionalContent(value: unknown, name: string): string | undefined {
    if (value === undefined || value === null) return undefined;
    return requiredContent(value, name);
}

/** An optional string, trimmed. Blank counts as not given. */
export function optionalText(value: unknown, name: string): string | undefined {
    if (value === undefined || value === null) return undefined;
    if (typeof value !== 'string') {
        throw new OutlookError('INVALID_REQUEST', `${name} must be a string (got ${describe(value)}).`);
    }
    return value.trim() || undefined;
}

export function flag(value: unknown, name: string, fallback: boolean): boolean {
    if (value === undefined || value === null) return fallback;
    if (typeof value !== 'boolean') {
        throw new OutlookError('INVALID_REQUEST', `${name} must be true or false (got ${describe(value)}).`);
    }
    return value;
}

/** Omitted takes the first. */
export function choice<T extends string>(value: unknown, name: string, allowed: readonly [T, ...T[]]): T {
    if (value === undefined || value === null) return allowed[0];
    const chosen = allowed.find(option => option === value);
    if (chosen === undefined) {
        throw new OutlookError('INVALID_REQUEST', `${name} must be one of ${allowed.map(option => `'${option}'`).join(', ')} (got ${describe(value)}).`);
    }
    return chosen;
}

/** Rounded down, and clamped into [min, max] rather than refused. */
export function count(value: unknown, name: string, fallback: number, min: number, max: number): number {
    if (value === undefined || value === null) return fallback;
    if (typeof value !== 'number' || !Number.isFinite(value)) {
        throw new OutlookError('INVALID_REQUEST', `${name} must be a finite number (got ${describe(value)}).`);
    }
    return Math.min(max, Math.max(min, Math.floor(value)));
}

/** Each string is trimmed, and may not be blank. Omitted is an empty list. */
export function textList(value: unknown, name: string): string[] {
    if (value === undefined || value === null) return [];
    if (!Array.isArray(value)) {
        throw new OutlookError('INVALID_REQUEST', `${name} must be an array of strings (got ${describe(value)}).`);
    }
    return value.map((item, index) => requiredText(item, `${name}[${index}]`));
}

/** Names exactly as given, such as attachment file names. */
export function nameList(value: unknown, name: string): string[] {
    if (!Array.isArray(value)) {
        throw new OutlookError('INVALID_REQUEST', `${name} must be an array of strings (got ${describe(value)}).`);
    }
    return value.map((item, index) => {
        if (typeof item !== 'string' || item.trim() === '') {
            throw new OutlookError('INVALID_REQUEST', `${name}[${index}] must be a non-empty string (got ${describe(item)}).`);
        }
        return item;
    });
}

/** Duplicates are dropped; order is kept. */
export function entryIdList(value: unknown, name = 'entryIds'): string[] {
    if (!Array.isArray(value)) {
        throw new OutlookError('INVALID_REQUEST', `${name} must be an array of entry ids (got ${describe(value)}).`);
    }
    return [...new Set(value.map((id, index) => requiredText(id, `${name}[${index}]`)))];
}

export function emailRef(email: EmailRef | undefined | null, name = 'email'): EmailRef {
    const { entryId, storeId } = requireObject(email, name);
    const store = optionalText(storeId, `${name}.storeId`);
    return { entryId: requiredText(entryId, `${name}.entryId`), ...(store ? { storeId: store } : {}) };
}

export function stringRecord(value: unknown, name: string): Record<string, string> | undefined {
    if (value === undefined || value === null) return undefined;
    if (typeof value !== 'object' || Array.isArray(value)) {
        throw new OutlookError('INVALID_REQUEST', `${name} must be an object of strings (got ${describe(value)}).`);
    }
    const out: Record<string, string> = {};
    for (const [key, entry] of Object.entries(value)) {
        if (typeof entry !== 'string') {
            throw new OutlookError('INVALID_REQUEST', `${name}.${key} must be a string (got ${describe(entry)}).`);
        }
        out[key] = entry;
    }
    return out;
}

/**
 * Splits at commas and semicolons, but not inside quotes or angle brackets:
 * `"Doe, Jo" <jo@example.com>` is one recipient.
 */
export function recipientList(value: Recipients | undefined | null, name: string): string[] {
    if (value === undefined || value === null) return [];
    const parts = Array.isArray(value) ? value : [value];
    const out: string[] = [];
    parts.forEach((part, index) => {
        if (typeof part !== 'string') {
            throw new OutlookError('INVALID_REQUEST', `${name}[${index}] must be a string (got ${describe(part)}).`);
        }
        out.push(...splitAddressList(part));
    });
    return out;
}

function splitAddressList(text: string): string[] {
    const entries: string[] = [];
    let current = '';
    let quoted = false;
    let angled = false;
    for (const ch of text) {
        if (ch === '"' && !angled) quoted = !quoted;
        else if (ch === '<' && !quoted) angled = true;
        else if (ch === '>' && !quoted) angled = false;
        if ((ch === ',' || ch === ';') && !quoted && !angled) {
            entries.push(current);
            current = '';
        } else {
            current += ch;
        }
    }
    entries.push(current);
    return entries.map(entry => entry.trim()).filter(Boolean);
}

export interface ParsedRecipient {
    name: string;
    address: string;
}

/** `"Doe, Jo" <jo@example.com>` → name + address; a bare address has no name. */
export function parseRecipient(entry: string): ParsedRecipient {
    const angled = /^(.*)<([^<>]+)>\s*$/.exec(entry);
    if (!angled) return { name: '', address: entry.trim() };
    const name = angled[1].trim().replace(/^"(.*)"$/, '$1').trim();
    return { name, address: angled[2].trim() };
}
