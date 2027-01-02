import { InvalidInputError, requireNonEmpty } from './coerce.js';

/**
 * Unescape an iCalendar text value (RFC 5545 §3.3.11). One left-to-right pass: chained
 * .replace() calls would turn the escaped backslash in "\\n" into "\<newline>".
 */
export function unescapeICalText(value: string): string {
  return value.replace(/\\(\\|;|,|[nN])/g, (_, ch) => {
    if (ch === 'n' || ch === 'N') return '\n';
    if (ch === ',') return ',';
    if (ch === ';') return ';';
    return '\\';
  });
}

/**
 * Stripped from every text and parameter value written: controls (HTAB is legal in both; each
 * writer handles CR and LF first), DEL, C1, and the bidi overrides and isolates, which let a
 * title display as different text and a name as a different address. LRM/RLM are deliberately
 * kept: they cannot reorder surrounding text and occur legitimately in Arabic and Hebrew names.
 * Also lone UTF-16 surrogates, which have no UTF-8 encoding; under the `u` flag the surrogate
 * range matches only an unpaired one, so an emoji survives whole.
 */
export const UNSAFE_ICAL_CHARS = /[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F\u202A-\u202E\u2066-\u2069\uD800-\uDFFF]/gu;

/**
 * `requireNonEmpty`, judged on what `escapeICalText` will leave: a value made only of stripped
 * characters survives `trim()` but would be written as an empty property.
 */
export function requireNonEmptyText(value: unknown, fieldName: string, hint?: string): string {
  if (typeof value === 'string') requireNonEmpty(value.replace(UNSAFE_ICAL_CHARS, ''), fieldName, hint);
  return requireNonEmpty(value, fieldName, hint);
}

/**
 * Escape a text value for use in an iCalendar property (RFC 5545 §3.3.11).
 */
export function escapeICalText(value: string): string {
  return value
    // A bare CR would otherwise pass through and act as a line terminator downstream.
    .replace(/\r\n?/g, '\n')
    .replace(UNSAFE_ICAL_CHARS, '')
    .replace(/\\/g, '\\\\')
    .replace(/;/g, '\\;')
    .replace(/,/g, '\\,')
    .replace(/\n/g, '\\n');
}

/**
 * Quote a CN parameter value per RFC 5545 §3.2: DQUOTE quoting, not backslash escaping.
 * RFC 5545 cannot escape a DQUOTE inside one, so it becomes a single quote, as Python
 * icalendar and Outlook do (RFC 6868 caret encoding is poorly adopted).
 */
export function quoteParamValue(value: string): string {
  let cleaned = value.replace(/[\r\n]+/g, ' ');
  cleaned = cleaned.replace(UNSAFE_ICAL_CHARS, '');
  cleaned = cleaned.replace(/"/g, "'");
  if (/[,;:]/.test(cleaned) || value.includes('"')) {
    return `"${cleaned}"`;
  }
  return cleaned;
}

/** Refuse a present, non-string text field by its type; escapeICalText throws a TypeError on one. */
export function assertTextType(name: string, value: unknown): void {
  if (value != null && typeof value !== 'string') {
    throw new InvalidInputError(`${name} must be a string; received ${Array.isArray(value) ? 'array' : typeof value}.`);
  }
}
