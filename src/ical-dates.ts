// Caller-fixable input must throw coerce.ts's tagged InvalidInputError, which the CallTool
// boundary maps to InvalidParams; a plain Error surfaces as InternalError. See
// docs/conventions.md.
import { echoCallerText, InvalidInputError, resolveCalendarInstantMs, zoneOffsetMsAt } from './coerce.js';

/** Whether a stored value is a date or a time in the form one is stored in, on a day and at a time that exist. */
export const isStoredTime = (value: string) => /^\d{8}(?:T\d{6}Z?)?$/.test(value) && !rollsOver(formatICalDate(value)!);

export const DAY_MS = 24 * 60 * 60 * 1000;

/**
 * Format an iCalendar date/datetime string to ISO 8601.
 * Input formats: 20260320T083000, 20260320T083000Z, 20260324
 * Output: 2026-03-20T08:30:00, 2026-03-20T08:30:00Z, 2026-03-24
 */
export function formatICalDate(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  const cleaned = raw.replace(/\r/g, '');

  if (/^\d{8}$/.test(cleaned)) {
    return `${cleaned.slice(0, 4)}-${cleaned.slice(4, 6)}-${cleaned.slice(6, 8)}`;
  }

  const dtMatch = cleaned.match(/^(\d{4})(\d{2})(\d{2})T(\d{2})(\d{2})(\d{2})(Z?)$/);
  if (dtMatch) {
    const [, y, m, d, hh, mm, ss, z] = dtMatch;
    return `${y}-${m}-${d}T${hh}:${mm}:${ss}${z}`;
  }

  return cleaned;
}

/**
 * Convert an ISO 8601 datetime string to iCalendar UTC format.
 * Handles timezone offsets by converting to UTC via Date.
 * Preserves floating times (no offset, no Z) as-is.
 * e.g. "2026-04-07T18:45:00+10:00" → "20260407T084500Z"
 */
export function toICalUTC(isoString: string): string {
  // A plain Error on purpose: a broken internal contract, not caller-fixable input.
  if (/^\d{4}-\d{2}-\d{2}$/.test(isoString)) {
    throw new Error('date-only input must be handled by caller, not passed to toICalUTC');
  }
  if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}$/.test(isoString)) {
    return isoString.replace(/[-:]/g, '');
  }
  const d = new Date(isoString);
  // Caller-supplied and unscreened upstream, so it goes through the shared echo.
  if (isNaN(d.getTime())) throw new InvalidInputError(`Invalid date: "${echoCallerText(isoString)}"`);
  return d.toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');
}

export const WALL_CLOCK_ISO_RE = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}$/;

/** `ms`'s UTC components as `YYYY-MM-DDTHH:MM:SS`, the year four digits wide. */
export function formatWallClockIso(ms: number): string {
  const e = new Date(ms);
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${String(e.getUTCFullYear()).padStart(4, '0')}-${pad(e.getUTCMonth() + 1)}-${pad(e.getUTCDate())}T${pad(e.getUTCHours())}:${pad(e.getUTCMinutes())}:${pad(e.getUTCSeconds())}`;
}

/**
 * Whether a stored ISO value names a day its month does not have, or hour 24: a date parser
 * rolls either forward, so it is shown or refused as stored instead. Whatever follows the clock
 * (seconds' fraction, Z, offset) does not change that. A value not opening with a date is false.
 */
export function rollsOver(iso: string): boolean {
  const m = /^(\d{4}-\d{2}-\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2}))?)?/.exec(iso);
  if (!m) return false;
  const clock = `${m[1]}T${m[2] ?? '00'}:${m[3] ?? '00'}:${m[4] ?? '00'}`;
  const ms = Date.parse(`${clock}Z`);
  return Number.isNaN(ms) || formatWallClockIso(ms) !== clock;
}

/**
 * Validate and serialize a date/datetime value for use in DTSTART/DTEND.
 * Accepts only:
 *   - YYYY-MM-DD                       (date-only)
 *   - YYYY-MM-DDTHH:MM:SS              (floating local)
 *   - YYYY-MM-DDTHH:MM:SSZ             (UTC)
 *   - YYYY-MM-DDTHH:MM:SS+HH:MM        (with offset, normalized to UTC; +HHMM also parses)
 * Returns the ICS form (`YYYYMMDD`, or a datetime with `Z` for instants).
 *
 * The ONLY thing that turns a caller-supplied start/end into an iCal value;
 * formatDateTimeProperty never parses the caller's string itself. The shapes are anchored so
 * nothing reaches `new Date()`'s legacy parser, which reads `2026/04/18` as HOST-LOCAL
 * midnight, and an impossible day (`2026-02-31`) is refused rather than rolled into the next
 * month. Same two traps as coerceUtcDate in src/coerce.ts.
 */
export function validateAndFormatICalDate(value: string, fieldName: string): string {
  if (typeof value !== 'string') {
    throw new InvalidInputError(`${fieldName} must be a string`);
  }
  if (/[\x00-\x1F\x7F]/.test(value)) {
    throw new InvalidInputError(`${fieldName} contains control characters`);
  }
  const trimmed = value.trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(trimmed)) {
    assertRealCalendarDate(trimmed, trimmed, fieldName);
    return trimmed.replace(/-/g, '');
  }
  // The pattern admits any 2-4 digit offset; V8 then parses only +/-HH:MM and +/-HHMM.
  const dtMatch = /^(\d{4}-\d{2}-\d{2})T(\d{2}:\d{2}:\d{2})(Z|[+-]\d{2}:?\d{0,2})?$/.exec(trimmed);
  if (!dtMatch) {
    // The only rejection here quoting an unconstrained value (U+2028 passes the control guard),
    // so it echoes; the others quote values already matched to an anchored shape.
    throw new InvalidInputError(`${fieldName} must be ISO-8601 date or datetime (got: "${echoCallerText(trimmed)}")`);
  }
  const [, datePart, timePart, tz] = dtMatch;
  // The date part alone: an offset legitimately moves the UTC date.
  assertRealCalendarDate(datePart, trimmed, fieldName);
  // RFC 5545 §3.3.12 hours run 00-23. V8 reads T24:00:00 as next-day midnight, and the floating
  // form would be written verbatim; a leap second (60) has no instant to normalise to.
  const [hh, mm, ss] = timePart.split(':').map(Number);
  if (hh > 23 || mm > 59 || ss > 59) {
    throw new InvalidInputError(`${fieldName} has a time out of range; hours run 00-23 and minutes and seconds 00-59 (got: ${trimmed})`);
  }
  const isoForParse = `${datePart}T${timePart}${tz || ''}`;
  const d = new Date(isoForParse);
  if (Number.isNaN(d.getTime())) {
    throw new InvalidInputError(`${fieldName} is not a valid datetime (got: ${trimmed})`);
  }
  if (!tz) {
    return `${datePart.replace(/-/g, '')}T${timePart.replace(/:/g, '')}`;
  }
  const utcYear = d.getUTCFullYear();
  if (utcYear < 1 || utcYear > 9999) {
    throw new InvalidInputError(`${fieldName} falls in year ${String(utcYear).padStart(4, '0')} once converted to UTC; ${YEAR_RANGE} (got: ${trimmed})`);
  }
  const utc = d.toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');
  return utc;
}

export const YEAR_RANGE = 'the year must be 0001-9999';

/**
 * Reject a YYYY-MM-DD that names a day its month does not have; `new Date` would silently
 * roll `2026-02-31` to 3 March. A rolled-over date no longer round-trips through toISOString.
 * Year 0000 is refused too, for the reason `YEAR_RANGE` gives.
 *
 * @param echo the caller's whole value, quoted unescaped in the message, so it must already
 *   match an anchored short shape.
 */
function assertRealCalendarDate(datePart: string, echo: string, fieldName: string): void {
  if (datePart.startsWith('0000')) {
    throw new InvalidInputError(`${fieldName} has year 0000; ${YEAR_RANGE} (got: ${echo})`);
  }
  const probe = new Date(`${datePart}T00:00:00Z`);
  if (Number.isNaN(probe.getTime()) || !probe.toISOString().startsWith(datePart)) {
    throw new InvalidInputError(`${fieldName} is not a real calendar date (got: ${echo})`);
  }
}

/** `ms` as a plain clock on `zone`, or why there is none. `zone` must be usable. */
export function plainClockIn(ms: number, zone: string): string | 'second-pass' | 'out-of-range' {
  const wall = formatWallClockIso(ms + zoneOffsetMsAt(ms, zone));
  if (!/^(?!0000)\d{4}-/.test(wall)) return 'out-of-range';
  return resolveCalendarInstantMs(wall, zone) === ms ? wall : 'second-pass';
}

export function icalUtc(ms: number): string {
  return `${formatWallClockIso(ms).replace(/[-:]/g, '')}Z`;
}

/**
 * The time frame a DTSTART/DTEND value is expressed in. RFC 5545 §3.3.4/§3.3.5
 * give a date/time property one of these forms, and two properties are only
 * comparable — to each other, or to a wall clock — when they share one:
 *   - date     — VALUE=DATE, an all-day value with no time at all
 *   - floating — a date-time with no zone: "whatever the local clock says",
 *                a different instant for every reader
 *   - utc      — a date-time pinned to an instant (trailing Z; a caller-supplied
 *                offset is normalized to Z before it reaches here)
 *   - zoned    — a date-time carried by a TZID parameter
 */
export type DateFrame = 'date' | 'floating' | 'utc' | 'zoned';
