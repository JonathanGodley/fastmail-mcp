import type { ParsedCalendarEvent } from './caldav-types.js';
import { isUsableTimezone, normalizeZoneForComparison } from './caldav-zones.js';
import { GREGORIAN_CYCLE_YEARS, resolveCalendarInstantMs } from './coerce.js';

// Returns undefined unless the RESULT is a plain `YYYY-MM-DD`. The input may be any stored
// text, and valid arithmetic can still leave four-digit years: 9999-12-31 renders as
// `+010000-01-01T...`, and near the maximum date `toISOString` throws. So the check runs after
// the increment, on the WHOLE ISO string before slicing, where `^` is what rejects the `+`.
export function nextDay(dateStr: string): string | undefined {
  const d = new Date(dateStr);
  d.setUTCDate(d.getUTCDate() + 1);
  if (Number.isNaN(d.getTime())) return undefined;
  const iso = d.toISOString();
  return /^\d{4}-\d{2}-\d{2}T/.test(iso) ? iso.slice(0, 10) : undefined;
}

/**
 * Parse an ISO-ish date/datetime string in a fixed UTC frame, so a naive datetime is not read
 * in the process's local zone. Only for comparing two values that both pass through here, as
 * `removeExceptionVEvents` does; never for placing an event against a window, which must use
 * `resolveCalendarInstantMs` (#162).
 */
export function parseICalDateAsUTC(iso: string): Date {
  if (/^\d{4}-\d{2}-\d{2}$/.test(iso)) return new Date(iso + 'T00:00:00Z');
  if (/Z$|[+-]\d{2}:?\d{2}$/.test(iso)) return new Date(iso);
  return new Date(iso + 'Z');
}

export const DATE_ONLY_EVENT_VALUE = /^\d{4}-\d{2}-\d{2}$/;

/**
 * Which zone one of an event's values is written in: its own TZID where ICU can resolve it,
 * the configured zone otherwise (absent, floating, or an unresolvable name such as "AUS Eastern
 * Standard Time", on which `zoneOffsetMsAt` would throw and fail the whole read).
 *
 * NORMALISED BEFORE IT IS TESTED: the stored spelling can carry RFC 5545 §3.2.19's leading
 * slash ('/America/New_York'), which `isUsableTimezone` rejects, and the exact window filter
 * would then drop the event. Shared by the window filter and `sortEventsByStart` so they agree.
 */
export function zoneForValue<Z extends string | undefined>(
  name: string | null | undefined,
  configuredZone: Z,
): string | Z {
  if (!name) return configuredZone;
  const normalized = normalizeZoneForComparison(name);
  return isUsableTimezone(normalized) ? normalized : configuredZone;
}

/**
 * The date-only value one calendar day after a date-only one. `Date.UTC` maps a two-digit year
 * to 19xx, so the arithmetic runs a whole 400-year Gregorian cycle away, where leap rules repeat.
 */
export function nextDateOnly(dateOnly: string): string {
  const [y, mo, d] = dateOnly.split('-').map(Number);
  const shifted = new Date(Date.UTC(y + GREGORIAN_CYCLE_YEARS, mo - 1, d + 1));
  const year = shifted.getUTCFullYear() - GREGORIAN_CYCLE_YEARS;
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${String(year).padStart(4, '0')}-${pad(shifted.getUTCMonth() + 1)}-${pad(shifted.getUTCDate())}`;
}

/**
 * Whether a parsed event falls inside the requested window: EXACT, and authoritative for what
 * the caller is shown (#162). The margin for what the server withholds widens the REQUESTED
 * range in `getCalendarEvents`; a filter cannot keep what the server never sent.
 *
 * Every value is resolved by what it is:
 *   - a `Z` or offset value is the instant it names;
 *   - a date-only value is local midnight in its zone, and a date-only `end` is ALREADY
 *     exclusive (measured, docs/fastmail-action-availability.md);
 *   - a wall clock resolves via `zoneForValue`, never as UTC;
 *   - an event with nothing readable to judge is KEPT: a missing event is what #64 prevents.
 *
 * A master the server declined to expand still carries its ORIGINAL DTSTART; the recurrence
 * guard in `getCalendarEvents` keeps it, not this function.
 *
 * `zone` is REQUIRED so no call site falls through to the host zone.
 */
export function eventIntersectsWindow(
  event: Pick<ParsedCalendarEvent, 'start' | 'end' | 'timeZone' | 'endTimeZone'>,
  windowStartMs: number,
  windowEndMs: number,
  zone: string,
): boolean {
  const anchor = event.start || event.end;
  if (!anchor) return true;

  const startZone = zoneForValue(event.timeZone, zone);
  // `endTimeZone` is emitted ONLY when end's zone differs from start's, so `undefined` here
  // means "same as start" and must inherit start's zone rather than fall back to configured.
  const endZone = event.endTimeZone === undefined ? startZone : zoneForValue(event.endTimeZone, zone);
  const anchorZone = event.start ? startZone : endZone;

  const startMs = resolveCalendarInstantMs(anchor, anchorZone);
  if (Number.isNaN(startMs)) return true;

  const parsedEnd = event.end ? resolveCalendarInstantMs(event.end, endZone) : NaN;
  let endMs: number;
  if (!Number.isNaN(parsedEnd)) {
    endMs = Math.max(parsedEnd, startMs);
  } else if (event.start && DATE_ONLY_EVENT_VALUE.test(event.start.trim())) {
    // An all-day event with no end covers its whole day, reached in LOCAL days so a DST day
    // still ends at midnight. The NaN arm is only '9999-12-31', whose next day does not resolve;
    // a flat 24 hours there keeps the event at least as wide as its day.
    const nextMidnight = resolveCalendarInstantMs(nextDateOnly(event.start.trim()), anchorZone);
    endMs = Number.isNaN(nextMidnight) ? startMs + 24 * 60 * 60 * 1000 : nextMidnight;
  } else {
    // A missing or unreadable end makes the event a point in time, not an unbounded one.
    endMs = startMs;
  }

  // A zero-width instant (an event with no duration) has no interval to overlap, so it counts
  // as inside when the window contains it. `windowEnd` is exclusive, matching CalDAV.
  if (startMs === endMs) return startMs >= windowStartMs && startMs < windowEndMs;
  return startMs < windowEndMs && endMs > windowStartMs;
}

/**
 * How far a HALF-OPEN calendar window is allowed to run past the bound the caller gave.
 *
 * The window is also the range the SERVER EXPANDS OVER, one VEVENT per occurrence with no cap
 * in Cyrus, and `limit` bounds none of that work, so the missing half of a one-sided window
 * cannot be open-ended. A month is what a calendar client shows; Cyrus's JMAP
 * `CalendarEvent/query` and Microsoft Graph's `calendarView` both require an upper bound.
 *
 * 31 so the same date next month is always inside. Fixed 24-hour days; see `shiftIsoDays`.
 * Applies only to an INVENTED bound, and is disclosed through `windowClamp`.
 */
export const CALENDAR_OPEN_WINDOW_DAYS = 31;

/**
 * How many in-window occurrences ONE CalDAV resource may expand to before this server declines
 * to materialise it.
 *
 * The caller chooses the span but an invitation sender chooses the DENSITY: one
 * `FREQ=MINUTELY` series fills any window. 5000 passes dense-but-real cases:
 *
 *   10 years of a DAILY series            3,653   passes
 *   a month at every 10 minutes           4,464   passes
 *   a month at every 5 minutes            8,928   trips
 *   a month of FREQ=MINUTELY             44,640   trips
 *
 * It counts blocks returned for the widened request, so it can slightly exceed the in-window
 * count, accepted to avoid a per-block parse. A tripped resource fails the call with an
 * InvalidInputError naming the series.
 *
 * RESIDUAL: this bounds what this server parses and shows, never what Cyrus generates or
 * transfers. Cyrus's `expand_cb` has no limit and `CALDAV:max-instances` has no handler, and
 * tsdav's `fetchCalendarObjects` buffers the whole multistatus with no paging.
 */
export const CALENDAR_MAX_OCCURRENCES_PER_SERIES = 5000;

// The four-digit-year range. Past it `toISOString` emits `+010000-...`, which tsdav rejects
// with a plain Error, surfacing a caller-fixable argument as InternalError.
export const LATEST_REPRESENTABLE_INSTANT = '9999-12-31T23:59:59Z';
export const EARLIEST_REPRESENTABLE_INSTANT = '0000-01-01T00:00:00Z';

/**
 * Pull an already-resolved instant back inside the representable range. Applies to a
 * caller-named bound too: `endDate: "9999-12-31"` on a UTC-5 account resolves past year 9999.
 * Saturates rather than rejects, since `9999-12-31` is a fair question; a saturated caller
 * bound is named in the window clamp.
 */
export function saturateInstant(iso: string): string {
  if (/^\d{4}-/.test(iso)) return iso;
  return iso.startsWith('-') ? EARLIEST_REPRESENTABLE_INSTANT : LATEST_REPRESENTABLE_INSTANT;
}

/**
 * Which end a value `saturateInstant` moved was pulled to. Only meaningful for a value that did
 * move.
 */
export function saturationEdge(saturatedValue: string): 'earliest' | 'latest' {
  return saturatedValue === EARLIEST_REPRESENTABLE_INSTANT ? 'earliest' : 'latest';
}

/**
 * Shift an ISO-8601 UTC instant by whole days, saturating at the representable range.
 *
 * 24-hour days deliberately, NOT `coerceCalendarWindowEnd`'s local days: that advances a bound
 * the caller named, while this invents one nobody named, so a DST hour is not a wrong answer
 * and the note names the resulting instant.
 */
export function shiftIsoDays(iso: string, days: number): string {
  return shiftIsoMs(iso, days * 24 * 60 * 60 * 1000);
}

/**
 * Shift an ISO-8601 UTC instant by milliseconds, saturating at the representable range: the
 * request margin below pushes `endDate: "9999-12-31"` past it.
 */
export function shiftIsoMs(iso: string, ms: number): string {
  const shifted = new Date(Date.parse(iso) + ms)
    .toISOString()
    .replace(/\.\d{3}Z$/, 'Z');
  return saturateInstant(shifted);
}

// The widest UTC offset any IANA zone has used (+14:00), and so how far the range SENT TO THE
// SERVER runs past the caller's window at each edge (#162). Cyrus matches an all-day value on
// its UTC day and resolves a floating time as UTC, so a narrow window loses both server-side
// (scripts/probes/calendar-window-frames.probe.mjs). `eventIntersectsWindow` then judges
// exactly.
export const MAX_UTC_OFFSET_MS = 14 * 60 * 60 * 1000;
