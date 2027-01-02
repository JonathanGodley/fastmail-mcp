import { isUsableTimezone } from './caldav-zones.js';
import { GREGORIAN_CYCLE_YEARS, resolveCalendarInstantMs, utcMsFromComponents, zoneOffsetMsAt } from './coerce.js';
import { formatWallClockIso, WALL_CLOCK_ISO_RE } from './ical-dates.js';

/** RFC 5545 §3.3.6: [+/-]P[nW | nDTnHnMnS]. The one pattern every DURATION parse in this file matches against. */
const ICAL_DURATION_RE = /^([+-])?P(?:(\d+)W)?(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?)?$/;

interface ParsedICalDuration {
  sign: 1 | -1;
  weeks: number;
  days: number;
  hours: number;
  minutes: number;
  seconds: number;
}

/**
 * Parse a DURATION value into its components, or undefined if malformed. Shared by
 * `parseICalDuration` and `resolveDurationEndMs` so the two agree on validity.
 */
function parseICalDurationComponents(duration: string): ParsedICalDuration | undefined {
  const m = duration.match(ICAL_DURATION_RE);
  if (!m) return undefined;

  const [, sign, weeks, days, hours, minutes, seconds] = m;

  // At least one component must be present (reject bare "P")
  if (!weeks && !days && !hours && !minutes && !seconds) return undefined;
  // If T is present in input, at least one time component must exist (reject "P1DT")
  if (duration.includes('T') && !hours && !minutes && !seconds) return undefined;

  return {
    sign: sign === '-' ? -1 : 1,
    weeks: parseInt(weeks || '0', 10),
    days: parseInt(days || '0', 10),
    hours: parseInt(hours || '0', 10),
    minutes: parseInt(minutes || '0', 10),
    seconds: parseInt(seconds || '0', 10),
  };
}

/**
 * The end a DURATION implies from `start`, in start's format, or undefined if malformed or
 * outside years 0001-9999, which have no iCalendar form.
 *
 * `tzid` is the start's zone. A wall-clock start in a zone ICU can resolve gets the RFC 5545
 * §3.3.6 split (`resolveDurationEndMs`) and its end is that zone's wall clock, or a `Z` value
 * where no wall clock names it. Every other start is plain arithmetic: exact for a UTC or
 * date-only start, and for a floating one or one whose TZID cannot be resolved (a vendor
 * name), on its wall clock with no transitions.
 */
export function parseICalDuration(duration: string, start: string, tzid?: string): string | undefined {
  const inYearRange = (ms: number) => {
    const year = new Date(ms).getUTCFullYear();
    return year >= 1 && year <= 9999;
  };

  if (tzid && WALL_CLOCK_ISO_RE.test(start) && isUsableTimezone(tzid)) {
    const endMs = resolveDurationEndMs(duration, start, tzid);
    // NaN is a nominal end the resolver cannot read: one outside years 0000-9999.
    if (endMs === undefined || Number.isNaN(endMs)) return undefined;
    // An exact part can push the end past Date's range, where `zoneOffsetMsAt` throws.
    if (Number.isNaN(new Date(endMs).getTime())) return undefined;
    const wallMs = endMs + zoneOffsetMsAt(endMs, tzid);
    if (!inYearRange(wallMs)) return undefined;
    const wallIso = formatWallClockIso(wallMs);
    // A repeated wall clock reads back as its first occurrence, so the second has no wall
    // clock in this zone and is given in UTC.
    if (resolveCalendarInstantMs(wallIso, tzid) === endMs) return wallIso;
    return inYearRange(endMs) ? new Date(endMs).toISOString().replace(/\.\d{3}Z$/, 'Z') : undefined;
  }

  const parsed = parseICalDurationComponents(duration);
  if (!parsed) return undefined;
  const { sign, weeks, days, hours, minutes, seconds } = parsed;

  const ms = (weeks * 7 * 86400000) + (days * 86400000) + (hours * 3600000) + (minutes * 60000) + (seconds * 1000);

  const startDate = new Date(start);
  if (isNaN(startDate.getTime())) return undefined;

  const endMs = startDate.getTime() + sign * ms;
  const endDate = new Date(endMs);

  if (/^\d{4}-\d{2}-\d{2}$/.test(start)) {
    return inYearRange(endMs) ? endDate.toISOString().slice(0, 10) : undefined;
  }

  // `new Date()` reads a floating time as process-local, so do the arithmetic in UTC by hand.
  if (WALL_CLOCK_ISO_RE.test(start)) {
    const [datePart, timePart] = start.split('T');
    const [y, mo, d] = datePart.split('-').map(Number);
    const [h, mi, s] = timePart.split(':').map(Number);
    const wallMs = utcMsFromComponents(y, mo, d, h, mi, s) + sign * ms;
    return inYearRange(wallMs) ? formatWallClockIso(wallMs) : undefined;
  }

  // Without a designator `new Date()` reads the start in the process's zone.
  if (!/(Z|[+-]\d{2}:?\d{2})$/.test(start)) return undefined;
  return inYearRange(endMs) ? endDate.toISOString().replace(/\.\d{3}Z$/, 'Z') : undefined;
}

/**
 * The end instant of a DURATION from a wall-clock `startIso` in `tzid`; undefined if the
 * DURATION is malformed, NaN if the nominal end cannot be resolved. RFC 5545 §3.3.6 makes
 * weeks/days nominal (same wall clock N days later) and hours/minutes/seconds exact elapsed
 * time, so the day shift is resolved to an instant FIRST and the time part added as
 * milliseconds: across a spring-forward, `PT6H` from 23:00 ends at 06:00, not 05:00.
 */
export function resolveDurationEndMs(durationValue: string, startIso: string, tzid: string): number | undefined {
  const parsed = parseICalDurationComponents(durationValue);
  if (!parsed) return undefined;
  const { sign, weeks, days, hours, minutes, seconds } = parsed;

  const nominalDays = sign * ((weeks * 7) + days);

  const [datePart, timePart] = startIso.split('T');
  const [y, mo, d] = datePart.split('-').map(Number);
  // `Date.UTC` maps a two-digit year to 19xx, so build a Gregorian cycle away and shift back,
  // as `nextDateOnly` does.
  const shifted = new Date(Date.UTC(y + GREGORIAN_CYCLE_YEARS, mo - 1, d));
  shifted.setUTCDate(shifted.getUTCDate() + nominalDays);
  const year = shifted.getUTCFullYear() - GREGORIAN_CYCLE_YEARS;
  const pad = (n: number) => String(n).padStart(2, '0');
  const nominalIso = `${String(year).padStart(4, '0')}-${pad(shifted.getUTCMonth() + 1)}-${pad(shifted.getUTCDate())}T${timePart}`;

  const nominalMs = resolveCalendarInstantMs(nominalIso, tzid);

  const exactMs = sign * ((hours * 3600000) + (minutes * 60000) + (seconds * 1000));
  return nominalMs + exactMs;
}
