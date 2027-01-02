import { describeDateProperty } from './caldav-date-frames.js';
import { isUsableTimezone } from './caldav-zones.js';
import { resolveCalendarInstantMs, utcMsFromComponents } from './coerce.js';
import { hasRecurrenceId } from './ical-components.js';
import { formatWallClockIso, isStoredTime } from './ical-dates.js';
import { findValueBoundary } from './ical-line.js';
import { parseAllICalProperties } from './ical-properties.js';
import { storedParamFault } from './ical-zone-params.js';

// ---- one occurrence of a series (#146) ----

/** Which occurrence a value names: a date for an all-day series, else an instant. */
export type OccurrenceKey = { kind: 'date'; date: string } | { kind: 'instant'; ms: number };

export function sameOccurrence(a: OccurrenceKey | undefined, b: OccurrenceKey): boolean {
  if (!a) return false;
  return a.kind === 'date' ? b.kind === 'date' && a.date === b.date : b.kind === 'instant' && a.ms === b.ms;
}

export function msFromICalDateTime(value: string): number {
  return utcMsFromComponents(+value.slice(0, 4), +value.slice(4, 6), +value.slice(6, 8),
    +value.slice(9, 11), +value.slice(11, 13), +value.slice(13, 15));
}

export function wallClockIso(value: string): string {
  return `${value.slice(0, 4)}-${value.slice(4, 6)}-${value.slice(6, 8)}T${value.slice(9, 11)}:${value.slice(11, 13)}:${value.slice(13, 15)}`;
}

/**
 * The occurrence a DTSTART or RECURRENCE-ID line names, each value read in its OWN frame (a
 * `TZID` resolved by ICU, `VALUE=DATE`, or `Z`), so a stored zoned value and an expanded `Z` one
 * naming the same instant compare equal. `undefined` for anything it cannot place: floating, an
 * unusable zone, a malformed parameter list or value, a day or a time that does not exist.
 */
export function readOccurrenceKey(line: string): OccurrenceKey | undefined {
  const d = describeDateProperty(line);
  if (storedParamFault(line) !== undefined || !isStoredTime(d.value)) return undefined;
  if (d.frame === 'date') return /^\d{8}$/.test(d.value) ? { kind: 'date', date: d.value } : undefined;
  if (d.frame === 'utc') return /^\d{8}T\d{6}Z$/.test(d.value) ? { kind: 'instant', ms: msFromICalDateTime(d.value) } : undefined;
  if (d.frame !== 'zoned' || !/^\d{8}T\d{6}$/.test(d.value)) return undefined;
  const zone = d.tzid!;
  if (/[\x00-\x1F\x7F]/.test(zone) || !isUsableTimezone(zone)) return undefined;
  return { kind: 'instant', ms: resolveCalendarInstantMs(wallClockIso(d.value), zone) };
}

/** Whether an edited occurrence carries `RANGE`, and so changes the ones after it as well. */
export const appliesToRange = (block: string) =>
  parseAllICalProperties(block, 'RECURRENCE-ID').some(line => /;RANGE=/i.test(line.slice(0, findValueBoundary(line))));

/**
 * Whether the server counts on a start in the zone `tzid` names: not under these three names, as
 * they are spelled here, though it does under others for UTC (measured,
 * docs/fastmail-action-availability.md, "Stored times that do not exist").
 */
const isCountedOnIn = (tzid: string) => !['UTC', 'Etc/UTC', 'GMT'].includes(tzid);

/**
 * A block's DTSTART line, with the time of an edited occurrence that does not exist (30 February,
 * 25:00) written as the one it counts on to, which is where the server lists it (measured). The
 * server counts on only a time in a named zone (`isCountedOnIn`), and not a series' own start, so
 * any other is as stored.
 */
export function startLineOf(block: string): string | undefined {
  const line = parseAllICalProperties(block, 'DTSTART')[0];
  if (line === undefined || !hasRecurrenceId(block)) return line;
  const value = lineValue(line);
  if (!/^\d{8}T\d{6}$/.test(value) || isStoredTime(value)) return line;
  const { frame, tzid } = describeDateProperty(line);
  if (frame !== 'zoned' || !isCountedOnIn(tzid!)) return line;
  const real = formatWallClockIso(msFromICalDateTime(value)).replace(/[-:]/g, '');
  return `${line.slice(0, findValueBoundary(line) + 1)}${real}`;
}

/**
 * The instant the server's expansion keeps a start at, a date being midnight UTC (measured,
 * docs/fastmail-action-availability.md, "Two occurrences at one start"). It holds one occurrence at any instant, so two starts that share
 * one hide one of the two, a date and a time included.
 */
export const expandedMs = (key: OccurrenceKey) => (key.kind === 'date' ? msFromICalDateTime(`${key.date}T000000`) : key.ms);

export const startsTogether = (a: OccurrenceKey | undefined, b: OccurrenceKey | undefined) => a !== undefined && b !== undefined && expandedMs(a) === expandedMs(b);

/** Whether two date lines have the same text after their names, and so one moment: a check that spares a zone conversion for each. */
export const isWrittenAlike = (a: string | undefined, b: string | undefined) =>
  a !== undefined && b !== undefined && a.slice(a.search(/[;:]/)) === b.slice(b.search(/[;:]/));

/** `readOccurrenceKey`, with a clock that has no zone read as the server's expansion gives it: as that clock in UTC. */
export function placedKey(line: string | undefined): OccurrenceKey | undefined {
  if (line === undefined) return undefined;
  const { frame, value } = describeDateProperty(line);
  if (frame !== 'floating') return readOccurrenceKey(line);
  return storedParamFault(line) === undefined && isStoredTime(value) ? { kind: 'instant', ms: msFromICalDateTime(value) } : undefined;
}

export const lineValue = (line: string) => line.slice(findValueBoundary(line) + 1).trim();

/** Whether an edited block stands for the occurrence the series gives at `ms`. */
export const isNamed = (block: string, ms: number) => {
  const key = placedKey(parseAllICalProperties(block, 'RECURRENCE-ID')[0]);
  return key !== undefined && expandedMs(key) === ms;
};
