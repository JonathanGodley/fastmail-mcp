import { describeDateProperty, skippedClock, zoneState } from './caldav-date-frames.js';
import type { DatePropertyFrame } from './caldav-date-frames.js';
import { counted } from './caldav-limits.js';
import { lineValue, msFromICalDateTime, readOccurrenceKey, startLineOf } from './caldav-occurrence-key.js';
import { mixedForms, seriesWallMs } from './caldav-series-shift.js';
import { veventEnd } from './caldav-series-steps.js';
import { isUsableTimezone } from './caldav-zones.js';
import { describeUntrustedAt, InvalidInputError, ZONE_ECHO_LIMIT, zoneOffsetMsAt } from './coerce.js';
import { DAY_MS, isStoredTime } from './ical-dates.js';
import { parseICalDuration } from './ical-duration.js';
import { foldICalLine } from './ical-fold.js';
import { detectLineEnding, hasICalProperty, parseAllICalProperties, parseICalValue, removeAllICalProperties, replaceICalProperty } from './ical-properties.js';
import { storedParamFault } from './ical-zone-params.js';

/**
 * Which of a block's end and length is stored so that no length can be taken from it: blank, no
 * time or length at all, or on a day or at a time that does not exist. A length beside an end is
 * not read. An end in a time zone nothing here can use is not one of these.
 */
export function unreadableSide(block: string): 'end' | 'length' | undefined {
  const ends = parseAllICalProperties(block, 'DTEND').map(line => describeDateProperty(line));
  if (ends.length > 0) return ends.every(({ frame, value }) => isStoredTime(value) && (frame === 'date') === /^\d{8}$/.test(value)) ? undefined : 'end';
  // From a start of its own, since that is not what is judged here.
  const isLength = (line: string) => parseICalDuration(lineValue(line), '2000-01-01T00:00:00Z') !== undefined;
  return parseAllICalProperties(block, 'DURATION').every(isLength) ? undefined : 'length';
}

/** The start and the elapsed length of an event block, a date or a floating clock counted as UTC. */
export function blockTimes(block: string): { startMs: number; lengthMs: number } | undefined {
  const line = startLineOf(block);
  if (line === undefined || mixedForms(block) || unreadableSide(block)) return undefined;
  const d = describeDateProperty(line);
  const key = readOccurrenceKey(line);
  const startMs = d.frame === 'floating' ? seriesWallMs(line, d) : key?.kind === 'date' ? msFromICalDateTime(`${key.date}T000000`) : key?.ms;
  const { endMs } = veventEnd(block, 'UTC', 0);
  return startMs === undefined || endMs === undefined ? undefined : { startMs, lengthMs: endMs - startMs };
}

/** A block's length from the way it is stored alone, for one whose end is after the year 9999 and so has no `blockTimes`; undefined beside an end. */
export function lengthAsStored(block: string): number | undefined {
  if (hasICalProperty(block, 'DTEND')) return undefined;
  const duration = parseICalValue(block, 'DURATION')?.trim();
  if (duration === undefined) return startsOnADate(block) ? DAY_MS : 0;
  const from = '2000-01-01T00:00:00Z';
  const end = parseICalDuration(duration, from);
  return end === undefined ? undefined : Date.parse(end) - Date.parse(from);
}

/** Refuses a new series, `block` its first occurrence, that would start with one ending after the year 9999. A series already stored may have such an end. */
export function refuseLateEnd(block: string, unchanged: boolean, refuse: (reason: string) => InvalidInputError): void {
  if (unchanged || blockTimes(block) !== undefined || lengthAsStored(block) === undefined) return;
  throw refuse('the first occurrence of the new series would end after the year 9999. Pass an earlier start, or both start and end');
}

export function lengthInWords(lengthMs: number | undefined): string {
  if (lengthMs === undefined) return 'an unreadable length';
  let left = lengthMs;
  const words = ([['day', DAY_MS], ['hour', 3_600_000], ['minute', 60_000], ['second', 1000]] as const).flatMap(([unit, ms]) => {
    const n = Math.floor(left / ms);
    left -= n * ms;
    return n === 0 ? [] : [counted(n, unit)];
  });
  return words.join(' ') || 'no time';
}

/** Whether two event blocks run for the same time: as elapsed time, or by the same stored length. */
export function sameLength(a: string, b: string): boolean {
  const duration = parseICalValue(a, 'DURATION')?.trim();
  if (duration !== undefined && duration === parseICalValue(b, 'DURATION')?.trim()) return true;
  return blockTimes(a)?.lengthMs === blockTimes(b)?.lengthMs;
}

const lengthParts = (lengthMs: number): [hours: number, minutes: number, seconds: number] =>
  [Math.floor(lengthMs / 3_600_000), Math.floor(lengthMs / 60_000) % 60, (lengthMs / 1000) % 60];

/**
 * A repeating event's length as the web app stores one. A day stays 24 hours on a timed event,
 * since `P1D` is a calendar day, which is 23 or 25 hours long across a daylight-saving change.
 */
export function durationLine(lengthMs: number, allDay: boolean): string {
  if (allDay) return `DURATION:P${lengthMs / DAY_MS}D`;
  const [hours, minutes, seconds] = lengthParts(lengthMs);
  return `DURATION:PT${[[hours, 'H'], [minutes, 'M'], [seconds, 'S']].map(([n, unit]) => (n ? `${n}${unit}` : '')).join('') || '0S'}`;
}

/** `block` with `from`'s lines named `name`, where it has none. */
export const withLinesOf = (block: string, from: string, name: string) =>
  parseAllICalProperties(from, name).slice(0, 1).reduce((out, line) => replaceICalProperty(out, name, foldICalLine(line, detectLineEnding(block))), block);

/** `block`, one event block and not a whole record, with its length set in place of every end or length it states. */
export function withLength(block: string, lengthMs: number): string {
  const line = durationLine(lengthMs, startsOnADate(block));
  // An end holds the place of the first length while every length goes.
  const ended = hasICalProperty(block, 'DTEND') ? block : replaceICalProperty(block, 'DURATION', 'DTEND:');
  return removeAllICalProperties(replaceICalProperty(removeAllICalProperties(ended, 'DURATION'), 'DTEND', line), 'DTEND');
}

/** Refuses to keep the length of a block whose stored end or length cannot be read; `pass` is what gives the block another. */
export function refuseUnreadableLength(block: string, pass: 'end' | 'start and end'): void {
  const side = unreadableSide(block);
  if (side === undefined) return;
  throw new InvalidInputError(`The stored ${side} cannot be read, so ${side === 'end' ? 'the length' : 'it'} cannot be kept. Pass ${pass} as well. Nothing was changed.`);
}

/** Whether a block states several lengths and no end, of which a write that keeps its length keeps the first, the one a read goes by. */
export const hasSpareLengths = (block: string) => !hasICalProperty(block, 'DTEND') && parseAllICalProperties(block, 'DURATION').length > 1;

/** Whether a block's start and end are both times or both dates, stored in two forms: two zones, or one of them in none. */
export const hasTwoZones = (block: string): boolean => {
  const [start, end] = ['DTSTART', 'DTEND'].map(name => parseAllICalProperties(block, name)[0]);
  return start !== undefined && end !== undefined && zoneState(start) !== zoneState(end) && !mixedForms(block);
};

/** Whether one of a block's start and end is a clock with no zone and the other a moment, between which no time passes. */
export const hasUnplacedSide = (block: string): boolean => hasTwoZones(block)
  && ['DTSTART', 'DTEND'].some(name => describeDateProperty(parseAllICalProperties(block, name)[0]).frame === 'floating');

/** Refuses to change one side of a block whose end is stored in another zone than its start, which a length cannot carry. */
export function refuseTwoZones(block: string, what: 'This event' | 'An edited occurrence of this event', advice = 'Make this change in Fastmail'): void {
  if (!hasTwoZones(block)) return;
  const [start, end] = ['DTSTART', 'DTEND'].map(name => parseAllICalProperties(block, name)[0]);
  const [from, to] = [start, end].map(line => describeDateProperty(line));
  const named = (d: DatePropertyFrame) => (d.frame === 'floating' ? 'no time zone' : `"${d.frame === 'utc' ? 'UTC' : describeUntrustedAt(d.tzid, ZONE_ECHO_LIMIT)}"`);
  throw new InvalidInputError(`${what} starts in ${from.frame === 'floating' ? '' : 'time zone '}${named(from)} and ends in ${named(to)}, `
    + 'and a repeating event keeps a length, which cannot carry the second zone. '
    + `${advice}. Nothing was changed.`);
}

/** Whether daylight saving skips a block's start that day, or the block runs across a change of its clocks; undefined where neither. */
export function clockChangeIn(block: string): 'skipped start' | 'across' | undefined {
  const line = parseAllICalProperties(block, 'DTSTART')[0] ?? 'DTSTART:';
  const { frame, tzid } = describeDateProperty(line);
  const times = blockTimes(block);
  if (frame !== 'zoned' || !times || times.lengthMs < 0 || !isUsableTimezone(tzid!)) return undefined;
  if (skippedClock(line) !== undefined) return 'skipped start';
  return zoneOffsetMsAt(times.startMs, tzid) === zoneOffsetMsAt(times.startMs + times.lengthMs, tzid) ? undefined : 'across';
}

/** How long each occurrence lasts, as a result says it, where the first one's end is at another clock time than the others'; else undefined. */
export function describeFixedLength(block: string): string | undefined {
  const change = clockChangeIn(block);
  const lengthMs = blockTimes(block)?.lengthMs;
  if (change === undefined || !lengthMs) return undefined;
  const [hours, minutes, seconds] = lengthParts(lengthMs);
  const lasts = ([[hours, 'hour'], [minutes, 'minute'], [seconds, 'second']] as const).filter(([n]) => n).map(([n, unit]) => counted(n, unit)).join(' ');
  return `Each occurrence lasts ${lasts}: ${change === 'skipped start' ? 'daylight saving skips the start of the first one, which falls later that day' : 'the first one runs across a daylight-saving change'}, so others can end at another clock time.`;
}

/**
 * Whether a block is an edited occurrence of an all-day series that the web app stores as a clock
 * with no zone, marked to be shown without it (measured, docs/fastmail-action-availability.md,
 * "Editing a whole series"). It is all-day on the date of that clock. A date in its RECURRENCE-ID
 * is what says the series is all-day.
 */
export function isDayStoredAsClock(block: string): boolean {
  if (parseICalValue(block, 'SHOW-WITHOUT-TIME')?.trim().toUpperCase() !== 'TRUE') return false;
  const [start, named] = ['DTSTART', 'RECURRENCE-ID'].map(name => parseAllICalProperties(block, name)[0]);
  if (start === undefined || named === undefined || storedParamFault(start) !== undefined) return false;
  const d = describeDateProperty(start);
  return d.frame === 'floating' && /^\d{8}T\d{6}$/.test(d.value) && describeDateProperty(named).frame === 'date';
}

/**
 * An `isDayStoredAsClock` block with the date, and the length in days, it is read and rewritten
 * with; any other block as it is. A length stored in hours is the one day: the clock it would run
 * from is one nobody is shown.
 */
export function withItsDates(block: string): string {
  if (!isDayStoredAsClock(block)) return block;
  const lengthMs = parseICalValue(block, 'DURATION')?.toUpperCase().includes('T') ? 0 : blockTimes(block)?.lengthMs ?? 0;
  const days = lengthMs > 0 && lengthMs % DAY_MS === 0 ? lengthMs / DAY_MS : 1;
  const dated = replaceICalProperty(block, 'DTSTART', `DTSTART;VALUE=DATE:${parseICalValue(block, 'DTSTART')!.trim().slice(0, 8)}`);
  return withLength(removeAllICalProperties(dated, 'SHOW-WITHOUT-TIME'), days * DAY_MS);
}

// A reminder reads and writes in the all-day form exactly when the event is all-day (#200).
export function startsOnADate(vevent: string): boolean {
  const start = parseAllICalProperties(vevent, 'DTSTART')[0];
  return start !== undefined && (describeDateProperty(start).frame === 'date' || isDayStoredAsClock(vevent));
}
