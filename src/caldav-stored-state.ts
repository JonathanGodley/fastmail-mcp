import { comparisonState } from './caldav-comparison.js';
import { describeDateProperty, zoneState } from './caldav-date-frames.js';
import type { DatePropertyFrame } from './caldav-date-frames.js';
import { reminderState } from './caldav-event-reminders.js';
import { appliesToRange } from './caldav-occurrence-key.js';
import { readOnSeriesClock } from './caldav-series-clock.js';
import { blockTimes } from './caldav-series-length.js';
import { fieldValue, occurrenceNameKey } from './caldav-series-request.js';
import { exclusionLines } from './caldav-series-shift.js';
import { readTransparency } from './caldav-transparency.js';
import { isUsableTimezone, normalizeZoneForComparison } from './caldav-zones.js';
import { resolveCalendarInstantMs } from './coerce.js';
import { paramName, paramValue } from './ical-attendees.js';
import { extractVEventBlocks } from './ical-components.js';
import { formatICalDate, icalUtc } from './ical-dates.js';
import { findValueBoundary, splitPropertyLine } from './ical-line.js';
import { asciiLower, detectLineEnding, parseAllICalProperties } from './ical-properties.js';

/** The end of a repeat rule on a series that starts at `start`, as the moment it is. */
function untilState(until: string, start: DatePropertyFrame): string {
  // On a floating series, or an all-day one, a Z says nothing: either is stored with it or without.
  if (start.frame === 'floating' || start.frame === 'date') return until.replace(/Z$/, '');
  const zone = start.frame === 'utc' ? 'UTC' : normalizeZoneForComparison(start.tzid!);
  const clock = /^\d{8}T\d{6}$/.test(until) ? formatICalDate(until) : undefined;
  const ms = clock !== undefined && isUsableTimezone(zone) ? resolveCalendarInstantMs(clock, zone) : NaN;
  return Number.isNaN(ms) ? until : icalUtc(ms);
}

/** The repeat rules of `block` in a form two spellings of one share: the server writes its parts in an order of its own and leaves defaults out. */
export const ruleState = (block: string) => (line: string) => comparisonState(line.slice(findValueBoundary(line) + 1).trim().toUpperCase().split(';')
  .filter(part => part !== 'INTERVAL=1' && part !== 'WKST=MO').map((part) => {
    const [name, ...rest] = part.split('=');
    const values = rest.join('=');
    if (name === 'UNTIL') return comparisonState([name, untilState(values, describeDateProperty(parseAllICalProperties(block, 'DTSTART')[0] ?? 'DTSTART:'))]);
    return comparisonState([name, ...values.split(',').map(value => value.replace(/^\+/, '')).sort()]);
  }).sort());

/**
 * When a block happens, in a form two spellings of it share. The zones count, since they set the
 * clock of the occurrences after it; a length ends in the start's.
 */
export const timesState = (block: string) => {
  const [start, end, length] = ['DTSTART', 'DTEND', 'DURATION'].map(name => parseAllICalProperties(block, name)[0]);
  return comparisonState([start && [zoneState(start), describeDateProperty(start).value], start && zoneState(end ?? start), blockTimes(block)?.lengthMs ?? end ?? length]);
};

/** A block's lines named `name`, each in the form `stateOf` gives it, in one order and none twice. */
export const linesState = (block: string, name: string, stateOf: (line: string) => string) =>
  [...new Set(parseAllICalProperties(block, name).map(line => `${name} ${stateOf(line)}`))].sort();

/** What a block says apart from its reminders and free/busy, whose change alone raises no number. */
const mainState = (block: string) => comparisonState([
  timesState(block),
  ['SUMMARY', 'DESCRIPTION', 'LOCATION'].map(name => fieldValue(block, name)),
  linesState(block, 'RRULE', ruleState(block)),
  [...new Set(exclusionLines(block).map(occurrenceNameKey))].sort(),
  peopleState(block),
]);

export const quietState = (block: string, login: string) => comparisonState([readTransparency(block), reminderState(block, login, true)]);

/** Whether a change of `before` to `after` is one the web app raises the number for: judged by value, not by what a call passed. */
export const raisesNumber = (before: string, after: string) => mainState(before) !== mainState(after);

/**
 * An ORGANIZER or ATTENDEE line in a form two spellings of it share, without the delivery results
 * the server keeps on one. No answer is the same as the one of a guest yet to give one, which the
 * server writes in for a guest it mails (derived from the Cyrus source, `check_changes`).
 */
const personState = (line: string) => {
  const split = splitPropertyLine(line);
  if (!split) return line;
  const params = split.head.slice(1).filter(p => paramName(p) !== 'SCHEDULE-STATUS').map(p => `${paramName(p)}=${paramValue(p)}`)
    .filter(p => asciiLower(p) !== 'partstat=needs-action');
  return comparisonState([...params.sort(), asciiLower(split.value)]);
};

export const peopleState = (block: string) => ['ORGANIZER', 'ATTENDEE'].flatMap(name => linesState(block, name, personState));

/**
 * Whether a record read back holds what `written` does. Compared by meaning, since Cyrus stores
 * its own serialisation of what it is sent (a length of 5400 seconds comes back as 1 hour 30).
 * Neither the number nor a stamp is part of it, since a write may move neither, and the server
 * raises the number of a block it mails about by itself (derived, as `personState`). Covers which
 * occurrences there are and who is on the event, beside the fields a change can set.
 */
export function storesSeriesAs(held: string, written: string, login: string): boolean {
  const state = (data: string) => comparisonState(extractVEventBlocks(readOnSeriesClock(data)).map(block => comparisonState([
    linesState(block, 'RECURRENCE-ID', occurrenceNameKey),
    appliesToRange(block),
    mainState(block),
    quietState(block, login),
    linesState(block, 'EXRULE', ruleState(block)),
    // A series that has one is refused, so any here is the server's.
    linesState(block, 'RDATE', line => line),
  ])).sort());
  return state(held) === state(written);
}

/** A fetched record with its final line ending, which the CalDAV library trims, so that putting it back stores the same bytes. */
export const wholeRecord = (data: string) => (data.endsWith('\n') ? data : data + detectLineEnding(data));
