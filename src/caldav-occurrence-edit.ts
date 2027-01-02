import { comparisonState } from './caldav-comparison.js';
import { describeDateProperty, zoneState } from './caldav-date-frames.js';
import type { DatePropertyFrame } from './caldav-date-frames.js';
import { reminderState } from './caldav-event-reminders.js';
import { startLineOf } from './caldav-occurrence-key.js';
import type { ResolvedOccurrence } from './caldav-occurrence-resolve.js';
import { blockStart, occurrenceMapKey } from './caldav-series-clock.js';
import { durationLine, hasUnplacedSide, withItsDates } from './caldav-series-length.js';
import { fieldValue } from './caldav-series-request.js';
import { seriesWallMs, shiftedLine } from './caldav-series-shift.js';
import { veventEnd } from './caldav-series-steps.js';
import { peopleState } from './caldav-stored-state.js';
import { readTransparency } from './caldav-transparency.js';
import { isUsableTimezone, normalizeZoneForComparison } from './caldav-zones.js';
import { InvalidInputError } from './coerce.js';
import { organizerAddress } from './ical-attendees.js';
import { extractVEventBlocks, hasRecurrenceId, walkICalComponents } from './ical-components.js';
import { icalUtc, plainClockIn, WALL_CLOCK_ISO_RE } from './ical-dates.js';
import { foldICalLine } from './ical-fold.js';
import { splitPropertyLine } from './ical-line.js';
import { asciiLower, detectLineEnding, hasICalProperty, parseAllICalProperties, parseICalValue, propertyName, removeAllICalProperties, replaceICalProperty } from './ical-properties.js';
import { raisedSequence, stamped, withSequence } from './ical-revision.js';
import { unescapeICalText } from './ical-text.js';
import { extractTzidParam } from './ical-zone-params.js';
import { MAX_SPAN_END_MS } from './vtimezone.js';

/** What a block says of an occurrence, in a form that compares equal however the server spells it. */
export interface OccurrenceContent {
  start?: string;
  endMs?: number;
  title: string;
  description: string;
  location: string;
  transparency: string;
  reminders: string;
}

export function occurrenceContent(block: string, configuredZone: string, login: string, isFloating: boolean): OccurrenceContent {
  const start = blockStart(block, isFloating);
  const text = (name: string) => unescapeICalText(parseICalValue(block, name) ?? '').trim();
  return {
    start: start && occurrenceMapKey(start),
    // Dates are compared as dates: two of them can be one midnight in a zone that skipped a day.
    endMs: veventEnd(withItsDates(block), start?.kind === 'date' || isFloating ? 'UTC' : configuredZone, 0).endMs,
    title: text('SUMMARY'),
    description: text('DESCRIPTION'),
    location: text('LOCATION'),
    transparency: readTransparency(block),
    reminders: reminderState(block, login, true),
  };
}

export const sameContent = (a: OccurrenceContent, b: OccurrenceContent) =>
  (Object.keys({ ...a, ...b }) as Array<keyof OccurrenceContent>).every(key => a[key] === b[key]);

/**
 * Whether a change has a part `occurrenceContent` cannot tell in an expansion, which only the
 * stored record shows: a zone, since an expansion gives every time in UTC, who is on it, or space around a text.
 */
export function changesUnseen(before: string, after: string): boolean {
  const zones = (block: string) => {
    const [start, end] = ['DTSTART', 'DTEND'].map(name => parseAllICalProperties(block, name)[0]);
    return [start, end ?? start].map(line => line && zoneState(line)).join('\n');
  };
  return zones(before) !== zones(after) || comparisonState(peopleState(before)) !== comparisonState(peopleState(after)) || ['SUMMARY', 'DESCRIPTION', 'LOCATION'].some((name) => {
    const [was, is] = [fieldValue(before, name), fieldValue(after, name)];
    return was !== is && was.trim() === is.trim();
  });
}

/**
 * Whether no occurrence of this record was ever changed or deleted by itself. The web app raises
 * the number at the first such change whatever it is, and not at every later one (measured,
 * docs/fastmail-action-availability.md, "Sequence numbers on a series").
 */
export const isFirstOccurrenceChange = (blocks: string[]) =>
  !blocks.some(block => hasRecurrenceId(block) || hasICalProperty(block, 'EXDATE'));

/**
 * What one block becomes where the record's number is `sequence` afterwards: a write that raises it
 * stamps every block, and one that does not leaves each block's stamps, as the web app does.
 */
export function numberedBlock(block: string, sequence: number, raisedAt: string | undefined, lineEnding: string): string {
  return withSequence(raisedAt === undefined ? block : stamped(block, raisedAt), sequence, lineEnding);
}

/**
 * Why this series cannot be written to, as far as the record alone says; else its ORGANIZER values
 * and ATTENDEE lines, which decide the rest. Both are read over the whole record: one outside a
 * block's own lines could still reach the server. An alarm's are not, since an email reminder's
 * recipient is no guest. `raises` is false for a write that leaves no revision number behind.
 */
export function seriesPeople(data: string, raises: boolean): { reason: string } | { organizers: string[]; attendees: string[] } {
  const organizers: string[] = [];
  const attendees: string[] = [];
  let unnamed = false;
  walkICalComponents(data, (line, stack) => {
    if (stack.includes('VALARM')) return;
    const name = propertyName(line);
    if (name === 'ORGANIZER') organizers.push(line);
    if (name === 'ATTENDEE') attendees.push(line);
    // A line whose name cannot be read could be an ORGANIZER to the server (#278), where one can stand.
    const holdsPeople = stack.length > 1 && stack[1] !== 'VTIMEZONE';
    if (holdsPeople && name === undefined && line.trim() !== '') unnamed = true;
  });
  if (unnamed) return { reason: 'it is stored in a malformed form' };
  const blocks = extractVEventBlocks(data);
  if (blocks.some(block => parseAllICalProperties(block, 'ORGANIZER').length > 1)) return { reason: 'it names more than one organizer' };
  if (organizers.length === 0 && attendees.length > 0) {
    return { reason: 'it lists attendees but no organizer, so whether anyone would be mailed is unknown' };
  }
  const addresses = organizers.map((line) => {
    const split = splitPropertyLine(line);
    return split && organizerAddress(split.value);
  });
  if (addresses.some(address => address === undefined)) return { reason: 'its organizer cannot be read' };
  // One outside every block's own lines could be mailed, and nothing here could say so.
  const named = new Set(blocks.flatMap(block => parseAllICalProperties(block, 'ATTENDEE')));
  if (attendees.some(line => !named.has(line))) return { reason: 'it is stored in a malformed form' };
  if (raises && raisedSequence(blocks) === undefined) return { reason: 'the revision number stored on it is not one this server can raise' };
  return { organizers: addresses.map(address => asciiLower(address!)), attendees };
}

/**
 * The whole event block an unedited occurrence stands for (#146), as the web app stores an edited
 * one (docs/fastmail-action-availability.md, "Editing one occurrence of a series"): the series
 * block without its rule, exclusions and extra dates, naming and starting at the occurrence. Its end is the one
 * the server's own expansion gives it, written as the series writes its own; a length is kept.
 */
export function occurrenceBlock(master: string, resolved: ResolvedOccurrence, expandedBlock: string, configuredZone: string): string {
  const lineEnding = detectLineEnding(master);
  const fold = (line: string) => foldICalLine(line, lineEnding);
  let block = ['RRULE', 'EXDATE', 'RDATE'].reduce(removeAllICalProperties, master);
  const named = `${resolved.params}:${resolved.value}`;
  block = replaceICalProperty(block, 'DTSTART', [`RECURRENCE-ID${named}`, `DTSTART${named}`].map(fold).join(lineEnding));
  const endLine = parseAllICalProperties(master, 'DTEND')[0];
  if (endLine === undefined) return block;

  const unreadable = () => new InvalidInputError('The end of that occurrence cannot be read. Nothing was changed.');
  if (resolved.target.kind === 'date') {
    const date = parseICalValue(expandedBlock, 'DTEND')?.trim() ?? '';
    if (!/^\d{8}$/.test(date)) throw unreadable();
    return replaceICalProperty(block, 'DTEND', fold(`DTEND;VALUE=DATE:${date}`));
  }
  const { endMs } = veventEnd(expandedBlock, configuredZone, 0);
  if (endMs === undefined) throw unreadable();
  const isFloating = resolved.written.kind === 'floating' && describeDateProperty(endLine).frame === 'floating';
  const end = isFloating ? `DTEND:${icalUtc(endMs).slice(0, -1)}` : timedEndLine(endLine, resolved.target.ms, endMs);
  return replaceICalProperty(block, 'DTEND', fold(end));
}

/**
 * `block`, an occurrence of `master` that starts at the series' clock, for a call that takes its zone off: where the
 * two sides of the series are not both moments, its end is as far on by the clock as the series' is.
 */
export function endingByClocks(block: string, master: string): string {
  if (!hasUnplacedSide(master)) return block;
  const [from, to] = [master, block].map((b) => { const line = startLineOf(b)!; return seriesWallMs(line, describeDateProperty(line)); });
  const endLine = parseAllICalProperties(master, 'DTEND')[0];
  const moved = from === undefined || to === undefined ? undefined : shiftedLine(endLine, describeDateProperty(endLine), to - from);
  return moved === undefined ? block : replaceICalProperty(removeAllICalProperties(block, 'DURATION'), 'DTEND', foldICalLine(moved, detectLineEnding(block)));
}

/** The end line of a timed event from `startMs` to `endMs`, in the form the stored `endLine` has. */
function timedEndLine(endLine: string, startMs: number, endMs: number): string {
  const end = describeDateProperty(endLine);
  if (end.frame === 'utc' && endMs < MAX_SPAN_END_MS) return `DTEND:${icalUtc(endMs)}`;
  const zone = end.frame === 'zoned' ? normalizeZoneForComparison(end.tzid!) : undefined;
  const clock = zone !== undefined && isUsableTimezone(zone) ? plainClockIn(endMs, zone) : undefined;
  if (clock !== undefined && WALL_CLOCK_ISO_RE.test(clock)) return `DTEND;TZID=${extractTzidParam(endLine)}:${clock.replace(/[-:]/g, '')}`;
  // No clock in its zone names this end (the second pass of a repeated hour, or a year past 9999): a length does.
  return durationLine(endMs - startMs, false);
}

/** The end line of an occurrence of a series from `startMs` to `endMs`, in the form the stored `endLine` has, or a length where none names an end past the year 9999. */
export function movedEndLine(endLine: string, series: DatePropertyFrame['frame'], startMs: number, endMs: number): string {
  const isPast = endMs >= MAX_SPAN_END_MS;
  if (series === 'date') return isPast ? durationLine(endMs - startMs, true) : `DTEND;VALUE=DATE:${icalUtc(endMs).slice(0, 8)}`;
  if (!isPast && series === 'floating' && describeDateProperty(endLine).frame === 'floating') return `DTEND:${icalUtc(endMs).slice(0, -1)}`;
  return timedEndLine(endLine, startMs, endMs);
}
