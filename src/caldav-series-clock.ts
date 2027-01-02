import { describeDateProperty } from './caldav-date-frames.js';
import type { CalendarObjectMatch } from './caldav-dav-answers.js';
import { displayInstant } from './caldav-display-clock.js';
import { expandedMs, isWrittenAlike, lineValue, msFromICalDateTime, placedKey, readOccurrenceKey, startLineOf, wallClockIso } from './caldav-occurrence-key.js';
import type { OccurrenceKey } from './caldav-occurrence-key.js';
import { wholeSeries } from './caldav-occurrence-series.js';
import { isDayStoredAsClock, withItsDates } from './caldav-series-length.js';
import { withoutRepeatedDates } from './caldav-series-shift.js';
import { steppableSeries } from './caldav-series-steps.js';
import { MAX_UTC_OFFSET_MS, shiftIsoMs } from './caldav-window.js';
import { zoneNamesEqual } from './caldav-zones.js';
import { resolveCalendarInstantMs, resolveUsableTimezone } from './coerce.js';
import { getDefaultTimezone } from './email-formatter.js';
import { editVEvents, extractVEventBlocks, hasRecurrenceId } from './ical-components.js';
import { hasFoldedComponentMarker } from './ical-content-lines.js';
import { formatICalDate, icalUtc } from './ical-dates.js';
import { foldICalLine } from './ical-fold.js';
import { detectLineEnding, hasICalProperty, parseAllICalProperties, replaceICalProperty } from './ical-properties.js';
import { inheritableStoredTzid, storedParamFault } from './ical-zone-params.js';
import { occurrencesAt } from './recurrence-step.js';

/**
 * Where a block of a series starts, by the date it is on where it is all-day; undefined where that
 * cannot be read. `readsClock` is whether a clock with no zone can be: in any stored block, and in one
 * from the server's expansion, which writes every time in UTC, only where the series is floating.
 */
export function blockStart(block: string, readsClock: boolean): OccurrenceKey | undefined {
  if (isDayStoredAsClock(block) && expandedStart(block, readsClock) === undefined) return undefined;
  const line = startLineOf(withItsDates(block));
  return line === undefined ? undefined : readsClock ? placedKey(line) : readOccurrenceKey(line);
}

/** Whether a stored block starts at a clock with no zone that can be read. */
export const isOnFloatingTime = (block: string) => {
  const line = parseAllICalProperties(block, 'DTSTART')[0];
  return line !== undefined && describeDateProperty(line).frame === 'floating' && placedKey(line) !== undefined && !isDayStoredAsClock(block);
};

/** Whether a stored block starts in a time zone it names, one this server cannot resolve included. */
export const isInNamedZone = (block: string) => {
  const line = parseAllICalProperties(block, 'DTSTART')[0];
  return line !== undefined && describeDateProperty(line).frame === 'zoned' && storedParamFault(line) === undefined;
};

/** `blockStart` where the server's expansion puts it, which shows one occurrence at any instant: a clock with no zone is at that clock in UTC. */
export function expandedStart(block: string, readsClock: boolean): OccurrenceKey | undefined {
  if (!isDayStoredAsClock(block)) return blockStart(block, readsClock);
  return placedKey(parseAllICalProperties(block, 'DTSTART')[0]);
}

export const OCCURRENCE_TWICE = 'the answer holds one occurrence more than once';

export type HeldRecord = { record: string } | { unusable: string };

/** The record an expansion is read beside, and, where the server may not hold it, a read of the one it does, to show `what`. */
export interface RecordBeside {
  record: string;
  reread?: (what: string) => Promise<HeldRecord>;
}

export interface ShownOccurrences {
  /** The occurrences an expansion shows, by `occurrenceMapKey`. */
  shown: Map<string, string>;
  /** Each name it held the series' own block for (`leftoversIn`), and whether it held the edited one too. */
  leftovers: Map<string, boolean>;
}

/** What `CalDAVCalendarClient.expandSeries` read of one series. */
export type ExpandedSeries = { blocks: string[] } | { absent: true } | { unusable: string };

/** The occurrence an expanded block is: by RECURRENCE-ID, or its start as the bare first instance. */
export function expandedOccurrenceKey(block: string): OccurrenceKey | undefined {
  const line = parseAllICalProperties(block, 'RECURRENCE-ID')[0] ?? parseAllICalProperties(block, 'DTSTART')[0];
  return line === undefined ? undefined : readOccurrenceKey(line);
}

/** Of a name `onSeriesClock` reads: the moment the server's expansion gives it as, the start beside it, and the moment of the occurrence it is. */
interface ClockName { given: number; start: number; is: number }

/** A record with those names written in the series' zone, and the ones the server's expansion gives as another moment. */
export interface ClockReading { data: string; names: ClockName[] }

/**
 * Read an edited occurrence's name that has no time zone, in a series that has one, as the web app does: on
 * the series' clock (measured, docs/fastmail-action-availability.md, "An occurrence named with no time zone").
 * The server's expansion gives that name as its digits in UTC, and the series' own occurrence beside it.
 * Any other such name stays as stored, not having been measured, as does one where another edited occurrence
 * has either moment: the two could not be told apart, or writing the name in the zone would hide the other.
 */
export function onSeriesClock(record: string, configuredZone: string): ClockReading {
  const asStored: ClockReading = { data: record, names: [] };
  const blocks = extractVEventBlocks(record);
  /** The value of a block's one name, where that has no zone; `hasRecurrenceId` is true of one in an alarm alone too. */
  const floatingName = (block: string) => {
    const lines = parseAllICalProperties(block, 'RECURRENCE-ID');
    return lines.length === 1 && describeDateProperty(lines[0]).frame === 'floating' ? lineValue(lines[0]) : undefined;
  };
  if (blocks.every(block => floatingName(block) === undefined)) return asStored;
  const repeated = withoutRepeatedDates(record, configuredZone);
  const dated = repeated?.isKnown ? repeated.data : record;
  if ('reason' in wholeSeries(dated)) return asStored;
  const master = extractVEventBlocks(dated).find(block => !hasRecurrenceId(block))!;
  const steppable = steppableSeries([master], configuredZone);
  const zone = steppable?.at.zone;
  if (!steppable || zone === undefined || zoneNamesEqual(zone, 'UTC') || !zoneNamesEqual(zone, configuredZone)) return asStored;
  const seriesLine = parseAllICalProperties(master, 'DTSTART')[0];
  // Its zone could not be written on the name.
  if (storedParamFault(seriesLine) !== undefined) return asStored;

  const entries = editedEntries(blocks);
  const read = entries.flatMap(({ at, start, name: given }) => {
    const digits = floatingName(blocks[at]);
    if (digits === undefined || given === undefined || start === undefined) return [];
    // Its name cannot be replaced.
    if (hasFoldedComponentMarker(blocks[at].split(/\r?\n/))) return [];
    const own = describeDateProperty(parseAllICalProperties(blocks[at], 'DTSTART')[0]);
    if (own.frame !== 'zoned' || !zoneNamesEqual(own.tzid!, zone)) return [];
    const is = resolveCalendarInstantMs(wallClockIso(digits), zone);
    const isTaken = entries.some(other => other.at !== at && (other.name === is || other.name === given || (given !== is && (other.start === given || other.start === is))));
    return isTaken || digits.slice(9) !== lineValue(seriesLine).slice(9) ? [] : [{ at, digits, given, start, is }];
  });
  const givenAt = occurrencesAt(steppable.rule, steppable.at, read.map(({ is }) => is));
  const named = new Map(read.filter(({ is }) => givenAt(is) === 'occurrence').map(name => [name.at, name]));
  if (named.size === 0) return asStored;
  const tzid = inheritableStoredTzid('DTSTART', seriesLine);
  const data = editVEvents(record, (block, at) => {
    const name = named.get(at);
    return name ? replaceICalProperty(block, 'RECURRENCE-ID', foldICalLine(`RECURRENCE-ID;TZID=${tzid}:${name.digits}`, detectLineEnding(record))) : block;
  });
  return { data, names: [...named.values()].filter(({ given, is }) => given !== is) };
}

/** The blocks of an answer of the server's expansion, each of `names` given as the occurrence it is. */
export function withClockNames(answer: string[], names: ClockName[]): string[] {
  if (names.length === 0) return answer;
  return answer.map((block) => {
    const [given, start] = ['RECURRENCE-ID', 'DTSTART'].map((property) => {
      const line = parseAllICalProperties(block, property)[0];
      const key = line === undefined ? undefined : placedKey(line);
      return key && expandedMs(key);
    });
    const name = names.find(of => of.given === given && of.start === start);
    return name ? replaceICalProperty(block, 'RECURRENCE-ID', `RECURRENCE-ID:${icalUtc(name.is)}`) : block;
  });
}

/** `match` with its record as `onSeriesClock` reads it. */
export function matchOnSeriesClock(match: CalendarObjectMatch): CalendarObjectMatch {
  const { data } = match.object;
  if (typeof data !== 'string') return match;
  const read = readOnSeriesClock(data);
  return read === data ? match : { ...match, object: { ...match.object, data: read }, asHeld: data };
}

/** A record as `onSeriesClock` reads it. One read back after a write is judged so too: the server may have kept a name with no zone. */
export const readOnSeriesClock = (record: string): string => onSeriesClock(record, resolveUsableTimezone(getDefaultTimezone())).data;

export const recordAsHeld = ({ object, asHeld }: CalendarObjectMatch): string => asHeld ?? object.data ?? '';

/** A block of the server's expansion that is the series' own, though that occurrence is stored elsewhere as an edited one. */
export interface Leftover {
  at: number;
  name: string;
  isBesideEdited: boolean;
  /** Where each edited block of that name is put, `NaN` where that cannot be read. */
  starts: number[];
}

export const isStartIn = (ms: number, range: { start: string; end: string }) => ms >= Date.parse(range.start) && ms < Date.parse(range.end);

/**
 * The blocks in an answer of the server's expansion that are the series' own, at the original
 * moment of an occurrence stored on floating time in a series that is not, or in a time zone in a
 * series on floating time (docs/fastmail-action-availability.md, "One occurrence on floating time"), or
 * of one of `names`.
 * None is a block that still carries its rule or extra dates, which stands for more than one date. Nor,
 * in a series on floating time, is one with no other beside it where no edited copy's start can be read,
 * or one starts in the `range` asked for and the record has none in its place: it may be the edited one.
 */
export function leftoversIn(answer: string[], { data: record, names }: ClockReading, range: { start: string; end: string }): Leftover[] {
  const blocks = extractVEventBlocks(record);
  const series = blocks.find(block => !hasRecurrenceId(block));
  if (series === undefined) return [];
  const isFloating = isOnFloatingTime(series);
  const isOtherwise = isFloating ? isInNamedZone : isOnFloatingTime;
  if (names.length === 0 && !blocks.some(isOtherwise)) return [];
  const isClockName = new Set(names.map(({ is }) => is));
  const entries = editedEntries(blocks);
  const held = heldByEdited(entries);
  const edited = new Map<string | undefined, typeof entries>();
  for (const entry of entries) {
    const name = placedKey(parseAllICalProperties(blocks[entry.at], 'RECURRENCE-ID')[0]);
    if (name !== undefined) edited.set(occurrenceMapKey(name), [...edited.get(occurrenceMapKey(name)) ?? [], entry]);
  }
  const placed = (key: OccurrenceKey | undefined) => (key ? expandedMs(key) : Number.NaN);
  const shown = answer.map((block) => {
    const key = expandedOccurrenceKey(block);
    return { block, name: key && occurrenceMapKey(key), original: placed(key), start: placed(placedKey(parseAllICalProperties(block, 'DTSTART')[0] ?? '')) };
  });
  const elsewhere = new Set(shown.filter(({ start, original }) => start !== original).map(({ name }) => name));
  const isMissing = ({ at, start }: EditedEntry) => start !== undefined && isStartIn(start, range) && held.get(start) === at;
  return shown.flatMap(({ block, name, original, start }, at): Leftover[] => {
    const own = edited.get(name);
    if (!own?.some(of => isClockName.has(of.name!) || isOtherwise(blocks[of.at])) || start !== original) return [];
    const starts = own.map(of => of.start ?? Number.NaN);
    if (starts.includes(original)) return [];
    if (isFloating && !elsewhere.has(name) && (starts.every(Number.isNaN) || own.some(isMissing))) return [];
    if (hasICalProperty(block, 'RRULE') || hasICalProperty(block, 'RDATE')) return [];
    return [{ at, name: name!, isBesideEdited: elsewhere.has(name), starts }];
  });
}

/** The server's verification window around an occurrence: its UTC day or instant, widened by MAX_UTC_OFFSET_MS. */
export function occurrenceWindow(target: OccurrenceKey): { start: string; end: string } {
  const from = target.kind === 'date' ? msFromICalDateTime(`${target.date}T000000`) : target.ms;
  const to = target.kind === 'date' ? from + 24 * 60 * 60 * 1000 : target.ms;
  return {
    start: shiftIsoMs(new Date(from).toISOString(), -MAX_UTC_OFFSET_MS),
    end: shiftIsoMs(new Date(to).toISOString(), MAX_UTC_OFFSET_MS),
  };
}

/** `occurrenceWindow` around each of `keys`, the overlapping ones joined. */
export function occurrenceWindows(keys: OccurrenceKey[]): Array<{ start: string; end: string }> {
  const windows = keys.map(occurrenceWindow).sort((a, b) => Date.parse(a.start) - Date.parse(b.start));
  const joined: typeof windows = [];
  for (const window of windows) {
    const last = joined.at(-1);
    if (last && Date.parse(window.start) <= Date.parse(last.end)) {
      if (Date.parse(window.end) > Date.parse(last.end)) last.end = window.end;
    } else joined.push(window);
  }
  return joined;
}

export const displayOccurrence = (key: OccurrenceKey, zone: string) => (key.kind === 'date' ? formatICalDate(key.date)! : displayInstant(key.ms, zone));

export const occurrenceMapKey = (key: OccurrenceKey) => (key.kind === 'date' ? `date:${key.date}` : `ms:${key.ms}`);

/** An edited block by its place in the record, where the server's expansion puts it and the start it was made from; undefined where one cannot be read. */
export interface EditedEntry { at: number; start?: number; name?: number }

export function editedEntries(blocks: string[]): EditedEntry[] {
  const placed = (key: OccurrenceKey | undefined) => key && expandedMs(key);
  return blocks.flatMap((block, at) => {
    const named = parseAllICalProperties(block, 'RECURRENCE-ID')[0];
    if (named === undefined) return [];
    const name = placed(placedKey(named));
    return [{ at, start: isWrittenAlike(parseAllICalProperties(block, 'DTSTART')[0], named) ? name : placed(expandedStart(block, true)), name }];
  });
}

/** Which edited block the server's expansion holds at each start one has or was made from (`expansionOf`): a block not held at its own start is hidden. */
export function heldByEdited(edited: EditedEntry[]): Map<number, number | undefined> {
  const held = new Map<number, number | undefined>();
  for (const { at, start, name } of edited) {
    if (name !== undefined && name !== start) held.set(name, undefined);
    if (start !== undefined) held.set(start, at);
  }
  return held;
}
