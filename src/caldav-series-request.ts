import { comparisonState } from './caldav-comparison.js';
import { describeDateProperty } from './caldav-date-frames.js';
import type { DatePropertyFrame } from './caldav-date-frames.js';
import { classifyWrittenLine } from './caldav-event-display.js';
import { readOccurrenceKey, startLineOf } from './caldav-occurrence-key.js';
import type { OccurrenceKey } from './caldav-occurrence-key.js';
import type { ProvenOccurrence } from './caldav-occurrence-resolve.js';
import type { RuledSeries } from './caldav-occurrence-series.js';
import { displayOccurrence, isOnFloatingTime, occurrenceMapKey } from './caldav-series-clock.js';
import { startsOnADate } from './caldav-series-length.js';
import { exclusionLines, seriesWallMs } from './caldav-series-shift.js';
import { seriesStart } from './caldav-series-steps.js';
import type { DroppedParts } from './caldav-series-types.js';
import { readTransparency } from './caldav-transparency.js';
import type { CalendarRecurrenceRule } from './caldav-types.js';
import { isUsableTimezone } from './caldav-zones.js';
import { InvalidInputError } from './coerce.js';
import { validateAndFormatICalDate } from './ical-dates.js';
import { parseAllICalProperties, parseICalValue } from './ical-properties.js';
import { parseRecurrenceRule, recurrenceRuleLine } from './ical-recurrence-rule.js';
import { unescapeICalText } from './ical-text.js';
import { menuRuleProblem } from './recurrence-step.js';

/** The text fields a whole-series change carries to an edited occurrence, by property. */
export const SERIES_TEXT_FIELDS: Array<[field: 'title' | 'description' | 'location' | 'transparency', property: string]> = [
  ['title', 'SUMMARY'], ['description', 'DESCRIPTION'], ['location', 'LOCATION'], ['transparency', 'TRANSP'],
];

/** A field's value as it is stored: absent and empty are one, and free/busy is what it means. */
export const fieldValue = (block: string, property: string) => (property === 'TRANSP' ? readTransparency(block)
  : unescapeICalText(parseICalValue(block, property) ?? ''));

/** A rule whose occurrences keep the start's own time of day, so that moving it moves them all. */
export const keepsStartTime = (rule: CalendarRecurrenceRule | undefined) => rule !== undefined
  && ['daily', 'weekly', 'monthly', 'yearly'].includes(rule.frequency) && !rule.byHour && !rule.byMinute && !rule.bySecond;

/** Two rules of the same parts, in whatever order and with a part left out as good as undefined. A client may send 7 as "7" or ["7"], and [7, 21] as "7,21". */
function sameRule(a: CalendarRecurrenceRule, b: CalendarRecurrenceRule): boolean {
  const parts = (rule: CalendarRecurrenceRule) => comparisonState(Object.entries(rule).filter(([, value]) => value !== undefined)
    .map(([name, value]) => comparisonState([name, typeof value === 'string' ? value.split(',') : [value].flat().map(entry => String(entry ?? ''))])).sort());
  return parts(a) === parts(b);
}

export const shownRule = (master: string, configuredZone: string) =>
  parseRecurrenceRule(parseICalValue(master, 'RRULE')?.trim() ?? '', configuredZone, describeDateProperty(parseAllICalProperties(master, 'DTSTART')[0] ?? 'DTSTART:').frame);

/** Whether a rule says what a series' stored one does: a read shows it so, or this server would write the two alike. */
export function isStoredRule(master: string, passed: CalendarRecurrenceRule, configuredZone: string): boolean {
  const frame = describeDateProperty(parseAllICalProperties(master, 'DTSTART')[0] ?? 'DTSTART:');
  const shown = shownRule(master, configuredZone);
  if (!shown || sameRule(passed, shown)) return shown !== undefined;
  const at = seriesStart(frame);
  if (at.zone !== undefined && !isUsableTimezone(at.zone)) return false;
  // A stored end with no Z is on the series' own clock, though a read shows it bare and a passed one is on the configured clock.
  const ownRule = parseRecurrenceRule(parseICalValue(master, 'RRULE')?.trim() ?? '', at.zone ?? configuredZone, frame.frame);
  if (!ownRule) return false;
  const own = { rule: ownRule, at: { ...at, untilZone: at.zone ?? configuredZone } };
  const asked = passed.until === shown.until ? { rule: { ...passed, until: own.rule.until }, at: own.at } : { rule: passed, at: { ...at, untilZone: configuredZone } };
  // A stored rule this server would not write is only itself, and one passed that it would not is refused below.
  if (menuRuleProblem(own.rule, own.at) || menuRuleProblem(asked.rule, asked.at)) return false;
  try {
    return recurrenceRuleLine(asked.rule, asked.at) === recurrenceRuleLine(own.rule, own.at);
  } catch (err) {
    if (err instanceof InvalidInputError) return false;
    throw err;
  }
}

/** A date or a time in the forms a read shows one in. */
const SHOWN_TIME_RE = /^\d{4}-\d{2}-\d{2}(?:T\d{2}:\d{2}:\d{2}(?:Z|[+-]\d{2}:\d{2})?)?$/;

export const UNREADABLE_START = 'an unreadable start';

export const shownStart = (block: string, configuredZone: string): string => {
  const line = startLineOf(block);
  const time = line === undefined ? undefined : classifyWrittenLine(line, configuredZone).time;
  return time !== undefined && SHOWN_TIME_RE.test(time) ? time : UNREADABLE_START;
};

/** A block's start as a listing shows it. `key`, where it is, holds a clock with no zone as if it were UTC, which only the block says. */
export const displayStart = (key: OccurrenceKey, block: string, configuredZone: string): string =>
  (isOnFloatingTime(block) ? shownStart(block, configuredZone) : displayOccurrence(key, configuredZone));

/**
 * Where an occurrence edited on its own now is, as a listing shows it, where that is not the start
 * the series gave it. An unedited one has not moved, and its `block` can be the series' own, which
 * starts at the first occurrence. Compared as shown: a clock with no zone and the same digits in UTC
 * are one `OccurrenceKey` and two shown times.
 */
export function movedTo({ resolved, block, editedAt, currentStart, series }: ProvenOccurrence, configuredZone: string): { now?: string } {
  if (editedAt === undefined) return {};
  const now = displayStart(currentStart, block, configuredZone);
  return now === resolved.display ? {} : { now };
}

/** The occurrence an edited block stands for, as a read shows it. */
export const shownName = (block: string, configuredZone: string): string => {
  const line = parseAllICalProperties(block, 'RECURRENCE-ID')[0];
  return (line === undefined ? undefined : classifyWrittenLine(line, configuredZone).time) ?? UNREADABLE_START;
};

export const UNMOVABLE_NAME = 'a deleted or edited occurrence of it is stored in a form that cannot be moved with the series';

export const droppedParts = ({ master, overrides }: RuledSeries): DroppedParts =>
  ({ exclusions: new Set(exclusionLines(master).map(line => occurrenceNameKey(line))).size, edited: overrides.length });

/** What had become of the first occurrence by itself; `unknown` where an exclusion or an edited block names none that can be read. */
export function firstOccurrenceWas({ master, overrides }: RuledSeries, frame: DatePropertyFrame): DroppedParts['firstWas'] {
  const wallOf = (line: string | undefined) => (line === undefined ? undefined : seriesWallMs(line, frame));
  const first = wallOf(parseAllICalProperties(master, 'DTSTART')[0]);
  const deleted = exclusionLines(master).map(wallOf);
  const edited = overrides.map(block => wallOf(parseAllICalProperties(block, 'RECURRENCE-ID')[0]));
  if (first !== undefined && edited.includes(first)) return 'edited';
  if (first !== undefined && deleted.includes(first)) return 'deleted';
  return [...deleted, ...edited].includes(undefined) || (first === undefined && deleted.length + edited.length > 0) ? 'unknown' : undefined;
}

/** An exclusion as counted: by the occurrence it names, or its text where that cannot be placed. */
export const occurrenceNameKey = (line: string) => {
  const key = readOccurrenceKey(line);
  return key ? occurrenceMapKey(key) : line;
};

/** Whether the start or end a call passes makes an all-day series timed, or the reverse. */
export const switchesKind = (block: string, value: string | undefined, label: 'start' | 'end' = 'start') =>
  value !== undefined && /^\d{8}$/.test(validateAndFormatICalDate(value, label)) !== startsOnADate(block);
