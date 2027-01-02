import { describeDateProperty, onOneClock } from './caldav-date-frames.js';
import type { DatePropertyFrame } from './caldav-date-frames.js';
import { expandedMs, msFromICalDateTime, placedKey, readOccurrenceKey } from './caldav-occurrence-key.js';
import { seriesStart, seriesSteps } from './caldav-series-steps.js';
import { isUsableTimezone } from './caldav-zones.js';
import { InvalidInputError, resolveCalendarInstantMs, zoneOffsetMsAt } from './coerce.js';
import { editVEvents, extractVEventBlocks, hasRecurrenceId, walkICalComponents } from './ical-components.js';
import { hasFoldedComponentMarker } from './ical-content-lines.js';
import { DAY_MS, formatWallClockIso, icalUtc, isStoredTime, plainClockIn, WALL_CLOCK_ISO_RE } from './ical-dates.js';
import { findValueBoundary } from './ical-line.js';
import { hasICalProperty, parseAllICalProperties, removeAllICalProperties } from './ical-properties.js';
import { ruleUntilValue } from './ical-recurrence-rule.js';
import { storedParamFault } from './ical-zone-params.js';
import { occurrencesAt, SeriesTooLongError } from './recurrence-step.js';

/**
 * The clock a DTSTART, RECURRENCE-ID or EXDATE line names on the series' own clock, as if that
 * were UTC, so that a move of the series is one number whatever daylight saving does. `series` is
 * the frame of the series' start. An occurrence in an hour daylight saving skips is at the series'
 * own clock, whether the line names that or the later one it falls at (measured,
 * docs/fastmail-action-availability.md, "A start the clocks skip, and a start with no zone").
 * Undefined for a line that cannot be placed on it.
 */
export function seriesWallMs(line: string, series: DatePropertyFrame): number | undefined {
  const d = describeDateProperty(line);
  if (storedParamFault(line) !== undefined || !isStoredTime(d.value)) return undefined;
  if (d.frame === 'date' || series.frame === 'date') {
    return d.frame === series.frame && /^\d{8}$/.test(d.value) ? msFromICalDateTime(`${d.value}T000000`) : undefined;
  }
  if (!/^\d{8}T\d{6}Z?$/.test(d.value)) return undefined;
  const ownMs = onOneClock(d, series) ? msFromICalDateTime(d.value) : undefined;
  const zone = series.frame === 'utc' ? 'UTC' : series.tzid;
  const key = readOccurrenceKey(line);
  if (key?.kind !== 'instant' || zone === undefined || !isUsableTimezone(zone)) return ownMs;
  const wallMs = ownMs ?? key.ms + zoneOffsetMsAt(key.ms, zone);
  if (!/^\d{8}T\d{6}Z?$/.test(series.value)) return wallMs;
  // A clock at the series' time of day is the series' own; from its instant alone, one on a day its zone skips would be the next day's.
  if (ownMs !== undefined && d.value.slice(8, 15) === series.value.slice(8, 15)) return ownMs;
  return seriesClockAt(key.ms, series.value, zone) ?? wallMs;
}

/**
 * The clock at `start`'s time of day that names `ms` in `zone`, as if it were UTC; undefined where
 * none does. An occurrence at a clock daylight saving skips that day happens after the gap, so the
 * clock read there is not the series' own. A gap that ends at midnight puts it on the next date too.
 */
export function seriesClockAt(ms: number, start: string, zone: string): number | undefined {
  const day = Math.floor((ms + zoneOffsetMsAt(ms, zone)) / DAY_MS) * DAY_MS;
  const timeOfDay = msFromICalDateTime(`19700101${start.slice(8, 15)}`);
  return [day + timeOfDay, day - DAY_MS + timeOfDay].find(clock => resolveCalendarInstantMs(formatWallClockIso(clock), zone) === ms);
}

/** The clock of the series at `line`, moved by `byMs`; undefined where there is none, before the move or after it, in the years a date can be written for. */
function shiftedClock(line: string, series: DatePropertyFrame, byMs: number): string | undefined {
  const wallMs = seriesWallMs(line, series);
  if (wallMs === undefined) return undefined;
  const [was, is] = [wallMs, wallMs + byMs].map(formatWallClockIso);
  return [was, is].every(iso => WALL_CLOCK_ISO_RE.test(iso) && !iso.startsWith('0000')) ? is : undefined;
}

/** The value of `line` once the series' clock has moved by `byMs`, in the form it is stored in; undefined where there is none. */
function shiftedValue(line: string, series: DatePropertyFrame, byMs: number): string | undefined {
  const iso = shiftedClock(line, series, byMs);
  if (iso === undefined) return undefined;
  const compact = iso.replace(/[-:]/g, '');
  const d = describeDateProperty(line);
  if (d.frame === 'date') return compact.slice(0, 8);
  if (onOneClock(d, series)) return `${compact}${d.frame === 'utc' ? 'Z' : ''}`;
  const ms = resolveCalendarInstantMs(iso, series.frame === 'utc' ? 'UTC' : series.tzid);
  if (d.frame === 'utc') return icalUtc(ms);
  const clock = plainClockIn(ms, d.tzid!);
  return WALL_CLOCK_ISO_RE.test(clock) ? clock.replace(/[-:]/g, '') : undefined;
}

/**
 * `line` moved as `shiftedValue` moves it, each value of a list; undefined if any cannot be. With
 * `newStart`, the series' start in another zone or now all-day or timed, it is written as that
 * clock in that form; one away from the series' own time of day names no date.
 */
export function shiftedLine(line: string, series: DatePropertyFrame, byMs: number, newStart?: string): string | undefined {
  const boundary = findValueBoundary(line);
  if (boundary === -1) return undefined;
  const head = line.slice(0, boundary);
  const toDates = newStart !== undefined && describeDateProperty(newStart).frame === 'date';
  const values = line.slice(boundary + 1).split(',').map((value) => {
    if (newStart === undefined) return shiftedValue(`${head}:${value.trim()}`, series, byMs);
    const clock = shiftedClock(`${head}:${value.trim()}`, series, byMs)?.replace(/[-:]/g, '');
    return !toDates ? clock : clock?.endsWith('T000000') ? clock.slice(0, 8) : undefined;
  });
  const newHead = newStart === undefined ? head : head.split(';')[0] + newStart.slice('DTSTART'.length, findValueBoundary(newStart));
  return values.includes(undefined) ? undefined : `${newHead}:${values.join(',')}`;
}

/**
 * Each of a series' exclusions as one line, a list of them split. A date alone excludes nothing from
 * a timed series (measured).
 */
export const exclusionLines = (master: string): string[] => valueLines(master, 'EXDATE');

export const valueLines = (block: string, name: string): string[] => parseAllICalProperties(block, name).flatMap((line) => {
  const boundary = findValueBoundary(line);
  return line.slice(boundary + 1).split(',').map(value => `${line.slice(0, boundary)}:${value.trim()}`);
});

/**
 * A series whose extra dates the rule gives anyway, without them: what the server can leave on an
 * invitation after an edit (measured, docs/fastmail-action-availability.md, "A repeating
 * invitation"). `isKnown` is false where the rule is not one this server can step, so that nothing
 * says whether they repeat it. Undefined for a series with none, for one with a date the rule does not
 * give, for a malformed record, and for one with a component's BEGIN or END line folded inside an event.
 */
export function withoutRepeatedDates(icalData: string, configuredZone: string): { data: string; isKnown: boolean } | undefined {
  const blocks = extractVEventBlocks(icalData);
  const master = blocks.find(block => !hasRecurrenceId(block));
  if (master === undefined || !blocks.some(block => hasICalProperty(block, 'RDATE')) || blocks.some(block => block !== master && hasICalProperty(block, 'RDATE'))) return undefined;
  // `firstVEventBounds` can throw on any other.
  if (!walkICalComponents(icalData) || blocks.some(block => hasFoldedComponentMarker(block.split(/\r?\n/)))) return undefined;
  const dates = valueLines(master, 'RDATE').map((line) => { const key = placedKey(line); return key && expandedMs(key); });
  const data = editVEvents(icalData, block => removeAllICalProperties(block, 'RDATE'));
  const { steppable } = seriesSteps([removeAllICalProperties(master, 'RDATE')], configuredZone);
  if (!steppable) return { data, isKnown: false };
  const given = occurrencesAt(steppable.rule, steppable.at, dates.filter(ms => ms !== undefined));
  return dates.every(ms => ms !== undefined && given(ms) === 'occurrence') ? { data, isKnown: true } : undefined;
}

/** Where the end a repeat rule states is, in its value alone: a parameter can have the same name. A part can have a space before it. */
export const RULE_END_RE = /((?:^|;)\s*UNTIL=)([^;]*)/i;

/** `line`, an RRULE one, with the end its rule states replaced. */
export function withRuleEnd(line: string, end: string): string {
  const valueAt = findValueBoundary(line) + 1;
  return line.slice(0, valueAt) + line.slice(valueAt).replace(RULE_END_RE, (_, name: string) => `${name}${end}`);
}

/**
 * An RRULE line whose end is the last second of its day on the series' clock, as the web app
 * leaves one after a time move (docs/fastmail-action-availability.md, "Editing a whole series").
 * A rule with no end, one that already is that, or one too late for this server to write comes
 * back as it was. Undefined for an end that cannot be placed on that clock. The day ends on the
 * clock of `now`, which is another where the series changes its zone, or between all-day and timed.
 */
export function ruleEndingWithItsDay(line: string, series: DatePropertyFrame, now: DatePropertyFrame): string | undefined {
  const until = RULE_END_RE.exec(line.slice(findValueBoundary(line) + 1))?.[2].trim();
  if (until === undefined || (series.frame === 'date' && now.frame === 'date')) return line;
  if (series.frame === 'floating' && now.frame === 'floating' && /T235959Z?$/.test(until)) return line;
  // Whatever time of day the end of an all-day series is stored with, it is that date.
  const wallMs = (series.frame === 'date' ? /^\d{8}/ : /^\d{8}$/).test(until) ? msFromICalDateTime(`${until.slice(0, 8)}T000000`)
    : seriesWallMs(`UNTIL:${series.frame === 'floating' ? until.replace(/Z$/, '') : until}`, series);
  if (wallMs === undefined) return undefined;
  if (!WALL_CLOCK_ISO_RE.test(formatWallClockIso(wallMs))) return line;
  let end: string;
  try {
    end = ruleUntilValue(formatWallClockIso(wallMs).slice(0, 10), seriesStart(now));
  } catch (err) {
    if (err instanceof SeriesTooLongError) return line;
    throw err;
  }
  return withRuleEnd(line, end);
}

/** An RRULE line whose end keeps the clock it has on `series`, on a series that loses its zone where it is, as the web app writes it (measured, docs/fastmail-action-availability.md, "Taking the time zone off an event"); otherwise as `ruleEndingWithItsDay`. */
export function ruleEndingAtItsClock(line: string, series: DatePropertyFrame): string | undefined {
  const until = RULE_END_RE.exec(line.slice(findValueBoundary(line) + 1))?.[2].trim();
  if (until === undefined) return line;
  if (/^\d{8}$/.test(until)) return withRuleEnd(line, `${until}T235959Z`);
  const wallMs = seriesWallMs(`UNTIL:${until}`, series);
  if (wallMs === undefined) return undefined;
  return WALL_CLOCK_ISO_RE.test(formatWallClockIso(wallMs)) ? withRuleEnd(line, icalUtc(wallMs)) : line;
}

/** What each side of a block that starts on a date and ends at a time, or the reverse, is; else undefined. */
export function mixedForms(block: string): { start: string; end: string } | undefined {
  const [start, end] = ['DTSTART', 'DTEND'].map(name => parseAllICalProperties(block, name)[0]);
  if (start === undefined || end === undefined) return undefined;
  const [from, to] = [start, end].map(line => (describeDateProperty(line).frame === 'date' ? 'a date' : 'a time'));
  return from === to ? undefined : { start: from, end: to };
}

/** Refuses a block from whose sides no length can be worked out, `advice` saying what to do about it. */
export function refuseMixedForms(block: string, what: 'This event' | 'An edited occurrence of this event', advice?: string): void {
  const mixed = mixedForms(block);
  if (!mixed) return;
  throw new InvalidInputError(`${what} starts on ${mixed.start} and ends on ${mixed.end}, so it has no length for a repeating event to keep. `
    + `${advice ?? `Pass both start and end, as ${mixed.start === 'a date' ? 'dates' : 'times'}`}. Nothing was changed.`);
}
