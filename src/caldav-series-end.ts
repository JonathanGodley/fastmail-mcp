import { describeDateProperty } from './caldav-date-frames.js';
import { expandedMs, isNamed, msFromICalDateTime, placedKey } from './caldav-occurrence-key.js';
import { expandedStart } from './caldav-series-clock.js';
import { startsOnADate, withItsDates } from './caldav-series-length.js';
import { exclusionLines, RULE_END_RE } from './caldav-series-shift.js';
import { seriesSteps, veventEnd } from './caldav-series-steps.js';
import type { SteppableSeries } from './caldav-series-steps.js';
import type { ParsedCalendarEvent } from './caldav-types.js';
import { DATE_ONLY_EVENT_VALUE, MAX_UTC_OFFSET_MS, nextDateOnly, zoneForValue } from './caldav-window.js';
import { resolveCalendarInstantMs } from './coerce.js';
import { extractVEventBlocks, hasRecurrenceId } from './ical-components.js';
import { DAY_MS, formatICalDate, formatWallClockIso } from './ical-dates.js';
import { findValueBoundary } from './ical-line.js';
import { hasICalProperty, parseAllICalProperties, parseICalValue } from './ical-properties.js';
import { lastOccurrence, walk } from './recurrence-step.js';

/**
 * How far to each side of an occurrence a delete looks for another. Eight years is the longest gap
 * between two 29 Februaries (around 2100), and a yearly rule can skip years besides.
 */
export function searchReachMs(master: string): number {
  const rule = parseICalValue(master, 'RRULE') ?? '';
  const interval = /(?:^|;)FREQ=YEARLY(?:;|$)/i.test(rule) ? Number(/(?:^|;)INTERVAL=(\d+)/i.exec(rule)?.[1] ?? 1) : 1;
  return 8 * Math.max(interval, 1) * 366 * DAY_MS;
}

/** Whether that search, of `reach` to each side of `from`, takes a start: its windows go on for the widest zone offset past each end. */
export const isInReach = (ms: number, from: number, reach: number) => Math.abs(ms - from) < reach + MAX_UTC_OFFSET_MS;

/**
 * The instants no occurrence of a stored series starts before or after, read from the record; undefined
 * where it does not say, as for a rule with no end or a count of a rule this server cannot step.
 */
export function seriesExtent(blocks: string[], configuredZone: string): { from?: number; to?: number } {
  const master = blocks.find(block => !hasRecurrenceId(block))!;
  const starts = blocks.map(block => expandedStart(block, true));
  if (starts.includes(undefined)) return {};
  const all = starts.map(start => expandedMs(start!));
  const { steppable, isEnded } = seriesSteps(blocks, configuredZone);
  const last = steppable && lastOccurrence(steppable.rule, steppable.at);
  // An end this server cannot step to is in some zone, and a day past its date is after it in any.
  const until = /^\d{8}/.exec(RULE_END_RE.exec(parseICalValue(master, 'RRULE') ?? '')?.[2].trim() ?? '')?.[0];
  const end = last?.kind === 'last' ? resolveCalendarInstantMs(last.start, steppable!.at.zone ?? 'UTC')
    : isEnded ? -Infinity : until !== undefined ? msFromICalDateTime(`${until}T000000`) + 2 * DAY_MS : undefined;
  return { from: Math.min(...all), ...(end === undefined ? {} : { to: Math.max(end, ...all) }) };
}

/** Whether a series this server can step holds another occurrence where a delete of the one at `targetMs` looks for it (`searchReachMs`). */
export function hasOtherInReach(blocks: string[], { master, rule, at }: SteppableSeries, targetMs: number): boolean {
  const reach = searchReachMs(master);
  const isNear = (ms: number) => isInReach(ms, targetMs, reach);
  const edited = blocks.filter(hasRecurrenceId);
  const isEditedNear = edited.some((block) => {
    const start = expandedStart(block, true);
    return !isNamed(block, targetMs) && start !== undefined && isNear(expandedMs(start));
  });
  if (isEditedNear) return true;
  const isAllDay = startsOnADate(master);
  const names = [...exclusionLines(master).filter(line => isAllDay || describeDateProperty(line).frame !== 'date'),
    ...edited.map(block => parseAllICalProperties(block, 'RECURRENCE-ID')[0])];
  const gone = new Set(names.flatMap((line) => { const key = placedKey(line); return key ? [expandedMs(key)] : []; }));
  let isFound = false;
  walk(rule, at, (wallMs) => {
    const ms = at.zone === undefined ? wallMs : resolveCalendarInstantMs(formatWallClockIso(wallMs), at.zone);
    isFound = ms !== targetMs && isNear(ms) && !gone.has(ms);
    return isFound || (ms > targetMs && !isNear(ms));
  });
  return isFound;
}

/**
 * The end instant of the occurrence of `master` that starts at `start`, a clock or date in the
 * form its DTSTART has: that start plus the series' length, which a DTEND states as elapsed time
 * for a timed series and as whole days for an all-day one. Undefined when it cannot be placed.
 */
export function occurrenceEndMs(master: string, start: string, configuredZone: string): number | undefined {
  const endOf = (...lines: string[]) => veventEnd(['BEGIN:VEVENT', ...lines, 'END:VEVENT'].join('\n'), configuredZone, 0).endMs;
  const startLine = parseAllICalProperties(master, 'DTSTART')[0];
  const endLine = parseAllICalProperties(master, 'DTEND')[0];
  const stored = describeDateProperty(startLine);
  const moved = `${startLine.slice(0, findValueBoundary(startLine))}:${start.replace(/[-:]/g, '')}${stored.frame === 'utc' ? 'Z' : ''}`;
  if (endLine === undefined) return endOf(moved, ...parseAllICalProperties(master, 'DURATION').slice(0, 1));
  if (stored.frame === 'date') {
    const dayMs = (value: string) => Date.parse(formatICalDate(value) ?? '');
    const days = (dayMs(describeDateProperty(endLine).value) - dayMs(stored.value)) / (24 * 60 * 60 * 1000);
    return Number.isInteger(days) && days > 0 ? endOf(moved, `DURATION:P${days}D`) : endOf(moved);
  }
  const [movedMs, startMs, endMs] = [endOf(moved), endOf(startLine), endOf(startLine, endLine)];
  return movedMs === undefined || startMs === undefined || endMs === undefined ? undefined : movedMs + endMs - startMs;
}

/**
 * The instant after which a stored record, repeating or not, counts as ended (#146): the latest
 * of its rule's last occurrence and every edited occurrence, each judged as `veventEnd` judges
 * one event. A rule that ends before its start leaves only that start. Undefined when it never
 * does: a rule with no end or that the stepper cannot take, or an end that cannot be placed.
 */
export function seriesEndMs(icalData: string, configuredZone: string): number | undefined {
  const vevents = extractVEventBlocks(icalData);
  const ends = vevents.map(vevent => veventEnd(withItsDates(vevent), configuredZone, 0).endMs);
  const repeats = vevents.some(vevent => ['RRULE', 'RDATE'].some(name => hasICalProperty(vevent, name)));
  const { steppable: series, isEnded } = repeats ? seriesSteps(vevents, configuredZone) : { steppable: undefined, isEnded: true };
  if (!isEnded) {
    const last = series && lastOccurrence(series.rule, series.at);
    if (last?.kind !== 'last') return undefined;
    ends.push(occurrenceEndMs(series!.master, last.start, configuredZone));
  }
  let latest: number | undefined;
  for (const end of ends) {
    if (end === undefined) return undefined;
    latest = Math.max(latest ?? end, end);
  }
  return latest;
}

/**
 * When an event ends, by the read path's rules (`eventIntersectsWindow`), or undefined where its
 * start, or an end it states, cannot be read: such an event cannot be judged ended or not.
 */
export function eventEndMs(event: Pick<ParsedCalendarEvent, 'start' | 'end' | 'timeZone' | 'endTimeZone'>, zone: string): number | undefined {
  if (!event.start) return undefined;
  const startZone = zoneForValue(event.timeZone, zone);
  const endZone = event.endTimeZone === undefined ? startZone : zoneForValue(event.endTimeZone, zone);
  const startMs = resolveCalendarInstantMs(event.start, startZone);
  if (Number.isNaN(startMs)) return undefined;
  if (event.end) {
    const endMs = resolveCalendarInstantMs(event.end, endZone);
    return Number.isNaN(endMs) ? undefined : Math.max(endMs, startMs);
  }
  if (DATE_ONLY_EVENT_VALUE.test(event.start.trim())) {
    const nextMidnight = resolveCalendarInstantMs(nextDateOnly(event.start.trim()), startZone);
    return Number.isNaN(nextMidnight) ? startMs + 24 * 60 * 60 * 1000 : nextMidnight;
  }
  return startMs;
}
