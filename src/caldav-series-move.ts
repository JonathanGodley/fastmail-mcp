import { describeDateProperty, FLOATING, isAnotherZone, onOneClock } from './caldav-date-frames.js';
import type { DatePropertyFrame } from './caldav-date-frames.js';
import { classifyWrittenLine } from './caldav-event-display.js';
import { isTimeInUnknownZone } from './caldav-event-times.js';
import { changedEventCallerZone } from './caldav-new-times.js';
import { expandedMs, lineValue, placedKey } from './caldav-occurrence-key.js';
import type { OccurrenceKey } from './caldav-occurrence-key.js';
import type { RuledSeries } from './caldav-occurrence-series.js';
import { expandedStart } from './caldav-series-clock.js';
import { blockTimes, unreadableSide } from './caldav-series-length.js';
import { shownStart, switchesKind } from './caldav-series-request.js';
import { exclusionLines, RULE_END_RE, seriesWallMs } from './caldav-series-shift.js';
import { steppableSeries } from './caldav-series-steps.js';
import type { SteppableSeries } from './caldav-series-steps.js';
import type { DateMove, OtherDates, PastEnd } from './caldav-series-types.js';
import type { CalendarRecurrenceRule } from './caldav-types.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { LISTED_OCCURRENCES } from './caldav-write-text.js';
import { describeUntrustedAt, resolveCalendarInstantMs, ZONE_ECHO_LIMIT, zoneOffsetMsAt } from './coerce.js';
import type { InvalidInputError } from './coerce.js';
import { hasRecurrenceId } from './ical-components.js';
import { DAY_MS, formatICalDate, formatWallClockIso, validateAndFormatICalDate } from './ical-dates.js';
import { mapICalProperties, parseAllICalProperties, parseICalValue } from './ical-properties.js';
import { parseRecurrenceRule, RULE_WEEKDAYS } from './ical-recurrence-rule.js';
import { lastOccurrence, occurrencesAt, walk } from './recurrence-step.js';

/** Refuses times this server does not give a series that is stored as this one is. */
export function refuseSeriesReframe(master: string, fields: UpdateEventFields, refuse: (reason: string) => InvalidInputError): void {
  const startLine = parseAllICalProperties(master, 'DTSTART')[0];
  if (startLine === undefined || seriesWallMs(startLine, describeDateProperty(startLine)) === undefined) throw refuse('its start cannot be read');

  const callerZone = fields.timeZone === undefined ? undefined : changedEventCallerZone(fields.timeZone, master);
  // Both sides are judged by the start's frame: a length ends in it too, and an end stored in another is refused or replaced.
  const d = describeDateProperty(startLine);
  if (fields.start === undefined && switchesKind(master, fields.end, 'end')) {
    const [is, end, becomes] = d.frame === 'date' ? ['all-day', 'a time', 'timed'] : ['timed', 'a date alone', 'all-day'];
    throw refuse(`it is ${is} and the end passed is ${end}. To make every occurrence ${becomes}, pass start as well`);
  }
  for (const label of ['start', 'end'] as const) {
    const value = fields[label];
    if (value !== undefined) {
      const written = validateAndFormatICalDate(value, label);
      if (callerZone !== FLOATING && isTimeInUnknownZone(startLine)) {
        throw refuse(unknownZoneReason(d.tzid));
      }
      if (d.frame === 'floating' && written.endsWith('Z')) {
        throw refuse(`its times have no time zone, and the ${label} passed carries Z or an offset, which would give it one. `
          + 'Pass start and end with no Z or offset; to give the series a time zone, pass both and timeZone');
      }
    }
  }
  if (d.frame === 'utc' && callerZone !== undefined && callerZone !== FLOATING && fields.start !== undefined && fields.end !== undefined && isAnotherZone(d, callerZone)) {
    throw refuse('its times are stored in UTC, and this server does not put such a series in another time zone. Make this change in Fastmail');
  }
}

export const FREEING = 'in a call that passes occurrence with start, end and timeZone "floating"';

/** `block` with its start and end as the clocks they are stored at, in no zone. */
export function byClocksOf(block: string): string {
  return ['DTSTART', 'DTEND'].reduce((out, name) => mapICalProperties(out, name, line => (describeDateProperty(line).frame === 'date' ? line : `${name}:${lineValue(line).replace(/Z$/, '')}`)), block);
}

/** Refuses to take the zone off a series in one this server cannot resolve, where its rule's end or the name of an occurrence would have to be converted through that zone. */
export function refuseUnknownZoneSwitch({ master, overrides }: RuledSeries, hasNewRule: boolean, refuse: (reason: string) => InvalidInputError): void {
  const startLine = parseAllICalProperties(master, 'DTSTART')[0];
  if (!isTimeInUnknownZone(startLine)) return;
  const start = describeDateProperty(startLine);
  const names = [...exclusionLines(master), ...overrides.flatMap(block => parseAllICalProperties(block, 'RECURRENCE-ID'))];
  const hasEnd = !hasNewRule && RULE_END_RE.test(parseICalValue(master, 'RRULE') ?? '');
  if (hasEnd || names.some(line => !onOneClock(describeDateProperty(line), start))) throw refuse(unknownZoneReason(start.tzid));
}

const unknownZoneReason = (tzid: string | undefined) => `its times are in time zone "${describeUntrustedAt(tzid, ZONE_ECHO_LIMIT)}", which this server cannot resolve`;

/** `block` with its times on the clock of `series` written with no zone, so that they can be read by their digits where that zone cannot be resolved. */
export function byDigitsOf(block: string, series: DatePropertyFrame): string {
  return ['DTSTART', 'DTEND', 'RECURRENCE-ID', 'EXDATE'].reduce((out, name) => mapICalProperties(out, name, line => (
    onOneClock(describeDateProperty(line), series) ? `${name}:${lineValue(line)}` : line)), block);
}

/**
 * Refuses a move of the series that was not asked for by name, or whose stored result is
 * unmeasured. A row of the list carries the series' id with its own date, so a caller that sent a
 * later row's date would otherwise shift the whole series by months. `isFromUtc` is for a series
 * stored in UTC that becomes all-day, given in `was` on the configured clock.
 */
export function refuseSeriesMove(
  was: string, is: string, series: DatePropertyFrame, sides: { start: boolean; end: boolean },
  rule: 'follows' | 'ended' | 'outside', moveSeriesTo: boolean, isFromUtc: boolean, ofSplit: boolean, configuredZone: string, refuse: (reason: string) => InvalidInputError,
): boolean {
  const day = (block: string) => Math.floor(readStartClockMs(block, refuse) / DAY_MS);
  const first = `${ofSplit ? 'the series has that occurrence at' : 'its first occurrence starts at'} ${shownStart(was, configuredZone)}`;
  const now = describeDateProperty(parseAllICalProperties(is, 'DTSTART')[0]);
  const zoneOf = (d: DatePropertyFrame) => (d.frame === 'utc' ? 'UTC' : `"${describeUntrustedAt(d.tzid, ZONE_ECHO_LIMIT)}"`);
  const losesZone = now.frame === 'floating' && (series.frame === 'zoned' || series.frame === 'utc');
  // The first start is shown on the configured clock, where the two dates can be one.
  const clock = series.frame === 'date' || now.frame === 'date' ? (series.frame === now.frame || [series.frame, now.frame].includes('floating') ? '' : ` on the clock of ${zoneOf(series.frame === 'date' ? now : series)}`)
    : !onOneClock(series, now) ? ` on the clock of ${zoneOf(now)} than that start ${series.frame === 'floating' ? 'is' : `has on the clock of ${zoneOf(series)}`}`
    : series.frame === 'floating' ? '' : ` on the clock of the series' zone, ${zoneOf(series)}`;
  const isMoved = sides.start && day(was) !== day(is);
  if (isMoved) {
    if (!moveSeriesTo && isFromUtc) {
      const listed = shownStart(was, configuredZone).slice(0, 10);
      throw refuse(`its first occurrence is on ${listed}, as list_calendar_events shows it (get_calendar_event shows it in UTC), and the start passed is another date. `
        + `To make the series all-day where it is, pass "${listed}" as start; to move every occurrence to another date too, pass moveSeriesTo: true as well`);
    }
    if (!moveSeriesTo && losesZone) {
      throw refuse(`${first}, which is ${formatWallClockIso(readStartClockMs(was, refuse))} on the clock of ${zoneOf(series)}, and the start passed is on another date than that. `
        + 'To put the series on floating time where it is, pass that clock time as start, or neither start nor end; to move every occurrence by those days too, pass moveSeriesTo: true as well; to change one occurrence, pass occurrence instead of series');
    }
    if (!moveSeriesTo) {
      throw refuse(`${first}, and the start passed is on another date${clock}. start and end are the first occurrence's own times, not a later row's. `
        + 'To move every occurrence by those days, pass moveSeriesTo: true as well; to change one occurrence, pass occurrence instead of series');
    }
    const startLine = parseAllICalProperties(was, 'DTSTART')[0];
    if (rule !== 'follows' && isTimeInUnknownZone(startLine)) {
      throw refuse(`${unknownZoneReason(series.tzid)}, so the days of its repeat rule cannot be moved with the start. `
        + 'Pass recurrenceRule too, with the whole rule the series is to have from the new start');
    }
    if (rule !== 'follows') {
      throw refuse(`${first}, and its repeat rule ${rule === 'ended' ? 'ends before that' : 'is not one this server can step through'}, so its days cannot be moved with the start. `
        + 'Pass recurrenceRule too, with the whole rule the series is to have from the new start');
    }
  }
  if (sides.end && !sides.start) {
    const unread = unreadableSide(was);
    if (unread) {
      throw refuse(`the ${unread} it is stored with cannot be read, so an end alone cannot be told from the end of another of its occurrences. Pass start with it`);
    }
    const endDay = (block: string) => {
      const times = blockTimes(block);
      if (!times) return undefined;
      const endMs = times.startMs + times.lengthMs;
      return Math.floor((endMs + (series.frame === 'zoned' ? zoneOffsetMsAt(endMs, series.tzid) : 0)) / DAY_MS);
    };
    if (endDay(was) !== endDay(is)) {
      throw refuse(`${first}, and the end passed is on another date than ${ofSplit ? 'its end there' : 'that occurrence\'s own end'}${clock}. `
        + `${ofSplit ? '' : 'start and end are the first occurrence\'s own times, not a later row\'s. '}If that end is meant, pass start with it`);
    }
  }
  return isMoved;
}

/** A block's start on the clock it is stored on, as if that were UTC. */
function startClockMs(block: string): number | undefined {
  const line = parseAllICalProperties(block, 'DTSTART')[0];
  return line === undefined ? undefined : seriesWallMs(line, describeDateProperty(line));
}

export function readStartClockMs(block: string, refuse: (reason: string) => InvalidInputError): number {
  const ms = startClockMs(block);
  if (ms === undefined) throw refuse('its start cannot be read');
  return ms;
}

export const utcDateOf = (ms: number) => formatWallClockIso(ms).slice(0, 10);

/** The date a listing shows a start stored in UTC on. */
const listedDate = (ms: number, configuredZone: string) => utcDateOf(ms + zoneOffsetMsAt(ms, configuredZone));

/**
 * The date of the last occurrence of a series stored in UTC once it is all-day, where any of its
 * occurrences, a deleted one included, is then on another date than a listing showed: by the date
 * a listing gave the end, one could go or come in. It takes the first one's date from the
 * configured zone and keeps its rule, and across a daylight saving change that zone can put the
 * same UTC time on the day beside it. `byMs` takes a UTC start to its new date.
 */
export function endOnNewDates({ rule, at }: SteppableSeries, byMs: number, configuredZone: string): string | undefined {
  let last: string | undefined;
  let isAnyOff = false;
  const outcome = walk(rule, at, (ms) => {
    last = utcDateOf(ms + byMs);
    isAnyOff ||= listedDate(ms, configuredZone) !== last;
    return false;
  });
  return isAnyOff && outcome === 'ended' ? last : undefined;
}

/**
 * The occurrences `endOnNewDates` is about, of the series as it `was` and as it is `now`: those
 * `now` gives, less the ones in `skip`. `by` takes a UTC start to its new date, `shown` without the
 * days the call moves the series by and `all` with them.
 */
export function datesOffListing(was: SteppableSeries, now: SteppableSeries, by: { shown: number; all: number }, skip: Set<number>, configuredZone: string): OtherDates | undefined {
  const isEndless = [was, now].every(({ rule }) => rule.count === undefined && rule.until === undefined);
  const given = new Set<number>();
  let reachedMs = -Infinity;
  const nowOutcome = walk(now.rule, now.at, (ms) => { given.add(reachedMs = ms); return false; });
  const first: OtherDates['first'] = [];
  let [count, sinceOff] = [0, 0];
  let hasMore = false;
  const outcome = walk(was.rule, was.at, (ms) => {
    const isMs = ms + by.all;
    if (isMs > reachedMs) return true;
    sinceOff++;
    const of = listedDate(ms, configuredZone);
    if (of === utcDateOf(ms + by.shown)) return false;
    sinceOff = 0;
    if (skip.has(ms) || !given.has(isMs)) return false;
    hasMore = isEndless && count === LISTED_OCCURRENCES;
    if (hasMore) return true;
    if (++count <= LISTED_OCCURRENCES) first.push({ of, start: utcDateOf(isMs) });
    return false;
  });
  // Too far on to step further: clocks that still change do so every year, and a year is at most 366 steps.
  if (outcome === 'limit' || (outcome === 'stopped' && nowOutcome === 'limit')) hasMore ||= sinceOff < 366;
  return count === 0 ? undefined : { count, ...(hasMore ? { atLeast: true as const } : {}), first };
}

/**
 * The rule of a series stored in UTC once it repeats on the dates a listing shows instead: `shown`
 * for its first start, which UTC has on `stored`. Undefined where no one rule gives them all.
 */
export function ruleOnShownDates(rule: CalendarRecurrenceRule, stored: string, shown: string): CalendarRecurrenceRule | undefined {
  if (stored === shown) return rule;
  const { frequency, interval = 1, byDay } = rule;
  if (byDay === undefined) {
    const hasEveryMonth = (date: string) => Number(date.slice(8)) <= 28;
    return frequency === 'daily' || frequency === 'weekly' || (stored.slice(0, 7) === shown.slice(0, 7) && hasEveryMonth(stored) && hasEveryMonth(shown)) ? rule : undefined;
  }
  // Every other week, a day that goes into the next week would go into one the rule skips.
  if (frequency !== 'weekly' || (interval > 1 && byDay.length > 1)) return undefined;
  const days = Object.values(RULE_WEEKDAYS);
  const by = (Date.parse(shown) - Date.parse(stored)) / DAY_MS;
  return { ...rule, byDay: byDay.map(day => days[(days.indexOf(day) + by + 7) % 7]) };
}

/** What a move to another date did to the occurrences beside moving them; both lists hold the record's blocks, in its order. */
export function describeDateMove(before: string[], after: string[], keepsRule: boolean, configuredZone: string): Omit<DateMove, 'from' | 'rule'> {
  const master = (blocks: string[]) => blocks.find(block => !hasRecurrenceId(block))!;
  const [old, now] = [before, after].map(blocks => steppableSeries([master(blocks)], configuredZone));
  if (!now) return {};
  const last = lastOccurrence(now.rule, now.at);
  const dayOf = (key: OccurrenceKey, zone: string | undefined) => (key.kind === 'date' ? formatICalDate(key.date)!
    : formatWallClockIso(key.ms + (zone === undefined ? 0 : zoneOffsetMsAt(key.ms, zone))).slice(0, 10));
  // One stored in UTC that is now all-day had the dates a listing showed.
  const oldZone = old?.at.zone === 'UTC' && now.at.start.length === 10 ? configuredZone : (old ?? now).at.zone;
  const excluded = (blocks: string[]) => exclusionLines(master(blocks)).map(line => ({ line, key: placedKey(line)! }));
  const editedNames = (blocks: string[]) => blocks.filter(hasRecurrenceId).map(block => expandedMs(placedKey(parseAllICalProperties(block, 'RECURRENCE-ID')[0])!));
  const [deletions, nowDeleted, names, nowNamed] = [excluded(before), excluded(after), editedNames(before), editedNames(after)];
  // Each deletion's own date, at the time of day the series now has.
  const again = deletions.map(({ key }) => {
    const clock = `${dayOf(key, oldZone)}${now.at.start.slice(10)}`;
    return now.at.zone === undefined ? Date.parse(clock.length === 10 ? clock : `${clock}Z`) : resolveCalendarInstantMs(clock, now.at.zone);
  });
  const gave = old && occurrencesAt(old.rule, old.at, [...deletions.map(({ key }) => expandedMs(key)), ...names]);
  const gives = occurrencesAt(now.rule, now.at, [...nowDeleted.map(({ key }) => expandedMs(key)), ...nowNamed, ...again]);
  // An occurrence the old rule cannot be asked about is taken for one it gave.
  const isLeft = (was: number, is: number) => gave?.(was) !== 'none' && gives(is) === 'none';

  const undeleted = new Map<number, string>();
  deletions.forEach(({ line, key }, i) => {
    const movedTo = nowDeleted[i].key;
    if (!isLeft(expandedMs(key), expandedMs(movedTo))) return;
    // Past the rule's end there is nothing to leave out, unless the rule still gives the date it was deleted from.
    const isPastEnd = last.kind === 'last' && dayOf(movedTo, now.at.zone) > last.start.slice(0, 10);
    if (isPastEnd && gives(again[i]) !== 'occurrence') return;
    undeleted.set(expandedMs(key), classifyWrittenLine(line, configuredZone).time!);
  });
  const extra = names.filter((name, i) => isLeft(name, nowNamed[i])).length;

  const was = old && lastOccurrence(old.rule, old.at);
  const until = parseRecurrenceRule(parseICalValue(master(after), 'RRULE')?.trim() ?? '', configuredZone, describeDateProperty(parseAllICalProperties(master(after), 'DTSTART')[0]).frame)?.until;
  const recount = keepsRule && until !== undefined && was?.kind === 'last' && last.kind === 'last' && last.position !== was.position
    ? { before: was.position, after: last.position, until } : undefined;
  return {
    ...(undeleted.size ? { undeleted: [...undeleted.values()] } : {}),
    ...(extra ? { extra } : {}),
    ...(recount && { [recount.after < recount.before ? 'fewer' : 'more']: recount }),
  };
}

/** What is left of a series whose first start is after its rule's end. */
export function describePastEnd(blocks: string[], until: string): PastEnd {
  const master = blocks.find(block => !hasRecurrenceId(block))!;
  const msOf = (line: string) => expandedMs(placedKey(line)!);
  const first = msOf(parseAllICalProperties(master, 'DTSTART')[0]);
  const edited = blocks.filter(hasRecurrenceId).map(block => ({ start: expandedMs(expandedStart(block, true)!), name: msOf(parseAllICalProperties(block, 'RECURRENCE-ID')[0]) }));
  const isGone = exclusionLines(master).some(line => msOf(line) === first) || edited.some(({ start, name }) => name === first && start !== first);
  return { until, edited: edited.filter(({ name }) => name >= first).length, ...(isGone ? { firstGone: true } : {}) };
}
