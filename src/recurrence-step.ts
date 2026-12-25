// Steps the occurrences of a repeating event whose rule the Fastmail web app's repeat menu can
// write (#146). It is not a general RRULE expander and must not grow into one (#93): where a
// decision needs the occurrences of any other rule, the server expands them. Every caller runs
// `menuRuleProblem` first; the steppers throw on a rule it reports.
//
// A rule steps in the start's own wall-clock terms, so an occurrence keeps its clock time across
// a daylight-saving change. Only a comparison with an instant resolves one.

import { InvalidInputError, isUsableTimezone, resolveCalendarInstantMs, utcMsFromComponents, zoneOffsetMsAt } from './coerce.js';
import { MAX_VTIMEZONE_SPAN_DAYS } from './vtimezone.js';
import type { CalendarRecurrenceRule } from './caldav-client.js';

const DAY_MS = 24 * 60 * 60 * 1000;

/**
 * The most candidate dates one call examines, a date a month or year lacks included. Candidates
 * are at least a day apart, so every rule that fits the longest span a time zone definition can
 * cover finishes within it; a longer rule gets no exact definition anyway.
 */
export const MAX_RECURRENCE_STEPS = MAX_VTIMEZONE_SPAN_DAYS + 1;

const WEEKDAYS = ['monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday'];
const ORDINAL_WEEKDAY = new RegExp(`^(1st|2nd|3rd|4th|5th|last) (${WEEKDAYS.join('|')})$`);
const FREQUENCIES = ['daily', 'weekly', 'monthly', 'yearly'];
const MENU_PARTS = new Set(['frequency', 'interval', 'byDay', 'count', 'until']);

/** The first occurrence of a series, which is occurrence 1 of its rule. */
export interface SeriesStart {
  /** `YYYY-MM-DD` for an all-day series, else a plain `YYYY-MM-DDTHH:MM:SS` clock. */
  start: string;
  /** The zone `start` is a clock in; left out when it is floating or all-day. A UTC start is in `UTC`. */
  zone?: string;
  /**
   * The zone an `until` with a plain clock is read in: the configured zone for a rule as a read
   * shows it. `zone` when left out. A floating start compares its clock with a plain `until`
   * directly.
   */
  untilZone?: string;
}

/** A part of a rule, or `start`, that the stepper cannot take, and why, as a clause to follow its name. */
export interface MenuRuleProblem {
  part: string;
  problem: string;
}

export type LastOccurrence =
  | { kind: 'last'; start: string; position: number }
  | { kind: 'forever' }
  | { kind: 'limit' };

export type OccurrencePosition =
  | { kind: 'position'; position: number }
  | { kind: 'not-an-occurrence' }
  | { kind: 'limit' };

/**
 * A repeating event with an end that a time zone definition cannot reach: more than the longest
 * span from its start (`span`), or, sooner than that, past the last four-digit year (`year`).
 */
export class SeriesTooLongError extends InvalidInputError {
  constructor(reason: 'span' | 'year') {
    super(reason === 'year'
      ? 'This repeating event has an end, but runs past the year 9999, the last this server can write. Give it fewer occurrences or an earlier end.'
      : `This repeating event has an end, but runs for more than ${MAX_VTIMEZONE_SPAN_DAYS} days (about 100 years) from its first start, `
        + 'the longest this server can write. Give it fewer occurrences or an earlier end, or no end at all.',
    );
    this.name = 'SeriesTooLongError';
  }
}

interface Clock {
  /** The wall clock as if it were UTC, so arithmetic on it never meets a zone. */
  wallMs: number;
  allDay: boolean;
}

/** A plain date or clock; undefined for any other value, and for a day or time that does not exist. */
function readClock(text: unknown): Clock | undefined {
  if (typeof text !== 'string') return undefined;
  const m = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}):(\d{2}))?$/.exec(text);
  if (!m) return undefined;
  const [y, mo, d, h, mi, s] = m.slice(1).map(part => Number(part ?? 0));
  const wallMs = utcMsFromComponents(y, mo, d, h, mi, s);
  const allDay = m[4] === undefined;
  return showClock(wallMs, allDay) === text ? { wallMs, allDay } : undefined;
}

function showClock(wallMs: number, allDay: boolean): string {
  return new Date(wallMs).toISOString().slice(0, allDay ? 10 : 19);
}

/** Monday 0 to Sunday 6. */
const weekdayOf = (day: number) => (((day + 3) % 7) + 7) % 7;

const dayNumber = (y: number, month0: number, d: number) => utcMsFromComponents(y, month0 + 1, d, 0, 0, 0) / DAY_MS;

function daysInMonth(y: number, month0: number): number {
  return new Date(utcMsFromComponents(y, month0 + 2, 0, 0, 0, 0)).getUTCDate();
}

/** The day of month a menu ordinal ("2nd tuesday", "last friday") falls on. */
function ordinalDayOfMonth(byDay: string, y: number, month0: number): number {
  const [, ordinal, weekday] = ORDINAL_WEEKDAY.exec(byDay)!;
  const target = WEEKDAYS.indexOf(weekday);
  const length = daysInMonth(y, month0);
  if (ordinal === 'last') return length - (weekdayOf(dayNumber(y, month0, length)) - target + 7) % 7;
  return 1 + (target - weekdayOf(dayNumber(y, month0, 1)) + 7) % 7 + 7 * (Number(ordinal[0]) - 1);
}

const isPositiveInteger = (n: number) => Number.isSafeInteger(n) && n >= 1;

/** Whether `text` is a real date and time carrying Z or an offset, of at most 23:59. */
function isInstantText(text: unknown): boolean {
  return typeof text === 'string' && readClock(text.slice(0, 19))?.allDay === false && /^(Z|[+-]([01]\d|2[0-3]):[0-5]\d)$/.test(text.slice(19));
}

type Until = { wallMs: number; instantMs?: number };

/** The last moment `until` includes, on the series' own clock, with its instant where one decides. Undefined for one it cannot read. */
function readUntil(until: string, first: Clock, at: SeriesStart): Until | undefined {
  const plain = readClock(until);
  if (first.allDay && !plain?.allDay) return undefined;
  // A date takes in its whole day on the series' clock.
  if (plain?.allDay) return { wallMs: plain.wallMs + DAY_MS - 1 };
  if (plain && at.zone === undefined) return { wallMs: plain.wallMs };
  if (!plain && !isInstantText(until)) return undefined;
  const untilZone = at.untilZone ?? at.zone;
  const zone = at.zone ?? untilZone;
  if (zone === undefined) return undefined;
  const instantMs = resolveCalendarInstantMs(until, untilZone);
  return { wallMs: instantMs + zoneOffsetMsAt(instantMs, zone), instantMs };
}

/** Whether the occurrence at `wallMs` is after `until`. */
function isPast(wallMs: number, until: Until, at: SeriesStart): boolean {
  // Clocks order as instants do except beside an offset change, so the zone is asked only there.
  if (until.instantMs === undefined || Math.abs(wallMs - until.wallMs) > DAY_MS) return wallMs > until.wallMs;
  return resolveCalendarInstantMs(showClock(wallMs, false), at.zone ?? at.untilZone) > until.instantMs;
}

/**
 * The first part of `rule` the repeat menu cannot write for this start, or undefined when the
 * stepper can take it. A start its rule does not itself land on is one: the rule would then
 * describe occurrences that do not include the first. Never throws, whatever type a part's value
 * has: a caller's rule is checked here before anything else reads it.
 */
export function menuRuleProblem(rule: CalendarRecurrenceRule, at: SeriesStart): MenuRuleProblem | undefined {
  const first = readClock(at.start);
  if (!first) return { part: 'start', problem: 'must be a real date, or a date and time with no Z or offset' };
  for (const zone of [at.zone, at.untilZone]) {
    if (zone !== undefined && !isUsableTimezone(zone)) return { part: 'start', problem: 'is in a time zone this server cannot read' };
  }
  const { frequency, interval, byDay, count, until } = rule;
  if (!FREQUENCIES.includes(frequency)) return { part: 'frequency', problem: 'must be daily, weekly, monthly or yearly' };
  const other = Object.entries(rule).find(([part, value]) => value !== undefined && !MENU_PARTS.has(part));
  if (other) return { part: other[0], problem: 'is not supported' };
  if (interval !== undefined && !isPositiveInteger(interval)) return { part: 'interval', problem: 'must be a whole number of 1 or more' };

  if (byDay !== undefined) {
    const date = new Date(first.wallMs);
    if (frequency === 'weekly') {
      if (!Array.isArray(byDay) || [...byDay].some(d => !WEEKDAYS.includes(d))) {
        return { part: 'byDay', problem: 'must list weekdays by name, such as "monday", on a weekly rule' };
      }
      if (!byDay.includes(WEEKDAYS[weekdayOf(Math.floor(first.wallMs / DAY_MS))])) return { part: 'byDay', problem: 'must include the weekday of the start' };
    } else if (frequency === 'monthly') {
      if (!Array.isArray(byDay) || byDay.length !== 1 || typeof byDay[0] !== 'string' || !ORDINAL_WEEKDAY.test(byDay[0])) {
        return { part: 'byDay', problem: 'must be one weekday from "1st" to "5th" or "last", such as "2nd tuesday", on a monthly rule' };
      }
      if (ordinalDayOfMonth(byDay[0], date.getUTCFullYear(), date.getUTCMonth()) !== date.getUTCDate()) {
        return { part: 'byDay', problem: 'must be the weekday of the month the start falls on' };
      }
    } else {
      return { part: 'byDay', problem: 'is supported only on a weekly or monthly rule' };
    }
  }

  if (count !== undefined && until !== undefined) return { part: 'count', problem: 'cannot be given together with until' };
  if (count !== undefined && !isPositiveInteger(count)) return { part: 'count', problem: 'must be a whole number of 1 or more' };
  if (until !== undefined) {
    const end = readUntil(until, first, at);
    if (!first.allDay && at.zone === undefined && isInstantText(until)) {
      return { part: 'until', problem: 'must be a real date, or a date and time with no Z or offset, because the times of this event have no time zone' };
    }
    if (!end) return { part: 'until', problem: `must be a real date${first.allDay ? '' : ', or a date and time'}` };
    if (isPast(first.wallMs, end, at)) return { part: 'until', problem: 'is before the start' };
  }
  return undefined;
}

/** Whether the end of a rule is before its start, which the menu cannot make but a move of the start can. */
export function endsBeforeStart(rule: CalendarRecurrenceRule, at: SeriesStart): boolean {
  const first = readClock(at.start);
  const until = first && rule.until !== undefined ? readUntil(rule.until, first, at) : undefined;
  return until !== undefined && isPast(first!.wallMs, until, at);
}

/** The menu's second choice for a weekly rule that starts on `weekday`; its third is `WORKDAYS`, except at the weekend. */
const secondWeeklyChoice = (weekday: number) => (weekday > 4 ? [5, 6] : weekday % 2 === 0 ? [0, 2, 4] : [1, 3]);
const WORKDAYS = [0, 1, 2, 3, 4];

/**
 * The `byDay` a menu rule has once its series starts on the date of `to` instead of `from`, as the
 * web app leaves it (measured): the rule keeps its place in the list of choices the menu offers for
 * the start's date, and where the new date has none there it takes the first. A weekly set the menu
 * does not offer by itself keeps its days and gains the new start's. Undefined for none.
 */
export function byDayAfterMove({ frequency, byDay }: CalendarRecurrenceRule, from: string, to: string): string[] | undefined {
  const [was, is] = [from, to].map(start => Math.floor(readClock(start)!.wallMs / DAY_MS));
  if (byDay === undefined || was === is) return byDay;
  const weekday = weekdayOf(is);
  if (frequency === 'weekly') {
    const days = new Set(byDay.map(day => WEEKDAYS.indexOf(day)));
    const isChoice = (choice: number[]) => days.size === choice.length && choice.every(day => days.has(day));
    if (isChoice(WORKDAYS)) return weekday > 4 ? undefined : byDay;
    const next = isChoice(secondWeeklyChoice(weekdayOf(was))) ? secondWeeklyChoice(weekday) : [...days.add(weekday)].sort((a, b) => a - b);
    return next.map(day => WEEKDAYS[day]);
  }
  const date = new Date(is * DAY_MS);
  const dayOfMonth = date.getUTCDate();
  const isLast = dayOfMonth + 7 > daysInMonth(date.getUTCFullYear(), date.getUTCMonth());
  if (byDay[0].startsWith('last ')) return isLast ? [`last ${WEEKDAYS[weekday]}`] : undefined;
  return [`${['1st', '2nd', '3rd', '4th', '5th'][Math.ceil(dayOfMonth / 7) - 1]} ${WEEKDAYS[weekday]}`];
}

/**
 * The candidate days of a menu rule from its start, as days since 1970, in order; undefined for a
 * month or year that lacks the start's date. Ends where the four-digit years do.
 */
function* candidateDays(rule: CalendarRecurrenceRule, startWallMs: number): Generator<number | undefined, void> {
  const interval = rule.interval ?? 1;
  const firstDay = Math.floor(startWallMs / DAY_MS);
  const lastDay = dayNumber(9999, 11, 31);
  if (rule.frequency === 'daily' || rule.frequency === 'weekly') {
    const weekly = rule.frequency === 'weekly';
    // Weeks begin on Monday, the default the menu keeps, which decides the days of a week an interval skips.
    const base = weekly ? firstDay - weekdayOf(firstDay) : firstDay;
    const offsets = !weekly ? [0]
      : rule.byDay ? [...new Set(rule.byDay.map(d => WEEKDAYS.indexOf(d)))].sort((a, b) => a - b)
        : [weekdayOf(firstDay)];
    for (let period = base; period <= lastDay; period += interval * (weekly ? 7 : 1)) {
      for (const offset of offsets) {
        const day = period + offset;
        if (day > lastDay) return;
        if (day >= firstDay) yield day;
      }
    }
    return;
  }
  const start = new Date(startWallMs);
  const months = interval * (rule.frequency === 'yearly' ? 12 : 1);
  for (let month = start.getUTCFullYear() * 12 + start.getUTCMonth(); month < 10000 * 12; month += months) {
    const y = Math.floor(month / 12);
    const month0 = month % 12;
    const d = rule.byDay ? ordinalDayOfMonth(rule.byDay[0], y, month0) : start.getUTCDate();
    yield d <= daysInMonth(y, month0) ? dayNumber(y, month0, d) : undefined;
  }
}

/**
 * Pass each occurrence to `visit` until it returns true or the rule ends. `ended`: the rule's own
 * end was reached; `years`: its next occurrence would be past the year 9999.
 */
export function walk(
  rule: CalendarRecurrenceRule, at: SeriesStart, visit: (wallMs: number, position: number) => boolean,
): 'stopped' | 'ended' | 'years' | 'limit' {
  const problem = menuRuleProblem(rule, at);
  if (problem) throw new Error(`The repeat rule was not checked before it was stepped: ${problem.part} ${problem.problem}.`);
  const first = readClock(at.start)!;
  const until = rule.until === undefined ? undefined : readUntil(rule.until, first, at);
  const timeOfDay = first.wallMs - Math.floor(first.wallMs / DAY_MS) * DAY_MS;
  let position = 0;
  let steps = 0;
  for (const day of candidateDays(rule, first.wallMs)) {
    const wallMs = day === undefined ? undefined : day * DAY_MS + timeOfDay;
    if (wallMs !== undefined && until && isPast(wallMs, until, at)) return 'ended';
    if (++steps > MAX_RECURRENCE_STEPS) return 'limit';
    if (wallMs === undefined) continue;
    if (visit(wallMs, ++position)) return 'stopped';
    if (position === rule.count) return 'ended';
  }
  return until ? 'ended' : 'years';
}

/**
 * The last occurrence of a menu rule, its start in the form `at.start` has, and how many there
 * are; `forever` for a rule with no end; `limit` when the end lies past `MAX_RECURRENCE_STEPS` or
 * the year 9999. Throws on a rule `menuRuleProblem` reports.
 */
export function lastOccurrence(rule: CalendarRecurrenceRule, at: SeriesStart): LastOccurrence {
  let last = { wallMs: 0, position: 0 };
  const forever = rule.count === undefined && rule.until === undefined;
  const outcome = walk(rule, at, (wallMs, position) => {
    last = { wallMs, position };
    return forever;
  });
  if (forever) return { kind: 'forever' };
  if (outcome !== 'ended') return { kind: 'limit' };
  return { kind: 'last', start: showClock(last.wallMs, readClock(at.start)!.allDay), position: last.position };
}

/**
 * Which occurrence of a menu rule starts at `occurrence`, counting the start as 1 and counting
 * occurrences the series has since excluded. `occurrence` is in the form `at.start` has, or, for a
 * start in a zone, an instant with Z or an offset. Throws on a rule `menuRuleProblem` reports.
 */
export function occurrencePosition(rule: CalendarRecurrenceRule, at: SeriesStart, occurrence: string): OccurrencePosition {
  const allDay = readClock(at.start)?.allDay;
  const clock = readClock(occurrence);
  let targetMs = clock?.allDay === allDay ? clock?.wallMs : undefined;
  // In a zone the match is by instant: an occurrence at an hour the clocks skip is shown an hour later.
  let instantMs: number | undefined;
  if (at.zone !== undefined && (targetMs !== undefined || isInstantText(occurrence))) {
    instantMs = resolveCalendarInstantMs(occurrence, at.zone);
    targetMs = instantMs + zoneOffsetMsAt(instantMs, at.zone);
  }
  let found: number | undefined;
  const outcome = walk(rule, at, (wallMs, position) => {
    if (targetMs === undefined || wallMs > targetMs + DAY_MS) return true;
    const matches = instantMs === undefined ? wallMs === targetMs
      : wallMs >= targetMs - DAY_MS && resolveCalendarInstantMs(showClock(wallMs, false), at.zone) === instantMs;
    if (matches) found = position;
    return matches;
  });
  if (found !== undefined) return { kind: 'position', position: found };
  return { kind: outcome === 'limit' ? 'limit' : 'not-an-occurrence' };
}

/**
 * Whether a menu rule gives an occurrence at each of `instants`, worked out in one pass over the
 * rule and asked for one of them at a time. For a date or a clock with no zone the instant is that
 * value as if it were UTC. `limit`: it lies too far on to tell. Throws on a rule `menuRuleProblem`
 * reports.
 */
export function occurrencesAt(rule: CalendarRecurrenceRule, at: SeriesStart, instants: number[]): (instant: number) => 'occurrence' | 'none' | 'limit' {
  const { zone } = at;
  const wallOf = (instant: number) => (zone === undefined ? instant : instant + zoneOffsetMsAt(instant, zone));
  // In a zone the match is by instant, and an occurrence at an hour the clocks skip falls later, on the next day at the most.
  const near = zone === undefined ? [0] : [-1, 0, 1];
  const days = new Set<number>();
  let lastMs = -Infinity;
  for (const instant of instants) {
    const wallMs = wallOf(instant);
    lastMs = Math.max(lastMs, wallMs);
    for (const by of near) days.add(Math.floor(wallMs / DAY_MS) + by);
  }
  const given = new Set<number>();
  let reachedMs = -Infinity;
  const outcome = walk(rule, at, (wallMs) => {
    reachedMs = wallMs;
    if (wallMs > lastMs + DAY_MS) return true;
    if (days.has(Math.floor(wallMs / DAY_MS))) given.add(zone === undefined ? wallMs : resolveCalendarInstantMs(showClock(wallMs, false), zone));
    return false;
  });
  return (instant) => {
    if (given.has(instant)) return 'occurrence';
    return outcome === 'limit' && reachedMs <= wallOf(instant) + DAY_MS ? 'limit' : 'none';
  };
}
