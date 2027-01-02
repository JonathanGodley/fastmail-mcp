import { randomUUID } from 'node:crypto';
import { describeDateProperty } from './caldav-date-frames.js';
import { DEFAULT_REMINDERS_FLAG, OWN_REMINDERS_FLAG, scanAlarmBlocks, secondsIntoDay, storedReminders } from './caldav-event-reminders.js';
import { expandedMs, placedKey, startLineOf } from './caldav-occurrence-key.js';
import { wholeSeries } from './caldav-occurrence-series.js';
import { expandedOccurrenceKey, expandedStart, isInNamedZone, isOnFloatingTime, occurrenceMapKey } from './caldav-series-clock.js';
import { occurrenceEndMs } from './caldav-series-end.js';
import { clockOf, comesAgain, expansionOf, hiddenStarts } from './caldav-series-hidden.js';
import type { HiddenStart, RecoveredOccurrence } from './caldav-series-hidden.js';
import { durationLine, startsOnADate, withItsDates } from './caldav-series-length.js';
import { shownName, shownStart, UNREADABLE_START } from './caldav-series-request.js';
import { seriesSteps, veventEnd } from './caldav-series-steps.js';
import type { SeriesScope } from './caldav-write-scope.js';
import { isUsableTimezone } from './caldav-zones.js';
import { assertReminderForms, reminderLines } from './calendar-reminders.js';
import type { CalendarReminder, coerceReminders, WritableReminderSpec } from './calendar-reminders.js';
import { InvalidInputError, zoneOffsetMsAt } from './coerce.js';
import { validateOrganizerUsername } from './ical-attendees.js';
import { editVEvents, extractVEventBlocks, hasRecurrenceId, insertBeforeEndVEvent } from './ical-components.js';
import { refuseFoldedComponentMarkers } from './ical-content-lines.js';
import { DAY_MS, formatWallClockIso, icalUtc } from './ical-dates.js';
import { foldICalLine } from './ical-fold.js';
import { findValueBoundary } from './ical-line.js';
import { detectLineEnding, parseAllICalProperties, parseICalValue, removeAllICalProperties, replaceICalProperty } from './ical-properties.js';

/**
 * The occurrences of a stored series as the server's expansion shows them, but for an end in the
 * second pass of an hour that comes twice: the expansion gives that in the first pass (measured,
 * docs/fastmail-action-availability.md, "An occurrence in an hour that comes twice"), so an end
 * shown there is taken from `record`. `isUnsure` says whether an occurrence is shown with one.
 */
export function endsAsStored(record: string, configuredZone: string) {
  const blocks = extractVEventBlocks(record);
  const series = blocks.find(block => !hasRecurrenceId(block));
  const edited = new Map(blocks.filter(hasRecurrenceId).map((block) => {
    const name = placedKey(parseAllICalProperties(block, 'RECURRENCE-ID')[0]);
    return [name && occurrenceMapKey(name), block];
  }));
  /** The block an occurrence is stored in, and the zone it starts in, where its end is shown in such a first pass. */
  const storedFor = (shown: string) => {
    const block = edited.get(occurrenceMapKey(expandedOccurrenceKey(shown)!)) ?? series ?? '';
    const { frame, tzid } = describeDateProperty(parseAllICalProperties(block, 'DTSTART')[0] ?? 'DTSTART:');
    const { endMs } = veventEnd(shown, 'UTC', 0);
    return frame === 'zoned' && isUsableTimezone(tzid!) && endMs !== undefined && comesAgain(endMs, tzid!) ? { block, zone: tzid! } : undefined;
  };
  return {
    isUnsure: (shown: string) => storedFor(shown) !== undefined,
    withItsEnd: (shown: string): string => {
      const start = placedKey(parseAllICalProperties(shown, 'DTSTART')[0]);
      const stored = storedFor(shown);
      if (start?.kind !== 'instant' || !stored) return shown;
      const clock = formatWallClockIso(start.ms + zoneOffsetMsAt(start.ms, stored.zone));
      const endMs = occurrenceEndMs(stored.block, clock, configuredZone);
      return endMs === undefined ? shown : replaceICalProperty(removeAllICalProperties(shown, 'DURATION'), 'DTEND', `DTEND:${icalUtc(endMs)}`);
    },
  };
}

/** Whether an occurrence is on during `window`, so that the server's expansion of it would hold the occurrence. */
export const isWithin = ({ startMs, endMs }: RecoveredOccurrence, window: { start: string; end: string }) =>
  startMs < Date.parse(window.end) && Math.max(endMs, startMs + 1) > Date.parse(window.start);

/** The edited blocks whose start the server's expansion holds nothing at, because one stored later left it. */
export const atLeftStarts = (expansion: ReturnType<typeof expansionOf>) =>
  expansion?.edited.filter(({ start }) => start !== undefined && expansion.held.get(start) === undefined).map(({ at }) => at) ?? [];

/**
 * The order of a series' blocks that leaves the fewest starts with nothing in the server's
 * expansion (`expansionOf`), where the stored one leaves more. A start is listed where any one of
 * the edited occurrences there is stored after the one moved from there, so the order is made from
 * its end: a block can come next once the start it was moved from has one stored after it, or has
 * none at all, and of those that can, the latest stored does. Where none can, what remains is
 * occurrences that took each other's starts, one of which no order lists, and the latest stored
 * comes next. With two edited copies of one occurrence, another order can leave fewer.
 */
function listedOrder(blocks: string[], configuredZone: string): number[] | undefined {
  const expansion = expansionOf(blocks, configuredZone);
  const asStored = atLeftStarts(expansion);
  if (!expansion || asStored.length === 0) return undefined;
  const { edited } = expansion;
  const unsettled = new Set(edited.map(({ start }) => start));
  const waiting = [...edited];
  const fromEnd: number[] = [];
  while (waiting.length > 0) {
    const latest = waiting.map(({ name, start }) => name === start || !unsettled.has(name)).lastIndexOf(true);
    const [entry] = waiting.splice(latest === -1 ? waiting.length - 1 : latest, 1);
    fromEnd.push(entry.at);
    unsettled.delete(entry.start);
  }
  const slots = new Map(edited.map(({ at }, i) => [at, fromEnd[edited.length - 1 - i]]));
  const order = blocks.map((_, at) => slots.get(at) ?? at);
  // An order that lists no more would only change which of two is left out.
  return atLeftStarts(expansionOf(order.map(at => blocks[at]), configuredZone)).length < asStored.length ? order : undefined;
}

/** The edited blocks the server would not list in the best order of the record's blocks. With nothing listed at a start, a window around it can get no answer for the series at all. */
export function unlistedInAnyOrder(blocks: string[], configuredZone: string): number[] {
  const order = listedOrder(blocks, configuredZone) ?? blocks.map((_, at) => at);
  return atLeftStarts(expansionOf(order.map(at => blocks[at]), configuredZone)).map(at => order[at]);
}

export function inListedOrder(icalData: string, configuredZone: string): string {
  const blocks = extractVEventBlocks(icalData);
  if (!blocks.some(hasRecurrenceId) || 'reason' in wholeSeries(icalData)) return icalData;
  const order = listedOrder(blocks, configuredZone);
  return order ? editVEvents(icalData, (_, at) => blocks[order[at]]) : icalData;
}

/** The moments `zone` shows at `clock`, a clock as if it were UTC: two where it comes twice, none where it is skipped. */
function momentsShownAt(clock: number, zone: string): number[] {
  const moments = [-DAY_MS, DAY_MS].map(by => clock - zoneOffsetMsAt(clock + by, zone));
  return [...new Set(moments)].filter(ms => ms + zoneOffsetMsAt(ms, zone) === clock);
}

/**
 * Whether a rule this server cannot step might give an occurrence of `master`, a series on floating time, at `ms`:
 * not before its start, nor at a time of day that is neither the start's nor one the rule sets.
 */
function mayStartAt(master: string, ms: number): boolean {
  const own = expandedStart(master, true);
  if (own === undefined || ms < expandedMs(own)) return own === undefined;
  const rule = parseICalValue(master, 'RRULE') ?? '';
  const part = (name: string) => new RegExp(`(?:^|;) *${name}=([^;]*)`, 'i').exec(rule)?.[1].trim().toUpperCase();
  const repeated = ['HOURLY', 'MINUTELY', 'SECONDLY'].indexOf(part('FREQ') ?? '');
  const timeOf = (at: number) => new Date(at).toISOString().slice(11, 19).split(':').map(Number);
  const [asked, given] = [ms, expandedMs(own)].map(timeOf);
  return ['BYHOUR', 'BYMINUTE', 'BYSECOND'].every((name, unit) => (
    part(name)?.split(',').map(Number).includes(asked[unit]) ?? (unit <= repeated || asked[unit] === given[unit])));
}

/**
 * How many starts have more than one occurrence, as a listing shows them. Where one of two is on
 * floating time and the other is not, they start together where their clocks do (`sharesClock`);
 * any other two do at one moment. An occurrence the rule is too far on to be stepped to is not counted.
 */
function startsListedTwice(blocks: string[], configuredZone: string): number {
  const expansion = expansionOf(blocks, configuredZone);
  if (!expansion) return 0;
  const { edited, master, givenAt, replaced } = expansion;
  const rows = edited.flatMap(({ at, start }) => {
    const shown = shownStart(withItsDates(blocks[at]), configuredZone);
    return start === undefined || shown === UNREADABLE_START ? [] : [{ start, shown, clock: clockOf(shown), isFloating: isOnFloatingTime(blocks[at]) }];
  });
  type Row = typeof rows[number];
  const [isFloating, isAllDay] = [isOnFloatingTime(master), startsOnADate(master)];
  /** Where the series' own occurrence would be that starts with this one. */
  const besideOwn = (row: Row): number[] => {
    if (row.isFloating === isFloating) return [row.start];
    const clock = Date.parse(`${row.clock}Z`);
    return isFloating || isAllDay ? [clock] : momentsShownAt(clock, configuredZone);
  };
  const given = givenAt(rows.flatMap(besideOwn));
  const isBesideOwn = (row: Row) => besideOwn(row).some(ms => !replaced.has(ms) && given(ms) === 'occurrence');
  const starts = rows.flatMap((row) => {
    const sameKind = rows.filter(other => other.isFloating === row.isFloating && other.start === row.start);
    if (sameKind.length > 1 || (row.isFloating === isFloating && isBesideOwn(row))) return [sameKind[0].shown];
    const isShared = isBesideOwn(row) || rows.some(other => other.isFloating !== row.isFloating && other.clock === row.clock);
    return isShared ? [row.clock] : [];
  });
  return new Set(starts.map(shown => (shown.length === 10 ? clockOf(shown) : shown))).size;
}

/**
 * How many starts a change of the series' times or rule leaves with more than one occurrence, or
 * undefined for none. Refuses, by the moments, one after which a read could not tell: every read here goes by what
 * the server lists and by `hiddenOccurrences`. Both lists hold the record's blocks in its own
 * order, before the change and after it.
 */
export function countSharedStarts(before: string[], after: string[], by: 'move' | 'rule', scope: SeriesScope, configuredZone: string, refuse: (reason: string) => InvalidInputError, movesNone = false): number | undefined {
  const all = hiddenStarts(after, configuredZone);
  const nameOf = (block: string) => { const key = placedKey(parseAllICalProperties(block, 'RECURRENCE-ID')[0]); return key && expandedMs(key); };
  const names = after.map(block => (hasRecurrenceId(block) ? nameOf(block) : undefined));
  const isCopied = ({ at }: HiddenStart) => names.indexOf(names[at]) !== names.lastIndexOf(names[at]);
  const [wasMaster, master] = [before, after].map(blocks => blocks.find(block => !hasRecurrenceId(block))!);
  // The calendar server places a clock with no zone as if it were UTC, so a series that leaves a named zone passes the starts kept as stored.
  const leavesZone = isInNamedZone(wasMaster);
  const isKept = (at: number) => startLineOf(before[at]) === startLineOf(after[at]);
  // One the rule cannot be stepped to stays unchecked, and is not refused where nothing moves that could meet it.
  const isUnstepped = ({ at, start, why }: HiddenStart) => movesNone && why === 'unchecked' && start !== undefined
    && !(leavesZone && isKept(at) && mayStartAt(master, start));
  const hidden = all.find(entry => (entry.why === 'unchecked' && !isUnstepped(entry)) || isCopied(entry));
  const startsWhere = (at: number) => {
    const [was, is] = [before[at], after[at]].map(block => shownStart(withItsDates(block), configuredZone));
    return was === is ? `starts at ${is}` : `would then start at ${is}`;
  };
  if (!hidden) {
    // A rule changes no edited occurrence's start, and a move is written in `listedOrder`.
    const wasUnlisted = unlistedInAnyOrder(before, configuredZone);
    const unlisted = by === 'rule' ? undefined : unlistedInAnyOrder(after, configuredZone).find(at => !wasUnlisted.includes(at));
    if (unlisted !== undefined) {
      throw refuse(`the edited occurrence of ${shownName(before[unlisted], configuredZone)}, which ${startsWhere(unlisted)}, and another would then have taken each other's starts, and the calendar server would not list both. `
        + `Give that occurrence another start first, with occurrence in place of ${scope}`);
    }
    return all.some(isUnstepped) ? undefined : startsListedTwice(after, configuredZone) || undefined;
  }
  const { at, why } = hidden;
  const of = `the edited occurrence of ${shownName(before[at], configuredZone)}`;
  if (why === 'unchecked') {
    const unchecked = `so whether the ${by === 'move' ? 'move' : 'new rule'} would leave it and another occurrence on one start cannot be checked`;
    const { steppable, isEnded } = seriesSteps(after, configuredZone);
    throw refuse(steppable || isEnded ? `the start of ${of} cannot be placed among the series' occurrences, ${unchecked}. Give it another start in Fastmail first`
      : `its repeat rule is not one this server can step through, and ${of} has a start of its own, ${unchecked}. Pass recurrenceRule too, with the whole rule the series is to have`);
  }
  // A write to one occurrence is refused while two edited copies stand for it, so only the web app can part the two.
  const already = hiddenStarts(before, configuredZone).find(was => was.at === at && was.why !== 'unchecked');
  throw refuse(`${of}, which ${already ? `starts at ${shownStart(before[at], configuredZone)}` : startsWhere(at)}, is stored in two edited copies, and the calendar server would not show both. Give it another start in Fastmail first`);
}

/** The mark on an edited occurrence of an all-day series that keeps a time or a length of its own; see `isDayStoredAsClock`. */
const WITHOUT_TIME = 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE';

/**
 * An edited occurrence whose series goes between all-day and timed, as the web app leaves it
 * (docs/fastmail-action-availability.md, "Editing a whole series"). `name` is its new
 * RECURRENCE-ID and `seriesStart` the series' new start line, whose length is `seriesLengthMs`;
 * `own` is what it has of its own, which it keeps: the value of its start and its length. In an
 * all-day series that makes it a clock with no zone, marked to be shown without it.
 */
export function switchedOccurrence(edited: string, name: string, seriesStart: string, seriesLengthMs: number, own: { start?: string; lengthMs?: number }): string {
  const fold = (line: string) => foldICalLine(line, detectLineEnding(edited));
  const valueOf = (line: string) => describeDateProperty(line).value;
  const wasAllDay = startsOnADate(edited);
  const params = seriesStart.slice('DTSTART'.length, findValueBoundary(seriesStart));
  const isMarked = !wasAllDay && (own.start !== undefined || own.lengthMs !== undefined);
  let written: string;
  if (wasAllDay) {
    // A date is midnight, and one stored as a clock goes back to that clock.
    const clock = own.start ?? valueOf(name);
    written = `DTSTART${params}:${clock.length === 8 ? `${clock}T000000` : clock}`;
  } else if (isMarked) {
    written = `DTSTART:${own.start ?? `${valueOf(name)}T000000`}`;
  } else written = `DTSTART${params}:${valueOf(name)}`;
  // Its own length stays in the unit it is in, as the web app leaves `P2D` on a timed occurrence.
  const length = own.lengthMs === undefined ? durationLine(seriesLengthMs, !wasAllDay)
    : parseAllICalProperties(edited, 'DURATION')[0] ?? durationLine(own.lengthMs, wasAllDay);
  let out = removeAllICalProperties(removeAllICalProperties(edited, 'DTEND'), 'SHOW-WITHOUT-TIME');
  for (const [property, line] of [['RECURRENCE-ID', name], ['DTSTART', written], ['DURATION', length]]) out = replaceICalProperty(out, property, fold(line));
  return isMarked ? replaceICalProperty(out, 'SHOW-WITHOUT-TIME', WITHOUT_TIME) : out;
}

/**
 * A block's reminders once its series goes between all-day and timed, where none of the old kind
 * can stand: `wanted` where the call gives them, else the calendar's defaults, which the server
 * adds to a block flagged for them beside `KEEP_DEFAULT_REMINDERS` (measured,
 * docs/fastmail-action-availability.md, "One occurrence's reminder and the default reminders").
 * `was` is the block before the switch, whose reminders are the ones a read showed. The defaults
 * the server is to supply again are not counted as replaced.
 */
export function switchedReminders(
  was: string, is: string, wanted: ReturnType<typeof coerceReminders>, login: string, lineEnding: string,
): { data: string; removed: string[]; replaced: CalendarReminder[] } {
  const lines = is.split(/\r?\n/);
  refuseFoldedComponentMarkers(lines);
  const { blocks } = scanAlarmBlocks(lines);
  const gone = storedReminders(was, login).stored.map(({ reminder }, i) => ({ reminder, raw: lines.slice(blocks[i].start, blocks[i].end + 1).join(lineEnding) }))
    .filter(({ reminder }) => wanted !== undefined || !reminder.default);
  for (const { start, end } of [...blocks].reverse()) lines.splice(start, end - start + 1);
  let data = replaceICalProperty(lines.join(lineEnding), 'X-JMAP-USEDEFAULTALERTS', wanted ? OWN_REMINDERS_FLAG : DEFAULT_REMINDERS_FLAG);
  if (wanted?.length) {
    const unsupported = wanted.findIndex(spec => spec.form === 'unsupported');
    if (unsupported !== -1) {
      throw new InvalidInputError(`reminders[${unsupported}] is marked unsupported, and a series that changes between all-day and timed keeps none of the reminders it had. Leave it out. Nothing was changed.`);
    }
    assertReminderForms(wanted, startsOnADate(data));
    if (wanted.some(spec => spec.action === 'email')) validateOrganizerUsername(login, 'the address an email reminder goes to');
    const added = wanted.flatMap(spec => reminderLines(spec as WritableReminderSpec, login, randomUUID(), secondsIntoDay(data)));
    data = insertBeforeEndVEvent(data, added.map(line => foldICalLine(line, lineEnding)).join(lineEnding));
  }
  return { data, removed: gone.map(g => g.raw), replaced: gone.map(g => g.reminder) };
}
