import { describeDateProperty, FLOATING, skippedClock, zoneState } from './caldav-date-frames.js';
import { displayInstant } from './caldav-display-clock.js';
import { classifyWrittenLine } from './caldav-event-display.js';
import { followsDefaultReminders, reminderState, withoutDefaultAlarms } from './caldav-event-reminders.js';
import { planNewTimes, ruleOnClockOf } from './caldav-new-times.js';
import { endingByClocks, movedEndLine, numberedBlock } from './caldav-occurrence-edit.js';
import { expandedMs, isNamed, placedKey } from './caldav-occurrence-key.js';
import type { ProvenOccurrence } from './caldav-occurrence-resolve.js';
import { wholeSeries } from './caldav-occurrence-series.js';
import type { RuledSeries } from './caldav-occurrence-series.js';
import { occurrenceMapKey } from './caldav-series-clock.js';
import { hasOtherInReach, occurrenceEndMs } from './caldav-series-end.js';
import { blockTimes, clockChangeIn, lengthInWords, sameLength, unreadableSide, withItsDates, withLength } from './caldav-series-length.js';
import { inListedOrder } from './caldav-series-listing.js';
import { utcDateOf } from './caldav-series-move.js';
import type { WholeSeriesChange } from './caldav-series-plan.js';
import { fieldValue, occurrenceNameKey, SERIES_TEXT_FIELDS, shownName, shownRule, shownStart, UNREADABLE_START } from './caldav-series-request.js';
import { exclusionLines, refuseMixedForms } from './caldav-series-shift.js';
import { seriesStart, steppableSeries } from './caldav-series-steps.js';
import type { DroppedParts, FromOccurrence, SeriesEnd, SeriesShift, WholeSeriesRequest } from './caldav-series-types.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { classifyWrittenSide, LISTED_OCCURRENCES } from './caldav-write-text.js';
import { zoneNamesEqual } from './caldav-zones.js';
import { canonicalZoneName, resolveCalendarInstantMs, zoneOffsetMsAt } from './coerce.js';
import type { InvalidInputError } from './coerce.js';
import { paramName, paramValue } from './ical-attendees.js';
import { editVEvents, extractVEventBlocks, hasRecurrenceId, insertBeforeEndVEvent, withoutVEvents } from './ical-components.js';
import { DAY_MS, formatICalDate, formatWallClockIso, icalUtc, plainClockIn } from './ical-dates.js';
import { foldICalLine } from './ical-fold.js';
import { findValueBoundary, splitPropertyLine } from './ical-line.js';
import { detectLineEnding, mapICalProperties, parseAllICalProperties, parseICalValue, removeAllICalProperties, replaceICalProperty } from './ical-properties.js';
import { parseRecurrenceRule } from './ical-recurrence-rule.js';
import { icalNow, raisedSequence } from './ical-revision.js';
import { regenerateVTimezones, removeOrphanedVTimezones } from './ical-vtimezone.js';
import { lastOccurrence, occurrencePosition, walk } from './recurrence-step.js';

/** A stored series as the two it becomes when it is cut before one of its occurrences. */
export interface SeriesCut {
  /** The record without that occurrence and the later ones, its number raised and its link to the later series written. */
  earlierWith: (nextUid: string) => string;
  /** The record of a series that starts at that occurrence, with the later edited and deleted ones; nothing else of it is changed. `losesZone` where the call takes its zone off. */
  later: (losesZone?: boolean) => string;
  ends: SeriesEnd;
  /** How many deleted and edited occurrences are among the later ones. */
  parts: DroppedParts;
  /** How many occurrences a counted rule has left for the later series. */
  remaining?: number;
}

export const newEventUid = () => `${Date.now()}-${Math.random().toString(36).slice(2)}@fastmail-mcp`;

export const NOT_STEPPED = 'its repeat rule is not one create_calendar_event could make, so this server cannot work out where to cut the series';

/** An RRULE line whose end is `end`, a part such as `COUNT=3`, in place of the one it has. */
function ruleLineEnding(line: string, end: string): string {
  const boundary = findValueBoundary(line) + 1;
  const parts = line.slice(boundary).split(';').map(part => part.trim()).filter(part => part !== '' && !/^(COUNT|UNTIL)=/i.test(part));
  return `${line.slice(0, boundary)}${[...parts, end].join(';')}`;
}

const relationType = (line: string) => {
  const param = splitPropertyLine(line)?.head.slice(1).find(p => paramName(p) === 'RELTYPE');
  return param === undefined ? undefined : paramValue(param).toUpperCase();
};

/** `block` with one link of this kind, to the record of the id `uid` holds as it is stored. */
function linkedBlock(block: string, type: 'FIRST' | 'NEXT', uid: string): string {
  const lineEnding = detectLineEnding(block);
  const others = parseAllICalProperties(block, 'RELATED-TO').filter(line => relationType(line) !== type);
  return insertBeforeEndVEvent(removeAllICalProperties(block, 'RELATED-TO'),
    [...others, `RELATED-TO;RELTYPE=${type}:${uid}`].map(line => foldICalLine(line, lineEnding)).join(lineEnding));
}

/** `occurrenceEndMs` for the occurrence a series is cut at, all-day ones that end past the year 9999 included. */
function laterEndMs(master: string, clock: string, startMs: number, configuredZone: string): number | undefined {
  const { frame } = describeDateProperty(parseAllICalProperties(master, 'DTSTART')[0]);
  const endMs = occurrenceEndMs(master, clock, frame === 'zoned' || frame === 'utc' ? configuredZone : 'UTC');
  // An end no later than the start is read as a day.
  return endMs ?? (frame === 'date' ? startMs + (blockTimes(master)?.lengthMs || DAY_MS) : undefined);
}

/**
 * Cut a series before one of its occurrences, as the web app's "This and all future occurrences"
 * does (measured, docs/fastmail-action-availability.md, under that heading). Which side a
 * deleted or edited occurrence is on goes by the occurrence it stands for, wherever it starts
 * itself. The series is one `steppableSeries` takes, with a number that can be raised.
 */
export function cutSeries(stored: string, { master, overrides }: RuledSeries, { resolved, shown }: Pick<ProvenOccurrence, 'resolved' | 'shown'>, configuredZone: string, refuse: (reason: string) => InvalidInputError, verb: 'change' | 'delete'): SeriesCut {
  const steppable = steppableSeries([master], configuredZone);
  const startLine = parseAllICalProperties(master, 'DTSTART')[0];
  const chosenClock = formatICalDate(resolved.value)?.replace(/Z$/, '');
  if (!steppable || startLine === undefined || chosenClock === undefined) throw refuse(NOT_STEPPED);
  const { rule, at } = steppable;
  const { frame } = describeDateProperty(startLine);
  const targetMs = expandedMs(resolved.target);
  // A delete with occurrence needs another occurrence near that one; a change does not.
  const isAnyShown = [...shown.keys()].some(key => key !== occurrenceMapKey(resolved.target));
  const alone = () => (verb === 'change' || isAnyShown || hasOtherInReach([master, ...overrides], steppable, targetMs) ? 'Pass occurrence in place of fromOccurrence'
    : 'This server cannot delete that one by itself, because no other occurrence is near enough for it to find: delete it in Fastmail');
  const found = occurrencePosition(rule, at, at.zone === undefined ? chosenClock : new Date(targetMs).toISOString().replace('.000Z', 'Z'));
  if (found.kind === 'limit') throw refuse('that occurrence is too far on for this server to work out which one of the series it is');
  if (found.kind === 'not-an-occurrence') throw refuse(`that occurrence is an edited one on a date the repeat rule does not give, so the series cannot be cut there. ${alone()}, or name another one`);
  const { position } = found;
  if (position === 1) throw refuse(`that is its first occurrence. To ${verb} every occurrence, pass series: true in place of fromOccurrence`);

  const isLater = (line: string) => {
    const key = placedKey(line);
    if (!key) throw refuse('a deleted or edited occurrence of it is stored in a form that cannot be placed before or after that one');
    return expandedMs(key) >= targetMs;
  };
  const isLaterBlock = (block: string) => hasRecurrenceId(block) && isLater(parseAllICalProperties(block, 'RECURRENCE-ID')[0]);
  const exclusions = exclusionLines(master);
  const deleted = new Set(exclusions.flatMap((line) => { const key = placedKey(line); return key?.kind === resolved.target.kind ? [expandedMs(key)] : []; }));
  const instantOf = (wallMs: number) => (at.zone === undefined ? wallMs : resolveCalendarInstantMs(formatWallClockIso(wallMs), at.zone));
  let previousMs = 0;
  const last = lastOccurrence(rule, at);
  const isLast = last.kind === 'last' && last.position === position;
  // Beside the last one, an edited occurrence on a later date the rule does not give is left too.
  let isAnyLeft = !overrides.every(block => (isLast ? isNamed(block, targetMs) : isLaterBlock(block)));
  walk(rule, at, (wallMs, n) => {
    if (n === position) return true;
    previousMs = wallMs;
    isAnyLeft ||= !deleted.has(instantOf(wallMs));
    return false;
  });
  if (isLast && (isAnyLeft || verb === 'change')) throw refuse(`that is its last occurrence. ${alone()}`);
  if (!isAnyLeft) throw refuse(`every occurrence before that one has been deleted. To ${verb} every occurrence left, pass series: true in place of fromOccurrence`);

  const endMs = rule.until !== undefined && !deleted.has(instantOf(previousMs)) ? previousMs : Date.parse(chosenClock.length === 10 ? chosenClock : `${chosenClock}Z`) - DAY_MS;
  const endDay = formatWallClockIso(endMs).slice(0, 10).replace(/-/g, '');
  const end = rule.count !== undefined ? `COUNT=${position - 1}`
    : `UNTIL=${frame === 'date' ? `${endDay}T000000Z` : icalUtc(instantOf(endMs))}`;
  const remaining = rule.count === undefined ? undefined : rule.count - position + 1;

  const lineEnding = detectLineEnding(stored);
  const fold = (line: string) => foldICalLine(line, lineEnding);
  const withExclusions = (block: string, keep: (line: string) => boolean) => {
    if (exclusions.every(keep)) return block;
    const kept = parseAllICalProperties(block, 'EXDATE').flatMap((line) => {
      const values = exclusionLines(`BEGIN:VEVENT\n${line}\nEND:VEVENT`).filter(keep).map(value => value.slice(findValueBoundary(value) + 1));
      return values.length ? [`${line.slice(0, findValueBoundary(line))}:${values.join(',')}`] : [];
    });
    const bare = removeAllICalProperties(block, 'EXDATE');
    return kept.length ? insertBeforeEndVEvent(bare, kept.map(fold).join(lineEnding)) : bare;
  };
  const partOf = (block: string, drops: (block: string) => boolean) => withoutVEvents(editVEvents(stored, b => (hasRecurrenceId(b) ? b : block)), drops);

  const ended = withExclusions(mapICalProperties(master, 'RRULE', line => ruleLineEnding(line, end)), line => !isLater(line));
  const blocks = [master, ...overrides];
  const sequence = raisedSequence(blocks)!;
  const now = icalNow();
  const earlierWith = (nextUid: string) => {
    const linked = editVEvents(partOf(ended, isLaterBlock), b => linkedBlock(numberedBlock(b, sequence, now, lineEnding), 'NEXT', nextUid));
    return removeOrphanedVTimezones(regenerateVTimezones(linked, lineEnding, 'as-forever', true));
  };

  const later = (losesZone = false) => {
    let block = replaceICalProperty(master, 'DTSTART', fold(`${startLine.slice(0, findValueBoundary(startLine))}:${resolved.value}`));
    const endLine = parseAllICalProperties(master, 'DTEND')[0];
    // One that cannot be read goes on as it is, for the call to replace.
    if (endLine !== undefined && !unreadableSide(master)) {
      refuseMixedForms(master, 'This event', 'Change the series first, passing both start and end with series: true');
      const endsAt = laterEndMs(master, chosenClock, targetMs, configuredZone);
      if (endsAt === undefined) throw refuse('its end cannot be read');
      block = replaceICalProperty(block, 'DTEND', fold(movedEndLine(endLine, frame, targetMs, endsAt)));
      // Here an end would give the later ones another length, so it is a length, as a changed start of a series has.
      if (zoneState(startLine) === zoneState(endLine) && clockChangeIn(block) !== undefined) block = withLength(block, endsAt - targetMs);
    }
    if (losesZone) block = endingByClocks(block, master);
    if (remaining !== undefined) block = mapICalProperties(block, 'RRULE', line => ruleLineEnding(line, `COUNT=${remaining}`));
    block = withExclusions(block, isLater);
    return partOf(block, b => hasRecurrenceId(b) && !isLaterBlock(b));
  };

  return {
    earlierWith, later, remaining,
    ends: rule.count !== undefined ? { count: position - 1 } : { until: shownRule(ended, configuredZone)?.until ?? 'an unreadable time' },
    parts: { exclusions: new Set(exclusions.filter(isLater).map(occurrenceNameKey)).size, edited: overrides.filter(isLaterBlock).length },
  };
}

/**
 * The later part of a cut series as a record of its own, once the call's change is made on it.
 * It starts at the number the original had, and links to the first series of the chain, as the web
 * app's does (measured). A block on the calendar's default reminders is sent without the alarms
 * the server supplied, the form measured on a new record.
 */
export function asNewSeries(data: string, original: string, uid: string, configuredZone: string): string {
  const lineEnding = detectLineEnding(data);
  const blocks = extractVEventBlocks(original);
  const master = blocks.find(b => !hasRecurrenceId(b))!;
  const firstLink = parseAllICalProperties(master, 'RELATED-TO').find(line => relationType(line) === 'FIRST');
  const first = firstLink === undefined ? parseICalValue(master, 'UID')!.trim() : firstLink.slice(findValueBoundary(firstLink) + 1).trim();
  const sequence = raisedSequence(blocks)! - 1;
  const now = icalNow();
  const next = editVEvents(data, (block) => {
    const bare = followsDefaultReminders(block) ? withoutDefaultAlarms(block) : block;
    return linkedBlock(numberedBlock(replaceICalProperty(bare, 'UID', foldICalLine(`UID:${uid}`, lineEnding)), sequence, now, lineEnding), 'FIRST', first);
  });
  return inListedOrder(removeOrphanedVTimezones(regenerateVTimezones(next, lineEnding, 'as-forever')), configuredZone);
}

/**
 * What a call leaves the first occurrence of the later series of its own, where it was edited on
 * its own, and what the call did to the series without that. As in the web app, the change is
 * judged against the series' values and reaches such an occurrence only where it still had them
 * (measured). It keeps a value passed where a read shows it as before; a new time zone, or a switch
 * between all-day and timed, can give it a start or a length that is neither that nor the series'.
 */
export function toldOfFirst(
  before: string, after: string, fields: UpdateEventFields, { reminders, login }: WholeSeriesRequest, shift: SeriesShift, configuredZone: string,
): { keeps?: Omit<NonNullable<FromOccurrence['keeps']>, 'under'>; shift: SeriesShift } {
  const keyOf = (block: string, name: string) => { const line = parseAllICalProperties(block, name)[0]; const key = line === undefined ? undefined : placedKey(line); return key && expandedMs(key); };
  const firstOf = (data: string) => {
    const { master, overrides } = wholeSeries(data) as RuledSeries;
    const first = keyOf(master, 'DTSTART');
    return { master, own: overrides.find(block => first !== undefined && keyOf(block, 'RECURRENCE-ID') === first) };
  };
  const [{ master: series, own: was }, { master, own }] = [before, after].map(firstOf);
  if (was === undefined || own === undefined) return { shift };
  const names = { title: 'title', description: 'description', location: 'location', transparency: 'free/busy' };
  const isKept = (valueOf: (block: string) => unknown) => valueOf(own) !== valueOf(master) && valueOf(own) === valueOf(was);
  const timesOf = (block: string) => blockTimes(withItsDates(block));
  const startOf = (block: string) => shownStart(withItsDates(block), configuredZone);
  const lengthOf = (block: string) => timesOf(block)?.lengthMs;
  const [passesLength, losesLength] = [fields.end !== undefined || shift.length !== undefined, lengthOf(own) !== lengthOf(was)];
  const hasOwnStart = fields.start !== undefined && timesOf(own)?.startMs !== timesOf(master)?.startMs;
  const keepsStart = hasOwnStart && startOf(own) === startOf(was);
  const what = [
    ...SERIES_TEXT_FIELDS.filter(([field, property]) => (fields[field] !== undefined || fields.clearFields?.includes(field)) && isKept(block => fieldValue(block, property))).map(([field]) => names[field]),
    ...(keepsStart ? ['start'] : []),
    ...(passesLength && isKept(lengthOf) ? ['length'] : []),
    ...(reminders && isKept(block => reminderState(block, login)) ? ['reminders'] : []),
  ];
  const now = {
    ...(hasOwnStart && !keepsStart ? { start: startOf(own) } : {}),
    ...(passesLength && losesLength && lengthOf(own) !== lengthOf(master) ? { length: lengthInWords(lengthOf(own)) } : {}),
  };
  const hasNow = Object.keys(now).length > 0;

  // What is told of that one is not told again of the series.
  const others = <K extends string>(of: Partial<Record<K, Array<{ of: string; start: string }>>>, ...keys: K[]) => (now.start === undefined && !keepsStart ? {}
    : Object.fromEntries(keys.map((key) => { const list = of[key]?.filter(one => one.of !== shownName(was, configuredZone)); return [key, list?.length ? list : undefined]; })));
  const { zone, switched, length } = shift;
  const keepOwn = (length?.keepOwn ?? 0) - (losesLength && !sameLength(was, series) ? 1 : 0);
  return {
    ...(what.length || hasNow ? { keeps: { what, ...(hasNow ? { now } : {}) } } : {}),
    shift: {
      ...shift,
      ...(length ? { length: { before: length.before, after: length.after, ...(keepOwn > 0 ? { keepOwn } : {}) } } : {}),
      ...(zone ? { zone: { ...zone, ...others(zone, 'retimed', 'keepStart') } } : {}),
      ...others(shift, 'tookAlong'),
      ...(switched ? { switched: { ...switched, ...others(switched, 'edited', 'midnight', 'redated') } } : {}),
    },
  };
}

/** The dates, as a listing shows them, on which both of two series have an occurrence, the first of them bounded. */
export function datesOnBoth(earlier: string, later: string, configuredZone: string): FromOccurrence['bothOn'] {
  const shownDate = (ms: number) => utcDateOf(ms + zoneOffsetMsAt(ms, configuredZone));
  const datesOf = (data: string, fromMs: number, toMs: number) => {
    const { master, overrides } = wholeSeries(data) as RuledSeries;
    const named = [...exclusionLines(master), ...overrides.flatMap(b => parseAllICalProperties(b, 'RECURRENCE-ID'))];
    const gone = new Set(named.flatMap((line) => { const key = placedKey(line); return key ? [expandedMs(key)] : []; }));
    const dates = new Set(overrides.map(b => shownStart(withItsDates(b), configuredZone)).filter(start => start !== UNREADABLE_START).map(start => start.slice(0, 10)));
    const steppable = steppableSeries([master], configuredZone);
    if (steppable) {
      const { rule, at } = steppable;
      walk(rule, at, (wallMs) => {
        if (wallMs > toMs) return true;
        if (wallMs < fromMs) return false;
        const ms = at.zone === undefined ? wallMs : resolveCalendarInstantMs(formatWallClockIso(wallMs), at.zone);
        if (!gone.has(ms)) dates.add(at.zone === undefined ? utcDateOf(ms) : shownDate(ms));
        return false;
      });
    }
    return dates;
  };
  const msOf = (dates: Iterable<string>) => [...dates].map(date => Date.parse(date)).filter(ms => !Number.isNaN(ms));
  // An edited occurrence of the later series can be before its start.
  const from = Math.min(...msOf(extractVEventBlocks(later).map(b => shownStart(withItsDates(b), configuredZone).slice(0, 10))));
  // A clock in the series' zone and the date a listing shows are at most two days apart.
  const kept = datesOf(earlier, from - 2 * DAY_MS, Infinity);
  const last = msOf(kept).reduce((a, b) => Math.max(a, b), -Infinity);
  const both = [...datesOf(later, -Infinity, last + 3 * DAY_MS)].filter(date => kept.has(date)).sort();
  return both.length ? { count: both.length, first: both.slice(0, LISTED_OCCURRENCES) } : undefined;
}

/** What a whole-series change says of itself, and what of it is in the plan alone. */
export function toldChange({ startSide, endSide, newRule, unchanged, reminderOutcome, shift, lengthNote }: WholeSeriesChange, master: string, configuredZone: string) {
  const start = parseAllICalProperties(master, 'DTSTART')[0];
  const rule = unchanged ? undefined : newRule;
  // A new rule repeats the stored start, at another time than a read shows where that is skipped.
  const startLine = startSide?.formatted.line ?? (rule ? start : undefined);
  return {
    startLine,
    repeats: rule && ruleOnClockOf(rule, start && seriesStart(describeDateProperty(start)).zone, configuredZone),
    result: {
      start: startLine !== undefined && (startSide || skippedClock(startLine)) ? classifyWrittenLine(startLine, configuredZone) : undefined,
      end: endSide ? classifyWrittenSide(endSide, configuredZone) : undefined,
      ...(reminderOutcome ? { reminders: reminderOutcome } : {}),
      ...(Object.keys(shift).length ? { series: shift } : {}),
      ...(lengthNote ? { lengthNote } : {}),
    },
  };
}

/**
 * Whether create_calendar_event would make this series again from its times and repeat rule, asked
 * of create's own checks.
 */
export function isRemakeable(master: string, configuredZone: string): boolean {
  const startLine = parseAllICalProperties(master, 'DTSTART')[0];
  const times = blockTimes(master);
  if (startLine === undefined || times === undefined) return false;
  const d = describeDateProperty(startLine);
  const start = formatICalDate(d.value)?.replace(/Z$/, '');
  if (start === undefined) return false;
  const endMs = times.startMs + times.lengthMs;
  // `blockTimes` counts a floating clock as UTC.
  const zone = d.frame === 'zoned' ? d.tzid! : 'UTC';
  const endClock = d.frame === 'date' ? '' : plainClockIn(endMs, zone);
  // Create takes an end in the second pass of a repeated hour with its offset, which goes with no `timeZone`.
  const timed = endClock === 'second-pass' && zoneNamesEqual(zone, configuredZone) ? { start, end: displayInstant(endMs, zone) }
    : { start, end: endClock, timeZone: d.frame === 'floating' ? FLOATING : canonicalZoneName(zone) };
  try {
    const rule = parseRecurrenceRule(parseICalValue(master, 'RRULE')?.trim() ?? '', configuredZone, d.frame);
    if (rule === undefined) return false;
    planNewTimes(d.frame === 'date' ? { start, end: formatWallClockIso(endMs).slice(0, 10) } : timed, rule);
    return true;
  } catch {
    // Any refusal means create would not make it, and none may stop the delete this is asked for.
    return false;
  }
}
