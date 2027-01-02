import { asksFloating, describeDateProperty, onOneClock, zoneState } from './caldav-date-frames.js';
import type { DatePropertyFrame } from './caldav-date-frames.js';
import { patchBlockReminders, patchEventFields, patchSeriesReminders } from './caldav-event-patch.js';
import { followsDefaultReminders, reminderState } from './caldav-event-reminders.js';
import { isTimeInUnknownZone } from './caldav-event-times.js';
import type { WrittenSides } from './caldav-event-times.js';
import { changesStart } from './caldav-guest-lines.js';
import { seriesOver } from './caldav-new-times.js';
import { numberedBlock } from './caldav-occurrence-edit.js';
import { expandedMs, isWrittenAlike, placedKey, startLineOf, startsTogether } from './caldav-occurrence-key.js';
import type { RuledSeries } from './caldav-occurrence-series.js';
import { organisedBlocks } from './caldav-scheduling.js';
import { blockTimes, describeFixedLength, hasSpareLengths, hasTwoZones, hasUnplacedSide, isDayStoredAsClock, lengthAsStored, lengthInWords, refuseLateEnd, refuseTwoZones, refuseUnreadableLength, sameLength, startsOnADate, unreadableSide, withItsDates, withLength } from './caldav-series-length.js';
import { countSharedStarts, inListedOrder, switchedOccurrence, switchedReminders } from './caldav-series-listing.js';
import { byClocksOf, byDigitsOf, datesOffListing, describeDateMove, describePastEnd, endOnNewDates, FREEING, readStartClockMs, refuseSeriesMove, refuseSeriesReframe, refuseUnknownZoneSwitch, ruleOnShownDates, utcDateOf } from './caldav-series-move.js';
import { changeSeriesPeople, NO_MAIL } from './caldav-series-people.js';
import { droppedParts, fieldValue, firstOccurrenceWas, isStoredRule, keepsStartTime, SERIES_TEXT_FIELDS, shownName, shownRule, shownStart, switchesKind, UNMOVABLE_NAME } from './caldav-series-request.js';
import { exclusionLines, refuseMixedForms, ruleEndingAtItsClock, ruleEndingWithItsDay, seriesWallMs, shiftedLine, withRuleEnd } from './caldav-series-shift.js';
import { ruleEnded, seriesStart, seriesSteps, steppableSeries } from './caldav-series-steps.js';
import type { SteppableSeries } from './caldav-series-steps.js';
import type { DateMove, DroppedParts, KindSwitch, ReminderChanges, ReminderOutcome, SeriesShift, WholeSeriesRequest, ZoneChange } from './caldav-series-types.js';
import { quietState, raisesNumber } from './caldav-stored-state.js';
import { normalizeTransparency, readTransparency, transpLine } from './caldav-transparency.js';
import type { CalendarRecurrenceRule } from './caldav-types.js';
import type { SeriesMail, UpdateEventFields } from './caldav-write-results.js';
import { isUsableTimezone, zoneNamesEqual } from './caldav-zones.js';
import { describeReminder, specReminder } from './calendar-reminders.js';
import { zoneOffsetMsAt } from './coerce.js';
import type { InvalidInputError } from './coerce.js';
import { editVEvents, extractVEventBlocks, hasRecurrenceId, withoutVEvents } from './ical-components.js';
import { formatICalDate, formatWallClockIso } from './ical-dates.js';
import { foldICalLine } from './ical-fold.js';
import { findValueBoundary } from './ical-line.js';
import { detectLineEnding, hasICalProperty, mapICalProperties, parseAllICalProperties, parseICalValue, removeAllICalProperties, replaceICalProperty } from './ical-properties.js';
import { byDayValue, parseRecurrenceRule, recurrenceRuleLine, ruleInWords, ruleUntilValue } from './ical-recurrence-rule.js';
import { icalNow, raisedSequence } from './ical-revision.js';
import { regenerateVTimezones, removeOrphanedVTimezones } from './ical-vtimezone.js';
import { byDayAfterMove } from './recurrence-step.js';

/** A whole-series change worked out in full, with nothing written. */
export interface WholeSeriesChange {
  data: string;
  /** The rule passed, unless it is the one the series has. */
  newRule?: CalendarRecurrenceRule;
  shift: SeriesShift;
  startSide?: WrittenSides[number];
  endSide?: WrittenSides[number];
  /** The series' first start before and after the change, as a read shows it. */
  firstStart: { before: string; after: string };
  dropped?: DroppedParts;
  unchanged?: true;
  /** See `describeFixedLength`; set where the call gave a time or a rule. */
  lengthNote?: string;
  reminderOutcome?: ReminderOutcome;
  reminderChanges?: ReminderChanges;
  mail: SeriesMail;
}

/**
 * The whole end state of a change to every occurrence, as the web app leaves it
 * (docs/fastmail-action-availability.md, "Editing a whole series"; none of it is assumed to be
 * the server's doing): a field reaches each edited occurrence whose value equalled the series'
 * old one, a move shifts every exclusion and every edited occurrence's name, and a rule's end
 * goes to the end of its day. A new rule keeps the exclusions and edited occurrences as stored.
 */
export function planWholeSeries(
  stored: string, series: RuledSeries, fields: UpdateEventFields, request: WholeSeriesRequest, configuredZone: string,
  refuse: (reason: string) => InvalidInputError,
): WholeSeriesChange {
  const { master, overrides } = series;
  const { endsRepeat, reminders, login } = request;
  let { rule } = request;
  const lineEnding = detectLineEnding(stored);
  const fold = (line: string) => foldICalLine(line, lineEnding);
  const givesTimes = fields.start !== undefined || fields.end !== undefined;
  if (givesTimes && !endsRepeat) {
    refuseSeriesReframe(master, fields, refuse);
    if (asksFloating(fields.timeZone)) refuseUnknownZoneSwitch(series, rule !== undefined, refuse);
  }

  // The one event left where the repeat goes is changed as an event that does not repeat is.
  const patched = patchEventFields(master, { ...fields, clearFields: fields.clearFields?.filter(f => f !== 'recurrenceRule') }, configuredZone, endsRepeat ? undefined : 'series');
  let { data: block } = patched;
  const { startSide, endSide } = patched;
  const frame = describeDateProperty(parseAllICalProperties(master, 'DTSTART')[0] ?? 'DTSTART:');
  const wallOf = (b: string, prop: 'DTSTART' | 'RECURRENCE-ID') => {
    const line = prop === 'DTSTART' ? startLineOf(b) : parseAllICalProperties(b, prop)[0];
    return line === undefined ? undefined : seriesWallMs(line, frame);
  };
  const hasOwnStart = (edited: string) => wallOf(edited, 'DTSTART') !== wallOf(edited, 'RECURRENCE-ID');
  const newStart = parseAllICalProperties(block, 'DTSTART')[0] ?? 'DTSTART:';
  const newFrame = describeDateProperty(newStart);
  const switches = !endsRepeat && switchesKind(master, fields.start);
  const rezones = givesTimes && !endsRepeat && !onOneClock(frame, newFrame);
  /** The series loses its zone, or goes from all-day to a time with none. */
  const losesZone = rezones && newFrame.frame === 'floating';
  const isUnknownZone = losesZone && isTimeInUnknownZone(parseAllICalProperties(master, 'DTSTART')[0]);
  /** A block as its times can be read, where the zone taken off is one this server cannot resolve. */
  const readable = (b: string) => (isUnknownZone ? byDigitsOf(b, frame) : b);
  const endsElsewhere = asksFloating(fields.timeZone) && !startsOnADate(master) && hasTwoZones(master);
  const endsUnplaced = endsElsewhere && hasUnplacedSide(master);
  const measured = endsUnplaced ? byClocksOf(master) : readable(master);
  // A new length goes to the occurrences that really ran as long as the series; where the call keeps its clocks, they are the length.
  const goesByClocks = endsUnplaced || (endsElsewhere && sameLength(byClocksOf(master), block));
  const isAsLong = (a: string, b: string) => (goesByClocks ? sameLength(byClocksOf(a), byClocksOf(b)) : sameLength(readable(a), readable(b)));
  /** The clock a listing shows a time stored in UTC at. */
  const shownClock = (ms: number) => formatWallClockIso(ms + zoneOffsetMsAt(ms, configuredZone)).replace(/[-:]/g, '');
  const clockMs = (b: string) => readStartClockMs(b, refuse);
  // A series stored in UTC becomes all-day by the date a listing shows its first occurrence on, not by UTC's.
  const dated = switches && frame.frame === 'utc' ? replaceICalProperty(master, 'DTSTART', fold(`DTSTART;TZID=${configuredZone}:${shownClock(clockMs(master))}`)) : master;
  const datedFrame = describeDateProperty(parseAllICalProperties(dated, 'DTSTART')[0] ?? 'DTSTART:');
  const dateOf = (b: string) => utcDateOf(clockMs(b));
  // A zone that cannot be resolved refuses any move, which is all the end in this is read for.
  const ruleZone = frame.tzid !== undefined && isUsableTimezone(frame.tzid) ? frame.tzid : configuredZone;
  const storedRule = parseRecurrenceRule(parseICalValue(master, 'RRULE')?.trim() ?? '', ruleZone, frame.frame);
  const blocks = extractVEventBlocks(stored);
  let byMs = 0;
  let isMoved = false;
  let datedRule = storedRule;
  let listed: SteppableSeries | undefined;
  if (givesTimes && !endsRepeat) {
    byMs = clockMs(block) - clockMs(master);
    const ofOtherKind = rezones && !losesZone ? overrides.find(edited => startsOnADate(edited) !== startsOnADate(master)) : undefined;
    if (ofOtherKind !== undefined) {
      throw refuse(`the edited occurrence of ${shownName(ofOtherKind, configuredZone)} is ${startsOnADate(master) ? 'timed' : 'all-day'}, `
        + `and this server does not ${switches ? `make a series ${startsOnADate(master) ? 'timed' : 'all-day'}` : 'change the time zone of a series'} that has such an occurrence. Make this change in Fastmail`);
    }
    const { steppable, isEnded } = seriesSteps([master], configuredZone);
    const follows = rule || steppable ? 'follows' : isEnded ? 'ended' : 'outside';
    isMoved = refuseSeriesMove(dated, block, datedFrame, { start: !!startSide, end: !!endSide }, follows, request.moveSeriesTo, dated !== master, request.fromOccurrence !== undefined, configuredZone, refuse);
    if ((byMs !== 0 || (rezones && !losesZone)) && !rule && !keepsStartTime(storedRule)) {
      throw refuse('its repeat rule sets times of day of its own, or cannot be read, so moving its start would not move every occurrence');
    }
    if (dated !== master) listed = steppable;
    if (dated !== master && !rule && storedRule) {
      datedRule = steppable || dateOf(dated) === dateOf(master) ? ruleOnShownDates(storedRule, dateOf(master), dateOf(dated)) : undefined;
      if (datedRule === undefined) {
        throw refuse(`its repeat rule goes by the dates in UTC, where ${request.fromOccurrence ? 'that' : 'the first'} occurrence is on ${dateOf(master)}, not ${dateOf(dated)} as list_calendar_events shows it, `
          + 'and this server cannot work out one rule for the dates listed. Pass recurrenceRule too, with the whole rule the series is to have');
      }
    }
  }
  const moves = byMs !== 0 || rezones;

  // One passed back is no change, however it is stored, one no new rule may be like included.
  if (rule && !moves && isStoredRule(master, rule, configuredZone)) rule = undefined;
  if (rule) {
    refuseUnreadableLength(block, 'start and end');
    // With a start that cannot be read there is no length to work out, and the rule's own check refuses that start.
    const times = hasSpareLengths(block) ? blockTimes(block) : undefined;
    if (times) block = withLength(block, times.lengthMs);
  }

  let dropped: DroppedParts | undefined;
  let ruleEnd: SeriesShift['ruleEnd'];
  /** From a start in UTC to the date it is on once all-day, before any move. */
  const toDateMs = listed ? Date.parse(dateOf(dated)) - clockMs(master) : 0;
  const lastDate = listed && !rule && listed.rule.until !== undefined ? endOnNewDates(listed, toDateMs, configuredZone) : undefined;
  let movedRule: DateMove['rule'];
  const endingOf = (line: string) => {
    if (losesZone && byMs === 0 && frame.frame !== 'date') return ruleEndingAtItsClock(line, frame);
    return lastDate === undefined ? ruleEndingWithItsDay(line, datedFrame, newFrame) : withRuleEnd(line, ruleUntilValue(lastDate, seriesStart(newFrame)));
  };
  if (endsRepeat) {
    const firstWas = firstOccurrenceWas(series, frame);
    dropped = { ...droppedParts(series), ...(firstWas ? { firstWas } : {}) };
    for (const name of ['RRULE', 'EXDATE']) block = removeAllICalProperties(block, name);
  } else {
    if (rule) {
      const at = { ...seriesStart(newFrame), untilZone: configuredZone };
      block = replaceICalProperty(block, 'RRULE', fold(recurrenceRuleLine(rule, at)));
    } else if (moves) {
      block = mapICalProperties(block, 'RRULE', (line) => {
        const ending = endingOf(line);
        if (ending === undefined) throw refuse('the end of its repeat rule is stored in a form that cannot be moved with the series');
        if (!storedRule || !datedRule || (!isMoved && datedRule === storedRule)) return ending;
        const byDay = isMoved ? byDayAfterMove(datedRule, dateOf(dated), dateOf(block)) : datedRule.byDay;
        const daysOf = (days: string[] | undefined) => days && [...days].sort().join();
        if (daysOf(byDay) === daysOf(storedRule.byDay)) return ending;
        movedRule = { before: ruleInWords(storedRule), after: ruleInWords({ ...storedRule, byDay }) };
        const boundary = findValueBoundary(ending) + 1;
        const parts = ending.slice(boundary).split(';')
          .flatMap(part => (!/^BYDAY=/i.test(part.trim()) ? [part] : byDay === undefined ? [] : [`BYDAY=${byDayValue(byDay)}`]));
        return `${ending.slice(0, boundary)}${parts.join(';')}`;
      });
      const [before, after] = [shownRule(master, configuredZone)?.until, shownRule(block, configuredZone)?.until];
      const [storedLine] = parseAllICalProperties(master, 'RRULE');
      // A switch between all-day and timed writes the end of the same date in the other form, which moves an end only where it was partway through its day.
      const keepsDay = switches && lastDate === undefined && (frame.frame === 'date' || ruleEndingWithItsDay(storedLine, datedFrame, datedFrame) === storedLine);
      if (before !== undefined && after !== undefined && before !== after && !keepsDay) ruleEnd = { before, after };
    }
  }

  /** A line of an exclusion or an edited occurrence moved with the series; undefined for one that cannot be. */
  const movedOrNone = (line: string, by: number, of: DatePropertyFrame, keepsZone = false) => {
    const shifted = shiftedLine(line, of, by, rezones && !keepsZone ? newStart : undefined);
    // Only a list of exclusions may hold more than one, and what is told of a move reads each.
    // Where the zone goes, what is left of a name is its clock, and its zone may be one that cannot be resolved.
    const placed = losesZone && shifted !== undefined ? shifted : line;
    const values = /^EXDATE[;:]/i.test(placed) ? exclusionLines(placed) : [placed];
    return values.some(value => placedKey(value) === undefined) ? undefined : shifted;
  };
  /** An exclusion or an edited occurrence's name moved with the series; one left where it was would name nothing. */
  const moved = (line: string) => {
    const shifted = movedOrNone(line, byMs, frame);
    if (shifted === undefined) throw refuse(UNMOVABLE_NAME);
    return shifted;
  };
  if (moves) block = mapICalProperties(block, 'EXDATE', line => moved(line));
  // A name in its alarm alone is no line that `moved` is given.
  if (moves && !endsRepeat && overrides.some(edited => parseAllICalProperties(edited, 'RECURRENCE-ID').length === 0)) throw refuse(UNMOVABLE_NAME);

  let reminderOutcome: ReminderOutcome | undefined;
  let reminderChanges: ReminderChanges | undefined;
  const oldReminders = reminders && reminderState(master, login);
  if (reminders && !switches) {
    const patch = endsRepeat ? patchBlockReminders : patchSeriesReminders;
    ({ data: block, outcome: reminderOutcome, changes: reminderChanges } = patch(master, block, reminders, request.replaceReminders, login, lineEnding));
    if (reminderOutcome && !endsRepeat) reminderOutcome.of = 'series';
  }

  const lengthMs = switches || (givesTimes && !sameLength(measured, block)) ? blockTimes(block)?.lengthMs : undefined;
  // An all-day length has no meaning on a timed occurrence, nor hours on an all-day one.
  const followsLength = (edited: string) => startsOnADate(edited) === startsOnADate(master) && isAsLong(edited, master);
  const keepOwn = endsRepeat ? 0 : overrides.filter(edited => (switches ? !sameLength(edited, master) : !followsLength(edited))).length;
  const cleared = new Set(fields.clearFields);
  const keepStart: NonNullable<ZoneChange['keepStart']> = [];
  const unreadOwnSide = (edited: string, side: 'end' | 'length') =>
    refuse(`the stored ${side} of the edited occurrence of ${shownName(edited, configuredZone)} cannot be read. Change that occurrence first, passing both start and end`);
  const refuseUnreadableOwn = (edited: string) => {
    const side = unreadableSide(edited);
    if (side) throw unreadOwnSide(edited, side);
  };
  /** For one with no `blockTimes`, though its end or length is in a form that can be read: an end can still be in a zone that cannot be resolved, or a length run past the year 9999. */
  const unreadOwnTime = (edited: string) => {
    const start = startLineOf(edited);
    if (start === undefined || !placedKey(start)) return refuse(`the start of the edited occurrence of ${shownName(edited, configuredZone)} cannot be read`);
    return lengthAsStored(edited) === undefined ? unreadOwnSide(edited, 'end')
      : refuse(`the edited occurrence of ${shownName(edited, configuredZone)} ends after the year 9999. Change that occurrence first, passing both start and end`);
  };
  const isOnSeriesClock = (edited: string) => onOneClock(describeDateProperty(startLineOf(edited) ?? 'DTSTART:'), frame);
  /** The date and clock a line is written at, whatever its zone; undefined for a date in a timed series, or a time in an all-day one. */
  const digitsOf = (line: string) => {
    const own = describeDateProperty(line);
    return (own.frame === 'date') === (frame.frame === 'date') ? seriesWallMs(line, own) : undefined;
  };
  /** Whether an edited occurrence's name is written at the later clock of an hour the series' zone skips, and its start at the same digits, in whatever zone. */
  const isNamedLate = (edited: string) => {
    const nameLine = parseAllICalProperties(edited, 'RECURRENCE-ID')[0];
    if (nameLine === undefined || !onOneClock(describeDateProperty(nameLine), frame)) return false;
    const digits = digitsOf(nameLine);
    return digits !== undefined && digits !== wallOf(edited, 'RECURRENCE-ID') && digits === digitsOf(startLineOf(edited) ?? 'DTSTART:');
  };
  /** The start line of an edited occurrence that a change of the series' clock, date or zone writes again; undefined for one that keeps its start. */
  const startAfterMove = (edited: string): string | undefined => {
    const startLine = startLineOf(edited);
    if (!moves || startLine === undefined) return undefined;
    const own = describeDateProperty(startLine);
    // Once the clock or date moves, the web app takes a start along by its digits, not by its moment, and with
    // neither moved leaves one in another form as stored (measured, docs/fastmail-action-availability.md,
    // "Editing a whole series").
    const digits = digitsOf(startLine);
    const movedStart = (by: number, of: DatePropertyFrame) => {
      const shifted = movedOrNone(startLine, by, of, !isOnSeriesClock(edited));
      if (shifted === undefined) throw refuse(`the start of the edited occurrence of ${shownName(edited, configuredZone)} is stored in a form that cannot be moved with the series. Give it another start in Fastmail first`);
      return shifted;
    };
    if (byMs !== 0 && digits !== undefined && digits === wallOf(edited, 'RECURRENCE-ID')) return movedStart(byMs, isOnSeriesClock(edited) ? frame : own);
    if (byMs !== 0 && isNamedLate(edited)) return movedStart(byMs, own);
    return rezones && isOnSeriesClock(edited) ? movedStart(0, own) : undefined;
  };
  /** Whether an edited occurrence has the form of a series that starts in no zone and ends in one, which the call takes off. */
  const losesEndZone = (edited: string) => {
    if (!endsElsewhere || frame.frame !== 'floating' || startLineOf(edited) === undefined || !isOnSeriesClock(edited) || !hasTwoZones(edited)) return false;
    const [end, seriesEnd] = [edited, master].map(b => zoneState(parseAllICalProperties(b, 'DTEND')[0]));
    if (end === seriesEnd) return true;
    refuseTwoZones(edited, 'An edited occurrence of this event', `Take the time zone off the occurrence of ${shownName(edited, configuredZone)} first, ${FREEING}`);
    return false;
  };
  const withoutEndZone = (edited: string) => {
    const lengthMs = blockTimes(byClocksOf(edited))?.lengthMs;
    if (lengthMs === undefined) throw unreadOwnTime(edited);
    if (lengthMs <= 0) throw refuse(`the edited occurrence of ${shownName(edited, configuredZone)} would end at or before it starts, by the clock times it is stored at. Take the time zone off that occurrence first, ${FREEING}`);
    return withLength(edited, lengthMs);
  };
  /** An edited occurrence with a time of its own, in an all-day series put on floating time, which the web app leaves as stored. */
  const isOwnTimed = (edited: string) => switches && losesZone && hasRecurrenceId(edited) && !startsOnADate(edited);
  const followed = (edited: string): string => {
    let out = edited;
    for (const [field, property] of SERIES_TEXT_FIELDS) {
      if ((fields[field] === undefined && !cleared.has(field)) || (switches && field === 'transparency')) continue;
      if (fieldValue(edited, property).trim() !== fieldValue(master, property).trim() || fieldValue(block, property) === fieldValue(master, property)) continue;
      const line = parseAllICalProperties(block, property)[0];
      out = replaceICalProperty(out, property, line === undefined ? null : fold(line));
    }
    if (!switches && reminders && reminderState(edited, login) === oldReminders) {
      const { data, outcome } = patchSeriesReminders(out, out, reminders, request.replaceReminders, login, lineEnding);
      out = data;
      if (outcome && reminderOutcome) reminderOutcome.removed = [...new Set([...reminderOutcome.removed, ...outcome.removed])];
    }
    if (isOwnTimed(edited)) return mapICalProperties(out, 'RECURRENCE-ID', line => moved(line));
    const own = blockTimes(readable(edited));
    const starts = wallOf(edited, 'DTSTART');
    const [startLine, nameLine] = [startLineOf(edited)!, parseAllICalProperties(edited, 'RECURRENCE-ID')[0]];
    // By the clock alone, a start in the second pass of a repeated hour would be the first's.
    const isOneMoment = () => isWrittenAlike(startLine, nameLine) || startsTogether(placedKey(startLine), placedKey(nameLine));
    const isAtItsOwn = starts !== undefined && starts === wallOf(edited, 'RECURRENCE-ID') && isOneMoment();
    if (switches) {
      refuseUnreadableOwn(edited);
      refuseMixedForms(edited, 'An edited occurrence of this event', 'Change that occurrence first, passing both start and end');
      // The new start and length can both be read, so only an end after the year 9999 leaves none.
      if (lengthMs === undefined) throw refuse('the first occurrence changed would end after the year 9999, so the edited ones cannot be changed with it. Pass an earlier start');
      if (!own) throw unreadOwnTime(edited);
      const ownLength = sameLength(edited, master) ? undefined : own.lengthMs;
      if (ownLength !== undefined) refuseTwoZones(edited, 'An edited occurrence of this event');
      const { frame: ownFrame, value } = describeDateProperty(startLine);
      return switchedOccurrence(out, moved(nameLine), newStart, lengthMs, { start: isAtItsOwn ? undefined : ownFrame === 'utc' ? shownClock(own.startMs) : value, lengthMs: ownLength });
    }
    // Before the start, whose refusal advises another start, no help where the name cannot be moved either.
    if (moves) out = mapICalProperties(out, 'RECURRENCE-ID', line => moved(line));
    const movedStart = startAfterMove(edited);
    const movesToo = movedStart !== undefined;
    if (rezones && !movesToo) keepStart.push({ of: shownName(edited, configuredZone), start: shownStart(withItsDates(edited), configuredZone) });
    if (movesToo) out = mapICalProperties(out, 'DTSTART', () => movedStart);
    const takesLength = lengthMs !== undefined && followsLength(edited);
    if (takesLength || movesToo) {
      refuseUnreadableOwn(edited);
      refuseMixedForms(edited, 'An edited occurrence of this event', 'Change that occurrence first, passing both start and end');
      refuseTwoZones(edited, 'An edited occurrence of this event', losesZone ? `Put the end of the occurrence of ${shownName(edited, configuredZone)} in its start's time zone first, in a call that passes occurrence with start, end and timeZone` : undefined);
    }
    if (takesLength || (movesToo && hasICalProperty(edited, 'DTEND'))) {
      if (!own) throw unreadOwnTime(edited);
      out = withLength(out, takesLength ? lengthMs : own.lengthMs);
    }
    return out;
  };

  let next = blocks.map(b => (!hasRecurrenceId(b) ? block : endsRepeat ? b : followed(losesEndZone(b) ? withoutEndZone(b) : b)));
  const zoneName = (d: DatePropertyFrame) => (d.frame === 'utc' ? 'UTC' : d.tzid ?? null);
  let switched: KindSwitch | undefined;
  if (switches) {
    const to = newFrame.frame === 'date' ? 'all-day' : 'timed';
    const isGiven = fields.transparency !== undefined || cleared.has('transparency');
    const transparency = fields.transparency !== undefined ? normalizeTransparency(fields.transparency) : cleared.has('transparency') || to === 'timed' ? 'busy' : 'free';
    const keepsOwn = (at: number) => isOwnTimed(blocks[at]);
    next = next.map((b, i) => (keepsOwn(i) && !isGiven ? b : cleared.has('transparency') ? replaceICalProperty(b, 'TRANSP', null)
      : readTransparency(b) === transparency ? b : replaceICalProperty(b, 'TRANSP', transpLine(transparency))));
    const reset = next.map((b, i) => (keepsOwn(i) && !reminders ? { data: b, removed: [], replaced: [] } : switchedReminders(blocks[i], b, reminders, login, lineEnding)));
    next = reset.map(r => r.data);
    const replaced = [...new Map(reset.flatMap(r => r.replaced).map(r => [describeReminder(r), r])).values()];
    const keptTimed = next.filter(isDayStoredAsClock).length;
    const left = blocks.filter(isOwnTimed).length;
    const defaults = reminders ? {} : { defaultsFor: to, ...(keptTimed ? { keptTimed } : {}), ...(left ? { keptOwn: left } : {}) };
    reminderChanges = { added: reminders ? reminders.map(specReminder) : [], removed: replaced, ...defaults };
    reminderOutcome = {
      removed: [...new Set(reset.flatMap(r => r.removed))], leftDefaults: reminders !== undefined && followsDefaultReminders(master), unsupportedKept: 0, of: 'series',
      replaced, ...defaults,
    };
    const edited = blocks.flatMap((b, i) => {
      if (!hasRecurrenceId(b)) return [];
      const { value } = describeDateProperty(parseAllICalProperties(next[i], 'DTSTART')[0]);
      const start = shownStart(withItsDates(next[i]), configuredZone);
      const hasOwn = hasOwnStart(b);
      return [{
        of: shownName(b, configuredZone), start, clock: formatICalDate(value) ?? start,
        isMidnight: to === 'timed' && hasOwn && !keepsOwn(i) && value.endsWith('T000000'), isRedated: to === 'all-day' && hasOwn && shownStart(b, configuredZone).slice(0, 10) !== start,
      }];
    });
    const midnight = edited.filter(e => e.isMidnight);
    const redated = edited.filter(e => e.isRedated);
    const shownAs = (list: typeof edited) => list.map(({ of, start }) => ({ of, start }));
    const now = listed && steppableSeries([block], configuredZone);
    // One deleted is on no date, and one with a start of its own is told among the edited ones.
    const named = [...exclusionLines(master), ...overrides.filter(hasOwnStart).flatMap(b => parseAllICalProperties(b, 'RECURRENCE-ID'))];
    const skip = new Set(named.flatMap((line) => { const key = placedKey(line); return key ? [expandedMs(key)] : []; }));
    const otherDates = listed && now && datesOffListing(listed, now, { shown: toDateMs, all: byMs }, skip, configuredZone);
    const isShownZone = losesZone || (newFrame.tzid !== undefined && !zoneNamesEqual(newFrame.tzid, configuredZone));
    switched = {
      to, from: shownStart(master, configuredZone), transparency,
      ...(!isGiven && blocks.some((b, i) => !keepsOwn(i) && readTransparency(b) !== transparency) ? { byDefault: true } : {}),
      ...(edited.length ? { edited: shownAs(edited) } : {}), ...(midnight.length ? { midnight: midnight.map(({ of, clock }) => ({ of, start: clock })) } : {}),
      ...(isShownZone ? { zone: zoneName(newFrame) } : {}),
      ...(left ? { left: { count: left, ...(isGiven ? {} : { keepsFreeBusy: true as const }) } } : {}),
      ...(redated.length ? { redated: shownAs(redated) } : {}),
      ...(otherDates ? { otherDates: { ...otherDates, ...(isMoved ? { isMoved: true as const } : {}) } } : {}),
      ...(movedRule && !isMoved ? { rule: movedRule } : {}),
    };
  }
  const { fromOccurrence: from } = request;
  const people = changeSeriesPeople(request.people, {
    of: from ? 'fromOccurrence' : 'series', stored: from ? extractVEventBlocks(from.stored) : blocks, others: from && extractVEventBlocks(from.earlier),
    end: after => seriesOver(from ? from.stored : stored, [after.join('\n'), ...(from ? [from.earlier] : [])], configuredZone, request.nowMs),
  }, blocks, next, blocks.indexOf(master), !from && changesStart(master, block), after => (endsRepeat ? after.filter(b => !hasRecurrenceId(b)) : after));
  next = people.next;
  if (switched?.left) {
    const besidesName = (b: string) => removeAllICalProperties(b, 'RECURRENCE-ID');
    if (blocks.every((b, i) => !isOwnTimed(b) || besidesName(b) === besidesName(next[i]))) switched.left.isWhole = true;
  }
  const sharedStarts = !(moves || rule) ? undefined : countSharedStarts(blocks, next, moves ? 'move' : 'rule', request.fromOccurrence ? 'fromOccurrence' : 'series', configuredZone, refuse, losesZone && byMs === 0);
  const raises = endsRepeat || next.some((b, i) => raisesNumber(blocks[i], b));
  const unchanged = !raises && next.every((b, i) => quietState(b, login) === quietState(blocks[i], login));
  if (from) refuseLateEnd(block, unchanged, refuse);
  const now = raises ? icalNow() : undefined;
  const sequence = raisedSequence(blocks)! - (raises ? 0 : 1);
  let data = organisedBlocks(editVEvents(stored, (_, i) => numberedBlock(next[i], sequence, now, lineEnding)), people.mail);
  if (endsRepeat) data = withoutVEvents(data, hasRecurrenceId);
  if (givesTimes || rule || endsRepeat) data = removeOrphanedVTimezones(regenerateVTimezones(data, lineEnding, rule ? 'refuse' : 'as-forever'));
  if (moves) data = inListedOrder(data, configuredZone);
  const firstStart = { before: shownStart(master, configuredZone), after: shownStart(block, configuredZone) };
  const pastUntil = moves && ruleEnded([block], configuredZone) ? shownRule(block, configuredZone)?.until : undefined;
  const rezoned = rezones && !switches;
  const retimed = switches || !moves ? [] : blocks.flatMap((b, i) => {
    if (!hasRecurrenceId(b) || (!rezoned && isOnSeriesClock(b) && !isNamedLate(b))) return [];
    const [was, is] = [shownStart(b, configuredZone), shownStart(next[i], configuredZone)];
    return was === is ? [] : [{ of: shownName(b, configuredZone), start: is }];
  });
  const endZoneName = endsElsewhere && frame.frame === 'floating' ? zoneName(describeDateProperty(parseAllICalProperties(master, 'DTEND')[0])) : null;
  const endsFreed = endsRepeat ? 0 : overrides.filter(losesEndZone).length;
  const newLengthMs = lengthMs ?? (switches ? lengthAsStored(block) : undefined);
  const { fewer, more } = moves && !isMoved && !rule ? describeDateMove(blocks.map(readable), next, true, configuredZone) : {};
  return {
    data, newRule: rule, startSide, endSide, lengthNote: endsRepeat || !(startSide || endSide || rule) ? undefined : describeFixedLength(block), reminderOutcome, reminderChanges, dropped, ...(unchanged ? { unchanged } : {}),
    mail: unchanged ? NO_MAIL : people.mail,
    firstStart,
    shift: {
      ...(newLengthMs === undefined ? {}
        : { length: { before: lengthInWords(blockTimes(measured)?.lengthMs ?? lengthAsStored(master)), after: lengthInWords(newLengthMs), ...(keepOwn ? { keepOwn } : {}) } }),
      ...(ruleEnd ? { ruleEnd } : {}),
      ...(endZoneName === null ? {} : { endZone: { name: endZoneName, ...(endsFreed ? { edited: endsFreed } : {}) } }),
      ...(!rezoned && retimed.length ? { tookAlong: retimed } : {}),
      ...(switched ? { switched } : {}),
      ...(fewer || more ? { recount: { ...(fewer ? { fewer } : {}), ...(more ? { more } : {}) } } : {}),
      ...(sharedStarts ? { sharedStarts } : {}),
      ...(rezoned ? { zone: { before: zoneName(frame), after: zoneName(newFrame), from: firstStart.before, ...(retimed.length ? { retimed } : {}), ...(keepStart.length ? { keepStart } : {}),
        ...(losesZone && byMs !== 0 ? { clock: { before: formatWallClockIso(clockMs(master)), after: formatWallClockIso(clockMs(block)) } } : {}) } } : {}),
      ...(isMoved ? { move: { from: firstStart.before, ...(movedRule ? { rule: movedRule } : {}), ...describeDateMove(blocks.map(readable), next, !rule, configuredZone) } } : {}),
      ...(pastUntil !== undefined ? { pastEnd: describePastEnd(next, pastUntil) } : {}),
    },
  };
}
