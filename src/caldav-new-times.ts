import { asksFloating, describeDateProperty, describeWrittenEnd, describeWrittenSide, FLOATING, hasNoZone, skippedClock, validateDateConsistency } from './caldav-date-frames.js';
import { displayInstant } from './caldav-display-clock.js';
import { SeriesTimesError, settleSeriesClock } from './caldav-event-times.js';
import type { WrittenSides } from './caldav-event-times.js';
import { expandedMs, placedKey, readOccurrenceKey, startLineOf } from './caldav-occurrence-key.js';
import type { OccurrenceKey } from './caldav-occurrence-key.js';
import { expandedStart } from './caldav-series-clock.js';
import { seriesEndMs, seriesExtent } from './caldav-series-end.js';
import { blockTimes, describeFixedLength, durationLine, startsOnADate, withItsDates } from './caldav-series-length.js';
import { valueLines } from './caldav-series-shift.js';
import { MAX_ZONE_OFFSET_MS, seriesStart, veventEnd } from './caldav-series-steps.js';
import type { CalendarRecurrenceRule } from './caldav-types.js';
import { DATE_ONLY_EVENT_VALUE } from './caldav-window.js';
import type { SkippedStart, UpdateEventFields } from './caldav-write-results.js';
import { classifyWrittenSide } from './caldav-write-text.js';
import { describeUntrustedAt, echoCallerText, etcGmtOffsetNote, InvalidInputError, resolveCalendarInstantMs, resolveUsableTimezone, validateCallerTimezone, ZONE_ECHO_LIMIT, zoneOffsetMsAt } from './coerce.js';
import { getDefaultTimezone } from './email-formatter.js';
import { extractVEventBlocks, hasRecurrenceId } from './ical-components.js';
import { isVEventBegin } from './ical-content-lines.js';
import { formatICalDate, formatWallClockIso, isStoredTime, plainClockIn, validateAndFormatICalDate, WALL_CLOCK_ISO_RE } from './ical-dates.js';
import { foldICalLine } from './ical-fold.js';
import { hasICalProperty, parseAllICalProperties, parseICalValue } from './ical-properties.js';
import { coerceRecurrenceRule, recurrenceRuleLine } from './ical-recurrence-rule.js';
import { collectZoneInstants, referencedZoneTzids, regenerateVTimezones } from './ical-vtimezone.js';
import { formatDateTimeProperty, settleSecondPass } from './ical-write-dates.js';
import type { WriteTarget } from './ical-write-dates.js';
import { storedParamFault } from './ical-zone-params.js';
import { generateVTimezone } from './vtimezone.js';

/** `wasRunning`: a series over once the call is done, and not before it, so that its guests still hold an occurrence to come. */
export type ScopeEnd = { endMs?: number; ended: boolean; wasRunning?: true; /** Neither that it is over nor that it is not can be told. */ isUnknown?: true };

/** Whether every one of the records a call leaves of the one it is `stored` as is over by `nowMs`, by `seriesEndMs`. */
export function seriesOver(stored: string, left: string[], configuredZone: string, nowMs: number): ScopeEnd {
  const [before, ...ends] = [stored, ...left].map(record => seriesEndMs(record, configuredZone));
  if (ends.some(end => end === undefined)) return { ended: false };
  const endMs = Math.max(...ends as number[]);
  const ended = endMs < nowMs;
  return { endMs, ended, ...(ended && !(before !== undefined && before < nowMs) ? { wasRunning: true as const } : {}) };
}

/**
 * When a repeating invitation is over. Where its last occurrence cannot be worked out, an end date
 * long enough past still shows that it is (`seriesExtent`). `reading` is `stored` without extra
 * dates that repeat the rule's, or that nothing here can tell from those.
 */
export function invitationOver(stored: string, reading: string, configuredZone: string, nowMs: number): ScopeEnd {
  const over = seriesOver(reading, [reading], configuredZone, nowMs);
  if (over.endMs !== undefined) return over;
  const blocks = extractVEventBlocks(reading);
  const master = blocks.find(block => !hasRecurrenceId(block))!;
  const ends = blocks.map(block => veventEnd(withItsDates(block), configuredZone, nowMs).endMs);
  const hasEnd = /(?:^|;)\s*(?:COUNT|UNTIL)=/i.test(parseICalValue(master, 'RRULE') ?? '');
  if (!hasEnd || ends.some(end => end !== undefined && end >= nowMs)) return { ended: false };
  const msOf = (key: OccurrenceKey | undefined) => (key === undefined ? NaN : expandedMs(key));
  const lengths = blocks.map((block, i) => (ends[i] ?? NaN) - msOf(expandedStart(block, true)));
  const extra = extractVEventBlocks(stored).flatMap(block => valueLines(block, 'RDATE')).map(line => msOf(placedKey(line)));
  // The widest offset covers a clock or date with no zone, read in UTC here.
  const endMs = Math.max(seriesExtent(blocks, configuredZone).to ?? NaN, ...extra) + Math.max(...lengths) + MAX_ZONE_OFFSET_MS;
  return endMs < nowMs ? { endMs, ended: true } : { ended: false, isUnknown: true };
}

/** The zone a change names for an event: `FLOATING` where it takes the event's zone off, and undefined where that asks for what the event already is. */
export function changedEventCallerZone(timeZone: unknown, vevent: string): string | undefined {
  if (!asksFloating(timeZone)) return validateCallerTimezone(timeZone);
  return hasNoZone(vevent) ? undefined : FLOATING;
}

/**
 * The fields of a call whose `timeZone` takes the zone off `block`, with the times to write: the
 * ones given, or the clocks `block` has, as the web app keeps them (measured,
 * docs/fastmail-action-availability.md, "Taking the time zone off an event"). It shows a single event stored in UTC on
 * the account's clock, given as `utcZone`, and a series on UTC's. A stored length stands for the end.
 */
export function withClocksKept(fields: UpdateEventFields, block: string, utcZone = 'UTC'): UpdateEventFields {
  const { start, end, timeZone } = fields;
  if (!asksFloating(timeZone) || hasNoZone(block) || (start !== undefined && end !== undefined)) return fields;
  if (start !== undefined || end !== undefined) {
    const [passed, other] = start === undefined ? ['end', 'start'] : ['start', 'end'];
    throw new InvalidInputError(`timeZone "floating" takes the time zone off the start and the end together, and ${passed} was passed without ${other}. `
      + 'Pass both, as plain clock times, or neither, to keep the clock times the event has. Nothing was changed.');
  }
  const refuse = (why: string) => new InvalidInputError(`timeZone "floating" was passed with no times, and ${why}. Pass both start and end, as plain clock times. Nothing was changed.`);
  if (startsOnADate(block)) throw refuse('this event is all-day, so it has no clock times to keep');
  const clockOf = (line: string | undefined, side: 'start' | 'end') => {
    const { frame, value } = describeDateProperty(line ?? 'DTSTART:');
    if (line === undefined || storedParamFault(line) !== undefined || !isStoredTime(value)) throw refuse(`the stored ${side} cannot be read, so there is no clock time to keep`);
    const clock = formatICalDate(value)!.replace(/Z$/, '');
    if (frame !== 'utc') return clock;
    const ms = Date.parse(`${clock}Z`);
    return formatWallClockIso(ms + zoneOffsetMsAt(ms, utcZone));
  };
  const endLine = parseAllICalProperties(block, 'DTEND')[0];
  const kept = { start: clockOf(startLineOf(block), 'start'), ...(endLine === undefined ? {} : { end: clockOf(endLine, 'end') }) };
  // One stored with no length keeps having none.
  if (kept.end !== undefined && (kept.end < kept.start || (kept.end === kept.start && blockTimes(block)?.lengthMs !== 0))) {
    throw refuse(`the clock times it would keep, ${kept.start} to ${kept.end}, end at or before they start`);
  }
  return { ...fields, ...kept };
}

type NewEventTimes = { start: string; end: string; timeZone?: string | null };

/**
 * Create's refusals for the times of an event about to repeat, read off the block as it will be
 * stored, whichever call wrote them. An event stored in UTC is refused too: create never makes a
 * series there, whose occurrences would change clock time when daylight saving does. `keptEnd` is
 * the stored end line whose instant the call kept, where it had one.
 */
export function refuseStoredSeriesTimes(vevent: string, keptEnd: string | undefined): void {
  const startLine = parseAllICalProperties(vevent, 'DTSTART')[0];
  const start = startLine === undefined ? undefined : describeDateProperty(startLine);
  if (start?.frame === 'utc') {
    throw new SeriesTimesError('This event\'s times are stored in UTC, and a repeating event is kept on the clock of a time zone, so that its occurrences keep their time of day. '
      + 'Pass a new start or end too, which writes both in the configured time zone, or pass both with timeZone. Nothing was changed.');
  }
  const end = keptEnd === undefined ? undefined : describeDateProperty(keptEnd);
  const endKey = keptEnd === undefined ? undefined : readOccurrenceKey(keptEnd);
  if (end?.frame === 'zoned' && endKey?.kind === 'instant' && plainClockIn(endKey.ms, end.tzid!) !== formatICalDate(end.value)) {
    throw new SeriesTimesError(`A repeating event cannot end at "${formatICalDate(end.value)}", as this one is stored: daylight saving skips that time that day in time zone `
      + `"${describeUntrustedAt(end.tzid, ZONE_ECHO_LIMIT)}". Pass another end too. Nothing was changed.`);
  }
  if (hasICalProperty(vevent, 'DTEND')) throw new SeriesTimesError('This event\'s start or end cannot be read, so it cannot be made to repeat here. Nothing was changed.');
}

/** `skippedStart`, for a plan of a write that leaves `startLine`. */
export function toldSkippedStart(startLine: string | undefined, configuredZone: string): { skippedStart?: SkippedStart } {
  const skipped = startLine === undefined ? undefined : skippedClock(startLine);
  return skipped ? { skippedStart: { falls: displayInstant(skipped.ms, configuredZone), clock: skipped.clock, zone: skipped.zone } } : {};
}

/** A new event's `timeZone`, refused beside a start or end that names its own zone (#157). */
function newEventCallerZone(event: NewEventTimes): string | undefined {
  if (event.timeZone === undefined) return undefined;
  const callerZone = asksFloating(event.timeZone) ? FLOATING : validateCallerTimezone(event.timeZone);
  rejectTimezoneConflict(event.start, 'start');
  rejectTimezoneConflict(event.end, 'end');
  return callerZone;
}

/**
 * The start and end lines a new event is stored with. A plain clock is read in `callerZone`, else
 * the configured zone, and written in that zone, or as given with none where that is `FLOATING`;
 * a Z/offset value names its own instant and is written as that zone's clock (#257). A `repeating` event's go by `settleSeriesClock`, and it is
 * stored with a length, the time that passes, in place of an end.
 */
function writeNewTimes(event: NewEventTimes, callerZone: string | undefined, configuredZone: string, repeating: boolean) {
  const isFloating = callerZone === FLOATING;
  const zone = isFloating ? configuredZone : callerZone ?? configuredZone;
  const target: WriteTarget = isFloating ? { kind: 'floating' } : { kind: 'zone', tzid: zone, zone, source: callerZone ? 'caller' : 'default' };
  const readZone = isFloating ? null : zone;
  const sides: WrittenSides = [
    { label: 'start', propName: 'DTSTART', formatted: formatDateTimeProperty('DTSTART', event.start, target, readZone, configuredZone, '\r\n') },
    { label: 'end', propName: 'DTEND', formatted: formatDateTimeProperty('DTEND', event.end, target, readZone, configuredZone, '\r\n') },
  ];
  if (repeating) settleSeriesClock(sides, 'A repeating event', zone, () => zone, target);
  else settleSecondPass(sides, [], () => zone, '\r\n');
  const [startFormatted, endFormatted] = sides.map(side => side.formatted);

  // Classified from the serialized lines, as update does, so both reject the same pairs.
  const startFrame = describeWrittenSide(startFormatted);
  const endFrame = describeWrittenEnd(endFormatted, zone);
  const instants = repeating && startFormatted.ms !== undefined && endFormatted.ms !== undefined;
  validateDateConsistency(startFrame, endFrame, instants ? startFormatted.ms! < endFormatted.ms! : undefined);
  const block = ['BEGIN:VEVENT', startFormatted.line, endFormatted.line, 'END:VEVENT'].join('\r\n');
  return {
    startLine: startFormatted.line,
    endLine: repeating ? durationLine(blockTimes(block)!.lengthMs, startFrame.frame === 'date') : endFormatted.line,
    startFrame, endFrame,
    end: classifyWrittenSide({ ...sides[1], zone }, configuredZone),
    lengthNote: repeating ? describeFixedLength(block) : undefined,
    // A second-pass end has no clock its zone's instants can be read from; the length covers it.
    zonedSides: endFormatted.secondPass ? [{ label: 'start', frame: startFrame }] : [{ label: 'start', frame: startFrame }, { label: 'end', frame: endFrame }],
  };
}

/**
 * Everything a new event stores about when it happens, with every refusal its times or its rule
 * can raise, so that the approval preview refuses what the write does.
 */
export function planNewTimes(event: NewEventTimes, rule: CalendarRecurrenceRule | undefined) {
  const callerZone = newEventCallerZone(event);
  // Create's default for a designator-less value, so it is written floating only when asked (#157).
  const configuredZone = resolveUsableTimezone(getDefaultTimezone());
  const times = writeNewTimes(event, callerZone, configuredZone, rule !== undefined);
  const { startLine, endLine, startFrame, endFrame } = times;
  const ruleLine = rule && foldICalLine(recurrenceRuleLine(rule, { ...seriesStart(startFrame), untilZone: configuredZone }));

  // RFC 5545 §3.6.5 requires a VTIMEZONE for every TZID a component uses. A `text/calendar`
  // PUT — the only body type this server sends — gets none from Cyrus, so this generates one
  // instead (see vtimezone.ts). For what a CalDAV PUT does and does not reach on the platform
  // side, and why, see docs/conventions.md's "The VTIMEZONE residual" (#166).
  const zoneTzids = referencedZoneTzids([startFrame, endFrame]);
  const instants = collectZoneInstants(times.zonedSides);
  let definitionLines = instants.length === 0 ? [] : Array.from(
    zoneTzids,
    tzid => generateVTimezone(tzid, Math.min(...instants), Math.max(...instants), '\r\n'),
  ).flatMap(block => block.split('\r\n'));
  if (ruleLine) {
    // A series' definition has to reach its last occurrence.
    const bare = ['BEGIN:VCALENDAR', ...definitionLines, 'BEGIN:VEVENT', startLine, endLine, ruleLine, 'END:VEVENT', 'END:VCALENDAR'];
    const covered = regenerateVTimezones(bare.join('\r\n'), '\r\n', 'refuse').split('\r\n');
    definitionLines = covered.slice(1, covered.findIndex(isVEventBegin));
  }
  return { ...times, configuredZone, zone: seriesStart(startFrame).zone, ruleLine, definitionLines };
}

/**
 * Whether a new event's times are wrong with or without a repeat rule (an end before the start),
 * rather than ones only a series cannot have. A time zone definition's limits are not looked at.
 */
export function newTimesRefused(event: NewEventTimes): boolean {
  try {
    writeNewTimes(event, newEventCallerZone(event), resolveUsableTimezone(getDefaultTimezone()), true);
    return false;
  } catch (err) {
    return !(err instanceof SeriesTimesError);
  }
}

/**
 * The repeat rule a create with these arguments would write, or undefined for none; throws what
 * the create would throw for the rule or the times. An `until` that has a time is given on the
 * event's own clock, with that clock's zone as `untilZone` unless the value carries Z or an offset.
 * `skippedStart` is `WritePlan`'s.
 */
export function newSeriesRule(
  event: NewEventTimes & { recurrenceRule?: unknown },
): { rule: CalendarRecurrenceRule; untilZone?: string; skippedStart?: SkippedStart } | undefined {
  const rule = coerceRecurrenceRule(event.recurrenceRule);
  if (!rule) return undefined;
  const { configuredZone, zone, startLine } = planNewTimes(event, rule);
  return { ...ruleOnClockOf(rule, zone, configuredZone), ...toldSkippedStart(startLine, configuredZone) };
}

/** A rule for the approval preview, a time in its `until` given on the clock of the series' `zone`, or as it is where there is none. */
export function ruleOnClockOf(rule: CalendarRecurrenceRule, zone: string | undefined, configuredZone: string): { rule: CalendarRecurrenceRule; untilZone?: string } {
  if (rule.until === undefined || zone === undefined || DATE_ONLY_EVENT_VALUE.test(rule.until)) return { rule };
  const until = displayInstant(resolveCalendarInstantMs(rule.until, configuredZone), zone);
  return { rule: { ...rule, until }, ...(WALL_CLOCK_ISO_RE.test(until) ? { untilZone: zone } : {}) };
}

/**
 * `timeZone` only qualifies a designator-less value; with a `Z`/offset or a date-only value it
 * is a contradiction, and is rejected rather than ignored (docs/conventions.md). Runs before
 * anything is written.
 *
 * Validates under `start`/`end`, as the formatting call downstream does, so a malformed date
 * gets one rejection sentence whether or not `timeZone` was passed.
 */
function rejectTimezoneConflict(value: string, label: 'start' | 'end'): void {
  const serialized = validateAndFormatICalDate(value, label);
  // Echoed although validated: validation tested `value.trim()`, and `.trim()` strips U+2028,
  // so leading line separators survive into `value` itself.
  if (/^\d{8}$/.test(serialized)) {
    throw new InvalidInputError(
      `timeZone cannot be combined with a date-only ${label} ("${echoCallerText(value)}") — an all-day value has ` +
      `no time zone. Drop timeZone, or pass ${label} with a time component for it to qualify.`
    );
  }
  if (serialized.endsWith('Z')) {
    throw new InvalidInputError(
      `timeZone cannot be combined with ${label === 'end' ? 'an' : 'a'} ${label} that already carries Z or a UTC offset ("${echoCallerText(value)}") ` +
      `— that value already names a fixed instant of its own. Drop timeZone, or pass ${label} as a ` +
      `bare wall-clock value (no Z, no offset) for timeZone to qualify.`
    );
  }
}

/** `changedEventCallerZone` for a call, refused beside times it cannot qualify, or with none. */
export function checkedCallerZone({ timeZone, start, end }: UpdateEventFields, vevent: string): string | undefined {
  if (timeZone === undefined) return undefined;
  const callerZone = changedEventCallerZone(timeZone, vevent);
  const isFloating = asksFloating(timeZone);
  if (callerZone !== undefined && !isFloating && start === undefined && end === undefined) {
    throw new InvalidInputError(
      `timeZone was supplied ('${callerZone}'${etcGmtOffsetNote(callerZone)}) but neither start nor end was. timeZone only ` +
      "qualifies a start/end value being written in this same call — it cannot be applied to a " +
      "stored value on its own. Pass both start and end, as that zone's clock times, alongside timeZone to re-zone the event, " +
      "or drop timeZone."
    );
  }
  for (const [label, value] of [['start', start], ['end', end]] as const) {
    if (value === undefined) continue;
    if (isFloating && validateAndFormatICalDate(value, label).endsWith('Z')) {
      throw new InvalidInputError(`timeZone "floating" cannot be combined with ${label === 'end' ? 'an' : 'a'} ${label} that carries Z or a UTC offset ("${echoCallerText(value)}"): `
        + 'that is a moment, and a time with no time zone is only a clock time. Pass start and end as plain clock times, with no Z and no offset. Nothing was changed.');
    }
    rejectTimezoneConflict(value, label);
  }
  return callerZone;
}
