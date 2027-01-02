import { describeDateProperty, describeStoredSide, describeWrittenEnd, describeWrittenSide, FLOATING, isAnotherZone, isWrittenFloating, skippedClock, validateDateConsistency, zoneState } from './caldav-date-frames.js';
import { readOccurrenceKey, startLineOf } from './caldav-occurrence-key.js';
import { blockTimes, hasSpareLengths, refuseTwoZones, refuseUnreadableLength, startsOnADate, unreadableSide, withLength, withLinesOf } from './caldav-series-length.js';
import { switchesKind } from './caldav-series-request.js';
import { refuseMixedForms } from './caldav-series-shift.js';
import { timesState } from './caldav-stored-state.js';
import { isUsableTimezone, normalizeZoneForComparison } from './caldav-zones.js';
import { describeUntrustedAt, echoCallerText, InvalidInputError, ZONE_ECHO_LIMIT } from './coerce.js';
import { DAY_MS, formatICalDate, isStoredTime, plainClockIn, validateAndFormatICalDate } from './ical-dates.js';
import { foldICalLine } from './ical-fold.js';
import { parseAllICalProperties, removeAllICalProperties, replaceICalProperty } from './ical-properties.js';
import { formatDateTimeProperty, settleSecondPass } from './ical-write-dates.js';
import type { WriteTarget } from './ical-write-dates.js';
import { inheritableStoredTzid, sideOf } from './ical-zone-params.js';

export type WrittenSides = Parameters<typeof settleSecondPass>[0];

/**
 * Whose new times an update writes, where a repeating event is concerned (#146): one occurrence's,
 * a whole series' (which keeps its zone, UTC included), or those of an event about to repeat.
 */
export type SeriesTimes = 'occurrence' | 'series' | 'new-series';

/**
 * The start/end lines an update writes (#257). A plain value is read in `timeZone`, else the
 * configured zone; a Z/offset value names its own instant. With `timeZone` and both sides, the
 * event moves to that zone. Otherwise each side is written in the event's own frame for it:
 * - a named zone: that zone's clock, under the TZID as stored;
 * - floating: a plain value without `timeZone` stays the clock given; with `timeZone`, the
 *   configured zone's clock, still floating; a Z/offset value, the configured zone with its TZID;
 * - UTC or all-day: the configured zone with its TZID. On a UTC event the stored side left alone
 *   is rewritten too, as the same instant on that clock, so the pair stays in one form.
 */
export function writeUpdatedTimes(
  vevent: string,
  start: string | undefined,
  end: string | undefined,
  callerZone: string | undefined,
  configuredZone: string,
  lineEnding: string,
  ofSeries?: SeriesTimes,
): WrittenSides {
  const configured: WriteTarget = {
    kind: 'zone', tzid: configuredZone, zone: configuredZone, source: callerZone === undefined ? 'default' : 'configured',
  };
  const storedLine = (prop: 'DTSTART' | 'DTEND'): string | undefined => parseAllICalProperties(vevent, prop)[0];
  const unresolvable = (prop: 'DTSTART' | 'DTEND', tzid: string, consequence: string) => new InvalidInputError(
    `The stored ${sideOf(prop)} is in time zone "${describeUntrustedAt(tzid, ZONE_ECHO_LIMIT)}", which this server cannot resolve, ` +
    `so ${consequence}. Pass both start and end with no Z or offset and with timeZone, ` +
    'which writes the event in that zone instead, ' +
    'or both as date-only values.',
  );
  const targets = new Map<'start' | 'end', WriteTarget>();

  const write = (label: 'start' | 'end', propName: 'DTSTART' | 'DTEND', value: string): WrittenSides[number] => {
    const readZone = callerZone ?? configuredZone;
    const put = (target: WriteTarget, from: string | null) => {
      targets.set(label, target);
      return { label, propName, formatted: formatDateTimeProperty(propName, value, target, from, configuredZone, lineEnding) };
    };
    if (callerZone === FLOATING) return put({ kind: 'floating' }, null);
    // On a whole series the zone it is already in keeps the spelling it has.
    // One date is no time to read a zone off, so a start alone that makes an all-day series timed takes the zone named.
    const givesZone = start !== undefined && (end !== undefined || (ofSeries === 'series' && startsOnADate(vevent)));
    const isSeriesZone = () => ofSeries === 'series' && !isAnotherZone(describeDateProperty(storedLine('DTSTART') ?? 'DTSTART:'), callerZone!);
    if (callerZone && givesZone && !isSeriesZone()) {
      return put({ kind: 'zone', tzid: callerZone, zone: callerZone, source: 'caller' }, callerZone);
    }
    // A date-only value is written as it is, so it reads nothing stored.
    if (/^\d{8}$/.test(validateAndFormatICalDate(value, label))) return put(configured, readZone);
    // A DURATION-based event has no DTEND, so its end is in the start's frame.
    const ownProp = storedLine(propName) === undefined ? 'DTSTART' : propName;
    const line = storedLine(ownProp);
    const stored = line === undefined ? undefined : describeDateProperty(line);
    if (stored?.frame === 'utc' && (ofSeries === 'series' || (ofSeries === 'occurrence' && start === undefined))) return put({ kind: 'utc' }, readZone);
    // Read before the frame, so a line whose parameters cannot be read is refused, never guessed.
    const tzid = line === undefined || stored?.frame === 'utc' ? undefined : inheritableStoredTzid(ownProp, line);
    if (tzid !== undefined && stored?.frame === 'zoned') {
      const zone = normalizeZoneForComparison(stored.tzid!);
      if (!isUsableTimezone(zone)) throw unresolvable(ownProp, stored.tzid!, `the new ${label} cannot be converted into it`);
      return put({ kind: 'zone', tzid, zone, source: 'stored' }, readZone);
    }
    const isFloating = stored?.frame === 'floating' || (ofSeries === 'occurrence' && isWrittenFloating(vevent));
    if (isFloating && !/Z$/.test(validateAndFormatICalDate(value, label))) {
      return put({ kind: 'floating' }, callerZone ?? null);
    }
    // A UTC side beside a side left alone in a named zone goes into that zone, not a third one.
    if (stored?.frame === 'utc' && (start === undefined) !== (end === undefined)) {
      const partnerProp = propName === 'DTSTART' ? 'DTEND' : 'DTSTART';
      const partnerLine = storedLine(partnerProp);
      const partner = partnerLine === undefined ? undefined : describeDateProperty(partnerLine);
      const partnerTzid = partner?.frame === 'zoned' ? inheritableStoredTzid(partnerProp, partnerLine!) : undefined;
      const partnerZone = partnerTzid === undefined ? undefined : normalizeZoneForComparison(partner!.tzid!);
      if (partnerZone !== undefined && !isUsableTimezone(partnerZone)) {
        throw unresolvable(partnerProp, partner!.tzid!, `the new ${label} cannot be written in the same zone`);
      }
      if (partnerZone !== undefined) {
        return put({ kind: 'zone', tzid: partnerTzid!, zone: partnerZone, source: 'stored' }, readZone);
      }
    }
    return put(configured, readZone);
  };

  const sides: WrittenSides = [];
  if (start !== undefined) sides.push(write('start', 'DTSTART', start));
  if (end !== undefined) sides.push(write('end', 'DTEND', end));

  const othersStoredUtc: boolean[] = [];
  if (sides.length === 1) {
    const [only] = sides;
    const otherLabel = only.label === 'start' ? 'end' : 'start';
    const otherProp = only.propName === 'DTSTART' ? 'DTEND' : 'DTSTART';
    const otherLine = storedLine(otherProp);
    const other = otherLine === undefined ? undefined : describeDateProperty(otherLine);
    // The side left alone is checked as the passed side's own line is: a parameter that cannot be
    // read hides its zone, and the order check would then stand down.
    if (otherLine !== undefined && (other?.frame === 'zoned' || other?.frame === 'floating')) {
      inheritableStoredTzid(otherProp, otherLine);
    }
    // A stored UTC side goes into the zone the passed side was written in, so the pair keeps one
    // zone. A date-only value has no instant, and an unreadable stored value names none; the
    // frame check then refuses the pair.
    const into = targets.get(only.label);
    if (other?.frame === 'utc' && /^\d{8}T\d{6}Z$/.test(other.value) && only.formatted.ms !== undefined
      && into?.kind === 'zone') {
      targets.set(otherLabel, into);
      sides.push({
        label: otherLabel,
        propName: otherProp,
        formatted: formatDateTimeProperty(otherProp, formatICalDate(other.value)!, into, into.zone, configuredZone, lineEnding),
        rewritten: true,
      });
    } else if (other) {
      othersStoredUtc.push(other.frame === 'utc');
    }
  }
  const zoneOf = (label: 'start' | 'end') => {
    const target = targets.get(label);
    return target?.kind === 'zone' ? target.zone : configuredZone;
  };
  if (ofSeries) {
    for (const side of sides) side.zone = zoneOf(side.label);
    settleSeriesClock(sides, ofSeries === 'occurrence' ? 'An occurrence of a repeating event' : 'A repeating event', callerZone ?? configuredZone, zoneOf, targets.get('start'));
  } else settleSecondPass(sides, othersStoredUtc, zoneOf, lineEnding);
  return sides;
}

/** Refuses to keep a stored end not after the time a skipped start of `vevent`, as it is listed, really falls, which would leave no length. */
function refuseEndBeforeSkippedStart(vevent: string): void {
  const [start, storedStart, storedEnd] = [startLineOf(vevent), ...['DTSTART', 'DTEND'].map(name => parseAllICalProperties(vevent, name)[0])];
  const skipped = start === undefined ? undefined : skippedClock(start);
  const end = storedEnd === undefined ? undefined : readOccurrenceKey(storedEnd);
  if (!skipped || end?.kind !== 'instant' || end.ms > skipped.ms) return;
  const storedAs = start === storedStart ? '' : ` (stored as ${formatICalDate(describeDateProperty(storedStart!).value)})`;
  throw new InvalidInputError(`The stored end "${formatICalDate(describeDateProperty(storedEnd!).value)}" cannot be kept: daylight saving skips the stored start "${skipped.clock}"${storedAs} that day in time zone `
    + `"${describeUntrustedAt(skipped.zone, ZONE_ECHO_LIMIT)}", so the event really starts at ${plainClockIn(skipped.ms, skipped.zone)} there, and that end is not after it. Pass end too. Nothing was changed.`);
}

/** Whether a stored line is a time that can be read, in a time zone this server cannot resolve. */
export function isTimeInUnknownZone(line: string | undefined): boolean {
  const { frame, value, tzid } = describeDateProperty(line ?? 'DTSTART:');
  return frame === 'zoned' && isStoredTime(value) && !isUsableTimezone(normalizeZoneForComparison(tzid!));
}

/**
 * New times on a block of a repeating event (#146), which is stored as a start and a length, the
 * time that really passes between the start and the end given. A start alone keeps the length, or
 * makes a whole series that becomes all-day one day long and one that becomes timed an hour; an
 * end alone sets it from the stored start, and an unchanged one stays as it is spelled. Times equal
 * to the stored ones change nothing, except that an event about to repeat gets its length.
 */
export function writeSeriesTimes(
  vevent: string, start: string | undefined, end: string | undefined, callerZone: string | undefined, configuredZone: string, lineEnding: string, ofSeries: SeriesTimes,
): { sides: WrittenSides; startLine?: string; lengthMs?: number } {
  const storedStart = parseAllICalProperties(vevent, 'DTSTART')[0];
  const storedEnd = parseAllICalProperties(vevent, 'DTEND')[0];
  const storedLength = blockTimes(vevent)?.lengthMs;
  const givesNone = start === undefined && end === undefined;
  // The old length says nothing about the other kind of event, so none of its form is asked for.
  const switches = ofSeries === 'series' && switchesKind(vevent, start);
  if (end === undefined && !switches && (!givesNone || ofSeries === 'new-series')) refuseUnreadableLength(vevent, 'end');
  // One that cannot be read goes, for the end passed.
  const keepsSide = end === undefined || unreadableSide(vevent) !== 'end';
  if (!switches && keepsSide && ((givesNone && ofSeries === 'new-series') || (!givesNone && (start === undefined || end === undefined)))) {
    refuseMixedForms(vevent, 'This event');
    refuseTwoZones(vevent, 'This event');
  }
  if (end === undefined && ofSeries === 'new-series') refuseEndBeforeSkippedStart(vevent);
  const keepsLine = storedEnd === undefined && !hasSpareLengths(vevent);
  const asItWas = ofSeries === 'new-series' && !keepsLine ? { sides: [], lengthMs: storedLength } : { sides: [] };
  if (givesNone) return asItWas;
  if (end === undefined && storedEnd !== undefined && !switches) {
    inheritableStoredTzid('DTEND', storedEnd);
    // An end that cannot be read is refused above, and a start in an unknown zone below, by that zone.
    if (storedLength === undefined && !isTimeInUnknownZone(storedStart)) throw new InvalidInputError('The stored start cannot be read, so the length cannot be kept. Pass end as well. Nothing was changed.');
  }

  const bare = removeAllICalProperties(removeAllICalProperties(vevent, 'DTEND'), 'DURATION');
  const sides = writeUpdatedTimes(bare, start, end, callerZone, configuredZone, lineEnding, ofSeries);
  const startSide = sides.find(side => side.label === 'start');
  const endSide = sides.find(side => side.label === 'end');
  // A read shows a skipped start at the time it falls at, so that time passed back is the start as stored.
  const skipped = storedStart === undefined || ofSeries === 'new-series' ? undefined : skippedClock(storedStart);
  if (startSide && skipped && skipped.ms === startSide.formatted.ms && zoneState(startSide.formatted.line) === zoneState(storedStart!)) {
    startSide.formatted = { ...startSide.formatted, line: foldICalLine(storedStart!, lineEnding) };
  }
  const moved = startSide ? replaceICalProperty(bare, 'DTSTART', startSide.formatted.line) : bare;
  let lengthMs = storedLength;
  if (endSide) {
    const startFrame = startSide && !startSide.rewritten ? describeWrittenSide(startSide.formatted)
      : describeStoredSide(startLineOf(moved) ?? 'DTSTART:', configuredZone, parseAllICalProperties(moved, 'DTSTART')[0]);
    const endFrame = describeWrittenEnd(endSide.formatted, endSide.zone);
    const startMs = blockTimes(moved)?.startMs;
    const endMs = endSide.formatted.ms;
    const keepsNoLength = callerZone === FLOATING && start === end && storedLength === 0;
    if (!keepsNoLength) validateDateConsistency(startFrame, endFrame, startFrame.frame === 'zoned' && startMs !== undefined && endMs !== undefined ? startMs < endMs : undefined);
    lengthMs = blockTimes(replaceICalProperty(moved, 'DTEND', endSide.formatted.line))?.lengthMs;
    if (lengthMs === undefined) throw new InvalidInputError('The stored start cannot be read. Pass both start and end. Nothing was changed.');
  } else if (switches) {
    lengthMs = startsOnADate(moved) ? DAY_MS : DAY_MS / 24;
  } else if (startsOnADate(moved) !== startsOnADate(vevent)) {
    const [passed, stored] = startsOnADate(moved) ? ['a date', 'timed'] : ['a time', 'all-day'];
    throw new InvalidInputError(`start "${echoCallerText(start!)}" is ${passed} and the event is ${stored}, so its length cannot be kept. Pass end as well. Nothing was changed.`);
  }

  const keepsLength = !switches && lengthMs === storedLength;
  const next = keepsLength && keepsLine ? withLinesOf(moved, vevent, 'DURATION') : lengthMs === undefined ? moved : withLength(moved, lengthMs);
  if (timesState(next) === timesState(vevent)) return asItWas;
  // The same moments in another zone are a change only where the call names that zone for both. A
  // skipped time given for a series is one too: it is another time on every other day.
  const hasInstants = (block: string) => ['zoned', 'utc'].includes(describeDateProperty(parseAllICalProperties(block, 'DTSTART')[0] ?? 'DTSTART:').frame);
  if (ofSeries !== 'new-series' && !(ofSeries === 'series' && startSide?.formatted.asGiven) && !(callerZone && start !== undefined && end !== undefined) && keepsLength && hasInstants(moved) && hasInstants(vevent)
    && blockTimes(moved)?.startMs === blockTimes(vevent)?.startMs) return asItWas;
  if (end === undefined && !switches) refuseEndBeforeSkippedStart(vevent);
  return {
    sides, ...(startSide && startSide.formatted.line !== storedStart ? { startLine: startSide.formatted.line } : {}),
    ...(keepsLength && keepsLine ? {} : { lengthMs }),
  };
}

/** Times a single event may have and a series may not. */
export class SeriesTimesError extends InvalidInputError {}

/**
 * Keep a start daylight saving skips as the clock given, which every other occurrence has; a
 * single event's is moved forward. Refuse one that is written in another zone than it was read
 * in, where no clock is the one given; a start no clock in its zone names; and a skipped end.
 */
export function settleSeriesClock(sides: WrittenSides, what: string, readZone: string, zoneOf: (label: 'start' | 'end') => string, target: WriteTarget | undefined): void {
  const named = (zone: string) => describeUntrustedAt(zone, ZONE_ECHO_LIMIT);
  const [start, end] = (['start', 'end'] as const).map(label => sides.find(side => side.label === label));
  if (start?.formatted.secondPass) {
    throw new SeriesTimesError(`${what} cannot start in the hour that repeats when daylight saving ends, and `
      + `start "${echoCallerText(start.formatted.input ?? '')}" falls in its second pass in time zone "${named(zoneOf('start'))}". Pick another time.`);
  }
  if (start?.formatted.asGiven) {
    start.formatted = { ...start.formatted, ...start.formatted.asGiven };
  } else if (start?.formatted.moved) {
    const zone = target?.kind === 'zone' ? target.zone : target?.kind === 'utc' ? 'UTC' : undefined;
    throw new SeriesTimesError(`${what} cannot start at "${echoCallerText(start.formatted.input ?? '')}": daylight saving skips that time that day in time zone "${named(readZone)}", and the start is stored `
      + (zone === undefined ? 'with no time zone. Give the times passed with no timeZone.' : `in time zone "${named(zone)}". Give the times passed on that zone's clock, with timeZone: "${named(zone)}".`));
  }
  if (end?.formatted.moved) {
    throw new SeriesTimesError(`${what} cannot end at "${echoCallerText(end.formatted.input ?? '')}": daylight saving skips that time that day in time zone "${named(readZone)}". Pass another end.`);
  }
}
