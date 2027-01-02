import { displayInstant } from './caldav-display-clock.js';
import { msFromICalDateTime, wallClockIso } from './caldav-occurrence-key.js';
import type { OccurrenceKey } from './caldav-occurrence-key.js';
import type { OccurrenceSeries } from './caldav-occurrence-series.js';
import type { ShownOccurrences } from './caldav-series-clock.js';
import { seriesClockAt } from './caldav-series-shift.js';
import type { CalendarZoneWriteInfo } from './caldav-types.js';
import { nothingDone, OCCURRENCE_DONE, occurrenceParam, reachesLater, rowHint } from './caldav-write-scope.js';
import type { OccurrenceAction } from './caldav-write-scope.js';
import { zoneNamesEqual } from './caldav-zones.js';
import { echoCallerText, etcGmtOffsetNote, InvalidInputError, resolveCalendarInstantMs, zoneOffsetMsAt } from './coerce.js';
import { formatICalDate, icalUtc, plainClockIn, validateAndFormatICalDate } from './ical-dates.js';

export function occurrenceSeriesRefusal(action: OccurrenceAction, title: string, reason: string): InvalidInputError {
  return new InvalidInputError(
    `"${echoCallerText(title)}" is a repeating event, but one occurrence of it ${reachesLater(action) ? 'and every later one ' : ''}cannot be ${OCCURRENCE_DONE[action]} here: ${reason}.${nothingDone(action)}`,
  );
}

export function requireOccurrenceText(occurrence: unknown, action: OccurrenceAction): string {
  if (typeof occurrence === 'string' && occurrence.trim() !== '') return occurrence;
  throw new InvalidInputError(
    `${occurrenceParam(action)} must be a non-empty string; received ${typeof occurrence === 'string' ? 'a blank string' : Array.isArray(occurrence) ? 'array' : typeof occurrence}.`
    + `${nothingDone(action)} Pass the recurrenceId of the occurrence's list_calendar_events row${rowHint(action)}.`,
  );
}

export function unusableExpansion(action: OccurrenceAction, title: string, occurrence: string, why: string): InvalidInputError {
  return new InvalidInputError(
    `The calendar server's expansion of "${echoCallerText(title)}" around ${occurrenceParam(action)} "${echoCallerText(occurrence)}" cannot be used: ${why}.${nothingDone(action)}`,
  );
}

export function notAnOccurrence(action: OccurrenceAction, title: string, occurrence: string): InvalidInputError {
  return new InvalidInputError(
    `${occurrenceParam(action)} "${echoCallerText(occurrence)}" is not a current occurrence of "${echoCallerText(title)}": the calendar server's own expansion of the `
    + `series has no occurrence there, which is also what an occurrence already deleted looks like.${nothingDone(action)} `
    + `Pass the recurrenceId of a list_calendar_events row of this series${rowHint(action)}.`,
  );
}

/** What the occurrence argument resolves to: the occurrence to verify, and how the series' own frame writes it. */
export interface ResolvedOccurrence {
  target: OccurrenceKey;
  /** The parameters, each with its leading `;`, and the value that name it on any property line. */
  params: string;
  value: string;
  /** The occurrence by the display rule in the configured zone, or its date. */
  display: string;
  written: CalendarZoneWriteInfo;
  /** See `DeleteCalendarEventResult.occurrence.writtenAs`. */
  writtenAs?: string;
}

/**
 * Read the caller's `occurrence` against the series' own frame: a date-only value only
 * against an all-day series, a timed one only against a timed series, a designator-less wall
 * clock in the configured zone, as list_calendar_events shows `recurrenceId`. A timed occurrence
 * must be one the master's time of day names in the master's zone, a skipped clock included, which
 * refuses the second pass through a repeated hour there.
 */
export function resolveOccurrence(
  occurrence: string, series: OccurrenceSeries, title: string, configuredZone: string, action: OccurrenceAction,
): ResolvedOccurrence {
  let serialized: string;
  try {
    serialized = validateAndFormatICalDate(occurrence, occurrenceParam(action));
  } catch (err) {
    if (err instanceof InvalidInputError) throw new InvalidInputError(`${err.message}.${nothingDone(action)}`);
    throw err;
  }
  const quoted = `"${echoCallerText(occurrence)}"`;
  const refuse = (why: string) => new InvalidInputError(
    `${occurrenceParam(action)} ${quoted} does not name an occurrence of "${echoCallerText(title)}": ${why}.${nothingDone(action)} `
    + `Pass the recurrenceId of the occurrence's list_calendar_events row${rowHint(action)}.`,
  );
  // For a real occurrence this server will not write, unlike `refuse`.
  const decline = (why: string) => new InvalidInputError(
    `${occurrenceParam(action)} ${quoted} of "${echoCallerText(title)}" ${why}.${nothingDone(action)}`,
  );
  const isDate = /^\d{8}$/.test(serialized);
  if (series.frame === 'date') {
    if (!isDate) throw refuse('the series is all-day, so its occurrences are dates; pass a date-only value (YYYY-MM-DD)');
    const display = formatICalDate(serialized)!;
    return { target: { kind: 'date', date: serialized }, params: ';VALUE=DATE', value: serialized, display, written: { kind: 'allday' } };
  }
  if (isDate) throw refuse('the series has a time of day, so a date alone does not say which occurrence; pass the row\'s recurrenceId or start');
  const isFloating = series.frame === 'floating';
  if (isFloating && serialized.endsWith('Z')) throw refuse('the times of this series have no time zone, so pass its clock as the row shows it, with no Z or offset');

  const ms = serialized.endsWith('Z') || isFloating
    ? msFromICalDateTime(serialized)
    : resolveCalendarInstantMs(wallClockIso(serialized), configuredZone);
  // Read forward by the gap, a skipped clock would name the next occurrence after it instead.
  if (!isFloating && !serialized.endsWith('Z') && plainClockIn(ms, configuredZone) !== wallClockIso(serialized)) {
    throw refuse(`that clock does not exist in the configured time zone "${configuredZone}"${etcGmtOffsetNote(configuredZone)}, `
      + 'which skips it when daylight saving starts');
  }
  const display = isFloating ? wallClockIso(serialized) : displayInstant(ms, configuredZone);

  // One the zone's clocks skip is shown where it falls, and named by the series' own clock.
  const clockMs = series.frame === 'zoned' ? seriesClockAt(ms, series.value, series.zone!) ?? ms + zoneOffsetMsAt(ms, series.zone) : ms;
  const wall = new Date(clockMs).toISOString().replace(/[-:]/g, '').replace(/\.\d{3}Z$/, '');
  // A rule (BYHOUR) or a clock change can put a real occurrence at another time of day; what is
  // written names it by the start's time, so a write accepts only those occurrences.
  if (action !== 'read' && wall.slice(9, 15) !== series.value.slice(9, 15)) {
    throw decline(`is not at the series' own start time of day, and this server only ${{ deleted: 'removes', answered: 'answers' }[OCCURRENCE_DONE[action]] ?? 'changes'} occurrences at that time`);
  }
  if (series.frame === 'utc') {
    return { target: { kind: 'instant', ms }, params: '', value: `${wall}Z`, display, written: { kind: 'utc' }, writtenAs: formatICalDate(`${wall}Z`)! };
  }
  if (isFloating) return { target: { kind: 'instant', ms }, params: '', value: wall, display, written: { kind: 'floating' } };
  if (resolveCalendarInstantMs(wallClockIso(wall), series.zone) !== ms) {
    if (action === 'read') return { target: { kind: 'instant', ms }, params: '', value: icalUtc(ms), display, written: { kind: 'utc' } };
    throw decline(`falls in the second pass through an hour the clocks repeat, which ${action === 'delete' ? 'an exclusion' : 'a clock'} in the series' zone cannot name`);
  }
  return {
    target: { kind: 'instant', ms },
    params: `;TZID=${series.storedTzid}`,
    value: wall,
    display,
    written: { kind: 'zoned', zone: series.zone },
    ...((!zoneNamesEqual(series.zone!, configuredZone) || wallClockIso(wall) !== display) && { writtenAs: formatICalDate(wall)! }),
  };
}

/** One occurrence the server's own expansion has shown to exist, for a change or a read. */
export interface ProvenOccurrence extends ShownOccurrences {
  /** The caller's own value. */
  named: string;
  resolved: ResolvedOccurrence;
  series: OccurrenceSeries;
  /** Where the block of an occurrence already edited stands among the record's VEVENTs. */
  editedAt?: number;
  /** Its block as stored, else the one `occurrenceBlock` makes, or for a delete the series' own. */
  block: string;
  /** Where it is now, which for an edited one need not be near `resolved.target`. */
  currentStart: OccurrenceKey;
  master: string;
}
