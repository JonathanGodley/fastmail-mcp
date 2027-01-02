import { asksFloating, describeFrame, describeStoredSide, describeWrittenSide, FLOATING, isWrittenFloating, validateDateConsistency } from './caldav-date-frames.js';
import type { DatePropertyFrame } from './caldav-date-frames.js';
import { applyReminders, OWN_REMINDERS_FLAG, remindersHeld, secondsIntoDay } from './caldav-event-reminders.js';
import { writeSeriesTimes, writeUpdatedTimes } from './caldav-event-times.js';
import type { SeriesTimes, WrittenSides } from './caldav-event-times.js';
import { checkedCallerZone } from './caldav-new-times.js';
import { blockTimes, isDayStoredAsClock, startsOnADate, withItsDates, withLength } from './caldav-series-length.js';
import { fieldValue } from './caldav-series-request.js';
import { normalizeTransparency, transpLine } from './caldav-transparency.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import type { coerceReminders } from './calendar-reminders.js';
import { echoCallerText, InvalidInputError, validateClearFields } from './coerce.js';
import { editVEvents, extractVEvent } from './ical-components.js';
import { validateAndFormatICalDate } from './ical-dates.js';
import { foldICalLine } from './ical-fold.js';
import { detectLineEnding, parseAllICalProperties, parseICalValue, removeAllICalProperties, replaceICalProperty } from './ical-properties.js';
import { assertTextType, escapeICalText, requireNonEmptyText } from './ical-text.js';

/**
 * Validate an update's own fields and patch them into the first VEVENT of `stored`: everything but
 * guests, reminders and the timestamps. `ofSeries` marks the times of a repeating event, which
 * are held to what create holds a series' times to.
 */
export function patchEventFields(stored: string, fields: UpdateEventFields, configuredZone: string, ofSeries?: SeriesTimes) {
  const datePattern = /^\d{4}-\d{2}-\d{2}$/;
  const dateTimePattern = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}/;
  // Trimmed as validateAndFormatICalDate trims, or a padded value it accepts is refused here.
  const isoShaped = (value: string) => {
    const trimmed = String(value).trim();
    return datePattern.test(trimmed) || dateTimePattern.test(trimmed);
  };
  // Unvalidated by definition, so echoed.
  if (fields.start !== undefined && !isoShaped(fields.start)) {
    throw new InvalidInputError(`Invalid start date format: "${echoCallerText(fields.start)}". Expected ISO 8601 (e.g. 2026-04-07T14:00:00Z or 2026-04-07)`);
  }
  if (fields.end !== undefined && !isoShaped(fields.end)) {
    throw new InvalidInputError(`Invalid end date format: "${echoCallerText(fields.end)}". Expected ISO 8601 (e.g. 2026-04-07T14:00:00Z or 2026-04-07)`);
  }

  // `transparency` is clearable (#194) though an enum: removing TRANSP is the only way back to
  // a record with no free/busy line, a change to the record, not the state.
  const CLEARABLE_FIELDS = new Set(['description', 'location', 'transparency']);
  const providedStringFields = new Set<string>();
  if (fields.description !== undefined) providedStringFields.add('description');
  if (fields.location !== undefined) providedStringFields.add('location');
  if (fields.transparency !== undefined) providedStringFields.add('transparency');
  validateClearFields(fields.clearFields, CLEARABLE_FIELDS, providedStringFields);

  const callerTransparency = fields.transparency !== undefined
    ? normalizeTransparency(fields.transparency)
    : undefined;

  const lineEnding = detectLineEnding(stored);
  const fold = (line: string) => foldICalLine(line, lineEnding);

  const originalVevent = extractVEvent(stored);
  if (!originalVevent) {
    throw new Error('Cannot update event: the stored record holds no event');
  }

  let data = stored;
  // On a stored series a field given the value it has keeps its line as stored.
  const byValue = ofSeries === 'occurrence' || ofSeries === 'series';
  const setField = (property: string, line: string | null) => {
    if (byValue && fieldValue(`BEGIN:VEVENT\n${line ?? ''}\nEND:VEVENT`, property) === fieldValue(originalVevent, property)) return;
    data = replaceICalProperty(data, property, line);
  };
  // A read shows a stored text untrimmed and `text` is trimmed, so what a read gave is judged on `passed`.
  const setText = (property: string, passed: string, text: string) => {
    if (passed !== fieldValue(originalVevent, property)) setField(property, fold(`${property}:${escapeICalText(text)}`));
  };

  const callerZone = checkedCallerZone(fields, originalVevent);

  if (fields.title !== undefined) {
    assertTextType('title', fields.title);
    const title = requireNonEmptyText(fields.title, 'title');
    setText('SUMMARY', fields.title, title);
  }

  if (fields.description !== undefined) {
    const description = requireNonEmptyText(fields.description, 'description');
    setText('DESCRIPTION', fields.description, description);
  }

  const givesTimes = fields.start !== undefined || fields.end !== undefined;
  let written: WrittenSides = [];
  if (ofSeries) {
    const times = writeSeriesTimes(originalVevent, fields.start, fields.end, callerZone, configuredZone, lineEnding, ofSeries);
    written = times.sides;
    if (times.startLine !== undefined) data = replaceICalProperty(data, 'DTSTART', times.startLine);
    const { lengthMs } = times;
    if (lengthMs !== undefined) data = editVEvents(data, (block, index) => (index === 0 ? withLength(block, lengthMs) : block));
  } else if (givesTimes) {
    written = writeUpdatedTimes(originalVevent, fields.start, fields.end, callerZone, configuredZone, lineEnding);
    for (const side of written) {
      data = replaceICalProperty(data, side.propName, side.formatted.line);
      // DTEND and DURATION are mutually exclusive (RFC 5545 §3.6.1).
      if (side.propName === 'DTEND') data = removeAllICalProperties(data, 'DURATION');
    }
  }
  const startSide = written.find(side => side.propName === 'DTSTART');
  const endSide = written.find(side => side.propName === 'DTEND');

  // AN UPDATE CHANGES FREE/BUSY ONLY WHEN ASKED (#195, #194): an absent TRANSP already says
  // busy, so there is no gap to fill. No fold or escape: the line is a short owned literal.
  if (callerTransparency !== undefined) {
    setField('TRANSP', transpLine(callerTransparency));
  }

  // ONE OCCURRENCE EACH: RFC 5545 allows these at most once per VEVENT.
  // `removeAllICalProperties` is the tool if that changes.
  if (fields.clearFields && fields.clearFields.length > 0) {
    const KEY_BY_FIELD: Record<string, string> = { description: 'DESCRIPTION', location: 'LOCATION', transparency: 'TRANSP' };
    for (const field of fields.clearFields) {
      setField(KEY_BY_FIELD[field], null);
    }
  }

  // Judged on the pair that will be WRITTEN, the stored line standing in for an untouched side,
  // which is where single-sided frame flips come from. Skipped when neither side changed, so
  // a title edit is never blocked by an inconsistency already stored. A repeating event's were
  // judged where its length was worked out.
  if (givesTimes && !ofSeries) {
    const describeSide = (side: typeof startSide, prop: 'DTSTART' | 'DTEND'): DatePropertyFrame | undefined => {
      if (side && !side.rewritten) return describeWrittenSide(side.formatted);
      const line = side?.formatted.line ?? parseAllICalProperties(originalVevent, prop)[0];
      return line === undefined ? undefined : describeStoredSide(line, configuredZone);
    };
    const startFrame = describeSide(startSide, 'DTSTART');
    const endFrame = describeSide(endSide, 'DTEND');
    // One that has no length keeps having none where it only loses its zone.
    const keepsNoLength = callerZone === FLOATING && fields.start === fields.end && blockTimes(originalVevent)?.lengthMs === 0;
    if (startFrame && endFrame) {
      if (!keepsNoLength) validateDateConsistency(startFrame, endFrame);
    } else if (startSide && startFrame && !endFrame) {
      // A kept DURATION stands in for DTEND: a DATE DTSTART takes only a dur-day or dur-week
      // one (RFC 5545 §3.6.1).
      const duration = parseICalValue(originalVevent, 'DURATION')?.trim();
      const start = startFrame;
      if (duration && start.frame === 'date' && duration.includes('T')) {
        throw new InvalidInputError(
          `A date-only start takes only a length in whole days — start "${echoCallerText(start.input ?? start.display)}" `
          + `is ${describeFrame(start)} but the stored length "${echoCallerText(duration)}" has a time part. `
          + 'Pass start with a time, or pass end as well, which replaces the length.',
        );
      }
    }
  }

  if (fields.location !== undefined) {
    const location = requireNonEmptyText(fields.location, 'location');
    setText('LOCATION', fields.location, location);
  }
  return { data, startSide, endSide, lineEnding };
}

/** Refuses a zone, or a time that names a moment, for an occurrence of a floating series, whose times have none. */
export function refuseZoneOnFloating(block: string, fields: UpdateEventFields): void {
  if (!isWrittenFloating(block)) return;
  const refuse = (what: string, advice: string) => new InvalidInputError(`${what} cannot be passed for this occurrence: the times of its series have no time zone. ${advice}. Nothing was changed.`);
  if (fields.timeZone !== undefined && !asksFloating(fields.timeZone)) {
    throw refuse('timeZone', 'Pass start and end with no Z or offset and no timeZone; to give every occurrence a time zone, pass both and timeZone with series: true in place of occurrence');
  }
  for (const label of ['start', 'end'] as const) {
    const value = fields[label];
    if (value !== undefined && validateAndFormatICalDate(value, label).endsWith('Z')) throw refuse(`${label === 'start' ? 'A start' : 'An end'} with Z or an offset`, 'Pass start and end with neither');
  }
}

/**
 * `patchEventFields` for one occurrence's block. New dates replace the start, the length and the
 * mark of an `isDayStoredAsClock` one together; the dates a read already shows leave all three.
 */
export function patchOccurrence(block: string, fields: UpdateEventFields, configuredZone: string): ReturnType<typeof patchEventFields> {
  const patched = patchEventFields(withItsDates(block), fields, configuredZone, 'occurrence');
  if (!isDayStoredAsClock(block)) return patched;
  if (!patched.startSide && !patched.endSide) {
    return patchEventFields(block, { ...fields, start: undefined, end: undefined, timeZone: undefined }, configuredZone, 'occurrence');
  }
  return startsOnADate(patched.data) ? { ...patched, data: remindersHeld(patched.data, secondsIntoDay(block)) } : patched;
}

/** Apply an update's `reminders` to the first VEVENT of `data`, whose times before the update are `stored`'s. */
export function patchReminders(
  stored: string, data: string, reminders: ReturnType<typeof coerceReminders> & object, replace: boolean, login: string, lineEnding: string, newUid?: Parameters<typeof applyReminders>[5],
): ReturnType<typeof applyReminders> {
  // The caller read the reminders in the frame the event is leaving, and what is writable differs between the two.
  if (startsOnADate(extractVEvent(stored) ?? '') !== startsOnADate(extractVEvent(data) ?? '')) {
    throw new InvalidInputError('This call changes the event between all-day and timed, and reminders are written differently on each. Make that change without reminders, read the event again, then pass reminders in a second call.');
  }
  return applyReminders(data, reminders, replace, login, lineEnding, newUid);
}

/**
 * `patchReminders` for a block of a stored series. A block whose alarms change stops following the
 * calendar's defaults; the flag is written `FALSE`, the form tested beside `KEEP_DEFAULT_REMINDERS`.
 * Left `TRUE`, the server would drop the new alarms. A block of a series this account owns goes
 * through `patchSeriesReminders`; what the web app stores on the one event left when a repeat is
 * taken off, or on a received invitation, is not measured.
 */
export function patchBlockReminders(...args: Parameters<typeof patchReminders>): ReturnType<typeof patchReminders> {
  const patched = patchReminders(...args);
  if (!patched.outcome) return patched;
  return { ...patched, data: replaceICalProperty(patched.data, 'X-JMAP-USEDEFAULTALERTS', OWN_REMINDERS_FLAG) };
}

/** `patchBlockReminders` for a block, the series' own or an edited occurrence's, of a series this account owns: the flag's line is taken out, as the web app does (measured). */
export function patchSeriesReminders(...args: Parameters<typeof patchReminders>): ReturnType<typeof patchReminders> {
  const patched = patchReminders(...args);
  return patched.outcome ? { ...patched, data: removeAllICalProperties(patched.data, 'X-JMAP-USEDEFAULTALERTS') } : patched;
}
