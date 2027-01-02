import { describeDateProperty, skippedClock } from './caldav-date-frames.js';
import { displayFrame, displayInstant, displaySide } from './caldav-display-clock.js';
import type { CalendarEvent, CalendarEventNative, CalendarZoneWriteInfo, ParsedCalendarEvent } from './caldav-types.js';
import { DATE_ONLY_EVENT_VALUE } from './caldav-window.js';
import { zoneNamesEqual } from './caldav-zones.js';
import { etcGmtUtcOffset } from './coerce.js';
import { formatICalDate, isStoredTime } from './ical-dates.js';
import { findValueBoundary } from './ical-line.js';
import { parseRecurrenceRule } from './ical-recurrence-rule.js';
import { extractTzidParam } from './ical-zone-params.js';

/**
 * A parsed row as a read returns it (#257), with the zone fields `CalendarEvent` defines. Runs
 * at the read entry points only, after the window filter and the sort, which read the zone
 * metadata this drops.
 *
 * A series master stored in UTC keeps its `Z` start, and a `Z` end beside it: its rule repeats
 * that UTC time, not a local one, and no `native` would carry it.
 */
export function presentCalendarEvent(event: ParsedCalendarEvent, configuredZone: string): CalendarEvent {
  // A bare end with no zone of its own shares start's; `null` is a zone of its own (see `endTimeZone`).
  const { timeZone, endTimeZone = timeZone, startOnZone, endOnZone, recurrenceIdZone, recurrenceDateLines, ...row } = event;
  if (recurrenceDateLines !== undefined) row.recurrenceDates = presentRecurrenceDates(recurrenceDateLines, configuredZone);
  // Passed back as delete_calendar_event's `occurrence`, which reads a plain time the same way.
  if (row.recurrenceId !== undefined) {
    const frame = displayFrame(row.recurrenceId, recurrenceIdZone, configuredZone, false);
    row.recurrenceId = displaySide(row.recurrenceId, frame, configuredZone).shown;
  }
  const startFrame = row.start === undefined ? undefined : displayFrame(row.start, timeZone, configuredZone, !!startOnZone);
  const endFrame = row.end === undefined
    ? undefined
    : displayFrame(row.end, endTimeZone, configuredZone, !!endOnZone);
  const utcMaster = (row.recurrenceRule !== undefined || row.recurrenceDates !== undefined)
    && startFrame?.kind === 'self' && !DATE_ONLY_EVENT_VALUE.test(row.start!.trim());
  const start = startFrame && !utcMaster ? displaySide(row.start!, startFrame, configuredZone) : undefined;
  const end = endFrame && !(utcMaster && endFrame.kind === 'self') ? displaySide(row.end!, endFrame, configuredZone) : undefined;

  const extras: Partial<CalendarEvent> = {};
  const endNative = endFrame?.kind === 'zoned' && end?.native !== undefined ? { name: endFrame.name, clock: end.native } : undefined;
  if ((startFrame?.kind === 'zoned' && start?.native !== undefined) || startFrame?.kind === 'unresolvedInstant') {
    // An unresolvable start zone is still named on a listed row, without a clock.
    const native: CalendarEventNative = { timeZone: startFrame.name };
    if (startFrame.kind === 'zoned') native.start = start!.native;
    if (endNative) native.end = endNative.clock;
    const endZoneName = endNative?.name ?? (endFrame?.kind === 'unresolvedInstant' ? endFrame.name : undefined);
    if (endZoneName !== undefined && !zoneNamesEqual(startFrame.name, endZoneName)) native.endTimeZone = endZoneName;
    extras.native = native;
  } else if (endNative) {
    extras.native = { timeZone: endNative.name, end: endNative.clock };
  }
  if (startFrame?.kind === 'floating') extras.floating = true;
  else if (endFrame?.kind === 'floating') extras.endFloating = true;
  if (startFrame?.kind === 'unresolved') extras.unresolvedTimeZone = startFrame.name;
  if (endFrame?.kind === 'unresolved'
    && !(startFrame?.kind === 'unresolved' && zoneNamesEqual(startFrame.name, endFrame.name))) {
    extras.unresolvedEndTimeZone = endFrame.name;
  }

  // Rebuilt rather than mutated so the zone fields sit beside the times they qualify.
  const anchor = 'end' in row ? 'end' : 'start';
  const out: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(row)) {
    if (key === 'start' && start) out.start = start.shown;
    else if (key === 'recurrenceRule') {
      const rule = parseRecurrenceRule(value as string, configuredZone, DATE_ONLY_EVENT_VALUE.test(event.start?.trim() ?? '') ? 'date' : extras.floating ? 'floating' : 'zoned');
      if (rule) out.recurrenceRule = rule;
      else out.unparsedRecurrenceRule = value;
    }
    else if (key === 'end' && end) out.end = end.shown;
    else out[key] = value;
    if (key === anchor) Object.assign(out, extras);
  }
  return out as unknown as CalendarEvent;
}

/**
 * A window bound as the caller reads it, by `displayInstant` in the configured zone. A bound
 * saturated at the edge of the range has no four-digit local year there, so it stays as given.
 */
export function windowBoundText(utcIso: string, zone: string): string {
  const ms = Date.parse(utcIso);
  if (Number.isNaN(ms)) return utcIso;
  const shown = displayInstant(ms, zone);
  return shown.endsWith('Z') ? utcIso : shown;
}

/**
 * `recurrenceDates` as a read shows it (#257): every value of every RDATE line, each read in
 * its own line's frame and shown by the display rule like `start`. A date, a floating clock and
 * a value in a zone ICU cannot resolve keep their clock; of a PERIOD, each date-time end is
 * shown so and a duration is kept. A value this server cannot read is kept as stored.
 */
function presentRecurrenceDates(lines: string[], configuredZone: string): string {
  const shown: string[] = [];
  for (const line of lines) {
    const boundary = findValueBoundary(line);
    if (boundary === -1) continue;
    const tzid = extractTzidParam(line.slice(0, boundary))?.replace(/^"|"$/g, '').trim();
    for (const value of line.slice(boundary + 1).split(',').map(v => v.trim()).filter(v => v.length > 0)) {
      // A PERIOD's duration half is not a date, so it is kept like any value that cannot be read.
      shown.push(value.split('/').map(part => presentRecurrenceDate(part, tzid, configuredZone)).join('/'));
    }
  }
  return shown.join(',');
}

function presentRecurrenceDate(value: string, tzid: string | undefined, configuredZone: string): string {
  const iso = formatICalDate(value);
  if (iso === undefined) return value;
  // A `Z` or date value is its own frame in `displayFrame`, whatever the line's TZID.
  return displaySide(iso, displayFrame(iso, tzid ?? null, configuredZone, false), configuredZone).shown;
}

export function classifyWrittenLine(line: string, configuredZone: string): CalendarZoneWriteInfo {
  const d = describeDateProperty(line);
  const iso = formatICalDate(d.value) ?? d.value;
  const storedZone = d.frame === 'zoned' ? d.tzid : d.frame === 'floating' ? null : undefined;
  const side: Partial<ReturnType<typeof displaySide>> = isStoredTime(d.value) ? displaySide(iso, displayFrame(iso, storedZone, configuredZone, false), configuredZone) : {};
  const time = side.shown;
  const native = skippedClock(line)?.clock ?? side.native;
  switch (d.frame) {
    case 'date': return { kind: 'allday', time };
    case 'utc': return { kind: 'utc', time };
    case 'floating': return { kind: 'floating', time };
    case 'zoned': return native === undefined ? { kind: 'zoned', zone: d.tzid!, time } : { kind: 'zoned', zone: d.tzid!, time, native };
  }
}

/**
 * The trailing note a calendar read carries when an event's `native` zone is a signed Etc/GMT
 * name, whose sign is the inverse of its offset (`etcGmtOffsetNote`). A note rather than a field,
 * so the field stays the zone name a caller can pass back.
 */
export function buildEtcGmtZoneNote(events: CalendarEvent[]): string {
  const zones = new Set<string>();
  for (const e of events) {
    for (const zone of [e.native?.timeZone, e.native?.endTimeZone]) {
      if (zone && etcGmtUtcOffset(zone)) zones.add(zone);
    }
  }
  if (zones.size === 0) return '';
  const offsets = [...zones].map(z => `${z} is UTC${etcGmtUtcOffset(z)}`);
  return `\n\nNote: ${offsets.join(' and ')}; an Etc/GMT name carries the POSIX sign, the inverse of the offset.`;
}

/** The trailing note a calendar read carries when any event it returns is `malformedStructure` (#237). */
export function buildMalformedStructureNote(events: CalendarEvent[]): string {
  if (!events.some(e => e.malformedStructure)) return '';
  return '\n\nNote: an event marked `malformedStructure` has data that is not well formed, so the details '
    + 'shown for it may be incomplete.';
}

/**
 * The trailing note a listing carries when any row is `unreadable` (#239). It claims no transient
 * fault: some layouts this server cannot read come back the same on every retry.
 */
export function buildUnreadableEventNote(events: CalendarEvent[]): string {
  if (!events.some(e => e.unreadable)) return '';
  return '\n\nNote: an event marked `unreadable` is a record the calendar server reported in or near this window '
    + 'whose event data this server could not read, so only its `url` is known; its title, times, free/busy and '
    + 'whether it repeats are not. A retry helps only if the server failed to send the data.';
}
