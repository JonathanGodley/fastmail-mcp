import type { DAVCalendarObject } from 'tsdav';
import { describeDateProperty } from './caldav-date-frames.js';
import { storedReminders } from './caldav-event-reminders.js';
import { lineValue, startLineOf } from './caldav-occurrence-key.js';
import { withItsDates } from './caldav-series-length.js';
import { readTransparency } from './caldav-transparency.js';
import type { ParsedCalendarEvent } from './caldav-types.js';
import { normalizeZoneForComparison, zoneNamesEqual } from './caldav-zones.js';
import { resolveUsableTimezone } from './coerce.js';
import { parseAttendee } from './ical-attendees.js';
import { extractAllVEvents, extractVEventBlocks, hasOwnICalProperty, hasRecurrenceId, walkICalComponents } from './ical-components.js';
import { formatICalDate, isStoredTime } from './ical-dates.js';
import { parseICalDuration } from './ical-duration.js';
import { findValueBoundary } from './ical-line.js';
import { parseAllICalProperties, parseICalValue } from './ical-properties.js';
import { unescapeICalText } from './ical-text.js';

/**
 * Parse EVERY event a single CalDAV resource represents.
 *
 *   EXPANDED (a time-range query sent with `expand`): one VEVENT per in-window occurrence,
 *     several in ONE blob (scripts/probes/calendar-expand.probe.mjs); every block is an event.
 *   UNEXPANDED: the series MASTER plus optional overrides; only the master is emitted.
 *   NO VEVENT: a minimal event.
 *
 * WHICH SHAPE IT IS, IS TOLD, NEVER INFERRED FROM CONTENT. Cyrus's expansion (`expand_cb`,
 * imap/http_caldav.c) emits the series' first instance with no RRULE and no RECURRENCE-ID, so
 * a "no master means expanded" sniff takes that instance for a master and drops every sibling.
 *
 * The master is the block WITHOUT a RECURRENCE-ID, not the first block: RFC 5545 does not fix
 * component order. `normalizeMasterVEventFirst` applies the same rule on the write path; the
 * two stay separate implementations until the read/write divergence in #102 is settled.
 */
export function parseCalendarObjects(
  obj: DAVCalendarObject,
  options?: { includeParticipants?: boolean; expanded?: boolean; configuredZone?: string; blocks?: string[]; includeDefaultTransparency?: boolean; reminderLogin?: string },
): ParsedCalendarEvent[] {
  // `blocks` lets the listing path, which counts blocks first (CALENDAR_MAX_OCCURRENCES_PER_SERIES),
  // pass its extraction through: one walk of a large payload, one definition of a block.
  const blocks = options?.blocks ?? extractAllVEvents(typeof obj.data === 'string' ? obj.data : '');
  if (blocks.length === 0) {
    return [{
      id: obj.url || '',
      url: obj.url || '',
      title: 'Untitled',
      unreadable: true,
    }];
  }

  const events = parseVEventBlocks(obj, blocks, options);
  if (!walkICalComponents(obj.data)) {
    for (const event of events) event.malformedStructure = true;
  }
  return events;
}

function parseVEventBlocks(
  obj: DAVCalendarObject,
  blocks: string[],
  options?: { includeParticipants?: boolean; expanded?: boolean; configuredZone?: string; includeDefaultTransparency?: boolean; reminderLogin?: string },
): ParsedCalendarEvent[] {
  if (options?.expanded) {
    const events = blocks.map(b => parseVEvent(obj, b, options));
    if (blockCountProvesSeries(blocks)) {
      // Marks the first instance too, which Cyrus leaves with no RRULE and no RECURRENCE-ID.
      for (const event of events) event.isRecurring = true;
    }
    return events;
  }

  const master = blocks.find(b => !hasRecurrenceId(b));

  // No master: every block is a detached override naming a distinct instance.
  if (!master) return blocks.map(b => parseVEvent(obj, b, options));

  return [parseVEvent(obj, master, options)];
}

/**
 * Whether an EXPANDED blob's block list proves the resource is a repeating series. A `false`
 * means "ask", not "one-off": a lone unmarked block may be a series' only in-window instance,
 * which `readStoredRecords` resolves. Position-aware, as the reads are.
 */
function blockCountProvesSeries(blocks: string[]): boolean {
  return blocks.length > 1 || blocks.some(b => hasOwnICalProperty(b, 'RECURRENCE-ID'));
}

/**
 * Whether a stored resource reads as a repeating series: `isRecurringSeriesResource`, but
 * position-aware, so the listing and get_calendar_event agree on an event whose only marker
 * sits in a VALARM.
 */
export function readsAsRecurringSeries(icalData: string): boolean {
  const blocks = extractVEventBlocks(icalData);
  return blockCountProvesSeries(blocks)
    || blocks.some(b => hasOwnICalProperty(b, 'RRULE') || hasOwnICalProperty(b, 'RDATE'));
}

/**
 * Parse ONE event out of a resource: for an unexpanded resource, the series master.
 */
export function parseCalendarObject(obj: DAVCalendarObject, options?: { includeParticipants?: boolean; configuredZone?: string; includeDefaultTransparency?: boolean; reminderLogin?: string }): ParsedCalendarEvent {
  return parseCalendarObjects(obj, options)[0];
}

function parseVEvent(
  obj: DAVCalendarObject,
  vevent: string,
  options?: { includeParticipants?: boolean; configuredZone?: string; includeDefaultTransparency?: boolean; reminderLogin?: string },
): ParsedCalendarEvent {
  const title = parseICalValue(vevent, 'SUMMARY') || 'Untitled';
  const description = parseICalValue(vevent, 'DESCRIPTION');
  const dated = withItsDates(vevent);
  // Trimmed here because both feed formatICalDate, which anchors its pattern.
  const rawStart = parseICalValue(dated, 'DTSTART')?.trim();
  let rawEnd = parseICalValue(dated, 'DTEND')?.trim();
  const location = parseICalValue(vevent, 'LOCATION');
  // Trimmed because findCalendarObjectByUID matches it by exact equality.
  const uid = parseICalValue(vevent, 'UID')?.trim() || obj.url || '';

  // Injectable so a test can pin the zone rather than depend on the host's.
  const configuredZone = options?.configuredZone ?? resolveUsableTimezone(undefined);

  if (!rawEnd && rawStart) {
    // Trimmed here because this feeds parseICalDuration, which anchors its pattern.
    const rawDuration = parseICalValue(dated, 'DURATION')?.trim();
    if (rawDuration) {
      const start = lineValue(startLineOf(dated)!);
      // An all-day one keeps its end, which the listing shows too.
      const isNoTime = hasRecurrenceId(dated) && start.includes('T') && !isStoredTime(start);
      const startIso = isNoTime ? undefined : formatICalDate(start);
      if (startIso) {
        const startDesc = classifyZoneFromLines(parseAllICalProperties(dated, 'DTSTART'));
        const startTzid = startDesc.kind === 'tzid' ? normalizeZoneForComparison(startDesc.name) : undefined;
        const computedEnd = parseICalDuration(rawDuration, startIso, startTzid);
        if (computedEnd) {
          const event: ParsedCalendarEvent = {
            id: uid,
            url: obj.url || '',
            title: unescapeICalText(title),
            description: description ? unescapeICalText(description) : undefined,
            start: formatICalDate(rawStart),
            end: computedEnd,
            location: location ? unescapeICalText(location) : undefined,
          };
          // Start's zone only, never attachZoneFields: see its doc comment.
          attachStartZone(event, dated, configuredZone);
          event.endOnZone = true;
          attachTransparency(event, vevent, options?.includeDefaultTransparency);
          addRecurrenceToEvent(event, vevent);
          if (options?.includeParticipants) {
            addParticipantsToEvent(event, vevent);
          }
          attachReminders(event, vevent, options?.reminderLogin);
          return event;
        }
      }
    }
  }

  const event: ParsedCalendarEvent = {
    id: uid,
    url: obj.url || '',
    title: unescapeICalText(title),
    description: description ? unescapeICalText(description) : undefined,
    start: formatICalDate(rawStart),
    end: formatICalDate(rawEnd),
    location: location ? unescapeICalText(location) : undefined,
  };

  attachZoneFields(event, dated, configuredZone);
  attachTransparency(event, vevent, options?.includeDefaultTransparency);
  addRecurrenceToEvent(event, vevent);
  if (options?.includeParticipants) {
    addParticipantsToEvent(event, vevent);
  }
  attachReminders(event, vevent, options?.reminderLogin);

  return event;
}

/**
 * Put `reminders` and `usesDefaultReminders` on an event (#200), when the read asked for them
 * by naming the login an email reminder is judged against. BOTH return paths of `parseVEvent`
 * call this, as for `attachTransparency`.
 */
function attachReminders(event: ParsedCalendarEvent, vevent: string, login: string | undefined): void {
  if (login === undefined) return;
  let read: ReturnType<typeof storedReminders>;
  try {
    read = storedReminders(vevent, login);
  } catch {
    // A block whose components do not close: `malformedStructure` already says the read may be incomplete.
    return;
  }
  const { stored, followsDefaults } = read;
  if (stored.length > 0) event.reminders = stored.map(s => s.reminder);
  if (followsDefaults) event.usesDefaultReminders = true;
}

/**
 * Put `transparency` on an event, or decide not to (#194). BOTH return paths of `parseVEvent`
 * must call this: they build separate literals, and the Fastmail client writes both end
 * shapes (docs/fastmail-action-availability.md).
 */
function attachTransparency(event: ParsedCalendarEvent, vevent: string, includeDefault?: boolean): void {
  const transparency = readTransparency(vevent);
  if (includeDefault || transparency !== 'busy') {
    event.transparency = transparency;
  }
}

// A DTSTART/DTEND property's zone, for `timeZone`/`endTimeZone` (#139). `absent` is a missing
// property, which `describeDateProperty` has no line to classify.
type ZoneDescriptor =
  | { kind: 'tzid'; name: string }
  | { kind: 'floating' }
  | { kind: 'none' }
  | { kind: 'absent' };

/**
 * Classify a DTSTART/DTEND property's zone from its raw line(s). Built on
 * `describeDateProperty` so the read path and the write path's consistency check agree on what
 * `zoned` is. Its `date` and `utc` frames both become `none`: neither carries a zone name.
 */
function classifyZoneFromLines(rawLines: string[]): ZoneDescriptor {
  if (rawLines.length === 0) return { kind: 'absent' };
  const d = describeDateProperty(rawLines[0]);
  if (d.frame === 'zoned') return { kind: 'tzid', name: d.tzid! };
  if (d.frame === 'floating') return { kind: 'floating' };
  return { kind: 'none' };
}

function zoneDescriptorsEqual(a: ZoneDescriptor, b: ZoneDescriptor): boolean {
  if (a.kind !== b.kind) return false;
  if (a.kind === 'tzid' && b.kind === 'tzid') return zoneNamesEqual(a.name, b.name);
  return true;
}

function attachStartZone(event: ParsedCalendarEvent, vevent: string, configuredZone: string): ZoneDescriptor {
  const startDesc = classifyZoneFromLines(parseAllICalProperties(vevent, 'DTSTART'));

  if (startDesc.kind === 'tzid') {
    // Trimmed so downstream isUsableTimezone can resolve it; not slash-normalized, since the
    // stored spelling is what named the zone.
    if (!zoneNamesEqual(startDesc.name, configuredZone)) event.timeZone = startDesc.name.trim();
  } else if (startDesc.kind === 'floating') {
    event.timeZone = null;
  }
  return startDesc;
}

function attachEndZone(event: ParsedCalendarEvent, startDesc: ZoneDescriptor, vevent: string, configuredZone: string): void {
  const endDesc = classifyZoneFromLines(parseAllICalProperties(vevent, 'DTEND'));
  if (endDesc.kind === 'absent' || endDesc.kind === 'none') return;

  const compareDesc: ZoneDescriptor = startDesc.kind === 'absent'
    ? { kind: 'tzid', name: configuredZone }
    : startDesc;
  if (zoneDescriptorsEqual(endDesc, compareDesc)) return;

  // Trimmed as for `timeZone` above.
  event.endTimeZone = endDesc.kind === 'tzid' ? endDesc.name.trim() : null;
}

/**
 * Set `timeZone`, and where applicable `endTimeZone`, on a parsed event from the VEVENT's raw
 * DTSTART/DTEND lines (#139): the one rule for the matrix documented on `ParsedCalendarEvent`
 * and in docs/conventions.md. `endTimeZone` is relative to start, or to the configured zone
 * when start is absent.
 *
 * The DURATION branch in `parseVEvent` calls `attachStartZone` alone, deliberately: an empty
 * `DTEND;TZID=Europe/Paris:` takes that branch but still reads as `zoned`, and would leak a zone
 * that never computed `end`. A DURATION-computed end shares start's frame by construction, or
 * is a self-describing `Z` value when it falls in the second pass through a repeated hour.
 */
function attachZoneFields(event: ParsedCalendarEvent, vevent: string, configuredZone: string): void {
  const startDesc = attachStartZone(event, vevent, configuredZone);
  attachEndZone(event, startDesc, vevent, configuredZone);
}

/**
 * Attach the recurrence markers that say what KIND of date `start` is (#64). Read from the
 * block, not the resource, since that is the distinction reported. EVERY RDATE line is read
 * (#162): RFC 5545 §3.8.5.2 lets the property repeat.
 */
function addRecurrenceToEvent(event: ParsedCalendarEvent, vevent: string): void {
  const rrule = parseICalValue(vevent, 'RRULE');
  // Trimmed here because this feeds formatICalDate, which anchors its pattern.
  const recurrenceId = parseICalValue(vevent, 'RECURRENCE-ID')?.trim();
  if (recurrenceId) {
    event.isRecurring = true;
    event.recurrenceId = formatICalDate(recurrenceId);
    const frame = describeDateProperty(parseAllICalProperties(vevent, 'RECURRENCE-ID')[0]);
    if (frame.frame === 'zoned') event.recurrenceIdZone = frame.tzid!.trim();
    else if (frame.frame === 'floating') event.recurrenceIdZone = null;
  }
  if (rrule) {
    event.isRecurring = true;
    event.recurrenceRule = rrule;
  }
  // Read raw here; `presentCalendarEvent` shows each value in its own line's frame.
  const rdateLines = parseAllICalProperties(vevent, 'RDATE');
  const rdateValues = rdateLines
    .map(line => {
      const colonIdx = findValueBoundary(line);
      return colonIdx === -1 ? '' : line.substring(colonIdx + 1).trim();
    })
    .filter(value => value.length > 0);
  if (rdateValues.length > 0) {
    event.isRecurring = true;
    event.recurrenceDates = rdateValues.join(',');
    event.recurrenceDateLines = rdateLines;
  }
}

function addParticipantsToEvent(event: ParsedCalendarEvent, vevent: string): void {
  const attendeeLines = parseAllICalProperties(vevent, 'ATTENDEE');
  if (attendeeLines.length > 0) {
    event.participants = attendeeLines.map(parseAttendee);
  }
  const organizerLines = parseAllICalProperties(vevent, 'ORGANIZER');
  if (organizerLines.length > 0) {
    event.organizer = parseAttendee(organizerLines[0]);
  }
}
