import { DAVClient, DAVCalendar, DAVCalendarObject, DAVResponse, davRequest, urlEquals } from 'tsdav';
import { McpError } from '@modelcontextprotocol/sdk/types.js';
// Caller-fixable input must throw coerce.ts's tagged InvalidInputError, which the CallTool
// boundary maps to InvalidParams; a plain Error surfaces as InternalError. See
// docs/conventions.md.
import { InvalidInputError, PathAccessError, coerceBool, coerceStringArrayStrict, describeUntrusted, describeUntrustedAt, etcGmtOffsetNote, etcGmtUtcOffset, joinCapped, requireNonEmpty, validateClearFields, coerceCalendarWindowStart, coerceCalendarWindowEnd, startOfLocalDayUtcIso, describeTimezone, resolveCalendarInstantMs, echoCallerText, ZONE_ECHO_LIMIT, resolveUsableTimezone, isUsableTimezone as testTimezone, validateCallerTimezone, canonicalZoneName, GREGORIAN_CYCLE_YEARS, zoneOffsetMsAt, utcMsFromComponents, toolJson, relativeDateResolutions } from './coerce.js';
import type { RelativeDateResolution } from './coerce.js';
import { trimEnd } from './trim-end.js';
import { foldICalLine } from './ical-fold.js';
import { MAX_ICAL_FIELD_BYTES } from './ical-limits.js';
// A calendar window interprets local dates in the same zone the rest of the server displays,
// so it reads that stored value rather than re-deriving one from the environment.
import { getDefaultTimezone } from './email-formatter.js';
import { MAX_SPAN_END_MS, MAX_VTIMEZONE_SPAN_DAYS, generateVTimezone } from './vtimezone.js';
import { SeriesTooLongError, byDayAfterMove, endsBeforeStart, lastOccurrence, menuRuleProblem, occurrencePosition, occurrencesAt, walk } from './recurrence-step.js';
import type { LastOccurrence, SeriesStart } from './recurrence-step.js';
import { randomUUID } from 'node:crypto';
import { inspect } from 'node:util';
import { assertReminderForms, classifyAlarm, coerceReminders, describeReminder, formatDuration, movedOffset, newEventReminders, parseDuration, planReminders, REMINDER_COPY_PROPERTIES, reminderLines, specReminder } from './calendar-reminders.js';
import type { CalendarReminder, StoredReminder, WritableReminderSpec } from './calendar-reminders.js';
import { findValueBoundary, splitPropertyLine } from './ical-line.js';
// A cycle: task-record.ts imports from here too. Neither file may use the other's exports while it loads.
import { countBlocks, taskIdOf } from './task-record.js';

export { findValueBoundary };

const usableTimezones = new Map<string, boolean>();

/** `isUsableTimezone` remembered: each answer builds a formatter, and a record can name one zone on thousands of lines. */
function isUsableTimezone(zone: string): boolean {
  let usable = usableTimezones.get(zone);
  if (usable === undefined) {
    usable = testTimezone(zone);
    // Zone names come from stored text, so how many are kept is bounded.
    if (usableTimezones.size >= 1000) usableTimezones.clear();
    usableTimezones.set(zone, usable);
  }
  return usable;
}

export interface CalDAVConfig {
  username: string;
  password: string;
  serverUrl?: string;
  // Display name for the ORGANIZER this client emits. Resolved by the caller from the
  // environment (the server does that through its shared multi-name lookup, so a DXT
  // user_config spelling reaches it); left unset it falls back to the username.
  displayName?: string;
  // The clock "today" is read from for a default window; injectable so that window is
  // unit-testable. Read ONCE per call so the two ends of one window cannot straddle a midnight.
  now?: () => number;
}

export interface CalendarInfo {
  id: string;
  displayName: string;
  url: string;
  description?: string;
  color?: string;
}

export interface Participant {
  email: string;
  name?: string;
  role?: string;       // REQ-PARTICIPANT, OPT-PARTICIPANT, CHAIR
  status?: string;     // PARTSTAT: ACCEPTED, DECLINED, TENTATIVE, NEEDS-ACTION
  cutype?: string;     // CUTYPE: INDIVIDUAL, ROOM, RESOURCE, GROUP, UNKNOWN
  rsvp?: boolean;      // RSVP: TRUE/FALSE
  // An attendee whose SCHEDULE-AGENT is anything but SERVER: the calendar server does not mail
  // them (RFC 6638 §7.1). Never set on an organizer.
  silent?: true;
}

export interface CalendarEvent {
  id: string;
  // The resource's CalDAV URL, and a second series-wide delete handle: `findCalendarObjectByUID`
  // accepts it interchangeably with `id`. Kept on the row anyway: a UID is unique per
  // collection, not per account, so the url is what tells two same-UID records apart, and for a
  // resource with no VEVENT the url IS the id (parseCalendarObjects' minimal fallback).
  url: string;
  title: string;
  description?: string;
  start?: string;
  end?: string;
  location?: string;
  organizer?: Participant;
  participants?: Participant[];
  // ---- recurrence (#64) ----
  // Set for a series master AND for an expanded occurrence.
  isRecurring?: boolean;
  // From RECURRENCE-ID: its presence says `start`/`end` are the in-window occurrence rather
  // than the series' original DTSTART.
  recurrenceId?: string;
  // The RRULE, read (`parseRecurrenceRule`). Not exclusive with `recurrenceId`: RFC 5545
  // §3.8.5.3 lets an override block carry its own rule, and then this is that block's rule.
  recurrenceRule?: CalendarRecurrenceRule;
  // An RRULE `recurrenceRule` cannot carry whole, as stored, in its place.
  unparsedRecurrenceRule?: string;
  // Every RDATE line's values joined into one comma-separated list. It proves `start` is not
  // the only date this entry has, which the window guard in `getCalendarEvents` needs (#162).
  //
  // A read shows each value in its own line's frame (`presentRecurrenceDates`); the joined list
  // drops which frame that was, so it is evidence that other dates exist, not a timetable.
  //
  // Normally absent on the listing path: Cyrus strips RDATE (and RRULE) from an expanded block
  // (scripts/probes/calendar-expand.probe.mjs, calendar-rdate-expand.probe.mjs).
  recurrenceDates?: string;
  // ---- time zone (#139, #257) ----
  // `start`/`end` are shown by `displayInstant` in the configured zone; these say where that
  // is not the whole story. `presentCalendarEvent` is the one place they are set.
  //
  // The event's own clock, for each side stored in a named zone other than the configured one.
  native?: CalendarEventNative;
  // `start` is FLOATING (RFC 5545 §3.3.5): its clock is shown as written, in no zone.
  floating?: true;
  // `end` is floating and `start` is not.
  endFloating?: true;
  // `start` (and `end`, unless `unresolvedEndTimeZone` says otherwise) is stored in a zone ICU
  // cannot resolve, so it is shown on that zone's clock, unconverted.
  unresolvedTimeZone?: string;
  // `end` is stored in a zone ICU cannot resolve that is not `unresolvedTimeZone`.
  unresolvedEndTimeZone?: string;
  // `busy` or `free` (#194), derived from TRANSP by readTransparency. `string`, not the closed
  // `Transparency` union, because the account can hold tokens this server never writes.
  // Always present from `get_calendar_event`; listed rows carry it only when not busy.
  transparency?: string;
  // ---- reminders (#200), from `get_calendar_event` only ----
  reminders?: CalendarReminder[];
  // The event follows its calendar's default reminders, which may be none.
  usesDefaultReminders?: true;
  // Set when the payload this row was read from fails `walkICalComponents`, the structure the
  // writes refuse (#237): fields read block by block may be missing. `buildMalformedStructureNote`
  // owns the wording. Never on an `unreadable` row, which already reads nothing.
  malformedStructure?: true;
  // Set on, and only on, the "Untitled" placeholder for a record no VEVENT could be read out of
  // (#239). `buildUnreadableEventNote` owns the wording.
  unreadable?: true;
}

/**
 * An RRULE written out for the reader (#257). Weekdays and months are named in full, an ordinal
 * weekday reads "2nd monday" or "2nd-last friday", a leap month "march (leap)"; under an `rscale`
 * other than gregorian the months are numbered, up to 13. `interval` 1 and `firstDayOfWeek`
 * monday, the defaults, are left out. `until` follows the display rule, and on an all-day series is
 * a date.
 */
export interface CalendarRecurrenceRule {
  frequency: string;
  interval?: number;
  byDay?: string[];
  byMonth?: string[];
  byMonthDay?: number[];
  byYearDay?: number[];
  byWeekNo?: number[];
  byHour?: number[];
  byMinute?: number[];
  bySecond?: number[];
  bySetPosition?: number[];
  count?: number;
  until?: string;
  firstDayOfWeek?: string;
  rscale?: string;
  skip?: string;
}

/**
 * `timeZone` names the zone of `start`, or of `end` when only `end` is here; `endTimeZone`
 * appears only when both sides are here in different zones (a flight, #140).
 */
export interface CalendarEventNative {
  timeZone: string;
  start?: string;
  end?: string;
  endTimeZone?: string;
}

/**
 * A row as parsed, before `presentCalendarEvent`: `start`/`end` as stored, with the zone
 * metadata the window filter and the sort read. Never returned by a read.
 */
export interface ParsedCalendarEvent extends Omit<CalendarEvent, 'recurrenceRule'> {
  // The RRULE value as stored; the guards read it, so an unreadable rule still counts.
  recurrenceRule?: string;
  // The IANA name DTSTART was written in, when it differs from the configured zone. `null`
  // means `start` is FLOATING. A `Z` instant and an all-day value are omitted, not `null`.
  timeZone?: string | null;
  // The name `end` was written in, ONLY when it differs from `start`'s (legal per RFC 5545
  // §3.8.5.3 and #140). Omitted when `end` is absent or computed from a DURATION, which shares
  // start's zone. `null` means one end is floating and the other is not.
  endTimeZone?: string | null;
  // The `Z` value on this side is an instant stored in that side's zone (`timeZone`, and for
  // `end` its own or start's): a DURATION end in the second pass through a repeated hour
  // (`parseICalDuration`), or an expanded listing row whose stored record names the zone
  // (`applyStoredRecord`).
  startOnZone?: true;
  endOnZone?: true;
  // The TZID `recurrenceId` is a wall clock in, or `null` for a floating one; omitted for a `Z`
  // instant or a date.
  recurrenceIdZone?: string | null;
  // The RDATE lines `recurrenceDates` was read from, whose parameters say each value's frame.
  recurrenceDateLines?: string[];
}

// `total` is how many matched before the page was cut, since a capped page read as the whole
// answer looks like an empty calendar (#100).
export interface CalendarEventQueryResult {
  events: CalendarEvent[];
  total: number;
  // The offset the page starts at, for the summary's "from position N" and `nextPosition`.
  position?: number;
  // Set only when the window queried was narrower than the one the caller described. Structure,
  // not prose: the formatter owns the wording, as `QueryResult.exclusion` does for email.
  windowClamp?: CalendarWindowClamp;
  brokenCollections?: string[];
  relativeDates?: RelativeDateResolution[];
}

/**
 * The entries in the calendar home's own listing that failed to list (#136). Absent, never
 * empty, when every entry answered; `buildBrokenCollectionNote` owns the wording.
 *
 * A broken entry keeps only its href, so these are PATHS: there is no name, and no way to say
 * whether it was a calendar at all. No message built from it may claim a calendar was lost.
 */
export type BrokenCollections = string[];

/** What `getCalendars` returns: the listing, plus any collection that failed to list (#136). */
export interface CalendarListResult {
  calendars: CalendarInfo[];
  brokenCollections?: BrokenCollections;
}

/**
 * What `getCalendarEventById` returns. The event is nested rather than carrying the disclosure
 * as a field of its own because the event object IS the tool's JSON body — a `brokenCollections`
 * key inside it would read as a property of the event.
 */
export interface CalendarEventResult {
  event: CalendarEvent;
  /** For the approval preview's organizer line (#271). */
  scheduling: SchedulingFacts;
  /**
   * The OTHER records this id named, when it named more than one (#101). Absent, never empty,
   * when the id is unambiguous. `event` is the first copy in `CalendarObjectLookup`'s order.
   *
   * On the result, not on `CalendarEvent`: that is the shared row type the list path also
   * serialises, and the list path resolves no id.
   */
  otherCopies?: CalendarEventCopy[];
  /**
   * Whether the id was a resource url rather than a shared UID. Meaningful only beside
   * `otherCopies`: an addressed id's writes act on THIS record instead of being refused, so the
   * note must not tell the caller to pick a url. See `CalendarObjectLookup`.
   */
  addressedByUrl?: boolean;
  /** Set when the writes would refuse the addressed id (`CalendarObjectLookup.collision`). */
  addressCollision?: { addressedUid: string | undefined };
  /**
   * The records the id matched that this server could not use as this event, beside the one it
   * answered with (#239). Absent, never empty. Never the answered record itself.
   */
  unreadableCopies?: UnusableCopy[];
  brokenCollections?: BrokenCollections;
}

export interface DeleteCalendarEventResult {
  /** The deleted record's own UID, as update reports it, whichever form of id was passed. */
  eventId: string;
  /** The resource actually deleted, or the series an occurrence was removed from: a UID can spell another record's url. */
  url: string;
  /** Set when one occurrence was excluded rather than the resource deleted (#146). */
  occurrence?: {
    /** The excluded occurrence by the display rule in the configured zone, or its date. */
    excluded: string;
    /** The frame the exclusion was written in: the master's. */
    written: CalendarZoneWriteInfo;
    /** The time written in that frame; absent for a date, or where it is the one shown. */
    writtenAs?: string;
    /** Set when it had been edited on its own, so that its own content went with it. */
    wasEdited?: true;
    /** Set for an invitation: the occurrence is stored as declined, and nothing was excluded. */
    isDeclined?: true;
    /** The whole stored resource before the write, raw. */
    previousICalendar: string;
    /**
     * Set when the write was sent but not shown to have done what was asked: the sentence that leads
     * the result, starting `Not removed:`, `Not declined:`, `Not as asked:` or `Not confirmed:`.
     */
    failure?: string;
  };
  /** Set when a whole repeating event was deleted (#146). */
  series?: {
    /** The whole stored resource, raw. */
    previousICalendar: string;
    /** Whether create_calendar_event takes this series' times and repeat rule. */
    remakeable: boolean;
    /** Set when the delete was sent but the record not shown gone: the sentence that leads the result, starting `Not confirmed:`. */
    failure?: string;
  };
  /** Set when one occurrence and every later one were deleted (#146). */
  from?: FromOccurrence & {
    previousICalendar: string;
    /** As `series.failure`. */
    failure?: string;
  };
  /** Absent when a single event has neither an organizer nor guests, and when no guest is on what is deleted of a repeating one. */
  scheduling?: SchedulingOutcome;
  /** Set, and nothing deleted, on a dry run. */
  plan?: WritePlan;
  brokenCollections?: BrokenCollections;
}

/** Why, and to what, a calendar window ended up narrower than the one the caller described. */
export interface CalendarWindowClamp {
  // The bound the caller OMITTED, which had to be invented CALENDAR_OPEN_WINDOW_DAYS away
  // from the one they gave. `'both'` is the caller who named neither: the window then starts
  // at local midnight today and runs the same invented span forward. Absent when both bounds
  // were named.
  invented?: 'startDate' | 'endDate' | 'both';
  // Caller-named bounds whose resolved instant ran outside the four-digit-year range every
  // consumer of these values can express, and so were pulled back to its edge. `edge` names
  // WHICH edge, because the disclosure is an opposite statement at each end and a window can
  // saturate at both at once.
  saturated?: Array<{ bound: 'startDate' | 'endDate'; edge: 'earliest' | 'latest' }>;
  // The window actually queried. `end` is exclusive.
  start: string;
  end: string;
}

/**
 * Falls back when the configured name is unset, blank, or an unresolved DXT placeholder like
 * "${user_config.fastmail_caldav_display_name}", which would otherwise land in generated iCal.
 * The server's own lookup rejects placeholders too; this guard covers a directly-constructed
 * client.
 */
export function resolveDisplayName(raw: string | undefined, fallback: string): string {
  const trimmed = raw?.trim();
  if (!trimmed || /\$\{[^}]+\}/.test(trimmed)) return fallback;
  return trimmed;
}

/**
 * ICALENDAR STRUCTURE IS DECIDED ON WHOLE CONTENT LINES, NEVER WITH A `/m`-ANCHORED REGEX.
 *
 * RFC 5545 §3.1 knows one line break, CRLF (a bare LF is tolerated because real servers emit
 * it). JavaScript's `/m` anchors also match after U+2028, U+2029 and a bare CR, all of which
 * are legal unescaped inside a TEXT value, so a `/m` regex lets anyone who writes a SUMMARY or
 * DESCRIPTION forge structure: split a VEVENT so its dates vanish, fabricate a second event,
 * or make a resource report ANOTHER resource's UID, which `findCalendarObjectByUID` would then
 * hand to an irreversible delete. Do not "simplify" any of this back to a `/m` regex.
 *
 * Unfolding happens LATER than the component split (see `parseICalValue`), so a marker at the
 * head of a continuation line is text, not structure.
 */
interface ICalContentLine {
  /** The line's text, with no trailing line break. */
  text: string;
  /** Offset of the line's first character in the original payload. */
  start: number;
  /** Offset one past the line's last character, BEFORE its line break. */
  end: number;
}

/**
 * Split a payload into content lines on CRLF or LF and NOTHING else, keeping each line's
 * character offsets so a component can be sliced back out of the original string verbatim
 * (`normalizeMasterVEventFirst` does a literal substring replace on what it is handed).
 */
function icalContentLines(data: string): ICalContentLine[] {
  const out: ICalContentLine[] = [];
  let lineStart = 0;
  let i = 0;
  while (i < data.length) {
    const ch = data[i];
    if (ch === '\n') {
      out.push({ text: data.slice(lineStart, i), start: lineStart, end: i });
      i += 1;
      lineStart = i;
    } else if (ch === '\r' && data[i + 1] === '\n') {
      out.push({ text: data.slice(lineStart, i), start: lineStart, end: i });
      i += 2;
      lineStart = i;
    } else {
      i += 1;
    }
  }
  out.push({ text: data.slice(lineStart), start: lineStart, end: data.length });
  return out;
}

/**
 * Whether a line is a FOLDED CONTINUATION of the line above it (RFC 5545 §3.1). Structural
 * scans skip these: libical folds at a fixed octet count, so a fold placing `UID:` at the head
 * of a continuation is deterministic to construct.
 */
function isFoldedContinuation(line: string): boolean {
  return line.startsWith(' ') || line.startsWith('\t');
}

/**
 * Whether an iCalendar block contains the named property as a whole logical line. It fronts
 * the recurrence refusal on update/delete/respond and the ORGANIZER/ATTENDEE patch routing.
 *
 * CASE-INSENSITIVE (RFC 5545 §3.1): libical upper-cases names, but a third party can PUT
 * `rrule:`, and missing a real rule lets a delete destroy a series it should refuse. At any
 * depth, a VALARM's included.
 */
export function hasICalProperty(block: string, key: string): boolean {
  return propertiesNamed(block, key).length > 0;
}

/**
 * A block's LOGICAL lines, continuations unfolded. Text only, with no offsets: anything that
 * edits the payload uses `icalContentLines` + `structuralLine` instead.
 */
function unfoldedICalLines(block: string): string[] {
  return unfoldLines(icalContentLines(block).map(l => l.text));
}

/** Physical lines joined into logical ones: each continuation's text, less its lead space or tab, goes onto the line above. */
function unfoldLines(lines: string[]): string[] {
  const out: string[] = [];
  for (const text of lines) {
    if (isFoldedContinuation(text) && out.length > 0) out[out.length - 1] += text.slice(1);
    else out.push(text);
  }
  return out;
}

/** One property line, written folded or not, as a single logical line. */
function unfoldedLine(text: string): string {
  return unfoldedICalLines(text).join('\n');
}

/** A BEGIN: or END: line's kind and component name, upper-cased ('' for a bare marker); null for any other line. */
export function componentMarker(text: string): { begin: boolean; name: string } | null {
  const marker = markerLine(text);
  if (marker === null) return null;
  if (marker.startsWith('BEGIN:')) return { begin: true, name: marker.slice('BEGIN:'.length) };
  if (marker.startsWith('END:')) return { begin: false, name: marker.slice('END:'.length) };
  return null;
}

const isVEventBegin = (line: string) => {
  const marker = componentMarker(line);
  return marker !== null && marker.begin && marker.name === 'VEVENT';
};

/**
 * A line's text for STRUCTURAL comparison, or null if the line is a folded continuation.
 * Trailing whitespace (and a stray CR from `\r\r\n`) is trimmed; leading whitespace is not,
 * because it is what makes a line a continuation.
 */
function structuralLine(text: string): string | null {
  if (isFoldedContinuation(text)) return null;
  return trimEnd(text, (ch) => ch === '\r' || ch === '\t' || ch === ' ');
}

/**
 * `structuralLine` upper-cased, for matching a BEGIN:/END: component marker: RFC 5545 §3.1
 * names are case-insensitive. Every marker test on the read and write paths goes through this,
 * so a `begin:valarm` the reads treat as the alarm's is also the alarm's to the write helpers.
 */
function markerLine(text: string): string | null {
  return structuralLine(text)?.toUpperCase() ?? null;
}

/**
 * The write paths' component scans read PHYSICAL lines (callers splice physical indices), so a
 * marker split across a fold is invisible to them. Any logical line that unfolds to a marker is
 * refused up front, even a legal fold no producer seen here emits: fails closed with no
 * logical-to-physical mapping. A property whose text merely CONTAINS a marker is unaffected.
 */
function refuseFoldedComponentMarkers(lines: string[]): void {
  if (hasFoldedComponentMarker(lines)) {
    // Worded generically: a resource with no VTIMEZONE at all can trip this.
    throw new InvalidInputError(
      'Stored calendar resource has a component boundary hidden behind a folded line.'
    );
  }
}

function hasFoldedComponentMarker(lines: string[]): boolean {
  for (let i = 0; i < lines.length; i++) {
    if (isFoldedContinuation(lines[i])) continue; // only ever reached as part of the group below
    let j = i + 1;
    while (j < lines.length && isFoldedContinuation(lines[j])) j++;
    if (j === i + 1) continue; // this logical line was never folded
    const logical = lines[i] + lines.slice(i + 1, j).map(l => l.slice(1)).join('');
    if (/^(BEGIN|END):/i.test(logical)) return true;
  }
  return false;
}

/**
 * Every VEVENT's BEGIN and END line indices in physical `lines`: a block opens at a BEGIN:VEVENT
 * and closes at the next END:VEVENT, whatever lies between (`walkICalComponents` refuses the
 * layouts where that misreads).
 */
function veventSpans(lines: string[]): Array<{ start: number; end: number }> {
  const spans: Array<{ start: number; end: number }> = [];
  let openIdx = -1;
  for (let i = 0; i < lines.length; i++) {
    const marker = componentMarker(lines[i]);
    if (marker?.name !== 'VEVENT') continue;
    if (marker.begin) {
      if (openIdx === -1) openIdx = i;
    } else if (openIdx !== -1) {
      spans.push({ start: openIdx, end: i });
      openIdx = -1;
    }
  }
  return spans;
}

/** Every VEVENT block in a payload, as verbatim substrings of it. */
function extractVEventBlocks(data: string): string[] {
  const lines = icalContentLines(data);
  return veventSpans(lines.map(l => l.text)).map(s => data.slice(lines[s.start].start, lines[s.end].end));
}

export function extractVEvent(data: string): string | null {
  return extractVEventBlocks(data)[0] ?? null;
}

/**
 * Whether a STORED calendar resource holds a repeating series; what update, delete and respond
 * refuse on where the call names no part of it.
 * Read off the resource, never a listing row, whose RRULE expansion has stripped.
 *
 * Fails CLOSED, since it fronts an irreversible write. Any of four markers is enough: an
 * RRULE; an RDATE (RFC 5545 §3.8.5.2, a series with no rule at all, #162); more than one
 * VEVENT block (one resource is one UID, so a second block is an override); or any
 * RECURRENCE-ID (a series whose master was removed). The last two are what the read path's
 * `blockCountProvesSeries` counts, so the two halves agree on what a series is.
 *
 * The scan is VEVENT-WIDE, not position-aware, so a marker inside a VALARM counts. The reads
 * are position-aware (`ICalProperty.own`) and ignore it, so such an event reads as one-off
 * while update/delete/respond refuse it as repeating. The split is deliberate: the payload is
 * malformed, and refusing an irreversible write is the fail-closed direction. For the same
 * reason a marker hidden behind a fold throws: the block count cannot see the VEVENT it opens.
 */
export function isRecurringSeriesResource(icalData: string | null | undefined): boolean {
  if (!icalData) return false;
  refuseFoldedComponentMarkers(icalData.split(/\r?\n/));
  const blocks = extractVEventBlocks(icalData);
  if (blocks.length === 0) return false;
  if (blocks.length > 1) return true;
  return blocks.some((block) =>
    hasICalProperty(block, 'RRULE') || hasICalProperty(block, 'RDATE') || hasRecurrenceId(block));
}

/**
 * The event's SUMMARY for an error message, unescaped, falling back to the caller's id. Read off
 * the MASTER block so an override's re-titled occurrence cannot rename the series.
 */
function calendarObjectTitle(icalData: string | null | undefined, eventId: string): string {
  const blocks = extractVEventBlocks(icalData || '');
  // The master is the block with no RECURRENCE-ID; RFC 5545 does not fix component order, and
  // an all-overrides resource has no master at all, so fall through to the first block.
  const vevent = blocks.find((b) => !hasICalProperty(b, 'RECURRENCE-ID')) ?? blocks[0];
  const summary = vevent ? parseICalValue(vevent, 'SUMMARY') : undefined;
  return summary ? unescapeICalText(summary) : eventId;
}

/** What a write refusal says this server will not do; `respond` answers an invitation (#198). */
export type EventWriteAction = 'update' | 'delete' | 'respond';

const actionVerb = (action: EventWriteAction) => (action === 'respond' ? 'answer' : action);

/** The part of a repeating event a write is for, by the parameter that says so (#146); an answer takes no `fromOccurrence`. */
type SeriesScope = 'series' | 'occurrence' | 'fromOccurrence';

/** Each part a call can name, and how: the one list every refusal about the scope reads. */
const scopeChoices = (action: EventWriteAction): Array<{ scope: SeriesScope; pass: string }> => [
  { scope: 'series', pass: 'series: true for every occurrence' },
  {
    scope: 'occurrence',
    pass: `occurrence for one: the recurrenceId of that occurrence's list_calendar_events row${rowHint(action)}`,
  },
  ...(action === 'respond' ? [] : [{ scope: 'fromOccurrence' as const, pass: 'fromOccurrence, with that recurrenceId, for one other than the first and every later one' }]),
];

/** The part of a repeating event the call names, undefined for none; two are refused whatever the event is. */
function writeScope(action: EventWriteAction, args: { series?: unknown; occurrence?: unknown; fromOccurrence?: unknown }): SeriesScope | undefined {
  const named: SeriesScope[] = [
    ...(coerceBool(args.series, 'series') ? ['series' as const] : []),
    // `null` reads as absent (docs/conventions.md, lenient input coercion).
    ...(['occurrence', 'fromOccurrence'] as const).filter(name => args[name] !== undefined && args[name] !== null),
  ];
  if (named.length > 1) {
    throw new InvalidInputError(
      `${named.join(' and ')} were ${named.length === 2 ? 'both' : 'all'} passed, and a call ${ACTION_DOES[action]} one part of a repeating event. `
      + `Pass only one: ${scopeChoices(action).map(c => c.pass).join('; or ')}.${nothingDone(action)}`,
    );
  }
  return named[0];
}

/**
 * The refusal a write raises on a repeating event when the call does not say which part of it is
 * meant (#146). `refused` holds why a scope would be refused for this series, so a caller is never
 * sent to a parameter the next call refuses. `note` is said only where some scope is open.
 */
export function recurringSeriesRefusal(
  action: EventWriteAction,
  title: string,
  refused: Partial<Record<SeriesScope, string>> = {},
  note = '',
): InvalidInputError {
  // The unescaped title is attacker-choosable text (docs/conventions.md, untrusted values in
  // prose), so it goes through the shared echo inside its double quotes.
  const name = `"${echoCallerText(title)}"`;
  const choices = scopeChoices(action);
  const open = choices.filter(c => refused[c.scope] === undefined);
  const closed = choices.filter(c => refused[c.scope] !== undefined).map(c => `${c.scope} would be refused: ${refused[c.scope]!.replace(FROM_ADVICE, '')}. `).join('');
  const done = OCCURRENCE_DONE[action];
  return new InvalidInputError(
    (open.length > 0
      ? `${name} is a repeating event, so the call must say which part of it is ${done}. Pass ${open.map(c => c.pass).join('; or ')}. ${closed}`
      : `${name} is a repeating event that cannot be ${done} here, whole or in part, and no other parameter allows it. ${closed}`)
    + `${open.length > 0 ? note : ''}Nothing was ${done}. get_calendar_event still works on this id and is read-only.`,
  );
}

/** The refusal of a `series` write this server will not make on this series; `reason` is a clause of its own words. */
function wholeSeriesRefusal(action: EventWriteAction, title: string, reason: string): InvalidInputError {
  return new InvalidInputError(
    `"${echoCallerText(title)}" is a repeating event, but all of it cannot be ${OCCURRENCE_DONE[action]} here in one call: ${reason}.${nothingDone(action)}`,
  );
}

function notASeries(action: EventWriteAction, title: string): InvalidInputError {
  return new InvalidInputError(
    `series was passed, but "${echoCallerText(title)}" is not a repeating event.${nothingDone(action)} To ${action === 'update' ? 'change' : actionVerb(action)} this event, call again without series`
    + `${action === 'update' ? '; to make it repeat, pass recurrenceRule without series' : ''}.`,
  );
}

// ---- one occurrence of a series (#146) ----

/** Which occurrence a value names: a date for an all-day series, else an instant. */
type OccurrenceKey = { kind: 'date'; date: string } | { kind: 'instant'; ms: number };

function sameOccurrence(a: OccurrenceKey | undefined, b: OccurrenceKey): boolean {
  if (!a) return false;
  return a.kind === 'date' ? b.kind === 'date' && a.date === b.date : b.kind === 'instant' && a.ms === b.ms;
}

function msFromICalDateTime(value: string): number {
  return utcMsFromComponents(+value.slice(0, 4), +value.slice(4, 6), +value.slice(6, 8),
    +value.slice(9, 11), +value.slice(11, 13), +value.slice(13, 15));
}

/** Whether a stored value is a date or a time in the form one is stored in, on a day and at a time that exist. */
export const isStoredTime = (value: string) => /^\d{8}(?:T\d{6}Z?)?$/.test(value) && !rollsOver(formatICalDate(value)!);

function wallClockIso(value: string): string {
  return `${value.slice(0, 4)}-${value.slice(4, 6)}-${value.slice(6, 8)}T${value.slice(9, 11)}:${value.slice(11, 13)}:${value.slice(13, 15)}`;
}

/**
 * The occurrence a DTSTART or RECURRENCE-ID line names, each value read in its OWN frame (a
 * `TZID` resolved by ICU, `VALUE=DATE`, or `Z`), so a stored zoned value and an expanded `Z` one
 * naming the same instant compare equal. `undefined` for anything it cannot place: floating, an
 * unusable zone, a malformed parameter list or value, a day or a time that does not exist.
 */
function readOccurrenceKey(line: string): OccurrenceKey | undefined {
  const d = describeDateProperty(line);
  if (storedParamFault(line) !== undefined || !isStoredTime(d.value)) return undefined;
  if (d.frame === 'date') return /^\d{8}$/.test(d.value) ? { kind: 'date', date: d.value } : undefined;
  if (d.frame === 'utc') return /^\d{8}T\d{6}Z$/.test(d.value) ? { kind: 'instant', ms: msFromICalDateTime(d.value) } : undefined;
  if (d.frame !== 'zoned' || !/^\d{8}T\d{6}$/.test(d.value)) return undefined;
  const zone = d.tzid!;
  if (/[\x00-\x1F\x7F]/.test(zone) || !isUsableTimezone(zone)) return undefined;
  return { kind: 'instant', ms: resolveCalendarInstantMs(wallClockIso(d.value), zone) };
}

/** A series one occurrence of which can be written or read; see `assessOccurrenceSeries`. */
interface OccurrenceSeries {
  frame: DateFrame;
  /** The master DTSTART's value: `YYYYMMDD`, `YYYYMMDDTHHMMSS` or `…Z`. */
  value: string;
  /** The master's TZID as stored (quotes kept), which the EXDATE repeats; zoned only. */
  storedTzid?: string;
  /** The same TZID unquoted, as ICU resolves it; zoned only. */
  zone?: string;
  /** This and the keys below hold a floating series' clocks as if they were UTC, as the server's expansion gives them. */
  start: OccurrenceKey;
  overrides: OccurrenceKey[];
  /** Every occurrence the master's EXDATEs already exclude, where it can be read. */
  exclusions: OccurrenceKey[];
}

/**
 * Walk a resource's logical lines with the stack of open components, calling `onProperty` for
 * each property line. Returns false when the component markers do not nest, or a VEVENT opens
 * anywhere but directly inside the VCALENDAR: the layouts that hide lines from
 * `extractVEventBlocks`, which closes a block at the first END:VEVENT (#146, #237). Also when a
 * BEGIN or END line carries parameters: this server reads it as a property, and a parser that
 * reads it as a marker would see another structure. And when a marker's component name is empty
 * or not letters, digits and hyphens.
 */
function walkICalComponents(icalData: string, onProperty: (line: string, stack: string[]) => void = () => {}): boolean {
  const stack: string[] = [];
  for (const line of unfoldedICalLines(icalData)) {
    if (/^(BEGIN|END);/.test(markerLine(line) ?? '')) return false;
    const marker = componentMarker(line);
    if (marker && !/^[A-Za-z0-9-]+$/.test(marker.name)) return false;
    if (marker?.begin) {
      if (marker.name === 'VEVENT' && (stack.length !== 1 || stack[0] !== 'VCALENDAR')) return false;
      stack.push(marker.name);
    } else if (marker) {
      if (stack.pop() !== marker.name) return false;
    } else {
      onProperty(line, stack);
    }
  }
  return stack.length === 0;
}

/**
 * The refusal update, respond and whole-event delete raise on a stored resource
 * `walkICalComponents` rejects: every gate they run reads the resource block by block, so such a
 * layout can hide an RRULE or an ATTENDEE from them (#237).
 */
function hiddenLayoutRefusal(action: EventWriteAction, title: string): InvalidInputError {
  return new InvalidInputError(
    `"${echoCallerText(title)}" is stored in a malformed form, so this server will not ${action === 'update' ? 'change' : actionVerb(action)} it.`,
  );
}

/**
 * The names of the resource's properties, read over the WHOLE text rather than per VEVENT block,
 * so a component `extractVEventBlocks` cannot see past cannot hide a line from the series gates.
 * A top-level VTIMEZONE's RRULE and RDATE lines are left out: they are daylight rules, not the
 * event's. Undefined for a layout `walkICalComponents` rejects.
 */
function resourcePropertyNames(icalData: string): string[] | undefined {
  const names: string[] = [];
  const nests = walkICalComponents(icalData, (line, stack) => {
    const name = propertyName(line);
    const daylightRule = stack[0] === 'VCALENDAR' && stack[1] === 'VTIMEZONE' && (name === 'RRULE' || name === 'RDATE');
    if (name && !daylightRule) names.push(name);
  });
  return nests ? names : undefined;
}

/** A record that is one series: one main event (no RECURRENCE-ID) carrying the record's only RRULE, plus edited occurrences. */
interface RuledSeries {
  master: string;
  overrides: string[];
  /** How many properties of a name the whole record holds (`resourcePropertyNames`). */
  count: (name: string) => number;
}

function ruledSeries(icalData: string): RuledSeries | { reason: string } {
  const names = resourcePropertyNames(icalData);
  if (!names) {
    return { reason: 'it is stored in a malformed form' };
  }
  const count = (name: string) => names.filter(n => n === name).length;
  const blocks = extractVEventBlocks(icalData);
  const masters = blocks.filter(b => !hasRecurrenceId(b));
  const master = masters[0];
  if (masters.length !== 1 || count('RRULE') !== 1 || !hasOwnICalProperty(master, 'RRULE')) {
    return { reason: 'it is not one series with a single repeat rule on one main event' };
  }
  return { master, overrides: blocks.filter(b => hasRecurrenceId(b)), count };
}

/** Whether an edited occurrence carries `RANGE`, and so changes the ones after it as well. */
const appliesToRange = (block: string) =>
  parseAllICalProperties(block, 'RECURRENCE-ID').some(line => /;RANGE=/i.test(line.slice(0, findValueBoundary(line))));

/** Why a series is more than its rule and its edited and deleted occurrences, or undefined. */
function beyondRuleReason(count: RuledSeries['count'], cannot: 'verify' | 'make'): string | undefined {
  if (count('RDATE') > 0) return `it lists extra occurrence dates, which this server cannot ${cannot}`;
  if (count('EXRULE') > 0) return `it excludes occurrences by a rule, which this server cannot ${cannot}`;
  return undefined;
}

/**
 * The series a whole-series write is for, or why this server writes none like it (#146). Any
 * repeat rule will do, one outside the create menu included: the test is the kind of record
 * (CONTRIBUTING, "A destroy must not remove what the server cannot recreate").
 */
function wholeSeries(icalData: string): RuledSeries | { reason: string } {
  const series = ruledSeries(icalData);
  if ('reason' in series) return series;
  const beyond = beyondRuleReason(series.count, 'make');
  if (beyond !== undefined) return { reason: beyond };
  if (series.overrides.some(appliesToRange)) {
    return { reason: 'an edited occurrence of it applies to every later one too, which this server cannot make' };
  }
  return series;
}

/**
 * Whether one occurrence of this stored series can be deleted, changed or read here, or why not.
 *
 * Accepted: a `ruledSeries`. The property gates read the whole resource (`resourcePropertyNames`).
 * Who the series reaches is each write's own test (`seriesPeopleRefusal`), and a read mails no one.
 *
 * Returns the reason as a clause of the server's own words with any stored value already echoed.
 */
function assessOccurrenceSeries(icalData: string): { series: OccurrenceSeries } | { reason: string } {
  const ruled = ruledSeries(icalData);
  if ('reason' in ruled) return ruled;
  const { master, overrides, count } = ruled;
  const beyond = beyondRuleReason(count, 'verify');
  if (beyond !== undefined) return { reason: beyond };
  const starts = parseAllICalProperties(master, 'DTSTART');
  const d = starts.length === 1 ? describeDateProperty(starts[0]) : undefined;
  const readKey = d?.frame === 'floating' ? placedKey : readOccurrenceKey;
  const start = starts.length === 1 ? readKey(starts[0]) : undefined;
  // Before the frame: a parameter that cannot be read hides a TZID, so the start reads as floating.
  let storedTzid: string | undefined;
  if (d?.frame === 'zoned' || d?.frame === 'floating') {
    try {
      storedTzid = inheritableStoredTzid('DTSTART', starts[0]);
    } catch {
      return { reason: 'the time zone parameter on its start cannot be read' };
    }
  }
  if (d?.frame === 'zoned') {
    if (!isUsableTimezone(d.tzid!)) {
      return { reason: `its start's time zone "${describeUntrustedAt(d.tzid, ZONE_ECHO_LIMIT)}" is not one this server can resolve` };
    }
  }
  if (!d || !start || (d.frame === 'zoned' && storedTzid === undefined)) {
    return { reason: 'its start cannot be read' };
  }
  const overrideKeys: OccurrenceKey[] = [];
  for (const block of overrides) {
    const ids = parseAllICalProperties(block, 'RECURRENCE-ID');
    const boundary = ids.length === 1 ? findValueBoundary(ids[0]) : -1;
    if (boundary !== -1 && /;RANGE=/i.test(ids[0].slice(0, boundary))) {
      return { reason: 'an edited occurrence applies to a range of occurrences' };
    }
    const key = ids.length === 1 ? readKey(ids[0]) : undefined;
    if (!key || key.kind !== start.kind) {
      const valueAt = ids[0] === undefined ? -1 : findValueBoundary(ids[0]);
      const raw = valueAt === -1 ? '' : ` "${describeUntrustedAt(ids[0].slice(valueAt + 1), ZONE_ECHO_LIMIT)}"`;
      return { reason: `which occurrence an edited occurrence${raw} replaces cannot be read` };
    }
    overrideKeys.push(key);
  }
  // An EXDATE value list (RFC 5545 section 3.8.5.1) shares one parameter list; each value is read
  // in it. An unreadable one is skipped: this list only stops a duplicate being written.
  const exclusions: OccurrenceKey[] = [];
  for (const line of parseAllICalProperties(master, 'EXDATE')) {
    const boundary = findValueBoundary(line);
    if (boundary === -1) continue;
    for (const value of line.slice(boundary + 1).split(',')) {
      const key = readKey(`${line.slice(0, boundary)}:${value.trim()}`);
      if (key) exclusions.push(key);
    }
  }
  return {
    series: {
      frame: d.frame,
      value: d.value,
      storedTzid,
      zone: d.frame === 'zoned' ? d.tzid : undefined,
      start,
      overrides: overrideKeys,
      exclusions,
    },
  };
}

/** What a call does with the occurrence it names: `-from` is that one and every later one, named as `fromOccurrence`. */
type OccurrenceAction = 'delete' | 'update' | 'respond' | 'read' | 'delete-from' | 'update-from';

const OCCURRENCE_DONE: Record<OccurrenceAction, string> = { 'delete': 'deleted', 'update': 'changed', 'respond': 'answered', 'read': 'read', 'delete-from': 'deleted', 'update-from': 'changed' };
const ACTION_DOES: Record<EventWriteAction, string> = { update: 'changes', delete: 'deletes', respond: 'answers' };
const reachesLater = (action: OccurrenceAction) => action.endsWith('-from');
const occurrenceParam = (action: OccurrenceAction) => (reachesLater(action) ? 'fromOccurrence' : 'occurrence');
/** What a refusal ends its first sentence with; a read leaves nothing to reassure about. */
const nothingDone = (action: OccurrenceAction) => (action === 'read' ? '' : ` Nothing was ${OCCURRENCE_DONE[action]}.`);
const rowHint = (action: OccurrenceAction) => (reachesLater(action) ? ''
  : ', or its start for the first occurrence, whose row has no recurrenceId');

function occurrenceSeriesRefusal(action: OccurrenceAction, title: string, reason: string): InvalidInputError {
  return new InvalidInputError(
    `"${echoCallerText(title)}" is a repeating event, but one occurrence of it ${reachesLater(action) ? 'and every later one ' : ''}cannot be ${OCCURRENCE_DONE[action]} here: ${reason}.${nothingDone(action)}`,
  );
}

function requireOccurrenceText(occurrence: unknown, action: OccurrenceAction): string {
  if (typeof occurrence === 'string' && occurrence.trim() !== '') return occurrence;
  throw new InvalidInputError(
    `${occurrenceParam(action)} must be a non-empty string; received ${typeof occurrence === 'string' ? 'a blank string' : Array.isArray(occurrence) ? 'array' : typeof occurrence}.`
    + `${nothingDone(action)} Pass the recurrenceId of the occurrence's list_calendar_events row${rowHint(action)}.`,
  );
}

function unusableExpansion(action: OccurrenceAction, title: string, occurrence: string, why: string): InvalidInputError {
  return new InvalidInputError(
    `The calendar server's expansion of "${echoCallerText(title)}" around ${occurrenceParam(action)} "${echoCallerText(occurrence)}" cannot be used: ${why}.${nothingDone(action)}`,
  );
}

function notAnOccurrence(action: OccurrenceAction, title: string, occurrence: string): InvalidInputError {
  return new InvalidInputError(
    `${occurrenceParam(action)} "${echoCallerText(occurrence)}" is not a current occurrence of "${echoCallerText(title)}": the calendar server's own expansion of the `
    + `series has no occurrence there, which is also what an occurrence already deleted looks like.${nothingDone(action)} `
    + `Pass the recurrenceId of a list_calendar_events row of this series${rowHint(action)}.`,
  );
}

/** What the occurrence argument resolves to: the occurrence to verify, and how the series' own frame writes it. */
interface ResolvedOccurrence {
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
function resolveOccurrence(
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

/**
 * Where a block of a series starts, by the date it is on where it is all-day; undefined where that
 * cannot be read. `readsClock` is whether a clock with no zone can be: in any stored block, and in one
 * from the server's expansion, which writes every time in UTC, only where the series is floating.
 */
function blockStart(block: string, readsClock: boolean): OccurrenceKey | undefined {
  if (isDayStoredAsClock(block) && expandedStart(block, readsClock) === undefined) return undefined;
  const line = startLineOf(withItsDates(block));
  return line === undefined ? undefined : readsClock ? placedKey(line) : readOccurrenceKey(line);
}

/** Whether a stored block starts at a clock with no zone that can be read. */
const isOnFloatingTime = (block: string) => {
  const line = parseAllICalProperties(block, 'DTSTART')[0];
  return line !== undefined && describeDateProperty(line).frame === 'floating' && placedKey(line) !== undefined && !isDayStoredAsClock(block);
};

/** Whether a stored block starts in a time zone it names, one this server cannot resolve included. */
const isInNamedZone = (block: string) => {
  const line = parseAllICalProperties(block, 'DTSTART')[0];
  return line !== undefined && describeDateProperty(line).frame === 'zoned' && storedParamFault(line) === undefined;
};

/** `blockStart` where the server's expansion puts it, which shows one occurrence at any instant: a clock with no zone is at that clock in UTC. */
function expandedStart(block: string, readsClock: boolean): OccurrenceKey | undefined {
  if (!isDayStoredAsClock(block)) return blockStart(block, readsClock);
  return placedKey(parseAllICalProperties(block, 'DTSTART')[0]);
}

/**
 * Whether the server counts on a start in the zone `tzid` names: not under these three names, as
 * they are spelled here, though it does under others for UTC (measured,
 * docs/fastmail-action-availability.md, "Stored times that do not exist").
 */
const isCountedOnIn = (tzid: string) => !['UTC', 'Etc/UTC', 'GMT'].includes(tzid);

/**
 * A block's DTSTART line, with the time of an edited occurrence that does not exist (30 February,
 * 25:00) written as the one it counts on to, which is where the server lists it (measured). The
 * server counts on only a time in a named zone (`isCountedOnIn`), and not a series' own start, so
 * any other is as stored.
 */
function startLineOf(block: string): string | undefined {
  const line = parseAllICalProperties(block, 'DTSTART')[0];
  if (line === undefined || !hasRecurrenceId(block)) return line;
  const value = lineValue(line);
  if (!/^\d{8}T\d{6}$/.test(value) || isStoredTime(value)) return line;
  const { frame, tzid } = describeDateProperty(line);
  if (frame !== 'zoned' || !isCountedOnIn(tzid!)) return line;
  const real = formatWallClockIso(msFromICalDateTime(value)).replace(/[-:]/g, '');
  return `${line.slice(0, findValueBoundary(line) + 1)}${real}`;
}

/**
 * The instant the server's expansion keeps a start at, a date being midnight UTC (measured,
 * docs/fastmail-action-availability.md, "Two occurrences at one start"). It holds one occurrence at any instant, so two starts that share
 * one hide one of the two, a date and a time included.
 */
const expandedMs = (key: OccurrenceKey) => (key.kind === 'date' ? msFromICalDateTime(`${key.date}T000000`) : key.ms);

const startsTogether = (a: OccurrenceKey | undefined, b: OccurrenceKey | undefined) => a !== undefined && b !== undefined && expandedMs(a) === expandedMs(b);

/** Whether two date lines have the same text after their names, and so one moment: a check that spares a zone conversion for each. */
const isWrittenAlike = (a: string | undefined, b: string | undefined) =>
  a !== undefined && b !== undefined && a.slice(a.search(/[;:]/)) === b.slice(b.search(/[;:]/));

/** `readOccurrenceKey`, with a clock that has no zone read as the server's expansion gives it: as that clock in UTC. */
function placedKey(line: string | undefined): OccurrenceKey | undefined {
  if (line === undefined) return undefined;
  const { frame, value } = describeDateProperty(line);
  if (frame !== 'floating') return readOccurrenceKey(line);
  return storedParamFault(line) === undefined && isStoredTime(value) ? { kind: 'instant', ms: msFromICalDateTime(value) } : undefined;
}

const OCCURRENCE_TWICE = 'the answer holds one occurrence more than once';

type HeldRecord = { record: string } | { unusable: string };

/** The record an expansion is read beside, and, where the server may not hold it, a read of the one it does, to show `what`. */
interface RecordBeside {
  record: string;
  reread?: (what: string) => Promise<HeldRecord>;
}

interface ShownOccurrences {
  /** The occurrences an expansion shows, by `occurrenceMapKey`. */
  shown: Map<string, string>;
  /** Each name it held the series' own block for (`leftoversIn`), and whether it held the edited one too. */
  leftovers: Map<string, boolean>;
}

/** What `CalDAVCalendarClient.expandSeries` read of one series. */
type ExpandedSeries = { blocks: string[] } | { absent: true } | { unusable: string };

/** The occurrence an expanded block is: by RECURRENCE-ID, or its start as the bare first instance. */
function expandedOccurrenceKey(block: string): OccurrenceKey | undefined {
  const line = parseAllICalProperties(block, 'RECURRENCE-ID')[0] ?? parseAllICalProperties(block, 'DTSTART')[0];
  return line === undefined ? undefined : readOccurrenceKey(line);
}

/** Of a name `onSeriesClock` reads: the moment the server's expansion gives it as, the start beside it, and the moment of the occurrence it is. */
interface ClockName { given: number; start: number; is: number }

/** A record with those names written in the series' zone, and the ones the server's expansion gives as another moment. */
interface ClockReading { data: string; names: ClockName[] }

/**
 * Read an edited occurrence's name that has no time zone, in a series that has one, as the web app does: on
 * the series' clock (measured, docs/fastmail-action-availability.md, "An occurrence named with no time zone").
 * The server's expansion gives that name as its digits in UTC, and the series' own occurrence beside it.
 * Any other such name stays as stored, not having been measured, as does one where another edited occurrence
 * has either moment: the two could not be told apart, or writing the name in the zone would hide the other.
 */
function onSeriesClock(record: string, configuredZone: string): ClockReading {
  const asStored: ClockReading = { data: record, names: [] };
  const blocks = extractVEventBlocks(record);
  /** The value of a block's one name, where that has no zone; `hasRecurrenceId` is true of one in an alarm alone too. */
  const floatingName = (block: string) => {
    const lines = parseAllICalProperties(block, 'RECURRENCE-ID');
    return lines.length === 1 && describeDateProperty(lines[0]).frame === 'floating' ? lineValue(lines[0]) : undefined;
  };
  if (blocks.every(block => floatingName(block) === undefined)) return asStored;
  const repeated = withoutRepeatedDates(record, configuredZone);
  const dated = repeated?.isKnown ? repeated.data : record;
  if ('reason' in wholeSeries(dated)) return asStored;
  const master = extractVEventBlocks(dated).find(block => !hasRecurrenceId(block))!;
  const steppable = steppableSeries([master], configuredZone);
  const zone = steppable?.at.zone;
  if (!steppable || zone === undefined || zoneNamesEqual(zone, 'UTC') || !zoneNamesEqual(zone, configuredZone)) return asStored;
  const seriesLine = parseAllICalProperties(master, 'DTSTART')[0];
  // Its zone could not be written on the name.
  if (storedParamFault(seriesLine) !== undefined) return asStored;

  const entries = editedEntries(blocks);
  const read = entries.flatMap(({ at, start, name: given }) => {
    const digits = floatingName(blocks[at]);
    if (digits === undefined || given === undefined || start === undefined) return [];
    // Its name cannot be replaced.
    if (hasFoldedComponentMarker(blocks[at].split(/\r?\n/))) return [];
    const own = describeDateProperty(parseAllICalProperties(blocks[at], 'DTSTART')[0]);
    if (own.frame !== 'zoned' || !zoneNamesEqual(own.tzid!, zone)) return [];
    const is = resolveCalendarInstantMs(wallClockIso(digits), zone);
    const isTaken = entries.some(other => other.at !== at && (other.name === is || other.name === given || (given !== is && (other.start === given || other.start === is))));
    return isTaken || digits.slice(9) !== lineValue(seriesLine).slice(9) ? [] : [{ at, digits, given, start, is }];
  });
  const givenAt = occurrencesAt(steppable.rule, steppable.at, read.map(({ is }) => is));
  const named = new Map(read.filter(({ is }) => givenAt(is) === 'occurrence').map(name => [name.at, name]));
  if (named.size === 0) return asStored;
  const tzid = inheritableStoredTzid('DTSTART', seriesLine);
  const data = editVEvents(record, (block, at) => {
    const name = named.get(at);
    return name ? replaceICalProperty(block, 'RECURRENCE-ID', foldICalLine(`RECURRENCE-ID;TZID=${tzid}:${name.digits}`, detectLineEnding(record))) : block;
  });
  return { data, names: [...named.values()].filter(({ given, is }) => given !== is) };
}

/** The blocks of an answer of the server's expansion, each of `names` given as the occurrence it is. */
function withClockNames(answer: string[], names: ClockName[]): string[] {
  if (names.length === 0) return answer;
  return answer.map((block) => {
    const [given, start] = ['RECURRENCE-ID', 'DTSTART'].map((property) => {
      const line = parseAllICalProperties(block, property)[0];
      const key = line === undefined ? undefined : placedKey(line);
      return key && expandedMs(key);
    });
    const name = names.find(of => of.given === given && of.start === start);
    return name ? replaceICalProperty(block, 'RECURRENCE-ID', `RECURRENCE-ID:${icalUtc(name.is)}`) : block;
  });
}

/** `match` with its record as `onSeriesClock` reads it. */
function matchOnSeriesClock(match: CalendarObjectMatch): CalendarObjectMatch {
  const { data } = match.object;
  if (typeof data !== 'string') return match;
  const read = readOnSeriesClock(data);
  return read === data ? match : { ...match, object: { ...match.object, data: read }, asHeld: data };
}

/** A record as `onSeriesClock` reads it. One read back after a write is judged so too: the server may have kept a name with no zone. */
const readOnSeriesClock = (record: string): string => onSeriesClock(record, resolveUsableTimezone(getDefaultTimezone())).data;

const recordAsHeld = ({ object, asHeld }: CalendarObjectMatch): string => asHeld ?? object.data ?? '';

/** A block of the server's expansion that is the series' own, though that occurrence is stored elsewhere as an edited one. */
interface Leftover {
  at: number;
  name: string;
  isBesideEdited: boolean;
  /** Where each edited block of that name is put, `NaN` where that cannot be read. */
  starts: number[];
}

const isStartIn = (ms: number, range: { start: string; end: string }) => ms >= Date.parse(range.start) && ms < Date.parse(range.end);

/**
 * The blocks in an answer of the server's expansion that are the series' own, at the original
 * moment of an occurrence stored on floating time in a series that is not, or in a time zone in a
 * series on floating time (docs/fastmail-action-availability.md, "One occurrence on floating time"), or
 * of one of `names`.
 * None is a block that still carries its rule or extra dates, which stands for more than one date. Nor,
 * in a series on floating time, is one with no other beside it where no edited copy's start can be read,
 * or one starts in the `range` asked for and the record has none in its place: it may be the edited one.
 */
function leftoversIn(answer: string[], { data: record, names }: ClockReading, range: { start: string; end: string }): Leftover[] {
  const blocks = extractVEventBlocks(record);
  const series = blocks.find(block => !hasRecurrenceId(block));
  if (series === undefined) return [];
  const isFloating = isOnFloatingTime(series);
  const isOtherwise = isFloating ? isInNamedZone : isOnFloatingTime;
  if (names.length === 0 && !blocks.some(isOtherwise)) return [];
  const isClockName = new Set(names.map(({ is }) => is));
  const entries = editedEntries(blocks);
  const held = heldByEdited(entries);
  const edited = new Map<string | undefined, typeof entries>();
  for (const entry of entries) {
    const name = placedKey(parseAllICalProperties(blocks[entry.at], 'RECURRENCE-ID')[0]);
    if (name !== undefined) edited.set(occurrenceMapKey(name), [...edited.get(occurrenceMapKey(name)) ?? [], entry]);
  }
  const placed = (key: OccurrenceKey | undefined) => (key ? expandedMs(key) : Number.NaN);
  const shown = answer.map((block) => {
    const key = expandedOccurrenceKey(block);
    return { block, name: key && occurrenceMapKey(key), original: placed(key), start: placed(placedKey(parseAllICalProperties(block, 'DTSTART')[0] ?? '')) };
  });
  const elsewhere = new Set(shown.filter(({ start, original }) => start !== original).map(({ name }) => name));
  const isMissing = ({ at, start }: EditedEntry) => start !== undefined && isStartIn(start, range) && held.get(start) === at;
  return shown.flatMap(({ block, name, original, start }, at): Leftover[] => {
    const own = edited.get(name);
    if (!own?.some(of => isClockName.has(of.name!) || isOtherwise(blocks[of.at])) || start !== original) return [];
    const starts = own.map(of => of.start ?? Number.NaN);
    if (starts.includes(original)) return [];
    if (isFloating && !elsewhere.has(name) && (starts.every(Number.isNaN) || own.some(isMissing))) return [];
    if (hasICalProperty(block, 'RRULE') || hasICalProperty(block, 'RDATE')) return [];
    return [{ at, name: name!, isBesideEdited: elsewhere.has(name), starts }];
  });
}

/** The server's verification window around an occurrence: its UTC day or instant, widened by MAX_UTC_OFFSET_MS. */
function occurrenceWindow(target: OccurrenceKey): { start: string; end: string } {
  const from = target.kind === 'date' ? msFromICalDateTime(`${target.date}T000000`) : target.ms;
  const to = target.kind === 'date' ? from + 24 * 60 * 60 * 1000 : target.ms;
  return {
    start: shiftIsoMs(new Date(from).toISOString(), -MAX_UTC_OFFSET_MS),
    end: shiftIsoMs(new Date(to).toISOString(), MAX_UTC_OFFSET_MS),
  };
}

/** `occurrenceWindow` around each of `keys`, the overlapping ones joined. */
function occurrenceWindows(keys: OccurrenceKey[]): Array<{ start: string; end: string }> {
  const windows = keys.map(occurrenceWindow).sort((a, b) => Date.parse(a.start) - Date.parse(b.start));
  const joined: typeof windows = [];
  for (const window of windows) {
    const last = joined.at(-1);
    if (last && Date.parse(window.start) <= Date.parse(last.end)) {
      if (Date.parse(window.end) > Date.parse(last.end)) last.end = window.end;
    } else joined.push(window);
  }
  return joined;
}

const displayOccurrence = (key: OccurrenceKey, zone: string) => (key.kind === 'date' ? formatICalDate(key.date)! : displayInstant(key.ms, zone));

const occurrenceMapKey = (key: OccurrenceKey) => (key.kind === 'date' ? `date:${key.date}` : `ms:${key.ms}`);

/** What a block says of an occurrence, in a form that compares equal however the server spells it. */
interface OccurrenceContent {
  start?: string;
  endMs?: number;
  title: string;
  description: string;
  location: string;
  transparency: string;
  reminders: string;
}

function occurrenceContent(block: string, configuredZone: string, login: string, isFloating: boolean): OccurrenceContent {
  const start = blockStart(block, isFloating);
  const text = (name: string) => unescapeICalText(parseICalValue(block, name) ?? '').trim();
  return {
    start: start && occurrenceMapKey(start),
    // Dates are compared as dates: two of them can be one midnight in a zone that skipped a day.
    endMs: veventEnd(withItsDates(block), start?.kind === 'date' || isFloating ? 'UTC' : configuredZone, 0).endMs,
    title: text('SUMMARY'),
    description: text('DESCRIPTION'),
    location: text('LOCATION'),
    transparency: readTransparency(block),
    reminders: reminderState(block, login, true),
  };
}

const sameContent = (a: OccurrenceContent, b: OccurrenceContent) =>
  (Object.keys({ ...a, ...b }) as Array<keyof OccurrenceContent>).every(key => a[key] === b[key]);

/**
 * Whether a change has a part `occurrenceContent` cannot tell in an expansion, which only the
 * stored record shows: a zone, since an expansion gives every time in UTC, who is on it, or space around a text.
 */
function changesUnseen(before: string, after: string): boolean {
  const zones = (block: string) => {
    const [start, end] = ['DTSTART', 'DTEND'].map(name => parseAllICalProperties(block, name)[0]);
    return [start, end ?? start].map(line => line && zoneState(line)).join('\n');
  };
  return zones(before) !== zones(after) || comparisonState(peopleState(before)) !== comparisonState(peopleState(after)) || ['SUMMARY', 'DESCRIPTION', 'LOCATION'].some((name) => {
    const [was, is] = [fieldValue(before, name), fieldValue(after, name)];
    return was !== is && was.trim() === is.trim();
  });
}

const MAX_ICAL_INTEGER = 2_147_483_647;

/**
 * One above the highest SEQUENCE on any of `blocks`, or undefined where that is not a number the
 * property can hold, or a stored one is not: a write refuses rather than replace such a value.
 */
export function raisedSequence(blocks: string[]): number | undefined {
  const stored = blocks.map((block) => {
    const lines = parseAllICalProperties(block, 'SEQUENCE');
    const value = parseICalValue(block, 'SEQUENCE')?.trim() ?? '';
    return lines.length === 0 ? 0 : lines.length === 1 && /^\+?\d+$/.test(value) ? Number(value) : NaN;
  });
  const next = 1 + Math.max(...stored);
  return next <= MAX_ICAL_INTEGER ? next : undefined;
}

/** `block` with its SEQUENCE set to `sequence`, the line's parameters kept, and the line itself where it already says that. */
function withSequence(block: string, sequence: number, lineEnding: string): string {
  const line = parseAllICalProperties(block, 'SEQUENCE')[0];
  if (Number(parseICalValue(block, 'SEQUENCE') ?? 0) === sequence) return block;
  const head = line === undefined ? 'SEQUENCE' : line.slice(0, findValueBoundary(line));
  return replaceICalProperty(block, 'SEQUENCE', foldICalLine(`${head}:${sequence}`, lineEnding));
}

/**
 * Whether no occurrence of this record was ever changed or deleted by itself. The web app raises
 * the number at the first such change whatever it is, and not at every later one (measured,
 * docs/fastmail-action-availability.md, "Sequence numbers on a series").
 */
const isFirstOccurrenceChange = (blocks: string[]) =>
  !blocks.some(block => hasRecurrenceId(block) || hasICalProperty(block, 'EXDATE'));

/**
 * What one block becomes where the record's number is `sequence` afterwards: a write that raises it
 * stamps every block, and one that does not leaves each block's stamps, as the web app does.
 */
function numberedBlock(block: string, sequence: number, raisedAt: string | undefined, lineEnding: string): string {
  return withSequence(raisedAt === undefined ? block : stamped(block, raisedAt), sequence, lineEnding);
}

const icalNow = () => new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');

const stamped = (block: string, now: string) =>
  replaceICalProperty(replaceICalProperty(block, 'DTSTAMP', `DTSTAMP:${now}`), 'LAST-MODIFIED', `LAST-MODIFIED:${now}`);

/**
 * Why this series cannot be written to, as far as the record alone says; else its ORGANIZER values
 * and ATTENDEE lines, which decide the rest. Both are read over the whole record: one outside a
 * block's own lines could still reach the server. An alarm's are not, since an email reminder's
 * recipient is no guest. `raises` is false for a write that leaves no revision number behind.
 */
function seriesPeople(data: string, raises: boolean): { reason: string } | { organizers: string[]; attendees: string[] } {
  const organizers: string[] = [];
  const attendees: string[] = [];
  let unnamed = false;
  walkICalComponents(data, (line, stack) => {
    if (stack.includes('VALARM')) return;
    const name = propertyName(line);
    if (name === 'ORGANIZER') organizers.push(line);
    if (name === 'ATTENDEE') attendees.push(line);
    // A line whose name cannot be read could be an ORGANIZER to the server (#278), where one can stand.
    const holdsPeople = stack.length > 1 && stack[1] !== 'VTIMEZONE';
    if (holdsPeople && name === undefined && line.trim() !== '') unnamed = true;
  });
  if (unnamed) return { reason: 'it is stored in a malformed form' };
  const blocks = extractVEventBlocks(data);
  if (blocks.some(block => parseAllICalProperties(block, 'ORGANIZER').length > 1)) return { reason: 'it names more than one organizer' };
  if (organizers.length === 0 && attendees.length > 0) {
    return { reason: 'it lists attendees but no organizer, so whether anyone would be mailed is unknown' };
  }
  const addresses = organizers.map((line) => {
    const split = splitPropertyLine(line);
    return split && organizerAddress(split.value);
  });
  if (addresses.some(address => address === undefined)) return { reason: 'its organizer cannot be read' };
  // One outside every block's own lines could be mailed, and nothing here could say so.
  const named = new Set(blocks.flatMap(block => parseAllICalProperties(block, 'ATTENDEE')));
  if (attendees.some(line => !named.has(line))) return { reason: 'it is stored in a malformed form' };
  if (raises && raisedSequence(blocks) === undefined) return { reason: 'the revision number stored on it is not one this server can raise' };
  return { organizers: addresses.map(address => asciiLower(address!)), attendees };
}

/** `data` with each VEVENT block replaced by what `edit` returns for it; every byte outside them is kept. */
function editVEvents(data: string, edit: (block: string, index: number) => string): string {
  const lines = icalContentLines(data);
  let out = '';
  let at = 0;
  veventSpans(lines.map(l => l.text)).forEach((span, index) => {
    const start = lines[span.start].start;
    const end = lines[span.end].end;
    out += data.slice(at, start) + edit(data.slice(start, end), index);
    at = end;
  });
  return out + data.slice(at);
}

/**
 * The whole event block an unedited occurrence stands for (#146), as the web app stores an edited
 * one (docs/fastmail-action-availability.md, "Editing one occurrence of a series"): the series
 * block without its rule, exclusions and extra dates, naming and starting at the occurrence. Its end is the one
 * the server's own expansion gives it, written as the series writes its own; a length is kept.
 */
function occurrenceBlock(master: string, resolved: ResolvedOccurrence, expandedBlock: string, configuredZone: string): string {
  const lineEnding = detectLineEnding(master);
  const fold = (line: string) => foldICalLine(line, lineEnding);
  let block = ['RRULE', 'EXDATE', 'RDATE'].reduce(removeAllICalProperties, master);
  const named = `${resolved.params}:${resolved.value}`;
  block = replaceICalProperty(block, 'DTSTART', [`RECURRENCE-ID${named}`, `DTSTART${named}`].map(fold).join(lineEnding));
  const endLine = parseAllICalProperties(master, 'DTEND')[0];
  if (endLine === undefined) return block;

  const unreadable = () => new InvalidInputError('The end of that occurrence cannot be read. Nothing was changed.');
  if (resolved.target.kind === 'date') {
    const date = parseICalValue(expandedBlock, 'DTEND')?.trim() ?? '';
    if (!/^\d{8}$/.test(date)) throw unreadable();
    return replaceICalProperty(block, 'DTEND', fold(`DTEND;VALUE=DATE:${date}`));
  }
  const { endMs } = veventEnd(expandedBlock, configuredZone, 0);
  if (endMs === undefined) throw unreadable();
  const isFloating = resolved.written.kind === 'floating' && describeDateProperty(endLine).frame === 'floating';
  const end = isFloating ? `DTEND:${icalUtc(endMs).slice(0, -1)}` : timedEndLine(endLine, resolved.target.ms, endMs);
  return replaceICalProperty(block, 'DTEND', fold(end));
}

/**
 * `block`, an occurrence of `master` that starts at the series' clock, for a call that takes its zone off: where the
 * two sides of the series are not both moments, its end is as far on by the clock as the series' is.
 */
function endingByClocks(block: string, master: string): string {
  if (!hasUnplacedSide(master)) return block;
  const [from, to] = [master, block].map((b) => { const line = startLineOf(b)!; return seriesWallMs(line, describeDateProperty(line)); });
  const endLine = parseAllICalProperties(master, 'DTEND')[0];
  const moved = from === undefined || to === undefined ? undefined : shiftedLine(endLine, describeDateProperty(endLine), to - from);
  return moved === undefined ? block : replaceICalProperty(removeAllICalProperties(block, 'DURATION'), 'DTEND', foldICalLine(moved, detectLineEnding(block)));
}

/** The end line of a timed event from `startMs` to `endMs`, in the form the stored `endLine` has. */
function timedEndLine(endLine: string, startMs: number, endMs: number): string {
  const end = describeDateProperty(endLine);
  if (end.frame === 'utc' && endMs < MAX_SPAN_END_MS) return `DTEND:${icalUtc(endMs)}`;
  const zone = end.frame === 'zoned' ? normalizeZoneForComparison(end.tzid!) : undefined;
  const clock = zone !== undefined && isUsableTimezone(zone) ? plainClockIn(endMs, zone) : undefined;
  if (clock !== undefined && WALL_CLOCK_ISO_RE.test(clock)) return `DTEND;TZID=${extractTzidParam(endLine)}:${clock.replace(/[-:]/g, '')}`;
  // No clock in its zone names this end (the second pass of a repeated hour, or a year past 9999): a length does.
  return durationLine(endMs - startMs, false);
}

/** The end line of an occurrence of a series from `startMs` to `endMs`, in the form the stored `endLine` has, or a length where none names an end past the year 9999. */
function movedEndLine(endLine: string, series: DatePropertyFrame['frame'], startMs: number, endMs: number): string {
  const isPast = endMs >= MAX_SPAN_END_MS;
  if (series === 'date') return isPast ? durationLine(endMs - startMs, true) : `DTEND;VALUE=DATE:${icalUtc(endMs).slice(0, 8)}`;
  if (!isPast && series === 'floating' && describeDateProperty(endLine).frame === 'floating') return `DTEND:${icalUtc(endMs).slice(0, -1)}`;
  return timedEndLine(endLine, startMs, endMs);
}

// ---- a whole series (#146) ----

/** A write to a series, or one that makes an event into one, as its people gate names it. */
type SeriesWrite = 'occurrence' | 'delete-occurrence' | 'series' | 'end-repeat' | 'repeat' | 'delete' | 'update-from' | 'delete-from';

/** The writes this server makes to an invitation (#146). */
const RECEIVED_WRITES: ReadonlySet<SeriesWrite> = new Set(['occurrence', 'series', 'delete-occurrence', 'delete']);

const NOT_ONE_ORGANIZER = 'someone else organises it, or part of it, and its parts do not all name the same organizer';
const NAMED_OUTSIDE = 'someone else organises it, and its organizer is named outside its events as well';
const IN_PART_OR_WHOLE = 'someone else organises it, and one occurrence and every later one of an invitation cannot be';
/** Left out where a refusal lists every part, open or not. */
const FROM_ADVICE = ': use occurrence for one or series for all';

/** Why each other write is refused on a series someone else organises. */
const SERIES_PEOPLE_REFUSALS = {
  'end-repeat': 'someone else organises it, and this server does not stop an invitation repeating',
  'repeat': 'someone else organises it, and this server does not make an invitation repeat',
  'update-from': `${IN_PART_OR_WHOLE} changed${FROM_ADVICE}`,
  'delete-from': `${IN_PART_OR_WHOLE} deleted${FROM_ADVICE}`,
};

const DAY_MS = 24 * 60 * 60 * 1000;

/**
 * The clock a DTSTART, RECURRENCE-ID or EXDATE line names on the series' own clock, as if that
 * were UTC, so that a move of the series is one number whatever daylight saving does. `series` is
 * the frame of the series' start. An occurrence in an hour daylight saving skips is at the series'
 * own clock, whether the line names that or the later one it falls at (measured,
 * docs/fastmail-action-availability.md, "A start the clocks skip, and a start with no zone").
 * Undefined for a line that cannot be placed on it.
 */
function seriesWallMs(line: string, series: DatePropertyFrame): number | undefined {
  const d = describeDateProperty(line);
  if (storedParamFault(line) !== undefined || !isStoredTime(d.value)) return undefined;
  if (d.frame === 'date' || series.frame === 'date') {
    return d.frame === series.frame && /^\d{8}$/.test(d.value) ? msFromICalDateTime(`${d.value}T000000`) : undefined;
  }
  if (!/^\d{8}T\d{6}Z?$/.test(d.value)) return undefined;
  const ownMs = onOneClock(d, series) ? msFromICalDateTime(d.value) : undefined;
  const zone = series.frame === 'utc' ? 'UTC' : series.tzid;
  const key = readOccurrenceKey(line);
  if (key?.kind !== 'instant' || zone === undefined || !isUsableTimezone(zone)) return ownMs;
  const wallMs = ownMs ?? key.ms + zoneOffsetMsAt(key.ms, zone);
  if (!/^\d{8}T\d{6}Z?$/.test(series.value)) return wallMs;
  // A clock at the series' time of day is the series' own; from its instant alone, one on a day its zone skips would be the next day's.
  if (ownMs !== undefined && d.value.slice(8, 15) === series.value.slice(8, 15)) return ownMs;
  return seriesClockAt(key.ms, series.value, zone) ?? wallMs;
}

/**
 * The clock at `start`'s time of day that names `ms` in `zone`, as if it were UTC; undefined where
 * none does. An occurrence at a clock daylight saving skips that day happens after the gap, so the
 * clock read there is not the series' own. A gap that ends at midnight puts it on the next date too.
 */
function seriesClockAt(ms: number, start: string, zone: string): number | undefined {
  const day = Math.floor((ms + zoneOffsetMsAt(ms, zone)) / DAY_MS) * DAY_MS;
  const timeOfDay = msFromICalDateTime(`19700101${start.slice(8, 15)}`);
  return [day + timeOfDay, day - DAY_MS + timeOfDay].find(clock => resolveCalendarInstantMs(formatWallClockIso(clock), zone) === ms);
}

/** A line's clock where daylight saving skips it that day, its zone, and the instant it falls at; undefined for any other line. */
export function skippedClock(line: string): { clock: string; zone: string; ms: number } | undefined {
  const d = describeDateProperty(line);
  // One on no day or at no time is not one daylight saving skips.
  if (!isStoredTime(d.value)) return undefined;
  const clock = formatICalDate(d.value);
  const zone = d.frame === 'zoned' ? normalizeZoneForComparison(d.tzid!) : undefined;
  if (zone === undefined || clock === undefined || !WALL_CLOCK_ISO_RE.test(clock) || !isUsableTimezone(zone)) return undefined;
  const ms = resolveCalendarInstantMs(clock, zone);
  const falls = plainClockIn(ms, zone);
  return WALL_CLOCK_ISO_RE.test(falls) && falls !== clock ? { clock, zone, ms } : undefined;
}

/** Whether two date lines are on one clock: both dates, both floating, both UTC, or in one zone however it is spelled. */
const onOneClock = (a: DatePropertyFrame, b: DatePropertyFrame) => a.frame === b.frame && (a.frame !== 'zoned' || zoneNamesEqual(a.tzid!, b.tzid!));

/** The clock of the series at `line`, moved by `byMs`; undefined where there is none, before the move or after it, in the years a date can be written for. */
function shiftedClock(line: string, series: DatePropertyFrame, byMs: number): string | undefined {
  const wallMs = seriesWallMs(line, series);
  if (wallMs === undefined) return undefined;
  const [was, is] = [wallMs, wallMs + byMs].map(formatWallClockIso);
  return [was, is].every(iso => WALL_CLOCK_ISO_RE.test(iso) && !iso.startsWith('0000')) ? is : undefined;
}

/** The value of `line` once the series' clock has moved by `byMs`, in the form it is stored in; undefined where there is none. */
function shiftedValue(line: string, series: DatePropertyFrame, byMs: number): string | undefined {
  const iso = shiftedClock(line, series, byMs);
  if (iso === undefined) return undefined;
  const compact = iso.replace(/[-:]/g, '');
  const d = describeDateProperty(line);
  if (d.frame === 'date') return compact.slice(0, 8);
  if (onOneClock(d, series)) return `${compact}${d.frame === 'utc' ? 'Z' : ''}`;
  const ms = resolveCalendarInstantMs(iso, series.frame === 'utc' ? 'UTC' : series.tzid);
  if (d.frame === 'utc') return icalUtc(ms);
  const clock = plainClockIn(ms, d.tzid!);
  return WALL_CLOCK_ISO_RE.test(clock) ? clock.replace(/[-:]/g, '') : undefined;
}

/**
 * `line` moved as `shiftedValue` moves it, each value of a list; undefined if any cannot be. With
 * `newStart`, the series' start in another zone or now all-day or timed, it is written as that
 * clock in that form; one away from the series' own time of day names no date.
 */
function shiftedLine(line: string, series: DatePropertyFrame, byMs: number, newStart?: string): string | undefined {
  const boundary = findValueBoundary(line);
  if (boundary === -1) return undefined;
  const head = line.slice(0, boundary);
  const toDates = newStart !== undefined && describeDateProperty(newStart).frame === 'date';
  const values = line.slice(boundary + 1).split(',').map((value) => {
    if (newStart === undefined) return shiftedValue(`${head}:${value.trim()}`, series, byMs);
    const clock = shiftedClock(`${head}:${value.trim()}`, series, byMs)?.replace(/[-:]/g, '');
    return !toDates ? clock : clock?.endsWith('T000000') ? clock.slice(0, 8) : undefined;
  });
  const newHead = newStart === undefined ? head : head.split(';')[0] + newStart.slice('DTSTART'.length, findValueBoundary(newStart));
  return values.includes(undefined) ? undefined : `${newHead}:${values.join(',')}`;
}

/**
 * Each of a series' exclusions as one line, a list of them split. A date alone excludes nothing from
 * a timed series (measured).
 */
const exclusionLines = (master: string): string[] => valueLines(master, 'EXDATE');

const valueLines = (block: string, name: string): string[] => parseAllICalProperties(block, name).flatMap((line) => {
  const boundary = findValueBoundary(line);
  return line.slice(boundary + 1).split(',').map(value => `${line.slice(0, boundary)}:${value.trim()}`);
});

/**
 * A series whose extra dates the rule gives anyway, without them: what the server can leave on an
 * invitation after an edit (measured, docs/fastmail-action-availability.md, "A repeating
 * invitation"). `isKnown` is false where the rule is not one this server can step, so that nothing
 * says whether they repeat it. Undefined for a series with none, for one with a date the rule does not
 * give, for a malformed record, and for one with a component's BEGIN or END line folded inside an event.
 */
function withoutRepeatedDates(icalData: string, configuredZone: string): { data: string; isKnown: boolean } | undefined {
  const blocks = extractVEventBlocks(icalData);
  const master = blocks.find(block => !hasRecurrenceId(block));
  if (master === undefined || !blocks.some(block => hasICalProperty(block, 'RDATE')) || blocks.some(block => block !== master && hasICalProperty(block, 'RDATE'))) return undefined;
  // `firstVEventBounds` can throw on any other.
  if (!walkICalComponents(icalData) || blocks.some(block => hasFoldedComponentMarker(block.split(/\r?\n/)))) return undefined;
  const dates = valueLines(master, 'RDATE').map((line) => { const key = placedKey(line); return key && expandedMs(key); });
  const data = editVEvents(icalData, block => removeAllICalProperties(block, 'RDATE'));
  const { steppable } = seriesSteps([removeAllICalProperties(master, 'RDATE')], configuredZone);
  if (!steppable) return { data, isKnown: false };
  const given = occurrencesAt(steppable.rule, steppable.at, dates.filter(ms => ms !== undefined));
  return dates.every(ms => ms !== undefined && given(ms) === 'occurrence') ? { data, isKnown: true } : undefined;
}

/** Each property of the first VEVENT named `key` replaced in place by what `edit` returns, unfolded. */
function mapICalProperties(icalData: string, key: string, edit: (line: string) => string): string {
  const lineEnding = detectLineEnding(icalData);
  const lines = icalData.split(/\r?\n/);
  const { properties } = firstVEventProperties(lines, key);
  for (const p of [...properties].reverse()) {
    lines.splice(p.first, p.last - p.first + 1, ...foldICalLine(edit(p.text), lineEnding).split(/\r?\n/));
  }
  return lines.join(lineEnding);
}

function withoutVEvents(icalData: string, drop: (block: string) => boolean): string {
  const lines = icalData.split(/\r?\n/);
  for (const { start, end } of veventSpans(lines).reverse()) {
    if (drop(lines.slice(start, end + 1).join('\n'))) lines.splice(start, end - start + 1);
  }
  return lines.join(detectLineEnding(icalData));
}

/** Where the end a repeat rule states is, in its value alone: a parameter can have the same name. A part can have a space before it. */
const RULE_END_RE = /((?:^|;)\s*UNTIL=)([^;]*)/i;

/** `line`, an RRULE one, with the end its rule states replaced. */
function withRuleEnd(line: string, end: string): string {
  const valueAt = findValueBoundary(line) + 1;
  return line.slice(0, valueAt) + line.slice(valueAt).replace(RULE_END_RE, (_, name: string) => `${name}${end}`);
}

/**
 * An RRULE line whose end is the last second of its day on the series' clock, as the web app
 * leaves one after a time move (docs/fastmail-action-availability.md, "Editing a whole series").
 * A rule with no end, one that already is that, or one too late for this server to write comes
 * back as it was. Undefined for an end that cannot be placed on that clock. The day ends on the
 * clock of `now`, which is another where the series changes its zone, or between all-day and timed.
 */
function ruleEndingWithItsDay(line: string, series: DatePropertyFrame, now: DatePropertyFrame): string | undefined {
  const until = RULE_END_RE.exec(line.slice(findValueBoundary(line) + 1))?.[2].trim();
  if (until === undefined || (series.frame === 'date' && now.frame === 'date')) return line;
  if (series.frame === 'floating' && now.frame === 'floating' && /T235959Z?$/.test(until)) return line;
  // Whatever time of day the end of an all-day series is stored with, it is that date.
  const wallMs = (series.frame === 'date' ? /^\d{8}/ : /^\d{8}$/).test(until) ? msFromICalDateTime(`${until.slice(0, 8)}T000000`)
    : seriesWallMs(`UNTIL:${series.frame === 'floating' ? until.replace(/Z$/, '') : until}`, series);
  if (wallMs === undefined) return undefined;
  if (!WALL_CLOCK_ISO_RE.test(formatWallClockIso(wallMs))) return line;
  let end: string;
  try {
    end = ruleUntilValue(formatWallClockIso(wallMs).slice(0, 10), seriesStart(now));
  } catch (err) {
    if (err instanceof SeriesTooLongError) return line;
    throw err;
  }
  return withRuleEnd(line, end);
}

/** An RRULE line whose end keeps the clock it has on `series`, on a series that loses its zone where it is, as the web app writes it (measured, docs/fastmail-action-availability.md, "Taking the time zone off an event"); otherwise as `ruleEndingWithItsDay`. */
function ruleEndingAtItsClock(line: string, series: DatePropertyFrame): string | undefined {
  const until = RULE_END_RE.exec(line.slice(findValueBoundary(line) + 1))?.[2].trim();
  if (until === undefined) return line;
  if (/^\d{8}$/.test(until)) return withRuleEnd(line, `${until}T235959Z`);
  const wallMs = seriesWallMs(`UNTIL:${until}`, series);
  if (wallMs === undefined) return undefined;
  return WALL_CLOCK_ISO_RE.test(formatWallClockIso(wallMs)) ? withRuleEnd(line, icalUtc(wallMs)) : line;
}

/** What each side of a block that starts on a date and ends at a time, or the reverse, is; else undefined. */
function mixedForms(block: string): { start: string; end: string } | undefined {
  const [start, end] = ['DTSTART', 'DTEND'].map(name => parseAllICalProperties(block, name)[0]);
  if (start === undefined || end === undefined) return undefined;
  const [from, to] = [start, end].map(line => (describeDateProperty(line).frame === 'date' ? 'a date' : 'a time'));
  return from === to ? undefined : { start: from, end: to };
}

/** Refuses a block from whose sides no length can be worked out, `advice` saying what to do about it. */
function refuseMixedForms(block: string, what: 'This event' | 'An edited occurrence of this event', advice?: string): void {
  const mixed = mixedForms(block);
  if (!mixed) return;
  throw new InvalidInputError(`${what} starts on ${mixed.start} and ends on ${mixed.end}, so it has no length for a repeating event to keep. `
    + `${advice ?? `Pass both start and end, as ${mixed.start === 'a date' ? 'dates' : 'times'}`}. Nothing was changed.`);
}

const lineValue = (line: string) => line.slice(findValueBoundary(line) + 1).trim();

/**
 * Which of a block's end and length is stored so that no length can be taken from it: blank, no
 * time or length at all, or on a day or at a time that does not exist. A length beside an end is
 * not read. An end in a time zone nothing here can use is not one of these.
 */
function unreadableSide(block: string): 'end' | 'length' | undefined {
  const ends = parseAllICalProperties(block, 'DTEND').map(line => describeDateProperty(line));
  if (ends.length > 0) return ends.every(({ frame, value }) => isStoredTime(value) && (frame === 'date') === /^\d{8}$/.test(value)) ? undefined : 'end';
  // From a start of its own, since that is not what is judged here.
  const isLength = (line: string) => parseICalDuration(lineValue(line), '2000-01-01T00:00:00Z') !== undefined;
  return parseAllICalProperties(block, 'DURATION').every(isLength) ? undefined : 'length';
}

/** The start and the elapsed length of an event block, a date or a floating clock counted as UTC. */
function blockTimes(block: string): { startMs: number; lengthMs: number } | undefined {
  const line = startLineOf(block);
  if (line === undefined || mixedForms(block) || unreadableSide(block)) return undefined;
  const d = describeDateProperty(line);
  const key = readOccurrenceKey(line);
  const startMs = d.frame === 'floating' ? seriesWallMs(line, d) : key?.kind === 'date' ? msFromICalDateTime(`${key.date}T000000`) : key?.ms;
  const { endMs } = veventEnd(block, 'UTC', 0);
  return startMs === undefined || endMs === undefined ? undefined : { startMs, lengthMs: endMs - startMs };
}

/** A block's length from the way it is stored alone, for one whose end is after the year 9999 and so has no `blockTimes`; undefined beside an end. */
function lengthAsStored(block: string): number | undefined {
  if (hasICalProperty(block, 'DTEND')) return undefined;
  const duration = parseICalValue(block, 'DURATION')?.trim();
  if (duration === undefined) return startsOnADate(block) ? DAY_MS : 0;
  const from = '2000-01-01T00:00:00Z';
  const end = parseICalDuration(duration, from);
  return end === undefined ? undefined : Date.parse(end) - Date.parse(from);
}

/** Refuses a new series, `block` its first occurrence, that would start with one ending after the year 9999. A series already stored may have such an end. */
function refuseLateEnd(block: string, unchanged: boolean, refuse: (reason: string) => InvalidInputError): void {
  if (unchanged || blockTimes(block) !== undefined || lengthAsStored(block) === undefined) return;
  throw refuse('the first occurrence of the new series would end after the year 9999. Pass an earlier start, or both start and end');
}

function lengthInWords(lengthMs: number | undefined): string {
  if (lengthMs === undefined) return 'an unreadable length';
  let left = lengthMs;
  const words = ([['day', DAY_MS], ['hour', 3_600_000], ['minute', 60_000], ['second', 1000]] as const).flatMap(([unit, ms]) => {
    const n = Math.floor(left / ms);
    left -= n * ms;
    return n === 0 ? [] : [counted(n, unit)];
  });
  return words.join(' ') || 'no time';
}

/** Whether two event blocks run for the same time: as elapsed time, or by the same stored length. */
function sameLength(a: string, b: string): boolean {
  const duration = parseICalValue(a, 'DURATION')?.trim();
  if (duration !== undefined && duration === parseICalValue(b, 'DURATION')?.trim()) return true;
  return blockTimes(a)?.lengthMs === blockTimes(b)?.lengthMs;
}

const lengthParts = (lengthMs: number): [hours: number, minutes: number, seconds: number] =>
  [Math.floor(lengthMs / 3_600_000), Math.floor(lengthMs / 60_000) % 60, (lengthMs / 1000) % 60];

/**
 * A repeating event's length as the web app stores one. A day stays 24 hours on a timed event,
 * since `P1D` is a calendar day, which is 23 or 25 hours long across a daylight-saving change.
 */
function durationLine(lengthMs: number, allDay: boolean): string {
  if (allDay) return `DURATION:P${lengthMs / DAY_MS}D`;
  const [hours, minutes, seconds] = lengthParts(lengthMs);
  return `DURATION:PT${[[hours, 'H'], [minutes, 'M'], [seconds, 'S']].map(([n, unit]) => (n ? `${n}${unit}` : '')).join('') || '0S'}`;
}

/** `block` with `from`'s lines named `name`, where it has none. */
const withLinesOf = (block: string, from: string, name: string) =>
  parseAllICalProperties(from, name).slice(0, 1).reduce((out, line) => replaceICalProperty(out, name, foldICalLine(line, detectLineEnding(block))), block);

/** `block`, one event block and not a whole record, with its length set in place of every end or length it states. */
function withLength(block: string, lengthMs: number): string {
  const line = durationLine(lengthMs, startsOnADate(block));
  // An end holds the place of the first length while every length goes.
  const ended = hasICalProperty(block, 'DTEND') ? block : replaceICalProperty(block, 'DURATION', 'DTEND:');
  return removeAllICalProperties(replaceICalProperty(removeAllICalProperties(ended, 'DURATION'), 'DTEND', line), 'DTEND');
}

/** Refuses to keep the length of a block whose stored end or length cannot be read; `pass` is what gives the block another. */
function refuseUnreadableLength(block: string, pass: 'end' | 'start and end'): void {
  const side = unreadableSide(block);
  if (side === undefined) return;
  throw new InvalidInputError(`The stored ${side} cannot be read, so ${side === 'end' ? 'the length' : 'it'} cannot be kept. Pass ${pass} as well. Nothing was changed.`);
}

/** Whether a block states several lengths and no end, of which a write that keeps its length keeps the first, the one a read goes by. */
const hasSpareLengths = (block: string) => !hasICalProperty(block, 'DTEND') && parseAllICalProperties(block, 'DURATION').length > 1;

/** Whether a block's start and end are both times or both dates, stored in two forms: two zones, or one of them in none. */
const hasTwoZones = (block: string): boolean => {
  const [start, end] = ['DTSTART', 'DTEND'].map(name => parseAllICalProperties(block, name)[0]);
  return start !== undefined && end !== undefined && zoneState(start) !== zoneState(end) && !mixedForms(block);
};

/** Whether one of a block's start and end is a clock with no zone and the other a moment, between which no time passes. */
const hasUnplacedSide = (block: string): boolean => hasTwoZones(block)
  && ['DTSTART', 'DTEND'].some(name => describeDateProperty(parseAllICalProperties(block, name)[0]).frame === 'floating');

/** Refuses to change one side of a block whose end is stored in another zone than its start, which a length cannot carry. */
function refuseTwoZones(block: string, what: 'This event' | 'An edited occurrence of this event', advice = 'Make this change in Fastmail'): void {
  if (!hasTwoZones(block)) return;
  const [start, end] = ['DTSTART', 'DTEND'].map(name => parseAllICalProperties(block, name)[0]);
  const [from, to] = [start, end].map(line => describeDateProperty(line));
  const named = (d: DatePropertyFrame) => (d.frame === 'floating' ? 'no time zone' : `"${d.frame === 'utc' ? 'UTC' : describeUntrustedAt(d.tzid, ZONE_ECHO_LIMIT)}"`);
  throw new InvalidInputError(`${what} starts in ${from.frame === 'floating' ? '' : 'time zone '}${named(from)} and ends in ${named(to)}, `
    + 'and a repeating event keeps a length, which cannot carry the second zone. '
    + `${advice}. Nothing was changed.`);
}

/** Whether daylight saving skips a block's start that day, or the block runs across a change of its clocks; undefined where neither. */
function clockChangeIn(block: string): 'skipped start' | 'across' | undefined {
  const line = parseAllICalProperties(block, 'DTSTART')[0] ?? 'DTSTART:';
  const { frame, tzid } = describeDateProperty(line);
  const times = blockTimes(block);
  if (frame !== 'zoned' || !times || times.lengthMs < 0 || !isUsableTimezone(tzid!)) return undefined;
  if (skippedClock(line) !== undefined) return 'skipped start';
  return zoneOffsetMsAt(times.startMs, tzid) === zoneOffsetMsAt(times.startMs + times.lengthMs, tzid) ? undefined : 'across';
}

/** How long each occurrence lasts, as a result says it, where the first one's end is at another clock time than the others'; else undefined. */
function describeFixedLength(block: string): string | undefined {
  const change = clockChangeIn(block);
  const lengthMs = blockTimes(block)?.lengthMs;
  if (change === undefined || !lengthMs) return undefined;
  const [hours, minutes, seconds] = lengthParts(lengthMs);
  const lasts = ([[hours, 'hour'], [minutes, 'minute'], [seconds, 'second']] as const).filter(([n]) => n).map(([n, unit]) => counted(n, unit)).join(' ');
  return `Each occurrence lasts ${lasts}: ${change === 'skipped start' ? 'daylight saving skips the start of the first one, which falls later that day' : 'the first one runs across a daylight-saving change'}, so others can end at another clock time.`;
}

/** The text fields a whole-series change carries to an edited occurrence, by property. */
const SERIES_TEXT_FIELDS: Array<[field: 'title' | 'description' | 'location' | 'transparency', property: string]> = [
  ['title', 'SUMMARY'], ['description', 'DESCRIPTION'], ['location', 'LOCATION'], ['transparency', 'TRANSP'],
];

/** A field's value as it is stored: absent and empty are one, and free/busy is what it means. */
const fieldValue = (block: string, property: string) => (property === 'TRANSP' ? readTransparency(block)
  : unescapeICalText(parseICalValue(block, property) ?? ''));

/**
 * What a record, a block or a part of one says, as a text to compare or sort by and never to emit.
 * JSON and not joined text, since free text in it can hold any separator and would then read as other parts.
 */
const comparisonState = (parts: unknown) => JSON.stringify(parts);

/**
 * A block's reminders in a form two blocks are compared on. `ownOnly` leaves out the alarms the
 * server supplies to a block that follows the calendar's defaults, which it rewrites by itself.
 * One of the block's own that this server cannot write is its whole text, so a change to a part no
 * read shows counts. Its id and its being dismissed do not, as they do not on one it can write.
 */
const reminderState = (block: string, login: string, ownOnly = false) => {
  const { stored, followsDefaults, allDay } = storedReminders(block, login);
  const supplied = ownOnly ? [] : stored.filter(s => s.reminder.default).map(s => s.reminder);
  const text = textAsStored(block)!;
  const lines = text.split(/\r?\n/);
  const spans = scanAlarmBlocks(lines).blocks;
  const own = storedReminders(text, login).stored.map(({ key, reminder }, i) =>
    (key === undefined ? lines.slice(spans[i].start, spans[i].end + 1).filter(line => !REMINDER_COPY_PROPERTIES.has(line.split(/[;:]/, 1)[0].trim().toUpperCase())) : reminder));
  return [...[...supplied, ...own].map(comparisonState).sort(), followsDefaults, allDay].join('\n');
};

/** A rule whose occurrences keep the start's own time of day, so that moving it moves them all. */
const keepsStartTime = (rule: CalendarRecurrenceRule | undefined) => rule !== undefined
  && ['daily', 'weekly', 'monthly', 'yearly'].includes(rule.frequency) && !rule.byHour && !rule.byMinute && !rule.bySecond;

/** Two rules of the same parts, in whatever order and with a part left out as good as undefined. A client may send 7 as "7" or ["7"], and [7, 21] as "7,21". */
function sameRule(a: CalendarRecurrenceRule, b: CalendarRecurrenceRule): boolean {
  const parts = (rule: CalendarRecurrenceRule) => comparisonState(Object.entries(rule).filter(([, value]) => value !== undefined)
    .map(([name, value]) => comparisonState([name, typeof value === 'string' ? value.split(',') : [value].flat().map(entry => String(entry ?? ''))])).sort());
  return parts(a) === parts(b);
}

const shownRule = (master: string, configuredZone: string) =>
  parseRecurrenceRule(parseICalValue(master, 'RRULE')?.trim() ?? '', configuredZone, describeDateProperty(parseAllICalProperties(master, 'DTSTART')[0] ?? 'DTSTART:').frame);

/** Whether a rule says what a series' stored one does: a read shows it so, or this server would write the two alike. */
function isStoredRule(master: string, passed: CalendarRecurrenceRule, configuredZone: string): boolean {
  const frame = describeDateProperty(parseAllICalProperties(master, 'DTSTART')[0] ?? 'DTSTART:');
  const shown = shownRule(master, configuredZone);
  if (!shown || sameRule(passed, shown)) return shown !== undefined;
  const at = seriesStart(frame);
  if (at.zone !== undefined && !isUsableTimezone(at.zone)) return false;
  // A stored end with no Z is on the series' own clock, though a read shows it bare and a passed one is on the configured clock.
  const ownRule = parseRecurrenceRule(parseICalValue(master, 'RRULE')?.trim() ?? '', at.zone ?? configuredZone, frame.frame);
  if (!ownRule) return false;
  const own = { rule: ownRule, at: { ...at, untilZone: at.zone ?? configuredZone } };
  const asked = passed.until === shown.until ? { rule: { ...passed, until: own.rule.until }, at: own.at } : { rule: passed, at: { ...at, untilZone: configuredZone } };
  // A stored rule this server would not write is only itself, and one passed that it would not is refused below.
  if (menuRuleProblem(own.rule, own.at) || menuRuleProblem(asked.rule, asked.at)) return false;
  try {
    return recurrenceRuleLine(asked.rule, asked.at) === recurrenceRuleLine(own.rule, own.at);
  } catch (err) {
    if (err instanceof InvalidInputError) return false;
    throw err;
  }
}

/** What a call asks of a whole series beside the fields a single event takes. */
interface WholeSeriesRequest {
  rule: CalendarRecurrenceRule | undefined;
  /** `clearFields` names the rule. */
  endsRepeat: boolean;
  moveSeriesTo: boolean;
  reminders: ReturnType<typeof coerceReminders>;
  replaceReminders: boolean;
  login: string;
  nowMs: number;
  /** The series is the part of a stored one from the occurrence the call names as `fromOccurrence`; the earlier part is `earlier`, and `stored` the whole. */
  fromOccurrence?: { stored: string; earlier: string };
  people: SeriesPeopleRequest;
}

/** What a whole-series change did to every occurrence beside its start (#146). */
interface SeriesShift {
  /** The series' own length, in words, and how many edited occurrences keep one of their own. */
  length?: { before: string; after: string; keepOwn?: number };
  /** The `until` a move rewrote, as a read shows it. */
  ruleEnd?: { before: string; after: string };
  move?: DateMove;
  zone?: ZoneChange;
  /** The zone taken off the series' end, where its start had none, and off the ends of how many edited occurrences stored so too. */
  endZone?: { name: string; edited?: number };
  /** Each edited occurrence stored in another form than the series, or at the later clock of a skipped hour, that moved with it, in the same zone, as in `ZoneChange.retimed`. */
  tookAlong?: Array<{ of: string; start: string }>;
  switched?: KindSwitch;
  /** `DateMove`'s counts, where the series stays on its date and a rule end partway through its day went to the end of it. */
  recount?: Pick<DateMove, 'fewer' | 'more'>;
  /** How many starts have more than one occurrence after a change of the times or the rule. */
  sharedStarts?: number;
  /** A move left the first start after the rule's end; see `describePastEnd`. */
  pastEnd?: PastEnd;
}

interface PastEnd {
  /** The rule's end as a read shows it. */
  until: string;
  /** How many edited occurrences the server lists: those that stand for one at the first start or after it, wherever they start themselves. */
  edited: number;
  /** The first occurrence is deleted, or edited to another start, so Fastmail is not known to show the series. */
  firstGone?: true;
}

/** A series' change of zone (#146), null standing for none, since a stored zone can have any name. */
interface ZoneChange {
  before: string | null;
  after: string | null;
  /** The first start before, as a read shows it. */
  from: string;
  /** Each edited occurrence that starts at another time than it did: the one it stands for before the change, and its start after it, as reads show them. */
  retimed?: Array<{ of: string; start: string }>;
  /** Each edited occurrence that keeps its start, which is not on the series' old clock: the one it stands for before the change, and that start, as reads show them. */
  keepStart?: Array<{ of: string; start: string }>;
  /** The first start on the series' own clock, where a series that loses its zone moves on it too. */
  clock?: { before: string; after: string };
}

/** A series' change between all-day and timed (#146). */
interface KindSwitch {
  to: 'all-day' | 'timed';
  /** The first start before, as a read shows it. */
  from: string;
  /** The free/busy every occurrence now has; `byDefault` where the call did not give it and it was another on one of them. */
  transparency: string;
  byDefault?: true;
  /** Each edited occurrence: the one it stood for before, and its start now, as reads show them. */
  edited?: Array<{ of: string; start: string }>;
  /** Those of them that now start at midnight, having had a start of their own, each on the series' new clock. */
  midnight?: Array<{ of: string; start: string }>;
  /** The series' new zone, where it is not the configured one; null where it has none. */
  zone?: string | null;
  /** How many edited occurrences keep their start and end as stored; `isWhole` where no other field of any changes either, `keepsFreeBusy` where that does not. */
  left?: { count: number; isWhole?: true; keepsFreeBusy?: true };
  /** Those of them that now have another date than a listing showed, having had a start of their own. */
  redated?: Array<{ of: string; start: string }>;
  /** The rule's own that are on another date than a listing showed, or were moved by other days than the first; see `datesOffListing`. */
  otherDates?: OtherDates;
  /** The rule in words, where a series stored in UTC had it name other days than the ones a listing showed. */
  rule?: { before: string; after: string };
}

interface OtherDates {
  count: number;
  atLeast?: true;
  /** The first of them: the date a listing showed, and the one it is on now. */
  first: Array<{ of: string; start: string }>;
  isMoved?: true;
}

/** What moving a series to another date does that its caller may not expect (#146). */
interface DateMove {
  /** The first start before, as a read shows it. */
  from: string;
  /** The rule in words, where the move changed the days it names. */
  rule?: { before: string; after: string };
  /** The dates or times of the deleted occurrences whose exclusions no longer match one the rule gives. */
  undeleted?: string[];
  /** How many edited occurrences no longer replace one the rule gives. */
  extra?: number;
  /** How many occurrences the rule gives, where its unmoved end, as a read shows it, leaves it fewer, or more. */
  fewer?: Recount;
  more?: Recount;
}

interface Recount {
  before: number;
  after: number;
  until: string;
}

/** A whole-series change worked out in full, with nothing written. */
interface WholeSeriesChange {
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

/** The deleted and edited occurrences of a series that a write does away with. */
interface DroppedParts {
  exclusions: number;
  edited: number;
  /** What had become of the first occurrence, where a repeat taken off leaves it as the series first had it. */
  firstWas?: 'deleted' | 'edited' | 'unknown';
}

/** A date or a time in the forms a read shows one in. */
const SHOWN_TIME_RE = /^\d{4}-\d{2}-\d{2}(?:T\d{2}:\d{2}:\d{2}(?:Z|[+-]\d{2}:\d{2})?)?$/;

const UNREADABLE_START = 'an unreadable start';

const shownStart = (block: string, configuredZone: string): string => {
  const line = startLineOf(block);
  const time = line === undefined ? undefined : classifyWrittenLine(line, configuredZone).time;
  return time !== undefined && SHOWN_TIME_RE.test(time) ? time : UNREADABLE_START;
};

/** A block's start as a listing shows it. `key`, where it is, holds a clock with no zone as if it were UTC, which only the block says. */
const displayStart = (key: OccurrenceKey, block: string, configuredZone: string): string =>
  (isOnFloatingTime(block) ? shownStart(block, configuredZone) : displayOccurrence(key, configuredZone));

/**
 * Where an occurrence edited on its own now is, as a listing shows it, where that is not the start
 * the series gave it. An unedited one has not moved, and its `block` can be the series' own, which
 * starts at the first occurrence. Compared as shown: a clock with no zone and the same digits in UTC
 * are one `OccurrenceKey` and two shown times.
 */
function movedTo({ resolved, block, editedAt, currentStart, series }: ProvenOccurrence, configuredZone: string): { now?: string } {
  if (editedAt === undefined) return {};
  const now = displayStart(currentStart, block, configuredZone);
  return now === resolved.display ? {} : { now };
}

/** The occurrence an edited block stands for, as a read shows it. */
const shownName = (block: string, configuredZone: string): string => {
  const line = parseAllICalProperties(block, 'RECURRENCE-ID')[0];
  return (line === undefined ? undefined : classifyWrittenLine(line, configuredZone).time) ?? UNREADABLE_START;
};

const UNMOVABLE_NAME = 'a deleted or edited occurrence of it is stored in a form that cannot be moved with the series';

const droppedParts = ({ master, overrides }: RuledSeries): DroppedParts =>
  ({ exclusions: new Set(exclusionLines(master).map(line => occurrenceNameKey(line))).size, edited: overrides.length });

/** What had become of the first occurrence by itself; `unknown` where an exclusion or an edited block names none that can be read. */
function firstOccurrenceWas({ master, overrides }: RuledSeries, frame: DatePropertyFrame): DroppedParts['firstWas'] {
  const wallOf = (line: string | undefined) => (line === undefined ? undefined : seriesWallMs(line, frame));
  const first = wallOf(parseAllICalProperties(master, 'DTSTART')[0]);
  const deleted = exclusionLines(master).map(wallOf);
  const edited = overrides.map(block => wallOf(parseAllICalProperties(block, 'RECURRENCE-ID')[0]));
  if (first !== undefined && edited.includes(first)) return 'edited';
  if (first !== undefined && deleted.includes(first)) return 'deleted';
  return [...deleted, ...edited].includes(undefined) || (first === undefined && deleted.length + edited.length > 0) ? 'unknown' : undefined;
}

/** An exclusion as counted: by the occurrence it names, or its text where that cannot be placed. */
const occurrenceNameKey = (line: string) => {
  const key = readOccurrenceKey(line);
  return key ? occurrenceMapKey(key) : line;
};

/** Whether the start or end a call passes makes an all-day series timed, or the reverse. */
const switchesKind = (block: string, value: string | undefined, label: 'start' | 'end' = 'start') =>
  value !== undefined && /^\d{8}$/.test(validateAndFormatICalDate(value, label)) !== startsOnADate(block);

/** Refuses times this server does not give a series that is stored as this one is. */
function refuseSeriesReframe(master: string, fields: UpdateEventFields, refuse: (reason: string) => InvalidInputError): void {
  const startLine = parseAllICalProperties(master, 'DTSTART')[0];
  if (startLine === undefined || seriesWallMs(startLine, describeDateProperty(startLine)) === undefined) throw refuse('its start cannot be read');

  const callerZone = fields.timeZone === undefined ? undefined : changedEventCallerZone(fields.timeZone, master);
  // Both sides are judged by the start's frame: a length ends in it too, and an end stored in another is refused or replaced.
  const d = describeDateProperty(startLine);
  if (fields.start === undefined && switchesKind(master, fields.end, 'end')) {
    const [is, end, becomes] = d.frame === 'date' ? ['all-day', 'a time', 'timed'] : ['timed', 'a date alone', 'all-day'];
    throw refuse(`it is ${is} and the end passed is ${end}. To make every occurrence ${becomes}, pass start as well`);
  }
  for (const label of ['start', 'end'] as const) {
    const value = fields[label];
    if (value !== undefined) {
      const written = validateAndFormatICalDate(value, label);
      if (callerZone !== FLOATING && isTimeInUnknownZone(startLine)) {
        throw refuse(unknownZoneReason(d.tzid));
      }
      if (d.frame === 'floating' && written.endsWith('Z')) {
        throw refuse(`its times have no time zone, and the ${label} passed carries Z or an offset, which would give it one. `
          + 'Pass start and end with no Z or offset; to give the series a time zone, pass both and timeZone');
      }
    }
  }
  if (d.frame === 'utc' && callerZone !== undefined && callerZone !== FLOATING && fields.start !== undefined && fields.end !== undefined && isAnotherZone(d, callerZone)) {
    throw refuse('its times are stored in UTC, and this server does not put such a series in another time zone. Make this change in Fastmail');
  }
}

const FREEING = 'in a call that passes occurrence with start, end and timeZone "floating"';

/** `block` with its start and end as the clocks they are stored at, in no zone. */
function byClocksOf(block: string): string {
  return ['DTSTART', 'DTEND'].reduce((out, name) => mapICalProperties(out, name, line => (describeDateProperty(line).frame === 'date' ? line : `${name}:${lineValue(line).replace(/Z$/, '')}`)), block);
}

/** Refuses to take the zone off a series in one this server cannot resolve, where its rule's end or the name of an occurrence would have to be converted through that zone. */
function refuseUnknownZoneSwitch({ master, overrides }: RuledSeries, hasNewRule: boolean, refuse: (reason: string) => InvalidInputError): void {
  const startLine = parseAllICalProperties(master, 'DTSTART')[0];
  if (!isTimeInUnknownZone(startLine)) return;
  const start = describeDateProperty(startLine);
  const names = [...exclusionLines(master), ...overrides.flatMap(block => parseAllICalProperties(block, 'RECURRENCE-ID'))];
  const hasEnd = !hasNewRule && RULE_END_RE.test(parseICalValue(master, 'RRULE') ?? '');
  if (hasEnd || names.some(line => !onOneClock(describeDateProperty(line), start))) throw refuse(unknownZoneReason(start.tzid));
}

const unknownZoneReason = (tzid: string | undefined) => `its times are in time zone "${describeUntrustedAt(tzid, ZONE_ECHO_LIMIT)}", which this server cannot resolve`;

/** `block` with its times on the clock of `series` written with no zone, so that they can be read by their digits where that zone cannot be resolved. */
function byDigitsOf(block: string, series: DatePropertyFrame): string {
  return ['DTSTART', 'DTEND', 'RECURRENCE-ID', 'EXDATE'].reduce((out, name) => mapICalProperties(out, name, line => (
    onOneClock(describeDateProperty(line), series) ? `${name}:${lineValue(line)}` : line)), block);
}

/** Whether `zone`, which a call names beside both times, is another than the one a series' start is stored in. */
const isAnotherZone = (start: DatePropertyFrame, zone: string) => {
  const stored = start.frame === 'utc' ? 'UTC' : start.tzid;
  return stored === undefined || !zoneNamesEqual(stored, zone);
};

/**
 * Refuses a move of the series that was not asked for by name, or whose stored result is
 * unmeasured. A row of the list carries the series' id with its own date, so a caller that sent a
 * later row's date would otherwise shift the whole series by months. `isFromUtc` is for a series
 * stored in UTC that becomes all-day, given in `was` on the configured clock.
 */
function refuseSeriesMove(
  was: string, is: string, series: DatePropertyFrame, sides: { start: boolean; end: boolean },
  rule: 'follows' | 'ended' | 'outside', moveSeriesTo: boolean, isFromUtc: boolean, ofSplit: boolean, configuredZone: string, refuse: (reason: string) => InvalidInputError,
): boolean {
  const day = (block: string) => Math.floor(readStartClockMs(block, refuse) / DAY_MS);
  const first = `${ofSplit ? 'the series has that occurrence at' : 'its first occurrence starts at'} ${shownStart(was, configuredZone)}`;
  const now = describeDateProperty(parseAllICalProperties(is, 'DTSTART')[0]);
  const zoneOf = (d: DatePropertyFrame) => (d.frame === 'utc' ? 'UTC' : `"${describeUntrustedAt(d.tzid, ZONE_ECHO_LIMIT)}"`);
  const losesZone = now.frame === 'floating' && (series.frame === 'zoned' || series.frame === 'utc');
  // The first start is shown on the configured clock, where the two dates can be one.
  const clock = series.frame === 'date' || now.frame === 'date' ? (series.frame === now.frame || [series.frame, now.frame].includes('floating') ? '' : ` on the clock of ${zoneOf(series.frame === 'date' ? now : series)}`)
    : !onOneClock(series, now) ? ` on the clock of ${zoneOf(now)} than that start ${series.frame === 'floating' ? 'is' : `has on the clock of ${zoneOf(series)}`}`
    : series.frame === 'floating' ? '' : ` on the clock of the series' zone, ${zoneOf(series)}`;
  const isMoved = sides.start && day(was) !== day(is);
  if (isMoved) {
    if (!moveSeriesTo && isFromUtc) {
      const listed = shownStart(was, configuredZone).slice(0, 10);
      throw refuse(`its first occurrence is on ${listed}, as list_calendar_events shows it (get_calendar_event shows it in UTC), and the start passed is another date. `
        + `To make the series all-day where it is, pass "${listed}" as start; to move every occurrence to another date too, pass moveSeriesTo: true as well`);
    }
    if (!moveSeriesTo && losesZone) {
      throw refuse(`${first}, which is ${formatWallClockIso(readStartClockMs(was, refuse))} on the clock of ${zoneOf(series)}, and the start passed is on another date than that. `
        + 'To put the series on floating time where it is, pass that clock time as start, or neither start nor end; to move every occurrence by those days too, pass moveSeriesTo: true as well; to change one occurrence, pass occurrence instead of series');
    }
    if (!moveSeriesTo) {
      throw refuse(`${first}, and the start passed is on another date${clock}. start and end are the first occurrence's own times, not a later row's. `
        + 'To move every occurrence by those days, pass moveSeriesTo: true as well; to change one occurrence, pass occurrence instead of series');
    }
    const startLine = parseAllICalProperties(was, 'DTSTART')[0];
    if (rule !== 'follows' && isTimeInUnknownZone(startLine)) {
      throw refuse(`${unknownZoneReason(series.tzid)}, so the days of its repeat rule cannot be moved with the start. `
        + 'Pass recurrenceRule too, with the whole rule the series is to have from the new start');
    }
    if (rule !== 'follows') {
      throw refuse(`${first}, and its repeat rule ${rule === 'ended' ? 'ends before that' : 'is not one this server can step through'}, so its days cannot be moved with the start. `
        + 'Pass recurrenceRule too, with the whole rule the series is to have from the new start');
    }
  }
  if (sides.end && !sides.start) {
    const unread = unreadableSide(was);
    if (unread) {
      throw refuse(`the ${unread} it is stored with cannot be read, so an end alone cannot be told from the end of another of its occurrences. Pass start with it`);
    }
    const endDay = (block: string) => {
      const times = blockTimes(block);
      if (!times) return undefined;
      const endMs = times.startMs + times.lengthMs;
      return Math.floor((endMs + (series.frame === 'zoned' ? zoneOffsetMsAt(endMs, series.tzid) : 0)) / DAY_MS);
    };
    if (endDay(was) !== endDay(is)) {
      throw refuse(`${first}, and the end passed is on another date than ${ofSplit ? 'its end there' : 'that occurrence\'s own end'}${clock}. `
        + `${ofSplit ? '' : 'start and end are the first occurrence\'s own times, not a later row\'s. '}If that end is meant, pass start with it`);
    }
  }
  return isMoved;
}

/** A block's start on the clock it is stored on, as if that were UTC. */
function startClockMs(block: string): number | undefined {
  const line = parseAllICalProperties(block, 'DTSTART')[0];
  return line === undefined ? undefined : seriesWallMs(line, describeDateProperty(line));
}

function readStartClockMs(block: string, refuse: (reason: string) => InvalidInputError): number {
  const ms = startClockMs(block);
  if (ms === undefined) throw refuse('its start cannot be read');
  return ms;
}

const utcDateOf = (ms: number) => formatWallClockIso(ms).slice(0, 10);

/** The date a listing shows a start stored in UTC on. */
const listedDate = (ms: number, configuredZone: string) => utcDateOf(ms + zoneOffsetMsAt(ms, configuredZone));

/**
 * The date of the last occurrence of a series stored in UTC once it is all-day, where any of its
 * occurrences, a deleted one included, is then on another date than a listing showed: by the date
 * a listing gave the end, one could go or come in. It takes the first one's date from the
 * configured zone and keeps its rule, and across a daylight saving change that zone can put the
 * same UTC time on the day beside it. `byMs` takes a UTC start to its new date.
 */
function endOnNewDates({ rule, at }: SteppableSeries, byMs: number, configuredZone: string): string | undefined {
  let last: string | undefined;
  let isAnyOff = false;
  const outcome = walk(rule, at, (ms) => {
    last = utcDateOf(ms + byMs);
    isAnyOff ||= listedDate(ms, configuredZone) !== last;
    return false;
  });
  return isAnyOff && outcome === 'ended' ? last : undefined;
}

/**
 * The occurrences `endOnNewDates` is about, of the series as it `was` and as it is `now`: those
 * `now` gives, less the ones in `skip`. `by` takes a UTC start to its new date, `shown` without the
 * days the call moves the series by and `all` with them.
 */
function datesOffListing(was: SteppableSeries, now: SteppableSeries, by: { shown: number; all: number }, skip: Set<number>, configuredZone: string): OtherDates | undefined {
  const isEndless = [was, now].every(({ rule }) => rule.count === undefined && rule.until === undefined);
  const given = new Set<number>();
  let reachedMs = -Infinity;
  const nowOutcome = walk(now.rule, now.at, (ms) => { given.add(reachedMs = ms); return false; });
  const first: OtherDates['first'] = [];
  let [count, sinceOff] = [0, 0];
  let hasMore = false;
  const outcome = walk(was.rule, was.at, (ms) => {
    const isMs = ms + by.all;
    if (isMs > reachedMs) return true;
    sinceOff++;
    const of = listedDate(ms, configuredZone);
    if (of === utcDateOf(ms + by.shown)) return false;
    sinceOff = 0;
    if (skip.has(ms) || !given.has(isMs)) return false;
    hasMore = isEndless && count === LISTED_OCCURRENCES;
    if (hasMore) return true;
    if (++count <= LISTED_OCCURRENCES) first.push({ of, start: utcDateOf(isMs) });
    return false;
  });
  // Too far on to step further: clocks that still change do so every year, and a year is at most 366 steps.
  if (outcome === 'limit' || (outcome === 'stopped' && nowOutcome === 'limit')) hasMore ||= sinceOff < 366;
  return count === 0 ? undefined : { count, ...(hasMore ? { atLeast: true as const } : {}), first };
}

/**
 * The rule of a series stored in UTC once it repeats on the dates a listing shows instead: `shown`
 * for its first start, which UTC has on `stored`. Undefined where no one rule gives them all.
 */
function ruleOnShownDates(rule: CalendarRecurrenceRule, stored: string, shown: string): CalendarRecurrenceRule | undefined {
  if (stored === shown) return rule;
  const { frequency, interval = 1, byDay } = rule;
  if (byDay === undefined) {
    const hasEveryMonth = (date: string) => Number(date.slice(8)) <= 28;
    return frequency === 'daily' || frequency === 'weekly' || (stored.slice(0, 7) === shown.slice(0, 7) && hasEveryMonth(stored) && hasEveryMonth(shown)) ? rule : undefined;
  }
  // Every other week, a day that goes into the next week would go into one the rule skips.
  if (frequency !== 'weekly' || (interval > 1 && byDay.length > 1)) return undefined;
  const days = Object.values(RULE_WEEKDAYS);
  const by = (Date.parse(shown) - Date.parse(stored)) / DAY_MS;
  return { ...rule, byDay: byDay.map(day => days[(days.indexOf(day) + by + 7) % 7]) };
}

/** What a move to another date did to the occurrences beside moving them; both lists hold the record's blocks, in its order. */
function describeDateMove(before: string[], after: string[], keepsRule: boolean, configuredZone: string): Omit<DateMove, 'from' | 'rule'> {
  const master = (blocks: string[]) => blocks.find(block => !hasRecurrenceId(block))!;
  const [old, now] = [before, after].map(blocks => steppableSeries([master(blocks)], configuredZone));
  if (!now) return {};
  const last = lastOccurrence(now.rule, now.at);
  const dayOf = (key: OccurrenceKey, zone: string | undefined) => (key.kind === 'date' ? formatICalDate(key.date)!
    : formatWallClockIso(key.ms + (zone === undefined ? 0 : zoneOffsetMsAt(key.ms, zone))).slice(0, 10));
  // One stored in UTC that is now all-day had the dates a listing showed.
  const oldZone = old?.at.zone === 'UTC' && now.at.start.length === 10 ? configuredZone : (old ?? now).at.zone;
  const excluded = (blocks: string[]) => exclusionLines(master(blocks)).map(line => ({ line, key: placedKey(line)! }));
  const editedNames = (blocks: string[]) => blocks.filter(hasRecurrenceId).map(block => expandedMs(placedKey(parseAllICalProperties(block, 'RECURRENCE-ID')[0])!));
  const [deletions, nowDeleted, names, nowNamed] = [excluded(before), excluded(after), editedNames(before), editedNames(after)];
  // Each deletion's own date, at the time of day the series now has.
  const again = deletions.map(({ key }) => {
    const clock = `${dayOf(key, oldZone)}${now.at.start.slice(10)}`;
    return now.at.zone === undefined ? Date.parse(clock.length === 10 ? clock : `${clock}Z`) : resolveCalendarInstantMs(clock, now.at.zone);
  });
  const gave = old && occurrencesAt(old.rule, old.at, [...deletions.map(({ key }) => expandedMs(key)), ...names]);
  const gives = occurrencesAt(now.rule, now.at, [...nowDeleted.map(({ key }) => expandedMs(key)), ...nowNamed, ...again]);
  // An occurrence the old rule cannot be asked about is taken for one it gave.
  const isLeft = (was: number, is: number) => gave?.(was) !== 'none' && gives(is) === 'none';

  const undeleted = new Map<number, string>();
  deletions.forEach(({ line, key }, i) => {
    const movedTo = nowDeleted[i].key;
    if (!isLeft(expandedMs(key), expandedMs(movedTo))) return;
    // Past the rule's end there is nothing to leave out, unless the rule still gives the date it was deleted from.
    const isPastEnd = last.kind === 'last' && dayOf(movedTo, now.at.zone) > last.start.slice(0, 10);
    if (isPastEnd && gives(again[i]) !== 'occurrence') return;
    undeleted.set(expandedMs(key), classifyWrittenLine(line, configuredZone).time!);
  });
  const extra = names.filter((name, i) => isLeft(name, nowNamed[i])).length;

  const was = old && lastOccurrence(old.rule, old.at);
  const until = parseRecurrenceRule(parseICalValue(master(after), 'RRULE')?.trim() ?? '', configuredZone, describeDateProperty(parseAllICalProperties(master(after), 'DTSTART')[0]).frame)?.until;
  const recount = keepsRule && until !== undefined && was?.kind === 'last' && last.kind === 'last' && last.position !== was.position
    ? { before: was.position, after: last.position, until } : undefined;
  return {
    ...(undeleted.size ? { undeleted: [...undeleted.values()] } : {}),
    ...(extra ? { extra } : {}),
    ...(recount && { [recount.after < recount.before ? 'fewer' : 'more']: recount }),
  };
}

/** What is left of a series whose first start is after its rule's end. */
function describePastEnd(blocks: string[], until: string): PastEnd {
  const master = blocks.find(block => !hasRecurrenceId(block))!;
  const msOf = (line: string) => expandedMs(placedKey(line)!);
  const first = msOf(parseAllICalProperties(master, 'DTSTART')[0]);
  const edited = blocks.filter(hasRecurrenceId).map(block => ({ start: expandedMs(expandedStart(block, true)!), name: msOf(parseAllICalProperties(block, 'RECURRENCE-ID')[0]) }));
  const isGone = exclusionLines(master).some(line => msOf(line) === first) || edited.some(({ start, name }) => name === first && start !== first);
  return { until, edited: edited.filter(({ name }) => name >= first).length, ...(isGone ? { firstGone: true } : {}) };
}

/** An edited occurrence that is, or hides, one the server does not list, by its block's place in the record; see `hiddenStarts`. */
interface HiddenStart {
  at: number;
  /** Where the server's expansion puts it; undefined where that cannot be read. */
  start?: number;
  /** `shared`: another occurrence has its start. `cleared`: a block stored later was edited away from there. `unchecked`: neither can be told. */
  why: 'shared' | 'cleared' | 'unchecked';
}

/** An edited block by its place in the record, where the server's expansion puts it and the start it was made from; undefined where one cannot be read. */
interface EditedEntry { at: number; start?: number; name?: number }

function editedEntries(blocks: string[]): EditedEntry[] {
  const placed = (key: OccurrenceKey | undefined) => key && expandedMs(key);
  return blocks.flatMap((block, at) => {
    const named = parseAllICalProperties(block, 'RECURRENCE-ID')[0];
    if (named === undefined) return [];
    const name = placed(placedKey(named));
    return [{ at, start: isWrittenAlike(parseAllICalProperties(block, 'DTSTART')[0], named) ? name : placed(expandedStart(block, true)), name }];
  });
}

/** Which edited block the server's expansion holds at each start one has or was made from (`expansionOf`): a block not held at its own start is hidden. */
function heldByEdited(edited: EditedEntry[]): Map<number, number | undefined> {
  const held = new Map<number, number | undefined>();
  for (const { at, start, name } of edited) {
    if (name !== undefined && name !== start) held.set(name, undefined);
    if (start !== undefined) held.set(start, at);
  }
  return held;
}

/**
 * What the server's expansion holds at each instant. It holds one thing there and is filled in this order, a later
 * entry replacing an earlier one: each exclusion, as nothing; then each edited block in the
 * record's order, which clears the start it was made from and takes its own. The rule's own
 * occurrences go where nothing is held. That the blocks' order counts is measured
 * (docs/fastmail-action-availability.md, "Two occurrences at one start"); the rest is the Cyrus source's.
 * One with the digits its name has, where either has no zone, clears nothing there (`leftoversIn`) and does here, on
 * purpose: one taken for hidden that is listed is not added again, and one taken for listed would be lost.
 * The blocks are those of a record `wholeSeries` accepts. Undefined where no edited one can hide another.
 */
function expansionOf(blocks: string[], configuredZone: string) {
  const placed = (key: OccurrenceKey | undefined) => key && expandedMs(key);
  const edited = editedEntries(blocks);
  // One where the series puts it stands in for the rule's own occurrence there.
  const moved = edited.filter(({ start, name }) => start === undefined || start !== name);
  const taken = new Map<number, number>();
  for (const { start } of edited) if (start !== undefined) taken.set(start, (taken.get(start) ?? 0) + 1);
  // One at its own original start comes last, where another shares it: one that moved there is the one to name.
  const isShared = (start: number) => (taken.get(start) ?? 0) > 1;
  const joined = edited.filter(({ start, name }) => start !== undefined && start === name && isShared(start));
  const master = blocks.find(block => !hasRecurrenceId(block));
  if (moved.length + joined.length === 0 || master === undefined) return undefined;
  const { steppable: series, isEnded } = seriesSteps([master], configuredZone);
  // Past the rule's end the first start is the one occurrence there is, which Fastmail shows and the server does not.
  const onlyStart = !series && isEnded ? placed(placedKey(parseAllICalProperties(master, 'DTSTART')[0])) : undefined;
  const givenAt = (starts: number[]) => (series ? occurrencesAt(series.rule, series.at, starts)
    : (start: number) => (onlyStart === undefined ? 'limit' : start === onlyStart ? 'occurrence' : 'none'));
  const given = givenAt(moved.flatMap(({ start }) => start ?? []));

  const replaced = new Set([...edited.map(({ name }) => name), ...exclusionLines(master).map(line => placed(placedKey(line)))]);
  return { edited, moved, joined, isShared, master, isListed: series !== undefined, given, givenAt, replaced, held: heldByEdited(edited) };
}

/** Each edited occurrence that the server's expansion would not list beside all the others. */
function hiddenStarts(blocks: string[], configuredZone: string): HiddenStart[] {
  const expansion = expansionOf(blocks, configuredZone);
  if (!expansion) return [];
  const { moved, joined, isShared, given, replaced, held } = expansion;
  return [...moved, ...joined].flatMap(({ at, start }): HiddenStart[] => {
    if (start === undefined) return [{ at, why: 'unchecked' }];
    if (isShared(start)) return [{ at, start, why: 'shared' }];
    if (held.get(start) !== at) return [{ at, start, why: 'cleared' }];
    if (replaced.has(start)) return [];
    const rule = given(start);
    return rule === 'none' ? [] : [{ at, start, why: rule === 'limit' ? 'unchecked' : 'shared' }];
  });
}

/** The edited occurrence whose start cannot be read, which stops every hidden one from being worked out, whatever the rule. */
const unreadStart = (blocks: string[]) => blocks.find(block => hasRecurrenceId(block) && expandedStart(block, true) === undefined);

/** The hidden edited blocks that, in a series on floating time, the server lists the series' own for (`leftoversIn`). */
function hiddenBesideOwn(blocks: string[]): Array<{ name?: number; start: number }> {
  const edited = editedEntries(blocks);
  const held = heldByEdited(edited);
  const hasDigitsOfName = (block: string) => lineValue(parseAllICalProperties(block, 'DTSTART')[0]) === lineValue(parseAllICalProperties(block, 'RECURRENCE-ID')[0]);
  return edited.flatMap(({ at, start, name }) => (
    start !== undefined && start !== name && held.get(start) !== at && isInNamedZone(blocks[at]) && hasDigitsOfName(blocks[at]) ? [{ name, start }] : []));
}

/**
 * The name of a zoned occurrence that, in a series on floating time, the server lists the series' own for at a
 * new start, where the series holds a start that cannot be read. One moved there takes that block's place, and
 * what is hidden or listed after that cannot be worked out, so for a refusal it counts as one that starts there.
 */
function seriesOwnAt(newStart: OccurrenceKey, leftovers: Map<string, boolean>, stored: string[]): string[] {
  const name = occurrenceMapKey({ kind: 'instant', ms: expandedMs(newStart) });
  const isFloating = stored.some(block => !hasRecurrenceId(block) && isOnFloatingTime(block));
  return isFloating && leftovers.has(name) && unreadStart(stored) !== undefined ? [name] : [];
}

/**
 * Refuses to delete an occurrence on floating time in a series that is not, or to give it times, where the series
 * holds an edited start that cannot be read: one that came into view would read as another one changed. Times
 * that leave it at its moment can bring one into view too, since they put the edited blocks in another order (`inListedOrder`).
 * In a series on floating time, only one the server gave the series' own beside is refused, or, for an update,
 * any whose answer held such a pair, or one that gives a new start, edited or not, where what is to be `written`
 * would bring one into view in the windows of the read after it, those of `checked` (#341 is about the rest).
 */
function refuseUncovering(action: 'update' | 'delete', title: string, blocks: string[], { editedAt, series, resolved, leftovers }: ProvenOccurrence, configuredZone: string, written = blocks, checked: OccurrenceKey[] = []): void {
  const isBesidePair = editedAt !== undefined && (action === 'delete' ? leftovers.get(occurrenceMapKey(resolved.target)) : [...leftovers.values()].includes(true));
  const stillHidden = new Set(hiddenBesideOwn(written).map(({ name }) => name));
  const uncovers = hiddenBesideOwn(blocks).some(({ name, start }) => !stillHidden.has(name) && occurrenceWindows(checked).some(window => isStartIn(start, window)));
  if (!(series.frame === 'floating' ? isBesidePair || uncovers : editedAt !== undefined && isOnFloatingTime(blocks[editedAt]))) return;
  const unread = unreadStart(blocks);
  if (unread === undefined) return;
  throw occurrenceSeriesRefusal(action, title, 'whether that occurrence hides another one of the series cannot be worked out, because the edited occurrence of '
    + `${shownName(unread, configuredZone)} has a start that cannot be read. Give that one a start in Fastmail first`);
}

/** Refuses to put an occurrence on floating time where `refuseUncovering` would then refuse to move or delete it. */
function refuseFloatingBesideUnread(title: string, blocks: string[], configuredZone: string): void {
  const unread = unreadStart(blocks);
  if (unread === undefined) return;
  throw occurrenceSeriesRefusal('update', title, `it was not put on floating time, because the edited occurrence of ${shownName(unread, configuredZone)} has a start that cannot be read, `
    + 'and beside that one these tools could not move or delete it afterwards');
}

/** The clock of a start as it is shown: a date's is midnight, and one in the second pass of a repeated hour is shown with its offset. */
const clockOf = (shown: string) => (shown.length === 10 ? `${shown}T00:00:00` : shown.slice(0, 19));

/** Why the server does not list an occurrence, where edited ones are put at its moment: the block at `editedAt`, or one not edited. */
function hiddenReason(blocks: string[], editedAt: number | undefined, { target, display }: ResolvedOccurrence, configuredZone: string): string | undefined {
  const own = editedAt === undefined ? blocks.find(block => !hasRecurrenceId(block))! : blocks[editedAt];
  const [standsAt, start] = editedAt === undefined ? [target, display] : [expandedStart(own, true), shownStart(withItsDates(own), configuredZone)];
  const over = blocks.filter((block, at) => at !== editedAt && hasRecurrenceId(block) && startsTogether(expandedStart(block, true), standsAt));
  if (over.length === 0) return undefined;
  const startsApart = (block: string) => [own, block].some(isOnFloatingTime) && clockOf(shownStart(withItsDates(block), configuredZone)) !== clockOf(start);
  return over.every(startsApart)
    ? 'the calendar server puts it and another occurrence of the series at one moment, though they start at different times, and shows only one of them'
    : 'another occurrence of the series is stored at the same start, and the calendar server shows only one of them';
}

/**
 * Tells whether an occurrence starts at the same clock as `block`, whose start is shown as `start`,
 * where one of the two is on floating time and the other is not: the server puts a floating start at
 * that clock in UTC, so its moments do not say. Undefined for any other pair.
 */
function sharesClock(block: string, start: string, series: OccurrenceSeries, stored: string[], configuredZone: string) {
  const edited = new Map(stored.filter(hasRecurrenceId).map((of) => {
    const name = placedKey(parseAllICalProperties(of, 'RECURRENCE-ID')[0]);
    return [name && occurrenceMapKey(name), of];
  }));
  return (key: string, shown: string): boolean | undefined => {
    const own = edited.get(key);
    const isFloating = own === undefined ? series.frame === 'floating' : isOnFloatingTime(own);
    if (isFloating === isOnFloatingTime(block)) return undefined;
    const at = blockStart(shown, false);
    return at !== undefined && clockOf(displayOccurrence(at, isFloating ? 'UTC' : configuredZone)) === clockOf(start);
  };
}

/** An occurrence of a stored series in the form the server's expansion gives one. */
interface RecoveredOccurrence {
  block: string;
  key: string;
  startMs: number;
  endMs: number;
}

/**
 * The occurrences of a stored series that the server's expansion leaves out because another holds
 * their instant (`expansionOf`): an edited one from its own block, the rule's own from the series.
 * Empty for a record `wholeSeries` does not accept, and for one with a start or a name that cannot
 * be read or lies outside four-digit years, since a listing of other events reads it too; the
 * rule's own is missing where the rule is not one this server can step, and so are two edited
 * copies of one occurrence.
 */
function hiddenOccurrences(stored: string, configuredZone: string): RecoveredOccurrence[] {
  // Unfolded: no property can be replaced in a record with a component's own line folded.
  const unfolded = unfoldedICalLines(stored).join(detectLineEnding(stored));
  const repeated = withoutRepeatedDates(unfolded, configuredZone);
  const icalData = repeated?.isKnown ? repeated.data : unfolded;
  const blocks = extractVEventBlocks(icalData);
  if (!blocks.some(hasRecurrenceId) || 'reason' in wholeSeries(icalData)) return [];
  const expansion = expansionOf(blocks, configuredZone);
  if (!expansion) return [];
  const { edited, moved, master, isListed, given, replaced, held } = expansion;
  const seriesLine = parseAllICalProperties(master, 'DTSTART')[0];
  const seriesStart = seriesLine === undefined ? undefined : placedKey(seriesLine);
  if (seriesStart === undefined) return [];
  const copies = new Map<number | undefined, number>();
  for (const { name } of edited) copies.set(name, (copies.get(name) ?? 0) + 1);

  const recovered = (of: string, startMs: number, named: { ms: number; isDate: boolean } | undefined, endMs: number | undefined): RecoveredOccurrence | undefined => {
    const lineOf = (property: string, ms: number, isDate: boolean) => (isDate ? `${property};VALUE=DATE:${icalUtc(ms).slice(0, 8)}` : `${property}:${icalUtc(ms)}`);
    const isDate = describeDateProperty(parseAllICalProperties(of, 'DTSTART')[0]).frame === 'date';
    const name = named === undefined ? [] : [lineOf('RECURRENCE-ID', named.ms, named.isDate)];
    let block = replaceICalProperty(removeAllICalProperties(of, 'RECURRENCE-ID'), 'DTSTART', [...name, lineOf('DTSTART', startMs, isDate)].join(detectLineEnding(of)));
    // One stored as a clock keeps its length, which says how many days it is on.
    if (endMs !== undefined && !isDayStoredAsClock(of)) {
      block = replaceICalProperty(removeAllICalProperties(block, 'DURATION'), 'DTEND', lineOf('DTEND', endMs, isDate));
    }
    const key = expandedOccurrenceKey(block);
    return key && { block, key: occurrenceMapKey(key), startMs, endMs: endMs ?? startMs };
  };
  const zoneFor = (frame: DateFrame) => (frame === 'floating' || frame === 'date' ? 'UTC' : configuredZone);

  const ofEdited = edited.map(({ at, start, name }) => {
    if (start === undefined || name === undefined) return undefined;
    if (held.get(start) === at || (copies.get(name) ?? 0) > 1) return [];
    const block = blocks[at];
    const [own, named] = ['DTSTART', 'RECURRENCE-ID'].map(property => describeDateProperty(parseAllICalProperties(block, property)[0]));
    return recovered(block, start, { ms: name, isDate: named.frame === 'date' }, veventEnd(block, zoneFor(own.frame), 0).endMs);
  });
  const { frame, value, tzid } = describeDateProperty(seriesLine);
  const taken = [...new Set(moved.flatMap(({ start }) => start ?? []))];
  const ofRule = !isListed ? [] : taken.filter(ms => held.get(ms) !== undefined && !replaced.has(ms) && given(ms) === 'occurrence').map((ms) => {
    const clockMs = tzid === undefined ? ms : seriesClockAt(ms, value, tzid) ?? ms + zoneOffsetMsAt(ms, tzid);
    const clock = formatWallClockIso(clockMs);
    const endMs = occurrenceEndMs(master, frame === 'date' ? clock.slice(0, 10) : clock, zoneFor(frame));
    const plain = removeAllICalProperties(removeAllICalProperties(master, 'RRULE'), 'EXDATE');
    // The server names every occurrence but the first.
    return recovered(plain, ms, ms === expandedMs(seriesStart) ? undefined : { ms, isDate: frame === 'date' }, endMs);
  });
  const all = [...ofEdited, ...ofRule];
  return all.includes(undefined) ? [] : all.flatMap(occurrence => occurrence ?? []);
}

/** Whether `ms` is in the first pass of an hour that comes twice in `zone`: the same clock comes again within the day. */
function comesAgain(ms: number, zone: string): boolean {
  const later = zoneOffsetMsAt(ms + DAY_MS, zone);
  const again = ms + zoneOffsetMsAt(ms, zone) - later;
  return again > ms && zoneOffsetMsAt(again, zone) === later;
}

/**
 * The occurrences of a stored series as the server's expansion shows them, but for an end in the
 * second pass of an hour that comes twice: the expansion gives that in the first pass (measured,
 * docs/fastmail-action-availability.md, "An occurrence in an hour that comes twice"), so an end
 * shown there is taken from `record`. `isUnsure` says whether an occurrence is shown with one.
 */
function endsAsStored(record: string, configuredZone: string) {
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
const isWithin = ({ startMs, endMs }: RecoveredOccurrence, window: { start: string; end: string }) =>
  startMs < Date.parse(window.end) && Math.max(endMs, startMs + 1) > Date.parse(window.start);

/** The edited blocks whose start the server's expansion holds nothing at, because one stored later left it. */
const atLeftStarts = (expansion: ReturnType<typeof expansionOf>) =>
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
function unlistedInAnyOrder(blocks: string[], configuredZone: string): number[] {
  const order = listedOrder(blocks, configuredZone) ?? blocks.map((_, at) => at);
  return atLeftStarts(expansionOf(order.map(at => blocks[at]), configuredZone)).map(at => order[at]);
}

function inListedOrder(icalData: string, configuredZone: string): string {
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
function countSharedStarts(before: string[], after: string[], by: 'move' | 'rule', scope: SeriesScope, configuredZone: string, refuse: (reason: string) => InvalidInputError, movesNone = false): number | undefined {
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
function switchedOccurrence(edited: string, name: string, seriesStart: string, seriesLengthMs: number, own: { start?: string; lengthMs?: number }): string {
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
function switchedReminders(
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

/**
 * The whole end state of a change to every occurrence, as the web app leaves it
 * (docs/fastmail-action-availability.md, "Editing a whole series"; none of it is assumed to be
 * the server's doing): a field reaches each edited occurrence whose value equalled the series'
 * old one, a move shifts every exclusion and every edited occurrence's name, and a rule's end
 * goes to the end of its day. A new rule keeps the exclusions and edited occurrences as stored.
 */
function planWholeSeries(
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

// ---- an occurrence and every later one (#146) ----

/** Where a series that was cut short ends: after so many occurrences, deleted ones counted, or at a time as a read shows it. */
type SeriesEnd = { count: number } | { until: string };

/** A stored series as the two it becomes when it is cut before one of its occurrences. */
interface SeriesCut {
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

/** A write to an occurrence and every later one, as its plan and its result tell it. */
interface FromOccurrence {
  /** The start of the occurrence, as the series had it. */
  at: string;
  ends: SeriesEnd;
  parts: DroppedParts;
  remaining?: number;
  /** Set where that occurrence was edited on its own and a change passed does not reach it: what it keeps, the start and the length it then has where those are neither its old ones nor the series', and the start the new series has it under. */
  keeps?: { what: string[]; now?: { start?: string; length?: string }; under: string };
  /** The dates on which both series then have an occurrence: how many, and the first of them. */
  bothOn?: { count: number; first: string[] };
}

export const newEventUid = () => `${Date.now()}-${Math.random().toString(36).slice(2)}@fastmail-mcp`;

const NOT_STEPPED = 'its repeat rule is not one create_calendar_event could make, so this server cannot work out where to cut the series';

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

/** Whether an edited block stands for the occurrence the series gives at `ms`. */
const isNamed = (block: string, ms: number) => {
  const key = placedKey(parseAllICalProperties(block, 'RECURRENCE-ID')[0]);
  return key !== undefined && expandedMs(key) === ms;
};

/**
 * How far to each side of an occurrence a delete looks for another. Eight years is the longest gap
 * between two 29 Februaries (around 2100), and a yearly rule can skip years besides.
 */
function searchReachMs(master: string): number {
  const rule = parseICalValue(master, 'RRULE') ?? '';
  const interval = /(?:^|;)FREQ=YEARLY(?:;|$)/i.test(rule) ? Number(/(?:^|;)INTERVAL=(\d+)/i.exec(rule)?.[1] ?? 1) : 1;
  return 8 * Math.max(interval, 1) * 366 * DAY_MS;
}

/** Whether that search, of `reach` to each side of `from`, takes a start: its windows go on for the widest zone offset past each end. */
const isInReach = (ms: number, from: number, reach: number) => Math.abs(ms - from) < reach + MAX_UTC_OFFSET_MS;

/**
 * The instants no occurrence of a stored series starts before or after, read from the record; undefined
 * where it does not say, as for a rule with no end or a count of a rule this server cannot step.
 */
function seriesExtent(blocks: string[], configuredZone: string): { from?: number; to?: number } {
  const master = blocks.find(block => !hasRecurrenceId(block))!;
  const starts = blocks.map(block => expandedStart(block, true));
  if (starts.includes(undefined)) return {};
  const all = starts.map(start => expandedMs(start!));
  const { steppable, isEnded } = seriesSteps(blocks, configuredZone);
  const last = steppable && lastOccurrence(steppable.rule, steppable.at);
  // An end this server cannot step to is in some zone, and a day past its date is after it in any.
  const until = /^\d{8}/.exec(RULE_END_RE.exec(parseICalValue(master, 'RRULE') ?? '')?.[2].trim() ?? '')?.[0];
  const end = last?.kind === 'last' ? resolveCalendarInstantMs(last.start, steppable!.at.zone ?? 'UTC')
    : isEnded ? -Infinity : until !== undefined ? msFromICalDateTime(`${until}T000000`) + 2 * DAY_MS : undefined;
  return { from: Math.min(...all), ...(end === undefined ? {} : { to: Math.max(end, ...all) }) };
}

/** Whether a series this server can step holds another occurrence where a delete of the one at `targetMs` looks for it (`searchReachMs`). */
function hasOtherInReach(blocks: string[], { master, rule, at }: SteppableSeries, targetMs: number): boolean {
  const reach = searchReachMs(master);
  const isNear = (ms: number) => isInReach(ms, targetMs, reach);
  const edited = blocks.filter(hasRecurrenceId);
  const isEditedNear = edited.some((block) => {
    const start = expandedStart(block, true);
    return !isNamed(block, targetMs) && start !== undefined && isNear(expandedMs(start));
  });
  if (isEditedNear) return true;
  const isAllDay = startsOnADate(master);
  const names = [...exclusionLines(master).filter(line => isAllDay || describeDateProperty(line).frame !== 'date'),
    ...edited.map(block => parseAllICalProperties(block, 'RECURRENCE-ID')[0])];
  const gone = new Set(names.flatMap((line) => { const key = placedKey(line); return key ? [expandedMs(key)] : []; }));
  let isFound = false;
  walk(rule, at, (wallMs) => {
    const ms = at.zone === undefined ? wallMs : resolveCalendarInstantMs(formatWallClockIso(wallMs), at.zone);
    isFound = ms !== targetMs && isNear(ms) && !gone.has(ms);
    return isFound || (ms > targetMs && !isNear(ms));
  });
  return isFound;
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
function cutSeries(stored: string, { master, overrides }: RuledSeries, { resolved, shown }: Pick<ProvenOccurrence, 'resolved' | 'shown'>, configuredZone: string, refuse: (reason: string) => InvalidInputError, verb: 'change' | 'delete'): SeriesCut {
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
function asNewSeries(data: string, original: string, uid: string, configuredZone: string): string {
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
function toldOfFirst(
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
function datesOnBoth(earlier: string, later: string, configuredZone: string): FromOccurrence['bothOn'] {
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
function toldChange({ startSide, endSide, newRule, unchanged, reminderOutcome, shift, lengthNote }: WholeSeriesChange, master: string, configuredZone: string) {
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
function isRemakeable(master: string, configuredZone: string): boolean {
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

/** The end of a repeat rule on a series that starts at `start`, as the moment it is. */
function untilState(until: string, start: DatePropertyFrame): string {
  // On a floating series, or an all-day one, a Z says nothing: either is stored with it or without.
  if (start.frame === 'floating' || start.frame === 'date') return until.replace(/Z$/, '');
  const zone = start.frame === 'utc' ? 'UTC' : normalizeZoneForComparison(start.tzid!);
  const clock = /^\d{8}T\d{6}$/.test(until) ? formatICalDate(until) : undefined;
  const ms = clock !== undefined && isUsableTimezone(zone) ? resolveCalendarInstantMs(clock, zone) : NaN;
  return Number.isNaN(ms) ? until : icalUtc(ms);
}

/** The repeat rules of `block` in a form two spellings of one share: the server writes its parts in an order of its own and leaves defaults out. */
const ruleState = (block: string) => (line: string) => comparisonState(line.slice(findValueBoundary(line) + 1).trim().toUpperCase().split(';')
  .filter(part => part !== 'INTERVAL=1' && part !== 'WKST=MO').map((part) => {
    const [name, ...rest] = part.split('=');
    const values = rest.join('=');
    if (name === 'UNTIL') return comparisonState([name, untilState(values, describeDateProperty(parseAllICalProperties(block, 'DTSTART')[0] ?? 'DTSTART:'))]);
    return comparisonState([name, ...values.split(',').map(value => value.replace(/^\+/, '')).sort()]);
  }).sort());

const zoneState = (line: string) => {
  const { frame, tzid } = describeDateProperty(line);
  return `${frame}:${tzid === undefined ? '' : canonicalZoneName(tzid)}`;
};

/**
 * When a block happens, in a form two spellings of it share. The zones count, since they set the
 * clock of the occurrences after it; a length ends in the start's.
 */
const timesState = (block: string) => {
  const [start, end, length] = ['DTSTART', 'DTEND', 'DURATION'].map(name => parseAllICalProperties(block, name)[0]);
  return comparisonState([start && [zoneState(start), describeDateProperty(start).value], start && zoneState(end ?? start), blockTimes(block)?.lengthMs ?? end ?? length]);
};

/** A block's lines named `name`, each in the form `stateOf` gives it, in one order and none twice. */
const linesState = (block: string, name: string, stateOf: (line: string) => string) =>
  [...new Set(parseAllICalProperties(block, name).map(line => `${name} ${stateOf(line)}`))].sort();

/** What a block says apart from its reminders and free/busy, whose change alone raises no number. */
const mainState = (block: string) => comparisonState([
  timesState(block),
  ['SUMMARY', 'DESCRIPTION', 'LOCATION'].map(name => fieldValue(block, name)),
  linesState(block, 'RRULE', ruleState(block)),
  [...new Set(exclusionLines(block).map(occurrenceNameKey))].sort(),
  peopleState(block),
]);

const quietState = (block: string, login: string) => comparisonState([readTransparency(block), reminderState(block, login, true)]);

/** Whether a change of `before` to `after` is one the web app raises the number for: judged by value, not by what a call passed. */
const raisesNumber = (before: string, after: string) => mainState(before) !== mainState(after);

/**
 * An ORGANIZER or ATTENDEE line in a form two spellings of it share, without the delivery results
 * the server keeps on one. No answer is the same as the one of a guest yet to give one, which the
 * server writes in for a guest it mails (derived from the Cyrus source, `check_changes`).
 */
const personState = (line: string) => {
  const split = splitPropertyLine(line);
  if (!split) return line;
  const params = split.head.slice(1).filter(p => paramName(p) !== 'SCHEDULE-STATUS').map(p => `${paramName(p)}=${paramValue(p)}`)
    .filter(p => asciiLower(p) !== 'partstat=needs-action');
  return comparisonState([...params.sort(), asciiLower(split.value)]);
};

const peopleState = (block: string) => ['ORGANIZER', 'ATTENDEE'].flatMap(name => linesState(block, name, personState));

/**
 * Whether a record read back holds what `written` does. Compared by meaning, since Cyrus stores
 * its own serialisation of what it is sent (a length of 5400 seconds comes back as 1 hour 30).
 * Neither the number nor a stamp is part of it, since a write may move neither, and the server
 * raises the number of a block it mails about by itself (derived, as `personState`). Covers which
 * occurrences there are and who is on the event, beside the fields a change can set.
 */
function storesSeriesAs(held: string, written: string, login: string): boolean {
  const state = (data: string) => comparisonState(extractVEventBlocks(readOnSeriesClock(data)).map(block => comparisonState([
    linesState(block, 'RECURRENCE-ID', occurrenceNameKey),
    appliesToRange(block),
    mainState(block),
    quietState(block, login),
    linesState(block, 'EXRULE', ruleState(block)),
    // A series that has one is refused, so any here is the server's.
    linesState(block, 'RDATE', line => line),
  ])).sort());
  return state(held) === state(written);
}

/** A record's text as two reads of it are compared: without its folds. */
const recordText = (data: unknown) => (typeof data === 'string' ? unfoldedICalLines(data).join('\n') : undefined);

/** `block` without the alarms the server supplied to it from the calendar's defaults, but for the lines of theirs `keeps` accepts. */
function withoutDefaultAlarms(block: string, keeps: (line: string) => boolean = () => false): string {
  const lines = block.split(/\r?\n/);
  const { stored } = storedReminders(block, '');
  scanAlarmBlocks(lines).blocks.map((alarm, i) => ({ ...alarm, isDefault: stored[i].reminder.default })).reverse()
    .forEach(({ start, end, isDefault }) => { if (isDefault) lines.splice(start, end - start + 1, ...lines.slice(start, end + 1).filter(keeps)); });
  return lines.join(detectLineEnding(block));
}

/**
 * `recordText` without what the server rewrites on a block that follows the calendar's default
 * reminders: the alarms marked as defaults, which are its own, and the tag on the flag's line.
 */
const textAsStored = (data: unknown) => (typeof data !== 'string' ? undefined : recordText(editVEvents(data, (block) => {
  if (!followsDefaultReminders(block)) return block;
  // Someone's dismissal of one is kept: the server carries it over and adds none to these.
  return mapICalProperties(withoutDefaultAlarms(block, line => /^ACKNOWLEDGED[;:]/i.test(line)), 'X-JMAP-USEDEFAULTALERTS', (line) => {
    const split = splitPropertyLine(line);
    return split ? `${split.head.filter((p, i) => i === 0 || paramName(p) !== 'X-JMAP-ATAG').join(';')}:${split.value}` : line;
  });
})));

/** A fetched record with its final line ending, which the CalDAV library trims, so that putting it back stores the same bytes. */
const wholeRecord = (data: string) => (data.endsWith('\n') ? data : data + detectLineEnding(data));

/** A write to a series, in whole or in part, or one that can mail an event's guests, that was sent and not done, with the record as it was before it (#146, #304). Also a delete of a task (#197). */
export class SeriesWriteError extends Error {
  readonly previousICalendar: string;
  constructor(message: string, previousICalendar: string) {
    super(message);
    this.name = 'SeriesWriteError';
    this.previousICalendar = previousICalendar;
  }
}

/** What became of a write, by a read after it; `held` is what that read gave. */
type JudgedWrite =
  | { state: 'done'; held?: DAVCalendarObject }
  /** The server said no; with `readsRefusal`, a read has also shown the record as it was, or not there where it was to be created. */
  | { state: 'refused'; message: string; isChanged?: true }
  /** The record is as it was, or not there where it was to be created, but the write may still land. */
  | { state: 'unchanged'; sendError?: Error; isChanged?: true }
  /** `isChanged`, above: of a delete, the record is still there but not as it was. */
  | { state: 'unknown'; why: string; sendError?: Error; held?: DAVCalendarObject };

const readAs = (isChanged?: true) => `read as ${isChanged ? 'still stored (changed since it was first read)' : 'unchanged'} just afterwards`;
const changedNotDeleted = (noun: 'event' | 'series') => `The ${noun} has changed since it was first read, and nothing was deleted.`;

/** One occurrence the server's own expansion has shown to exist, for a change or a read. */
interface ProvenOccurrence extends ShownOccurrences {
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

/**
 * The TZID parameter's value AS STORED (quotes included), searched quote-aware and only
 * before the value boundary, so a `;TZID=` inside another parameter's quoted value or inside
 * the value itself never matches.
 *
 * Takes a whole property line or the segment before its colon, property name included; a
 * string with no unquoted colon is read as all parameters. Do not pass a bare
 * `TZID=Europe/Paris` (no property name): segment 0 would then match.
 *
 * Returns `undefined`, never `''`, for an empty `TZID=`, so callers' no-TZID fallback fires.
 * A repeated TZID (malformed per RFC 5545 §3.2): the first wins. `TZID` matches in any case
 * (RFC 5545 §3.1).
 */
export function extractTzidParam(line: string): string | undefined {
  const boundary = findValueBoundary(line);
  const params = boundary === -1 ? line : line.slice(0, boundary);

  let inQuote = false;
  let segStart = 0;
  const segments: string[] = [];
  for (let i = 0; i < params.length; i++) {
    const ch = params[i];
    if (ch === '"') {
      inQuote = !inQuote;
    } else if (ch === ';' && !inQuote) {
      segments.push(params.slice(segStart, i));
      segStart = i + 1;
    }
  }
  segments.push(params.slice(segStart));

  for (const segment of segments) {
    if (segment.slice(0, 5).toUpperCase() === 'TZID=') {
      const value = segment.slice('TZID='.length);
      return value === '' ? undefined : value;
    }
  }
  return undefined;
}

/**
 * Why a stored property line's parameters cannot be trusted to locate its value, or `undefined`.
 * RFC 5545 §3.1: a parameter value is unquoted text with no `"`, or one quoted string, and values
 * are comma-separated. So a `"` must open a value (straight after `=` or `,`) and its partner must
 * close one (straight before `;`, `:` or `,`). A misplaced one, in any number, lets the quote-aware
 * scans in `findValueBoundary` and `extractTzidParam` read parameters as value or the reverse.
 */
function storedParamFault(line: string): 'quote' | 'no-value' | 'name-space' | undefined {
  let atValueStart = false;
  // Between a `;` and its `=`. §3.1's grammar allows no whitespace there, and a name with any
  // beside it is not recognised, so its value (a TZID, say) is silently not read.
  let inName = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (inName && (ch === ' ' || ch === '\t')) return 'name-space';
    if (ch === '"') {
      if (!atValueStart) return 'quote';
      const close = line.indexOf('"', i + 1);
      if (close === -1) return 'quote';
      const next = line[close + 1];
      if (next === undefined) return 'no-value';
      if (next !== ';' && next !== ':' && next !== ',') return 'quote';
      i = close;
      atValueStart = false;
      continue;
    }
    if (ch === ':') return undefined;
    if (ch === ';') inName = true;
    else if (ch === '=') inName = false;
    atValueStart = ch === '=' || ch === ',';
  }
  return 'no-value';
}

const sideOf = (prop: 'DTSTART' | 'DTEND') => (prop === 'DTSTART' ? 'start' : 'end');

/**
 * The TZID read from a stored DTSTART/DTEND line, for an update to write into or a deleted
 * occurrence to repeat, or a refusal when that line
 * cannot be read (#234): a misplaced quote or a missing value means what `extractTzidParam`
 * returns is wrong or missing, and a control character in the TZID (a lone CR included) would be
 * written into the new line.
 *
 * Deliberately not RFC 5545 §3.2's grammar: an unquoted comma (`TZID=Eastern Time (US & Canada),
 * Bogota`) or an empty `TZID=` breaks it but round-trips, so it is read as before.
 */
function inheritableStoredTzid(storedProp: 'DTSTART' | 'DTEND', line: string): string | undefined {
  const paramFault = storedParamFault(line);
  const tzid = paramFault === undefined ? extractTzidParam(line) : undefined;
  let reason: string;
  let echoed = '';
  if (paramFault !== undefined) {
    // What was parsed may not be the TZID, so the zone is shown as written, up to the next ; or :.
    const written = /;\s*TZID\s*=([^;:]*)/i.exec(line)?.[1];
    reason = paramFault === 'quote' ? 'a quote in its parameters is misplaced'
      : paramFault === 'name-space' ? 'a parameter name has whitespace beside it' : 'it has no value';
    if (written) echoed = ` (time zone "${describeUntrustedAt(written, ZONE_ECHO_LIMIT)}")`;
  } else if (tzid !== undefined && /[\x00-\x08\x0A-\x1F\x7F]/.test(tzid)) {
    reason = 'its time zone contains a control character';
    echoed = ` (time zone "${describeUntrustedAt(tzid, ZONE_ECHO_LIMIT)}")`;
  } else {
    return tzid;
  }
  throw new InvalidInputError(
    `The stored ${sideOf(storedProp)} is malformed: ${reason}${echoed}, so its time zone cannot be carried ` +
    `over to the new value. Pass both start and end with no Z or offset and with timeZone, ` +
    `or both as date-only values.`
  );
}

/** A property's name, upper-cased, read off its unfolded line; undefined for a line that is none. */
function propertyName(text: string): string | undefined {
  return /^([A-Za-z0-9-]+)[;:]/.exec(text)?.[1].toUpperCase();
}

interface ICalProperty {
  /** Upper-cased; '' for a line that is not blank but has no name `propertyName` can read. */
  name: string;
  /** The logical line: its physical lines unfolded, with no trailing CR. */
  text: string;
  /** Indices of its first and last physical line in the lines read. */
  first: number;
  last: number;
  /** The components it sits in, outermost first. */
  components: string[];
  /**
   * A property of the block itself, not of a component nested in it. A VALARM's DESCRIPTION,
   * ATTENDEE, DURATION or UID is the alarm's; read as the event's, an update writes the alarm's
   * recipient back as a real ATTENDEE. The block may open with its own BEGIN: line or be bare
   * properties.
   */
  own: boolean;
}

/**
 * Every property in a block's content lines, each read on its WHOLE LOGICAL LINE: the name is
 * matched after unfolding, so a name split across a fold (`ORGAN\r\n IZER:`) is found where the
 * server finds it, and an edit replaces every physical line the property spans. Every read and
 * edit in this file that finds a property by name goes through here. Component markers are
 * read on physical lines (see the line model above).
 */
export function icalProperties(lines: string[]): ICalProperty[] {
  const out: ICalProperty[] = [];
  const components: string[] = [];
  let base: number | undefined;
  for (let i = 0; i < lines.length; i++) {
    const marker = markerLine(lines[i]);
    if (marker === null) continue;
    const component = componentMarker(lines[i]);
    if (base === undefined && marker !== '') base = component?.begin ? 1 : 0;
    if (component?.begin) { components.push(component.name); continue; }
    if (component) { components.pop(); continue; }
    let last = i;
    // A lone CR before a fold is part of the value: only a line break and a space or tab fold.
    let text = lines[i];
    while (last + 1 < lines.length && isFoldedContinuation(lines[last + 1])) text += lines[++last].substring(1);
    text = text.replace(/\r$/, '');
    const name = propertyName(text) ?? '';
    if (text !== '') out.push({ name, text, first: i, last, components: [...components], own: components.length <= (base ?? 0) });
    i = last;
  }
  return out;
}

/** The block's properties named `key` (any case), at any depth. */
function propertiesNamed(block: string, key: string): ICalProperty[] {
  const name = key.toUpperCase();
  return icalProperties(icalContentLines(block).map(l => l.text)).filter(p => p.name === name);
}

/**
 * The first matching property's value in a VEVENT block, unfolded. Whole content lines only
 * (see the line-model comment above): this read decides which record a destroy resolves to.
 *
 * The property name matches in any case (RFC 5545 §3.1), as every write helper matches it, so a
 * read and the write it feeds agree on which line is the property.
 */
export function parseICalValue(vevent: string, key: string): string | undefined {
  const text = parseAllICalProperties(vevent, key)[0];
  const colonIdx = text === undefined ? -1 : findValueBoundary(text);
  // Not trimmed: whitespace inside a value is significant. Callers needing an exact match
  // (a UID equality check) trim at their own call site.
  return colonIdx === -1 ? undefined : text!.substring(colonIdx + 1);
}

/** Every occurrence of the block's own property `key` as its unfolded line (ATTENDEE, EXDATE and others repeat). */
export function parseAllICalProperties(vevent: string, key: string): string[] {
  return propertiesNamed(vevent, key).filter(p => p.own).map(p => p.text);
}

/**
 * Parse a raw ATTENDEE or ORGANIZER line into a Participant.
 */
export function parseAttendee(rawLine: string): Participant {
  const boundaryIdx = findValueBoundary(rawLine);
  const paramPart = boundaryIdx >= 0 ? rawLine.substring(0, boundaryIdx) : rawLine;
  const valuePart = boundaryIdx >= 0 ? rawLine.substring(boundaryIdx + 1) : '';

  const email = valuePart.replace(/^mailto:/i, '');

  const params: string[] = [];
  let current = '';
  let inQuote = false;
  const firstSemi = paramPart.indexOf(';');
  const paramStr = firstSemi >= 0 ? paramPart.substring(firstSemi + 1) : '';

  for (let i = 0; i < paramStr.length; i++) {
    const ch = paramStr[i];
    if (ch === '"') {
      inQuote = !inQuote;
      current += ch;
    } else if (ch === ';' && !inQuote) {
      if (current) params.push(current);
      current = '';
    } else {
      current += ch;
    }
  }
  if (current) params.push(current);

  const result: Participant = { email };
  let agentSeen = false;

  for (const param of params) {
    const eqIdx = param.indexOf('=');
    if (eqIdx === -1) continue;
    const pName = param.substring(0, eqIdx).toUpperCase();
    let pValue = param.substring(eqIdx + 1);
    if (pValue.startsWith('"') && pValue.endsWith('"')) {
      pValue = pValue.slice(1, -1);
    }

    switch (pName) {
      case 'CN':
        if (pValue) result.name = pValue;
        break;
      case 'PARTSTAT':
        result.status = pValue;
        break;
      case 'ROLE':
        result.role = pValue;
        break;
      case 'CUTYPE':
        result.cutype = pValue;
        break;
      case 'RSVP':
        result.rsvp = pValue.toUpperCase() === 'TRUE';
        break;
      case 'SCHEDULE-AGENT':
        // Only the first counts, as Cyrus reads it.
        if (!agentSeen && /^ATTENDEE/i.test(paramPart) && pValue.toUpperCase() !== 'SERVER') result.silent = true;
        agentSeen = true;
        break;
    }
  }

  return result;
}

/**
 * Format an iCalendar date/datetime string to ISO 8601.
 * Input formats: 20260320T083000, 20260320T083000Z, 20260324
 * Output: 2026-03-20T08:30:00, 2026-03-20T08:30:00Z, 2026-03-24
 */
export function formatICalDate(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  const cleaned = raw.replace(/\r/g, '');

  if (/^\d{8}$/.test(cleaned)) {
    return `${cleaned.slice(0, 4)}-${cleaned.slice(4, 6)}-${cleaned.slice(6, 8)}`;
  }

  const dtMatch = cleaned.match(/^(\d{4})(\d{2})(\d{2})T(\d{2})(\d{2})(\d{2})(Z?)$/);
  if (dtMatch) {
    const [, y, m, d, hh, mm, ss, z] = dtMatch;
    return `${y}-${m}-${d}T${hh}:${mm}:${ss}${z}`;
  }

  return cleaned;
}

/**
 * Convert an ISO 8601 datetime string to iCalendar UTC format.
 * Handles timezone offsets by converting to UTC via Date.
 * Preserves floating times (no offset, no Z) as-is.
 * e.g. "2026-04-07T18:45:00+10:00" → "20260407T084500Z"
 */
export function toICalUTC(isoString: string): string {
  // A plain Error on purpose: a broken internal contract, not caller-fixable input.
  if (/^\d{4}-\d{2}-\d{2}$/.test(isoString)) {
    throw new Error('date-only input must be handled by caller, not passed to toICalUTC');
  }
  if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}$/.test(isoString)) {
    return isoString.replace(/[-:]/g, '');
  }
  const d = new Date(isoString);
  // Caller-supplied and unscreened upstream, so it goes through the shared echo.
  if (isNaN(d.getTime())) throw new InvalidInputError(`Invalid date: "${echoCallerText(isoString)}"`);
  return d.toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');
}

export function detectLineEnding(data: string): string {
  return data.includes('\r\n') ? '\r\n' : '\n';
}

/** A component directly inside the first VEVENT, by the physical lines of its markers. */
interface VEventChild {
  name: string;
  start: number;
  end: number;
  /** It holds a component of its own. */
  nested: boolean;
}

/**
 * The first VEVENT's marker lines in a payload's physical lines, and the components directly
 * inside it, in order. The first of them is where a new property goes, since RFC 5545 puts
 * event properties before alarms.
 */
function firstVEventSpan(lines: string[]): { start: number; end: number; children: VEventChild[] } {
  const start = lines.findIndex(isVEventBegin);
  if (start === -1) throw new Error('The calendar data cannot be read: it holds no event.');
  const children: VEventChild[] = [];
  let open: VEventChild | undefined;
  let depth = 0;
  for (let i = start; i < lines.length; i++) {
    const marker = componentMarker(lines[i]);
    if (marker === null) continue;
    if (marker.begin) {
      depth++;
      if (depth === 2) open = { name: marker.name, start: i, end: i, nested: false };
      else if (open) open.nested = true;
    } else {
      depth--;
      if (depth === 1 && open) {
        open.end = i;
        children.push(open);
        open = undefined;
      }
      if (depth === 0) return { start, end: i, children };
    }
  }
  const title = calendarTitleOf(lines.slice(start).join('\n')) || 'Untitled';
  throw new Error(`The calendar data of "${echoCallerText(title)}" cannot be read: an event in it, or a part of one such as a reminder, is never closed.`);
}

/** `firstVEventSpan` for a write, which first refuses a marker hidden behind a fold: a physical-line splice cannot place it. */
function firstVEventBounds(lines: string[]): { start: number; end: number; firstNested: number } {
  refuseFoldedComponentMarkers(lines);
  const { start, end, children } = firstVEventSpan(lines);
  return { start, end, firstNested: children[0]?.start ?? -1 };
}

/** The first VEVENT's own properties named `key`, with physical line indices into `lines`. */
function firstVEventProperties(lines: string[], key: string) {
  const bounds = firstVEventBounds(lines);
  const name = key.toUpperCase();
  const properties = icalProperties(lines.slice(bounds.start, bounds.end + 1))
    .filter(p => p.own && p.name === name)
    .map(p => ({ ...p, first: p.first + bounds.start, last: p.last + bounds.start }));
  return { bounds, properties };
}

/**
 * Replace or insert an iCal property within the first VEVENT block, never inside a nested
 * component (VALARM etc.). The whole logical line is replaced, continuations included.
 * @param newLine Pre-folded replacement line, or null to remove the property.
 */
export function replaceICalProperty(icalData: string, key: string, newLine: string | null): string {
  if (!icalData) throw new Error('replaceICalProperty: empty input');
  const lineEnding = detectLineEnding(icalData);
  const lines = icalData.split(/\r?\n/);
  const { bounds, properties: [found] } = firstVEventProperties(lines, key);
  const newLines = newLine === null ? [] : newLine.split(/\r?\n/);
  if (found) lines.splice(found.first, found.last - found.first + 1, ...newLines);
  else lines.splice(bounds.firstNested !== -1 ? bounds.firstNested : bounds.end, 0, ...newLines);
  return lines.join(lineEnding);
}

/** Remove ALL occurrences of a property within the first VEVENT block, never inside a nested component. */
export function removeAllICalProperties(icalData: string, key: string): string {
  if (!icalData) throw new Error('removeAllICalProperties: empty input');
  const lineEnding = detectLineEnding(icalData);
  const lines = icalData.split(/\r?\n/);
  const { properties } = firstVEventProperties(lines, key);
  for (const p of [...properties].reverse()) lines.splice(p.first, p.last - p.first + 1);
  return lines.join(lineEnding);
}

// ---- answering an invitation (#198) ----

/** A VEVENT-level property as stored: its unfolded text, and the span of its physical lines. */
interface StoredProperty {
  text: string;
  start: number;
  end: number;
  /** The ending after the property's first physical line, which a refold reuses. */
  ending: string;
}

/**
 * Every property of the given name directly inside a VEVENT, never inside its VALARM (there an
 * ATTENDEE is the alarm's recipient), with the offsets of the physical lines it spans. The name
 * is matched on the unfolded line, so a fold inside it hides nothing. Assumes a layout
 * `walkICalComponents` accepts.
 */
function veventProperties(data: string, name: string): StoredProperty[] {
  const lines = icalContentLines(data);
  const key = name.toUpperCase();
  return icalProperties(lines.map(l => l.text))
    .filter(p => p.name === key && p.components[p.components.length - 1] === 'VEVENT')
    .map(p => {
      const after = lines[p.first].end;
      return {
        text: p.text,
        start: lines[p.first].start,
        end: lines[p.last].end,
        ending: data[after] === '\n' ? '\n' : detectLineEnding(data),
      };
    });
}

const paramName = (param: string) => param.split('=', 1)[0].trim().toUpperCase();

function paramValue(param: string): string {
  const value = param.slice(param.indexOf('=') + 1);
  return value.length >= 2 && value.startsWith('"') && value.endsWith('"') ? value.slice(1, -1) : value;
}

const hasMailto = (value: string) => /^mailto:/i.test(value);

/**
 * A calendar address as upstream Cyrus compares it (derived from upstream Cyrus), as a byte
 * string (one char per byte): `mailto:` stripped only at offset 0, never trimmed, then
 * percent-decoded byte by byte as libxml2's `xmlURIUnescapeString` does (each valid `%XX` becomes
 * its byte, `%00` included, and anything else is copied as written), then cut at the first NUL,
 * where Cyrus's C string compare stops. A look-alike or a stray space is therefore not this
 * account's address, as Cyrus would not schedule for it.
 */
function calendarAddress(value: string): string {
  const raw = Buffer.from(hasMailto(value) ? value.slice('mailto:'.length) : value, 'utf8');
  const hex = (byte: number) => /[0-9A-Fa-f]/.test(String.fromCharCode(byte));
  const bytes: number[] = [];
  for (let i = 0; i < raw.length; i++) {
    if (raw[i] === 0x25 && i + 2 < raw.length && hex(raw[i + 1]) && hex(raw[i + 2])) {
      bytes.push(parseInt(String.fromCharCode(raw[i + 1], raw[i + 2]), 16));
      i += 2;
    } else {
      bytes.push(raw[i]);
    }
  }
  const nul = bytes.indexOf(0);
  return Buffer.from(nul === -1 ? bytes : bytes.slice(0, nul)).toString('latin1');
}

/** A `calendarAddress` byte string as text, for a result. */
const addressText = (bytes: string) => Buffer.from(bytes, 'latin1').toString('utf8');

/** ASCII A-Z case folding only, as Cyrus's strcasecmp: Unicode lowercasing maps the Kelvin sign to k. */
const asciiLower = (s: string) => s.replace(/[A-Z]/g, c => String.fromCharCode(c.charCodeAt(0) + 32));

const calendarAddressKey = (value: string) => asciiLower(calendarAddress(value));

/**
 * The address an ORGANIZER value names, or undefined where it names none: an empty value,
 * `mailto:` alone, another kind of URI, or an address without text on both sides of an `@`.
 * Cyrus counts the first two as no organizer; refusing the others, which no reply could reach,
 * is stricter than Cyrus.
 */
function organizerAddress(value: string): string | undefined {
  if (!hasMailto(value) && value.includes(':')) return undefined;
  const address = calendarAddress(value);
  const at = address.lastIndexOf('@');
  return at > 0 && at < address.length - 1 ? address : undefined;
}

function nonServerAgent(params: string[]): string | undefined {
  return params.filter(p => paramName(p) === 'SCHEDULE-AGENT').map(paramValue)
    .find(value => asciiLower(value) !== 'server');
}

interface OwnAttendeeLine extends StoredProperty {
  head: string[];
  value: string;
  address: string;
}

function ownAttendeeLines(icalData: string, isOwn: (address: string) => boolean): OwnAttendeeLine[] {
  return veventProperties(icalData, 'ATTENDEE').flatMap((property) => {
    const split = splitPropertyLine(property.text);
    const address = split && calendarAddressKey(split.value);
    return split && address && isOwn(address) ? [{ ...property, ...split, address }] : [];
  });
}

/** Whether a line's first PARTSTAT, the one Cyrus reads, is `partstat`. */
const carriesPartstat = (line: OwnAttendeeLine, partstat: string) =>
  asciiLower(paramValue(line.head.slice(1).find(p => paramName(p) === 'PARTSTAT') ?? 'PARTSTAT=NEEDS-ACTION')) === asciiLower(partstat);

/** A property line's head with `values` set, each in place of its parameter or after the last. */
const withParams = (head: string[], values: Record<string, string>): string[] => Object.entries(values).reduce(([property, ...params], [name, value]) => (
  params.some(p => paramName(p) === name)
    ? [property, ...params.map(p => (paramName(p) === name ? `${p.split('=', 1)[0]}=${value}` : p))]
    : [property, ...params, `${name}=${value}`]), head);

/**
 * Set PARTSTAT on every VEVENT-level ATTENDEE line whose address `isOwn` accepts (addresses are
 * passed as `calendarAddressKey` makes them). An address is judged by its FIRST line, the one
 * Cyrus reads: when that line already carries the answer, none of its lines is touched, since
 * rewriting a later one would mail nobody. Only the rewritten lines' spans are replaced, each
 * refolded with its own line ending, so every other byte is as stored: an attendee may change
 * only its own PARTSTAT. `answered` holds each address rewritten. `beside` holds parameters set on
 * the line with the answer, as the web app does on a repeating invitation.
 */
export function setAttendeePartstat(
  icalData: string,
  isOwn: (address: string) => boolean,
  partstat: string,
  beside: Record<string, string> = {},
): { data: string; answered: string[] } {
  const lines = ownAttendeeLines(icalData, isOwn);
  const settled = new Set(lines.filter((line, i) =>
    lines.findIndex(l => l.address === line.address) === i && carriesPartstat(line, partstat)).map(l => l.address));
  const answered: string[] = [];
  let data = '';
  let at = 0;
  for (const line of lines) {
    if (settled.has(line.address) || carriesPartstat(line, partstat)) continue;
    const head = withParams(line.head, { PARTSTAT: partstat, ...beside });
    data += icalData.slice(at, line.start) + foldICalLine(`${head.join(';')}:${line.value}`, line.ending);
    at = line.end;
    if (!answered.includes(line.address)) answered.push(line.address);
  }
  return { data: data + icalData.slice(at), answered };
}

/**
 * Insert a property line into the first VEVENT block, before any sub-components
 * (VALARM etc.) per RFC 5545 ABNF (eventprop before alarmc).
 * Falls back to before END:VEVENT if no sub-components exist.
 */
export function insertBeforeEndVEvent(icalData: string, newLine: string): string {
  const lineEnding = detectLineEnding(icalData);
  const lines = icalData.split(/\r?\n/);
  const bounds = firstVEventBounds(lines);
  lines.splice(bounds.firstNested !== -1 ? bounds.firstNested : bounds.end, 0, ...newLine.split(/\r?\n/));
  return lines.join(lineEnding);
}

interface AlarmBlock {
  /** Physical line indexes of BEGIN:VALARM and END:VALARM. */
  start: number;
  end: number;
  /** The alarm's own properties, unfolded. */
  lines: string[];
  /** The alarm holds a component of its own. */
  nested: boolean;
}

/**
 * The VALARM blocks directly inside the first VEVENT of `lines` (physical lines), and the index
 * of that VEVENT's END line. Callers that splice run `refuseFoldedComponentMarkers` first.
 */
function scanAlarmBlocks(lines: string[]): { blocks: AlarmBlock[]; veventEnd: number } {
  const { end, children } = firstVEventSpan(lines);
  const blocks = children.filter(c => c.name === 'VALARM').map(c => ({
    start: c.start,
    end: c.end,
    lines: icalProperties(lines.slice(c.start, c.end + 1)).filter(p => p.own).map(p => p.text),
    nested: c.nested,
  }));
  return { blocks, veventEnd: end };
}

// TRUE on `X-JMAP-USEDEFAULTALERTS`: the server supplies the calendar's default reminders on
// every read (docs/fastmail-action-availability.md).
const DEFAULT_REMINDERS_FLAG = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE';
const OWN_REMINDERS_FLAG = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:FALSE';

// Sent with every update of a stored series. Without it a changed alarm on one block makes the
// server end the defaults on all of them (measured, docs/fastmail-action-availability.md), so
// `patchBlockReminders` and `patchSeriesReminders` end them on the changed block instead.
const KEEP_DEFAULT_REMINDERS = { 'X-Cyrus-rewrite-usedefaultalerts': 'F' };

function followsDefaultReminders(vevent: string): boolean {
  return parseICalValue(vevent, 'X-JMAP-USEDEFAULTALERTS')?.trim().toUpperCase() === 'TRUE';
}

/**
 * Whether a block is an edited occurrence of an all-day series that the web app stores as a clock
 * with no zone, marked to be shown without it (measured, docs/fastmail-action-availability.md,
 * "Editing a whole series"). It is all-day on the date of that clock. A date in its RECURRENCE-ID
 * is what says the series is all-day.
 */
function isDayStoredAsClock(block: string): boolean {
  if (parseICalValue(block, 'SHOW-WITHOUT-TIME')?.trim().toUpperCase() !== 'TRUE') return false;
  const [start, named] = ['DTSTART', 'RECURRENCE-ID'].map(name => parseAllICalProperties(block, name)[0]);
  if (start === undefined || named === undefined || storedParamFault(start) !== undefined) return false;
  const d = describeDateProperty(start);
  return d.frame === 'floating' && /^\d{8}T\d{6}$/.test(d.value) && describeDateProperty(named).frame === 'date';
}

/**
 * An `isDayStoredAsClock` block with the date, and the length in days, it is read and rewritten
 * with; any other block as it is. A length stored in hours is the one day: the clock it would run
 * from is one nobody is shown.
 */
function withItsDates(block: string): string {
  if (!isDayStoredAsClock(block)) return block;
  const lengthMs = parseICalValue(block, 'DURATION')?.toUpperCase().includes('T') ? 0 : blockTimes(block)?.lengthMs ?? 0;
  const days = lengthMs > 0 && lengthMs % DAY_MS === 0 ? lengthMs / DAY_MS : 1;
  const dated = replaceICalProperty(block, 'DTSTART', `DTSTART;VALUE=DATE:${parseICalValue(block, 'DTSTART')!.trim().slice(0, 8)}`);
  return withLength(removeAllICalProperties(dated, 'SHOW-WITHOUT-TIME'), days * DAY_MS);
}

/** The seconds from midnight to the clock an `isDayStoredAsClock` block stores, which its reminders count from; 0 for any other block. */
function secondsIntoDay(block: string): number {
  if (!isDayStoredAsClock(block)) return 0;
  const clock = parseICalValue(block, 'DTSTART')!.trim();
  // A reminder is given in whole minutes.
  return Number(clock.slice(9, 11)) * 3600 + Number(clock.slice(11, 13)) * 60;
}

/** `block`, which now starts `by` seconds earlier in its day, with each reminder of its own at the moment it was. */
function remindersHeld(block: string, by: number): string {
  const lines = block.split(/\r?\n/);
  const { stored } = storedReminders(block, '');
  scanAlarmBlocks(lines).blocks.map((alarm, i) => ({ ...alarm, isDefault: stored[i].reminder.default })).reverse().forEach(({ start, end, isDefault }) => {
    // The server places the ones it supplies by itself.
    if (isDefault) return;
    const alarm = unfoldLines(lines.slice(start, end + 1)).map((line) => {
      const split = /^TRIGGER[;:]/i.test(line) ? splitPropertyLine(line) : undefined;
      if (!split || split.head.slice(1).some(p => paramName(p) === 'RELATED' && asciiLower(paramValue(p)) === 'end')) return line;
      const offset = parseDuration(split.value);
      return offset ? `${split.head.join(';')}:${formatDuration(movedOffset(offset, by))}` : line;
    });
    lines.splice(start, end - start + 1, ...alarm.flatMap(line => foldICalLine(line, '\n').split('\n')));
  });
  return lines.join(detectLineEnding(block));
}

// A reminder reads and writes in the all-day form exactly when the event is all-day (#200).
function startsOnADate(vevent: string): boolean {
  const start = parseAllICalProperties(vevent, 'DTSTART')[0];
  return start !== undefined && (describeDateProperty(start).frame === 'date' || isDayStoredAsClock(vevent));
}

function storedReminders(text: string, login: string): { stored: StoredReminder[]; followsDefaults: boolean; allDay: boolean; startsAt: number } {
  const vevent = extractVEvent(text) ?? '';
  const followsDefaults = followsDefaultReminders(vevent);
  const allDay = startsOnADate(vevent);
  const startsAt = secondsIntoDay(vevent);
  const { blocks } = scanAlarmBlocks(text.split(/\r?\n/));
  return { stored: blocks.map(b => classifyAlarm(b.lines, login, followsDefaults, b.nested, allDay, startsAt)), followsDefaults, allDay, startsAt };
}

/** The reminders a write adds and removes, as a read shows them, for the approval preview (#200). */
export interface ReminderChanges {
  added: CalendarReminder[];
  removed: CalendarReminder[];
  /** A series becoming all-day or timed goes on the calendar's default reminders for that kind of event (#146). */
  defaultsFor?: KindSwitch['to'];
  /** How many edited occurrences of one made all-day are stored with a time, to which the server gives its timed defaults (read from the Cyrus source). */
  keptTimed?: number;
  /** How many edited occurrences keep reminders of their own, being left as stored. */
  keptOwn?: number;
}

/** What a `reminders` write did, for the response (#200). */
export interface ReminderOutcome {
  /** The removed alarms, raw as stored: the only copy of what the write took away. */
  removed: string[];
  /** What `of` names followed its calendar's defaults until this write changed its reminders. */
  leftDefaults: boolean;
  /** Stored reminders this server cannot write, kept beside a removal. */
  unsupportedKept: number;
  /** What was changed, where the event repeats. */
  of?: 'occurrence' | 'series';
  /** Set where a series became all-day or timed (#146): the reminders that replaced, and the rest as in `ReminderChanges`. */
  replaced?: CalendarReminder[];
  defaultsFor?: KindSwitch['to'];
  keptTimed?: number;
  keptOwn?: number;
}

/**
 * Make the first VEVENT's reminders the `wanted` list (#200): stored alarms that stay keep
 * their bytes, the rest are removed (`planReminders` refuses that without `replace`), and new
 * ones go last in the VEVENT. A list equal to what is stored returns `data` untouched. The
 * `X-JMAP-USEDEFAULTALERTS` line is never edited: the server turns it off itself when an
 * update changes the alarms (measured, docs/fastmail-action-availability.md); for a series see
 * `patchBlockReminders`.
 */
export function applyReminders(
  data: string, wanted: ReturnType<typeof coerceReminders> & object, replace: boolean, login: string,
  lineEnding: string, newUid: (spec: WritableReminderSpec) => string = () => randomUUID(),
): { data: string; outcome?: ReminderOutcome; changes: ReminderChanges } {
  const lines = data.split(/\r?\n/);
  refuseFoldedComponentMarkers(lines);
  const { blocks, veventEnd } = scanAlarmBlocks(lines);
  const { stored, followsDefaults, allDay, startsAt } = storedReminders(data, login);
  assertReminderForms(wanted, allDay);
  const plan = planReminders(stored, wanted, replace);
  const changes = { added: plan.add.map(specReminder), removed: plan.remove.map(at => stored[at].reminder) };
  if (plan.add.length === 0 && plan.remove.length === 0) return { data, changes };
  if (plan.add.some(spec => spec.action === 'email')) validateOrganizerUsername(login, 'the address an email reminder goes to');

  const removed = plan.remove.map(at => lines.slice(blocks[at].start, blocks[at].end + 1).join(lineEnding));
  let insertAt = veventEnd;
  for (const at of [...plan.remove].reverse()) {
    const count = blocks[at].end - blocks[at].start + 1;
    lines.splice(blocks[at].start, count);
    insertAt -= count;
  }
  const added = plan.add.flatMap(spec => reminderLines(spec, login, newUid(spec), startsAt))
    .flatMap(line => foldICalLine(line, lineEnding).split(/\r?\n/));
  lines.splice(insertAt, 0, ...added);
  return {
    data: lines.join(lineEnding),
    outcome: { removed, leftDefaults: followsDefaults, unsupportedKept: removed.length > 0 ? plan.unsupportedKept : 0 },
    changes,
  };
}

/**
 * Remove orphaned VTIMEZONE blocks whose TZID has no remaining references
 * in the file (outside VTIMEZONE blocks themselves). With `before`, only those it references go.
 */
export function removeOrphanedVTimezones(icalData: string, before?: string): string {
  const lineEnding = detectLineEnding(icalData);
  const lines = icalData.split(/\r?\n/);

  const tzBlocks = extractVTimezoneBlocks(lines);
  if (tzBlocks.length === 0) return icalData;

  const referenced = referencedZones(lines, tzBlocks);
  const beforeLines = before?.split(/\r?\n/);
  const wasReferenced = beforeLines && referencedZones(beforeLines, extractVTimezoneBlocks(beforeLines));
  const orphaned = tzBlocks.filter(tz => tz.tzid !== '' && !referenced.has(tz.tzid) && (wasReferenced?.has(tz.tzid) ?? true));

  for (let i = orphaned.length - 1; i >= 0; i--) {
    lines.splice(orphaned[i].start, orphaned[i].end - orphaned[i].start + 1);
  }

  return lines.join(lineEnding);
}

/** The TZIDs named outside the time zone definitions. */
function referencedZones(lines: string[], tzBlocks: ReturnType<typeof extractVTimezoneBlocks>): Set<string> {
  const excludedLines = new Set<number>();
  for (const block of tzBlocks) {
    for (let i = block.start; i <= block.end; i++) excludedLines.add(i);
  }
  const nonTzLines = lines.filter((_, i) => !excludedLines.has(i));
  // Unfolded, so a reference split across a folded line isn't missed.
  const unfoldedNonTzLines = unfoldLines(nonTzLines);

  // A reference is decided by the same parser that reads a TZID everywhere else (#187). A
  // substring search would count a `;TZID=` inside a quoted parameter or a DESCRIPTION, and
  // match `Europe/Pari` as a prefix of `Europe/Paris`.
  const referenced = new Set<string>();
  for (const line of unfoldedNonTzLines) {
    const tzid = extractTzidParam(line);
    if (tzid !== undefined) referenced.add(tzid.replace(/^"|"$/g, ''));
  }
  return referenced;
}

/**
 * Remove exception VEVENT blocks whose RECURRENCE-ID matches one of the orphaned dates.
 * Operates on the full iCal string. Never touches the master VEVENT (no RECURRENCE-ID).
 *
 * NO PRODUCTION CALLER: a whole-series change drops edited occurrences through `withoutVEvents`.
 */
export function removeExceptionVEvents(icalData: string, orphanedRecurrenceIds: Date[]): string {
  if (orphanedRecurrenceIds.length === 0) return icalData;

  // Compared as ISO strings in a fixed UTC frame, so floating and UTC values are not
  // reinterpreted in the process's local zone.
  const orphanedDateStrings = orphanedRecurrenceIds.map(d => {
    return d.toISOString().replace(/\.\d{3}Z$/, 'Z');
  });
  return withoutVEvents(icalData, block => {
    // Trimmed because formatICalDate anchors its pattern.
    const recurrenceId = parseICalValue(block, 'RECURRENCE-ID')?.trim();
    if (!recurrenceId) return false; // master VEVENT — never remove
    const recIdFormatted = formatICalDate(recurrenceId);
    if (!recIdFormatted) return false;
    const recDate = parseICalDateAsUTC(recIdFormatted);
    const recDateStr = recDate.toISOString().replace(/\.\d{3}Z$/, 'Z');
    return orphanedDateStrings.includes(recDateStr);
  });
}

/** RFC 5545 §3.3.6: [+/-]P[nW | nDTnHnMnS]. The one pattern every DURATION parse in this file matches against. */
const ICAL_DURATION_RE = /^([+-])?P(?:(\d+)W)?(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?)?$/;

interface ParsedICalDuration {
  sign: 1 | -1;
  weeks: number;
  days: number;
  hours: number;
  minutes: number;
  seconds: number;
}

/**
 * Parse a DURATION value into its components, or undefined if malformed. Shared by
 * `parseICalDuration` and `resolveDurationEndMs` so the two agree on validity.
 */
function parseICalDurationComponents(duration: string): ParsedICalDuration | undefined {
  const m = duration.match(ICAL_DURATION_RE);
  if (!m) return undefined;

  const [, sign, weeks, days, hours, minutes, seconds] = m;

  // At least one component must be present (reject bare "P")
  if (!weeks && !days && !hours && !minutes && !seconds) return undefined;
  // If T is present in input, at least one time component must exist (reject "P1DT")
  if (duration.includes('T') && !hours && !minutes && !seconds) return undefined;

  return {
    sign: sign === '-' ? -1 : 1,
    weeks: parseInt(weeks || '0', 10),
    days: parseInt(days || '0', 10),
    hours: parseInt(hours || '0', 10),
    minutes: parseInt(minutes || '0', 10),
    seconds: parseInt(seconds || '0', 10),
  };
}

const WALL_CLOCK_ISO_RE = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}$/;

/** `ms`'s UTC components as `YYYY-MM-DDTHH:MM:SS`, the year four digits wide. */
export function formatWallClockIso(ms: number): string {
  const e = new Date(ms);
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${String(e.getUTCFullYear()).padStart(4, '0')}-${pad(e.getUTCMonth() + 1)}-${pad(e.getUTCDate())}T${pad(e.getUTCHours())}:${pad(e.getUTCMinutes())}:${pad(e.getUTCSeconds())}`;
}

/**
 * Whether a stored ISO value names a day its month does not have, or hour 24: a date parser
 * rolls either forward, so it is shown or refused as stored instead. Whatever follows the clock
 * (seconds' fraction, Z, offset) does not change that. A value not opening with a date is false.
 */
function rollsOver(iso: string): boolean {
  const m = /^(\d{4}-\d{2}-\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2}))?)?/.exec(iso);
  if (!m) return false;
  const clock = `${m[1]}T${m[2] ?? '00'}:${m[3] ?? '00'}:${m[4] ?? '00'}`;
  const ms = Date.parse(`${clock}Z`);
  return Number.isNaN(ms) || formatWallClockIso(ms) !== clock;
}

/**
 * THE DISPLAY RULE (#257), for every time a calendar tool shows: the instant as a plain
 * `YYYY-MM-DDTHH:MM:SS` on `zone`'s clock. A time in the second pass through an hour repeated
 * when daylight saving ends carries its offset, because a plain clock there reads as the first
 * pass. Where the local year falls outside 0001-9999, or that offset is not a whole minute (a
 * local-mean-time zone), the instant is given in UTC with `Z`. `zone` must be usable.
 */
function displayInstant(ms: number, zone: string): string {
  const whole = Math.floor(ms / 1000) * 1000;
  const utc = `${formatWallClockIso(whole)}Z`;
  const clock = plainClockIn(whole, zone);
  if (clock === 'out-of-range') return utc;
  if (clock !== 'second-pass') return clock;
  const offsetMs = zoneOffsetMsAt(whole, zone);
  const wall = formatWallClockIso(whole + offsetMs);
  if (offsetMs % 60_000 !== 0) return utc;
  const minutes = Math.abs(offsetMs) / 60_000;
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${wall}${offsetMs < 0 ? '-' : '+'}${pad(Math.floor(minutes / 60))}:${pad(minutes % 60)}`;
}

// What one stored side of an event is written in, as `presentCalendarEvent` shows it. `self` is
// a value that names its own instant (`Z`) or has no time (date-only), or one this file cannot
// read, which is shown as it came. `unresolvedInstant` is an instant whose stored zone ICU
// cannot resolve: the calendar server resolved it, so only the zone's clock is unknown.
type DisplayFrame =
  | { kind: 'self' }
  | { kind: 'configured' }
  | { kind: 'floating' }
  | { kind: 'zoned'; name: string; zone: string }
  | { kind: 'unresolved'; name: string }
  | { kind: 'unresolvedInstant'; name: string };

/** `onZone`: see `ParsedCalendarEvent.startOnZone`. */
function displayFrame(value: string, storedZone: string | null | undefined, configuredZone: string, onZone: boolean): DisplayFrame {
  const wallClock = WALL_CLOCK_ISO_RE.test(value);
  if (!wallClock && !(onZone && typeof storedZone === 'string' && !DATE_ONLY_EVENT_VALUE.test(value.trim()))) {
    return { kind: 'self' };
  }
  if (storedZone === null) return { kind: 'floating' };
  if (storedZone === undefined || zoneNamesEqual(storedZone, configuredZone)) return { kind: 'configured' };
  const zone = normalizeZoneForComparison(storedZone);
  if (isUsableTimezone(zone)) return { kind: 'zoned', name: storedZone, zone };
  return wallClock ? { kind: 'unresolved', name: storedZone } : { kind: 'unresolvedInstant', name: storedZone };
}

/** One side's shown value and, for a `zoned` frame, its clock in that zone. */
function displaySide(value: string, frame: DisplayFrame, configuredZone: string): { shown: string; native?: string } {
  if (frame.kind === 'floating' || frame.kind === 'unresolved' || rollsOver(value)) return { shown: value };
  if (frame.kind === 'self' && DATE_ONLY_EVENT_VALUE.test(value.trim())) return { shown: value };
  const ms = resolveCalendarInstantMs(value, frame.kind === 'zoned' ? frame.zone : configuredZone);
  if (Number.isNaN(ms)) return { shown: value };
  const shown = displayInstant(ms, configuredZone);
  return frame.kind === 'zoned' ? { shown, native: displayInstant(ms, frame.zone) } : { shown };
}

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
function windowBoundText(utcIso: string, zone: string): string {
  const ms = Date.parse(utcIso);
  if (Number.isNaN(ms)) return utcIso;
  const shown = displayInstant(ms, zone);
  return shown.endsWith('Z') ? utcIso : shown;
}

/**
 * The end a DURATION implies from `start`, in start's format, or undefined if malformed or
 * outside years 0001-9999, which have no iCalendar form.
 *
 * `tzid` is the start's zone. A wall-clock start in a zone ICU can resolve gets the RFC 5545
 * §3.3.6 split (`resolveDurationEndMs`) and its end is that zone's wall clock, or a `Z` value
 * where no wall clock names it. Every other start is plain arithmetic: exact for a UTC or
 * date-only start, and for a floating one or one whose TZID cannot be resolved (a vendor
 * name), on its wall clock with no transitions.
 */
export function parseICalDuration(duration: string, start: string, tzid?: string): string | undefined {
  const inYearRange = (ms: number) => {
    const year = new Date(ms).getUTCFullYear();
    return year >= 1 && year <= 9999;
  };

  if (tzid && WALL_CLOCK_ISO_RE.test(start) && isUsableTimezone(tzid)) {
    const endMs = resolveDurationEndMs(duration, start, tzid);
    // NaN is a nominal end the resolver cannot read: one outside years 0000-9999.
    if (endMs === undefined || Number.isNaN(endMs)) return undefined;
    // An exact part can push the end past Date's range, where `zoneOffsetMsAt` throws.
    if (Number.isNaN(new Date(endMs).getTime())) return undefined;
    const wallMs = endMs + zoneOffsetMsAt(endMs, tzid);
    if (!inYearRange(wallMs)) return undefined;
    const wallIso = formatWallClockIso(wallMs);
    // A repeated wall clock reads back as its first occurrence, so the second has no wall
    // clock in this zone and is given in UTC.
    if (resolveCalendarInstantMs(wallIso, tzid) === endMs) return wallIso;
    return inYearRange(endMs) ? new Date(endMs).toISOString().replace(/\.\d{3}Z$/, 'Z') : undefined;
  }

  const parsed = parseICalDurationComponents(duration);
  if (!parsed) return undefined;
  const { sign, weeks, days, hours, minutes, seconds } = parsed;

  const ms = (weeks * 7 * 86400000) + (days * 86400000) + (hours * 3600000) + (minutes * 60000) + (seconds * 1000);

  const startDate = new Date(start);
  if (isNaN(startDate.getTime())) return undefined;

  const endMs = startDate.getTime() + sign * ms;
  const endDate = new Date(endMs);

  if (/^\d{4}-\d{2}-\d{2}$/.test(start)) {
    return inYearRange(endMs) ? endDate.toISOString().slice(0, 10) : undefined;
  }

  // `new Date()` reads a floating time as process-local, so do the arithmetic in UTC by hand.
  if (WALL_CLOCK_ISO_RE.test(start)) {
    const [datePart, timePart] = start.split('T');
    const [y, mo, d] = datePart.split('-').map(Number);
    const [h, mi, s] = timePart.split(':').map(Number);
    const wallMs = utcMsFromComponents(y, mo, d, h, mi, s) + sign * ms;
    return inYearRange(wallMs) ? formatWallClockIso(wallMs) : undefined;
  }

  // Without a designator `new Date()` reads the start in the process's zone.
  if (!/(Z|[+-]\d{2}:?\d{2})$/.test(start)) return undefined;
  return inYearRange(endMs) ? endDate.toISOString().replace(/\.\d{3}Z$/, 'Z') : undefined;
}

/**
 * The end instant of a DURATION from a wall-clock `startIso` in `tzid`; undefined if the
 * DURATION is malformed, NaN if the nominal end cannot be resolved. RFC 5545 §3.3.6 makes
 * weeks/days nominal (same wall clock N days later) and hours/minutes/seconds exact elapsed
 * time, so the day shift is resolved to an instant FIRST and the time part added as
 * milliseconds: across a spring-forward, `PT6H` from 23:00 ends at 06:00, not 05:00.
 */
function resolveDurationEndMs(durationValue: string, startIso: string, tzid: string): number | undefined {
  const parsed = parseICalDurationComponents(durationValue);
  if (!parsed) return undefined;
  const { sign, weeks, days, hours, minutes, seconds } = parsed;

  const nominalDays = sign * ((weeks * 7) + days);

  const [datePart, timePart] = startIso.split('T');
  const [y, mo, d] = datePart.split('-').map(Number);
  // `Date.UTC` maps a two-digit year to 19xx, so build a Gregorian cycle away and shift back,
  // as `nextDateOnly` does.
  const shifted = new Date(Date.UTC(y + GREGORIAN_CYCLE_YEARS, mo - 1, d));
  shifted.setUTCDate(shifted.getUTCDate() + nominalDays);
  const year = shifted.getUTCFullYear() - GREGORIAN_CYCLE_YEARS;
  const pad = (n: number) => String(n).padStart(2, '0');
  const nominalIso = `${String(year).padStart(4, '0')}-${pad(shifted.getUTCMonth() + 1)}-${pad(shifted.getUTCDate())}T${timePart}`;

  const nominalMs = resolveCalendarInstantMs(nominalIso, tzid);

  const exactMs = sign * ((hours * 3600000) + (minutes * 60000) + (seconds * 1000));
  return nominalMs + exactMs;
}

/** Every VEVENT block in an iCalendar payload, in the order the server serialised them. */
function extractAllVEvents(data: string): string[] {
  return extractVEventBlocks(data);
}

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

function hasRecurrenceId(block: string): boolean {
  return hasICalProperty(block, 'RECURRENCE-ID');
}

/**
 * `hasICalProperty` over the block's own lines only (`ICalProperty.own`): a property inside a
 * nested VALARM is the alarm's.
 */
function hasOwnICalProperty(block: string, key: string): boolean {
  return propertiesNamed(block, key).some(p => p.own);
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
function readsAsRecurringSeries(icalData: string): boolean {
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

// Comparison-only; the stored spelling is what gets emitted. Strips the one leading '/' RFC 5545
// §3.2.19 allows, as libical does; a vendor-prefixed TZID still compares unequal, the safe
// direction. Then canonicalises through `canonicalZoneName` (#157), so an alias such as 'NZ'
// equals the 'Pacific/Auckland' this server writes and a round trip is not falsely rejected
// as a two-zone event (#139). A name ICU cannot resolve is compared as the stripped string.
function normalizeZoneForComparison(name: string): string {
  const trimmed = name.trim();
  const stripped = trimmed.startsWith('/') ? trimmed.slice(1) : trimmed;
  return canonicalZoneName(stripped);
}

// Normalised as above, then case-insensitive, and no looser: an extra emitted field is the
// safe direction, calling two different zones the same is not.
function zoneNamesEqual(a: string, b: string): boolean {
  return normalizeZoneForComparison(a).toLowerCase() === normalizeZoneForComparison(b).toLowerCase();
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

/**
 * `recurrenceDates` as a read shows it (#257): every value of every RDATE line, each read in
 * its own line's frame and shown by the display rule like `start`. A date, a floating clock and
 * a value in a zone ICU cannot resolve keep their clock; of a PERIOD, each date-time end is
 * shown so and a duration is kept. A value this file cannot read is kept as stored.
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

const RULE_WEEKDAYS: Record<string, string> = {
  SU: 'sunday', MO: 'monday', TU: 'tuesday', WE: 'wednesday', TH: 'thursday', FR: 'friday', SA: 'saturday',
};
const RULE_MONTHS = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];
const RULE_FREQUENCIES = new Set(['SECONDLY', 'MINUTELY', 'HOURLY', 'DAILY', 'WEEKLY', 'MONTHLY', 'YEARLY']);

function ruleOrdinal(n: number): string {
  const tens = n % 100;
  const suffix = tens >= 11 && tens <= 13 ? 'th' : ({ 1: 'st', 2: 'nd', 3: 'rd' } as Record<number, string>)[n % 10] ?? 'th';
  return `${n}${suffix}`;
}

/** A comma list of integers in `min..max`, each signed only when `signed`; undefined for any bad item. */
function ruleNumbers(value: string, min: number, max: number, signed: boolean): number[] | undefined {
  const out: number[] = [];
  for (const item of value.split(',')) {
    const m = /^([+-]?)(\d{1,3})$/.exec(item);
    if (!m || (m[1] !== '' && !signed)) return undefined;
    const n = Number(m[2]);
    if (n < min || n > max) return undefined;
    out.push(m[1] === '-' ? -n : n);
  }
  return out;
}

/**
 * An RRULE value as a read shows it (`CalendarRecurrenceRule`). Undefined for any rule this
 * cannot carry whole (a part RFC 5545 and RFC 7529 do not define, a bad value, a repeated part,
 * no FREQ, or both COUNT and UNTIL), which the read returns as stored instead.
 *
 * On an all-day series the date an UNTIL is written with is the last day, whatever time follows
 * it: the web app stores midnight UTC, which on the configured clock can be the day before.
 */
export function parseRecurrenceRule(text: string, configuredZone: string, frame: DateFrame): CalendarRecurrenceRule | undefined {
  const parts = new Map<string, string>();
  for (const part of text.split(';')) {
    // A part with no `=` has an empty value, which no part accepts; an empty name is unknown.
    const eq = part.indexOf('=');
    const name = (eq === -1 ? part : part.slice(0, eq)).toUpperCase();
    const value = eq === -1 ? '' : part.slice(eq + 1);
    if (parts.has(name)) return undefined;
    parts.set(name, value);
  }
  const frequency = parts.get('FREQ')?.toUpperCase() ?? '';
  if (!RULE_FREQUENCIES.has(frequency)) return undefined;
  if (parts.has('COUNT') && parts.has('UNTIL')) return undefined;

  const rule: CalendarRecurrenceRule = { frequency: frequency.toLowerCase() };
  const fields: Array<() => boolean> = [];
  const read = (name: string, apply: (value: string) => boolean) => {
    const value = parts.get(name);
    if (value !== undefined) fields.push(() => apply(value));
  };
  const positive = (value: string) => (/^\d{1,9}$/.test(value) && Number(value) >= 1 ? Number(value) : undefined);
  const list = (key: keyof CalendarRecurrenceRule, min: number, max: number, signed: boolean) => (value: string) => {
    const numbers = ruleNumbers(value, min, max, signed);
    if (numbers) (rule as unknown as Record<string, unknown>)[key] = numbers;
    return numbers !== undefined;
  };

  read('INTERVAL', (value) => {
    const n = positive(value);
    if (n !== undefined && n !== 1) rule.interval = n;
    return n !== undefined;
  });
  read('BYDAY', (value) => {
    const days: string[] = [];
    for (const item of value.split(',')) {
      const m = /^([+-]?)(\d{1,2})?(SU|MO|TU|WE|TH|FR|SA)$/i.exec(item);
      if (!m) return false;
      const day = RULE_WEEKDAYS[m[3].toUpperCase()];
      if (m[2] === undefined) {
        if (m[1] !== '') return false;
        days.push(day);
        continue;
      }
      const n = Number(m[2]);
      if (n < 1 || n > 53) return false;
      days.push(m[1] === '-' ? `${n === 1 ? 'last' : `${ruleOrdinal(n)}-last`} ${day}` : `${ruleOrdinal(n)} ${day}`);
    }
    rule.byDay = days;
    return true;
  });
  read('BYMONTH', (value) => {
    // Another calendar (RFC 7529) has its own months, up to 13, which a Gregorian name would misname.
    const gregorian = (parts.get('RSCALE') ?? 'GREGORIAN').toUpperCase() === 'GREGORIAN';
    const months: string[] = [];
    for (const item of value.split(',')) {
      const m = /^(\d{1,2})(L?)$/i.exec(item);
      const n = Number(m?.[1]);
      if (!m || n < 1 || n > (gregorian ? 12 : 13)) return false;
      months.push(`${gregorian ? RULE_MONTHS[n - 1] : String(n)}${m[2] ? ' (leap)' : ''}`);
    }
    rule.byMonth = months;
    return true;
  });
  read('BYMONTHDAY', list('byMonthDay', 1, 31, true));
  read('BYYEARDAY', list('byYearDay', 1, 366, true));
  read('BYWEEKNO', list('byWeekNo', 1, 53, true));
  read('BYHOUR', list('byHour', 0, 23, false));
  read('BYMINUTE', list('byMinute', 0, 59, false));
  read('BYSECOND', list('bySecond', 0, 60, false));
  read('BYSETPOS', list('bySetPosition', 1, 366, true));
  read('COUNT', (value) => {
    const n = positive(value);
    if (n !== undefined) rule.count = n;
    return n !== undefined;
  });
  read('UNTIL', (value) => {
    if (!/^\d{8}(T\d{6}Z?)?$/i.test(value)) return false;
    const iso = formatICalDate(value.toUpperCase());
    if (iso === undefined || rollsOver(iso) || Number.isNaN(Date.parse(iso.endsWith('Z') || iso.length === 10 ? iso : `${iso}Z`))) return false;
    // A floating series' end is a moment on its own clock, which is stored with a Z all the same (measured, #146).
    rule.until = frame === 'date' ? iso.slice(0, 10) : frame === 'floating' ? iso.replace(/Z$/, '') : iso.endsWith('Z') ? displayInstant(Date.parse(iso), configuredZone) : iso;
    return true;
  });
  read('WKST', (value) => {
    const day = RULE_WEEKDAYS[value.toUpperCase()];
    if (day !== undefined && day !== 'monday') rule.firstDayOfWeek = day;
    return day !== undefined;
  });
  read('RSCALE', (value) => {
    if (!/^[A-Za-z0-9-]+$/.test(value)) return false;
    rule.rscale = value.toLowerCase();
    return true;
  });
  read('SKIP', (value) => {
    if (!/^(OMIT|BACKWARD|FORWARD)$/i.test(value)) return false;
    rule.skip = value.toLowerCase();
    return true;
  });

  const known = new Set(['FREQ', 'INTERVAL', 'BYDAY', 'BYMONTH', 'BYMONTHDAY', 'BYYEARDAY', 'BYWEEKNO', 'BYHOUR', 'BYMINUTE',
    'BYSECOND', 'BYSETPOS', 'COUNT', 'UNTIL', 'WKST', 'RSCALE', 'SKIP']);
  if ([...parts.keys()].some(name => !known.has(name))) return undefined;
  return fields.every(apply => apply()) ? rule : undefined;
}

/**
 * The `recurrenceRule` parameter as an object, or undefined when it was not passed: a blank string
 * is not a rule, as for `reminders`. A null part reads as left out. Spellings are settled here and
 * the values are otherwise not checked: `recurrenceRuleLine` does that, against the start.
 */
export function coerceRecurrenceRule(value: unknown): CalendarRecurrenceRule | undefined {
  if (value === undefined || value === null) return undefined;
  const shapeError = () => new InvalidInputError('recurrenceRule must be an object such as {"frequency": "weekly", "byDay": ["monday"], "count": 10}.');
  let raw: unknown = value;
  if (typeof value === 'string') {
    if (!value.trim()) return undefined;
    try { raw = JSON.parse(value); } catch { throw shapeError(); }
  }
  if (typeof raw !== 'object' || raw === null || Array.isArray(raw)) throw shapeError();

  const rule: Record<string, unknown> = Object.fromEntries(Object.entries(raw).filter(([, part]) => part !== null));
  if (typeof rule.frequency === 'string') rule.frequency = rule.frequency.trim().toLowerCase();
  if (rule.until !== undefined) rule.until = coerceRuleUntil(rule.until);
  for (const part of ['interval', 'count']) {
    const text = rule[part];
    if (typeof text === 'string' && /^\d+$/.test(text.trim())) rule[part] = Number(text);
  }
  rule.byDay = coerceStringArrayStrict(rule.byDay, 'recurrenceRule.byDay')?.map(day => day.toLowerCase());
  return rule as unknown as CalendarRecurrenceRule;
}

/** `until` in the spellings `start` takes, as a date, a plain clock or a `Z` instant. */
function coerceRuleUntil(value: unknown): string {
  try {
    return formatICalDate(validateAndFormatICalDate(value as string, 'recurrenceRule.until'))!;
  } catch (err) {
    throw new InvalidInputError(`${(err as Error).message}. Pass a date (2027-06-30) or a time spelled 2027-06-30T09:00:00, 2027-06-30T09:00:00Z or 2027-06-30T09:00:00+10:00.`);
  }
}

// The largest interval `parseRecurrenceRule` reads back.
const MAX_RULE_INTERVAL = 999_999_999;
const WRITABLE_RULE_PARTS = new Set(['frequency', 'interval', 'byDay', 'count', 'until']);

/**
 * The RRULE line, unfolded, for a rule a caller passed on a series starting at `at`, as the Fastmail
 * web app writes the same choice (docs/fastmail-action-availability.md, "Authoring the rest of the
 * repeat menu"). `at.untilZone` is the zone a plain clock in `until` is read in, the one a read
 * shows it on. Throws an `InvalidInputError` naming the part for a rule the app's menu cannot make,
 * and `SeriesTooLongError` for one that ends more than a time zone definition's span away, though
 * an all-day or floating series needs no definition (#146).
 */
export function recurrenceRuleLine(rule: CalendarRecurrenceRule, at: SeriesStart): string {
  const fault = menuRuleProblem(rule, at);
  if (fault && fault.part !== 'start' && !WRITABLE_RULE_PARTS.has(fault.part)) {
    throw new InvalidInputError(`recurrenceRule "${describeUntrusted(fault.part)}" is not supported. A new series takes frequency, interval, byDay, and count or until.`);
  }
  if (fault) {
    // The weekday is the one in the series' zone, where the date can differ from the one a read shows.
    const clock = fault.part === 'byDay' && at.zone !== undefined && /\bthe start\b/.test(fault.problem)
      ? `, a ${Object.values(RULE_WEEKDAYS)[new Date(at.start.slice(0, 10)).getUTCDay()]} on the clock of "${describeUntrustedAt(at.zone, ZONE_ECHO_LIMIT)}"` : '';
    throw new InvalidInputError(`${fault.part === 'start' ? 'start' : `recurrenceRule.${fault.part}`} ${fault.problem}${clock}.`);
  }
  const { frequency, interval = 1, byDay, count, until } = rule;
  if (interval > MAX_RULE_INTERVAL) throw new InvalidInputError(`recurrenceRule.interval must be at most ${MAX_RULE_INTERVAL}.`);

  const last = lastOccurrence(rule, at);
  const dayMs = (iso: string) => Date.parse(iso.slice(0, 10));
  const longestMs = dayMs(at.start) + MAX_VTIMEZONE_SPAN_DAYS * 24 * 60 * 60 * 1000;
  if (last.kind === 'limit' || (last.kind === 'last' && dayMs(last.start) > longestMs)) {
    throw new SeriesTooLongError(longestMs >= MAX_SPAN_END_MS ? 'year' : 'span');
  }

  const parts = [`FREQ=${frequency.toUpperCase()}`];
  if (interval > 1) parts.push(`INTERVAL=${interval}`);
  // The one day a weekly rule always holds is the start's own, which the app leaves to the start.
  if (byDay && (frequency === 'monthly' || new Set(byDay).size > 1)) parts.push(`BYDAY=${byDayValue(byDay)}`);
  if (count !== undefined) parts.push(`COUNT=${count}`);
  if (until !== undefined) parts.push(`UNTIL=${ruleUntilValue(until, at)}`);
  return `RRULE:${parts.join(';')}`;
}

/** BYDAY's value for a menu rule's `byDay`: weekdays in the order of the week, or the one ordinal weekday of a monthly rule. */
function byDayValue(byDay: string[]): string {
  const codeOf = (day: string) => Object.keys(RULE_WEEKDAYS).find(code => RULE_WEEKDAYS[code] === day)!;
  const [ordinal, day] = byDay[0].split(' ');
  if (day !== undefined) return `${ordinal === 'last' ? -1 : ordinal[0]}${codeOf(day)}`;
  return ['monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday'].filter(name => byDay.includes(name)).map(codeOf).join(',');
}

const REPEAT_UNIT: Record<string, string> = { daily: 'days', weekly: 'weeks', monthly: 'months', yearly: 'years' };

/** How often a menu rule repeats and on which days, in words that follow "repeats"; its end is not part of it. */
export function ruleInWords({ frequency, interval = 1, byDay }: CalendarRecurrenceRule): string {
  const every = interval === 1 ? frequency : `every ${interval} ${REPEAT_UNIT[frequency]}`;
  const days = [...new Set(byDay)].map(day => day.replace(/[a-z]+$/, name => name[0].toUpperCase() + name.slice(1)));
  const listed = days.length > 1 ? `${days.slice(0, -1).join(', ')} and ${days.at(-1)}` : days[0];
  return `${every}${listed === undefined ? '' : ` on ${frequency === 'monthly' ? 'the ' : ''}${listed}`}`;
}

/** UNTIL's value for an `until` that `menuRuleProblem` has accepted for this start. */
function ruleUntilValue(until: string, at: SeriesStart): string {
  const compact = (iso: string) => iso.replace(/[-:]/g, '');
  if (DATE_ONLY_EVENT_VALUE.test(at.start)) return `${compact(until)}T000000Z`;
  const wholeDay = DATE_ONLY_EVENT_VALUE.test(until);
  // A floating series ends on its own clock, written with a Z as the web app writes it.
  if (at.zone === undefined) return `${compact(until)}${wholeDay ? 'T235959' : ''}Z`;
  let ms: number;
  if (wholeDay) {
    // Counted back from the next day, since the last hour of a day can come twice.
    const next = nextDay(until);
    ms = next === undefined ? resolveCalendarInstantMs(`${until}T23:59:59`, at.zone) : resolveCalendarInstantMs(next, at.zone) - 1000;
  } else {
    ms = resolveCalendarInstantMs(until, at.untilZone ?? at.zone);
  }
  if (ms >= MAX_SPAN_END_MS) throw new SeriesTooLongError('year');
  return icalUtc(ms);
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

/**
 * Unescape an iCalendar text value (RFC 5545 §3.3.11). One left-to-right pass: chained
 * .replace() calls would turn the escaped backslash in "\\n" into "\<newline>".
 */
export function unescapeICalText(value: string): string {
  return value.replace(/\\(\\|;|,|[nN])/g, (_, ch) => {
    if (ch === 'n' || ch === 'N') return '\n';
    if (ch === ',') return ',';
    if (ch === ';') return ';';
    return '\\';
  });
}

/**
 * Stripped from every text and parameter value written: controls (HTAB is legal in both; each
 * writer handles CR and LF first), DEL, C1, and the bidi overrides and isolates, which let a
 * title display as different text and a name as a different address. LRM/RLM are deliberately
 * kept: they cannot reorder surrounding text and occur legitimately in Arabic and Hebrew names.
 * Also lone UTF-16 surrogates, which have no UTF-8 encoding; under the `u` flag the surrogate
 * range matches only an unpaired one, so an emoji survives whole.
 */
const UNSAFE_ICAL_CHARS = /[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F\u202A-\u202E\u2066-\u2069\uD800-\uDFFF]/gu;

/**
 * `requireNonEmpty`, judged on what `escapeICalText` will leave: a value made only of stripped
 * characters survives `trim()` but would be written as an empty property.
 */
export function requireNonEmptyText(value: unknown, fieldName: string, hint?: string): string {
  if (typeof value === 'string') requireNonEmpty(value.replace(UNSAFE_ICAL_CHARS, ''), fieldName, hint);
  return requireNonEmpty(value, fieldName, hint);
}

/**
 * Escape a text value for use in an iCalendar property (RFC 5545 §3.3.11).
 */
export function escapeICalText(value: string): string {
  return value
    // A bare CR would otherwise pass through and act as a line terminator downstream.
    .replace(/\r\n?/g, '\n')
    .replace(UNSAFE_ICAL_CHARS, '')
    .replace(/\\/g, '\\\\')
    .replace(/;/g, '\\;')
    .replace(/,/g, '\\,')
    .replace(/\n/g, '\\n');
}

/**
 * Validate and serialize a date/datetime value for use in DTSTART/DTEND.
 * Accepts only:
 *   - YYYY-MM-DD                       (date-only)
 *   - YYYY-MM-DDTHH:MM:SS              (floating local)
 *   - YYYY-MM-DDTHH:MM:SSZ             (UTC)
 *   - YYYY-MM-DDTHH:MM:SS+HH:MM        (with offset, normalized to UTC; +HHMM also parses)
 * Returns the ICS form (`YYYYMMDD`, or a datetime with `Z` for instants).
 *
 * The ONLY thing that turns a caller-supplied start/end into an iCal value;
 * formatDateTimeProperty never parses the caller's string itself. The shapes are anchored so
 * nothing reaches `new Date()`'s legacy parser, which reads `2026/04/18` as HOST-LOCAL
 * midnight, and an impossible day (`2026-02-31`) is refused rather than rolled into the next
 * month. Same two traps as coerceUtcDate in src/coerce.ts.
 */
export function validateAndFormatICalDate(value: string, fieldName: string): string {
  if (typeof value !== 'string') {
    throw new InvalidInputError(`${fieldName} must be a string`);
  }
  if (/[\x00-\x1F\x7F]/.test(value)) {
    throw new InvalidInputError(`${fieldName} contains control characters`);
  }
  const trimmed = value.trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(trimmed)) {
    assertRealCalendarDate(trimmed, trimmed, fieldName);
    return trimmed.replace(/-/g, '');
  }
  // The pattern admits any 2-4 digit offset; V8 then parses only +/-HH:MM and +/-HHMM.
  const dtMatch = /^(\d{4}-\d{2}-\d{2})T(\d{2}:\d{2}:\d{2})(Z|[+-]\d{2}:?\d{0,2})?$/.exec(trimmed);
  if (!dtMatch) {
    // The only rejection here quoting an unconstrained value (U+2028 passes the control guard),
    // so it echoes; the others quote values already matched to an anchored shape.
    throw new InvalidInputError(`${fieldName} must be ISO-8601 date or datetime (got: "${echoCallerText(trimmed)}")`);
  }
  const [, datePart, timePart, tz] = dtMatch;
  // The date part alone: an offset legitimately moves the UTC date.
  assertRealCalendarDate(datePart, trimmed, fieldName);
  // RFC 5545 §3.3.12 hours run 00-23. V8 reads T24:00:00 as next-day midnight, and the floating
  // form would be written verbatim; a leap second (60) has no instant to normalise to.
  const [hh, mm, ss] = timePart.split(':').map(Number);
  if (hh > 23 || mm > 59 || ss > 59) {
    throw new InvalidInputError(`${fieldName} has a time out of range; hours run 00-23 and minutes and seconds 00-59 (got: ${trimmed})`);
  }
  const isoForParse = `${datePart}T${timePart}${tz || ''}`;
  const d = new Date(isoForParse);
  if (Number.isNaN(d.getTime())) {
    throw new InvalidInputError(`${fieldName} is not a valid datetime (got: ${trimmed})`);
  }
  if (!tz) {
    return `${datePart.replace(/-/g, '')}T${timePart.replace(/:/g, '')}`;
  }
  const utcYear = d.getUTCFullYear();
  if (utcYear < 1 || utcYear > 9999) {
    throw new InvalidInputError(`${fieldName} falls in year ${String(utcYear).padStart(4, '0')} once converted to UTC; ${YEAR_RANGE} (got: ${trimmed})`);
  }
  const utc = d.toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');
  return utc;
}

const YEAR_RANGE = 'the year must be 0001-9999';

/**
 * Reject a YYYY-MM-DD that names a day its month does not have; `new Date` would silently
 * roll `2026-02-31` to 3 March. A rolled-over date no longer round-trips through toISOString.
 * Year 0000 is refused too, for the reason `YEAR_RANGE` gives.
 *
 * @param echo the caller's whole value, quoted unescaped in the message, so it must already
 *   match an anchored short shape.
 */
function assertRealCalendarDate(datePart: string, echo: string, fieldName: string): void {
  if (datePart.startsWith('0000')) {
    throw new InvalidInputError(`${fieldName} has year 0000; ${YEAR_RANGE} (got: ${echo})`);
  }
  const probe = new Date(`${datePart}T00:00:00Z`);
  if (Number.isNaN(probe.getTime()) || !probe.toISOString().startsWith(datePart)) {
    throw new InvalidInputError(`${fieldName} is not a real calendar date (got: ${echo})`);
  }
}

/**
 * FREE/BUSY TRANSPARENCY (#194). Callers say `busy`/`free`; iCalendar stores RFC 5545
 * §3.8.2.7's `OPAQUE`/`TRANSPARENT`. The iCal spellings stay in this file and are not accepted
 * as parameter aliases. The read direction is not total; see `readTransparency`.
 */
export const TRANSPARENCY_VALUES = ['busy', 'free'] as const;
export type Transparency = typeof TRANSPARENCY_VALUES[number];

const ICAL_TRANSP: Record<Transparency, string> = { busy: 'OPAQUE', free: 'TRANSPARENT' };
const TRANSPARENCY_BY_ICAL_TRANSP: Record<string, Transparency> = { OPAQUE: 'busy', TRANSPARENT: 'free' };

/**
 * The one write-side mapping, shared by the all-day default and an explicit `transparency`.
 */
function transpLine(transparency: Transparency): string {
  return `TRANSP:${ICAL_TRANSP[transparency]}`;
}

/**
 * A caller's `transparency` argument, resolved to one of the two values this server accepts.
 *
 * WHITELIST, NOT AN ESCAPE: the line is built by concatenation, so only one of two literals
 * this file owns ever reaches the payload, never the caller's text.
 *
 * The trim and case-fold are a backstop for a non-validating client and MUST NOT be
 * advertised: the schema's closed enum stops a validating client first. `OPAQUE`/`TRANSPARENT`
 * are refused too. The refusal echoes an unvalidated value (#190).
 */
export function normalizeTransparency(value: unknown, fieldName = 'transparency'): Transparency {
  const text = typeof value === 'string' ? value.trim().toLowerCase() : undefined;
  const match = TRANSPARENCY_VALUES.find(v => v === text);
  if (!match) {
    throw new InvalidInputError(
      `${fieldName} must be "busy" or "free" (got: "${echoCallerText(value)}"). ` +
      'busy blocks this event\'s time in your free/busy; free leaves you showing as available.',
    );
  }
  return match;
}

/**
 * What an event's `TRANSP` property says, for the `transparency` response field.
 *
 * An absent or empty `TRANSP` means `busy` (RFC 5545 §3.8.2.7 default). A token neither
 * spelling covers is reported verbatim, trimmed: folding it into `busy` would silently drop it.
 *
 * CASE-INSENSITIVE and unfolded, like `hasICalProperty` and unlike `parseICalValue`: a miss
 * here fails OPEN, reporting busy for a free event.
 *
 * FLAT, where `replaceICalProperty` tracks `nestDepth`, so a `TRANSP` inside a VALARM is read
 * here but not cleared by `clearFields`. Left: it needs an already-malformed record.
 */
function readTransparency(vevent: string): string {
  const line = propertiesNamed(vevent, 'TRANSP')[0]?.text;
  const boundary = line === undefined ? -1 : findValueBoundary(line);
  // §3.1 case-insensitivity applies to the value as well as the property name.
  const raw = boundary === -1 ? undefined : line!.slice(boundary + 1).trim();
  if (!raw) return 'busy';
  return TRANSPARENCY_BY_ICAL_TRANSP[raw.toUpperCase()] ?? raw;
}

/**
 * Validate an email address for use in ATTENDEE lines, against iCal property injection.
 * Rejections are caller-fixable; the configured username goes through
 * validateOrganizerUsername instead, which rethrows as a plain Error.
 */
export function validateAttendeeEmail(email: string): void {
  if (!email || typeof email !== 'string') {
    throw new InvalidInputError('Participant email is required');
  }
  // Both refusals echo: neither shape check screens line separators out of the quoted value.
  if (!/^[^@]+@[^@]+$/.test(email)) {
    throw new InvalidInputError(`Invalid participant email: "${echoCallerText(email)}"`);
  }
  // A CRITERION, not a whitelist: RFC 5322 specials (a route, display name, second address or
  // parameter delimiter), any whitespace, and every Unicode category C code point.
  if (/[()<>[\]:;\\,"]|\s|\p{C}/u.test(email)) {
    throw new InvalidInputError(`Invalid participant email (contains illegal characters): "${echoCallerText(email)}"`);
  }
}

/**
 * The participant addr-spec check, applied to the configured CalDAV username, which goes on the
 * ORGANIZER line and is the address an email reminder is sent to. Rethrown as a plain Error:
 * server configuration is not caller-fixable.
 */
function validateOrganizerUsername(username: string, use: 'the organizer\'s address' | 'the address an email reminder goes to' = 'the organizer\'s address'): void {
  try {
    validateAttendeeEmail(username);
  } catch (e) {
    // `detail` is already echoed at its throw; do not echo the finished sentence
    // (docs/conventions.md, sanitise the value, never the sentence).
    const detail = e instanceof Error ? e.message : String(e);
    throw new Error(`The configured CalDAV username is not usable as ${use}. ${detail}`);
  }
}

/**
 * Quote a CN parameter value per RFC 5545 §3.2: DQUOTE quoting, not backslash escaping.
 * RFC 5545 cannot escape a DQUOTE inside one, so it becomes a single quote, as Python
 * icalendar and Outlook do (RFC 6868 caret encoding is poorly adopted).
 */
export function quoteParamValue(value: string): string {
  let cleaned = value.replace(/[\r\n]+/g, ' ');
  cleaned = cleaned.replace(UNSAFE_ICAL_CHARS, '');
  cleaned = cleaned.replace(/"/g, "'");
  if (/[,;:]/.test(cleaned) || value.includes('"')) {
    return `"${cleaned}"`;
  }
  return cleaned;
}

// Where a freshly written TZID came from (#157), so a frame-mismatch error does not name a zone
// the caller never wrote:
//   - 'caller' - the caller passed `timeZone` on this call.
//   - 'stored' - the event's existing TZID, which the value was converted into.
//   - 'default' - the configured zone, applied because the call named none.
//   - 'configured' - the configured zone, where an update writes a UTC event although the
//     call's `timeZone` said how to read the value (#257).
export type TzidSource = 'caller' | 'stored' | 'default' | 'configured';

/**
 * Where a start/end is written (#257): a named zone, with `tzid` the spelling written on the line
 * and `zone` the name it is converted with; a floating clock; or UTC.
 */
export type WriteTarget =
  | { kind: 'zone'; tzid: string; zone: string; source: TzidSource }
  | { kind: 'floating' }
  | { kind: 'utc' };

export interface FormattedDateProperty {
  line: string;
  /** Where the zone the value is on the clock of came from. */
  tzidSource?: TzidSource;
  /** The instant written, for a timed value not kept as the clock it was given as. */
  ms?: number;
  /** The value named its own instant: a `Z`/offset input, or a stored `Z` side being rewritten. */
  namesInstant?: boolean;
  /**
   * The instant falls in the second pass through an hour repeated in the target zone, where no
   * plain clock names it; `line` is then provisionally written in UTC (see `settleSecondPass`).
   */
  secondPass?: boolean;
  /**
   * The caller's value as given; for one read into an instant, that instant by the display rule
   * and its zone; and for a clock the read zone skips, where it was moved to.
   */
  input?: string;
  readAs?: string;
  moved?: string;
  /** For a skipped clock written in the zone it was read in: the line that keeps it, and `moved` for that, which a repeating event takes. */
  asGiven?: { line: string; moved: string };
}

/** `ms` as a plain clock on `zone`, or why there is none. `zone` must be usable. */
export function plainClockIn(ms: number, zone: string): string | 'second-pass' | 'out-of-range' {
  const wall = formatWallClockIso(ms + zoneOffsetMsAt(ms, zone));
  if (!/^(?!0000)\d{4}-/.test(wall)) return 'out-of-range';
  return resolveCalendarInstantMs(wall, zone) === ms ? wall : 'second-pass';
}

export function icalUtc(ms: number): string {
  return `${formatWallClockIso(ms).replace(/[-:]/g, '')}Z`;
}

/**
 * Format a start/end input into the property line written (#257):
 * 1. date-only → `VALUE=DATE`, untouched by any zone;
 * 2. a plain clock with `readZone` null → kept as given, floating (a floating event, no `timeZone`);
 * 3. otherwise the value is read into an instant (a plain clock on `readZone`'s clock, a `Z`/offset
 *    as itself) and written as that instant's clock in `target`, so a clock skipped when daylight
 *    saving starts is written as the clock it resolved to, never as given.
 *
 * The form is decided from validateAndFormatICalDate's serialized value, never by re-reading
 * the input, so the two cannot disagree about what the caller wrote.
 */
export function formatDateTimeProperty(
  propName: 'DTSTART' | 'DTEND',
  value: string,
  target: WriteTarget,
  readZone: string | null,
  configuredZone: string,
  lineEnding: string,
): FormattedDateProperty {
  const serialized = validateAndFormatICalDate(value, sideOf(propName));
  const fold = (line: string) => foldICalLine(line, lineEnding);

  if (/^\d{8}$/.test(serialized)) {
    return { line: fold(`${propName};VALUE=DATE:${serialized}`), input: value };
  }
  const namesInstant = serialized.endsWith('Z');
  if (!namesInstant && readZone === null) {
    return { line: fold(`${propName}:${serialized}`), input: value };
  }
  const ms = resolveCalendarInstantMs(formatICalDate(serialized), readZone ?? 'UTC');
  const readAs = `${displayInstant(ms, configuredZone)} in time zone "${configuredZone}"${etcGmtOffsetNote(configuredZone)}`;
  const read: Pick<FormattedDateProperty, 'ms' | 'namesInstant' | 'input' | 'readAs' | 'moved' | 'asGiven'> = { ms, namesInstant, input: value, readAs };
  if (!namesInstant && readZone !== null) {
    const clockRead = plainClockIn(ms, readZone);
    if (clockRead !== 'second-pass' && clockRead !== 'out-of-range' && clockRead !== formatICalDate(serialized)) {
      const skipped = `no such clock in time zone "${readZone}"${etcGmtOffsetNote(readZone)}, which skips it when daylight saving starts, so it`;
      read.moved = `${skipped} was moved forward to ${clockRead} there`;
      if (target.kind === 'zone' && zoneNamesEqual(target.zone, readZone)) {
        read.asGiven = { line: fold(`${propName};TZID=${target.tzid}:${serialized}`), moved: `${skipped} falls at ${clockRead} there` };
      }
    }
  }
  if (target.kind === 'utc') return { line: fold(`${propName}:${icalUtc(ms)}`), ...read };

  const zone = target.kind === 'zone' ? target.zone : configuredZone;
  const clock = plainClockIn(ms, zone);
  if (clock === 'out-of-range') {
    throw new InvalidInputError(
      `${sideOf(propName)} falls outside years 0001-9999 on the clock of zone "${describeUntrustedAt(zone, ZONE_ECHO_LIMIT)}" it is written in; ${YEAR_RANGE} (got: "${echoCallerText(value)}")`,
    );
  }
  const tzidSource = target.kind === 'zone' ? target.source : undefined;
  if (clock === 'second-pass') return { line: fold(`${propName}:${icalUtc(ms)}`), secondPass: true, tzidSource, ...read };
  // Interpolated unescaped: a caller zone is ICU's canonical spelling, and a stored TZID passed
  // `inheritableStoredTzid`, so neither can carry `:`, `"`, CR or LF.
  const value8601 = clock.replace(/[-:]/g, '');
  return target.kind === 'zone'
    ? { line: fold(`${propName};TZID=${target.tzid}:${value8601}`), tzidSource, ...read }
    : { line: fold(`${propName}:${value8601}`), ...read };
}

/**
 * A pair in which a side has no plain clock in its zone (#257). Written in UTC on both sides when
 * every value names its own instant, or a stored UTC side being rewritten is the one with no
 * clock; refused otherwise, since a plain clock beside a UTC value is two forms. `others` are
 * stored sides left as they are: `true` for one stored in UTC.
 */
function settleSecondPass(
  sides: Array<{ label: 'start' | 'end'; propName: 'DTSTART' | 'DTEND'; formatted: FormattedDateProperty; rewritten?: boolean; zone?: string }>,
  othersStoredUtc: boolean[],
  zoneOf: (label: 'start' | 'end') => string,
  lineEnding: string,
): void {
  const stranded = sides.find(s => s.formatted.secondPass);
  if (!stranded) return;
  const allInstants = sides.every(s => s.formatted.namesInstant) && othersStoredUtc.every(Boolean);
  if (allInstants || sides.some(s => s.rewritten && s.formatted.secondPass)) {
    for (const s of sides) {
      s.formatted = { ...s.formatted, line: foldICalLine(`${s.propName}:${icalUtc(s.formatted.ms!)}`, lineEnding), tzidSource: undefined, secondPass: undefined };
    }
    return;
  }
  const zone = zoneOf(stranded.label);
  throw new InvalidInputError(
    `${stranded.label} "${echoCallerText(stranded.formatted.input ?? '')}", read as ${stranded.formatted.readAs}, falls in the second pass ` +
    `through the hour repeated when daylight saving ends in zone "${describeUntrustedAt(zone, ZONE_ECHO_LIMIT)}"${etcGmtOffsetNote(zone)}, ` +
    'so no clock in that zone names it. Pass start and end with no Z or offset and with a timeZone whose clock does (e.g. "UTC"), or both with Z or a UTC offset, which are then written in UTC.',
  );
}

type WrittenSides = Parameters<typeof settleSecondPass>[0];

/**
 * Whose new times an update writes, where a repeating event is concerned (#146): one occurrence's,
 * a whole series' (which keeps its zone, UTC included), or those of an event about to repeat.
 */
type SeriesTimes = 'occurrence' | 'series' | 'new-series';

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
function writeUpdatedTimes(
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
function isTimeInUnknownZone(line: string | undefined): boolean {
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
function writeSeriesTimes(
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

function isDateOnlyProperty(rawLine: string): boolean {
  return /;VALUE=DATE[;:]/.test(rawLine) || /;VALUE=DATE$/.test(rawLine);
}

/**
 * The time frame a DTSTART/DTEND value is expressed in. RFC 5545 §3.3.4/§3.3.5
 * give a date/time property one of these forms, and two properties are only
 * comparable — to each other, or to a wall clock — when they share one:
 *   - date     — VALUE=DATE, an all-day value with no time at all
 *   - floating — a date-time with no zone: "whatever the local clock says",
 *                a different instant for every reader
 *   - utc      — a date-time pinned to an instant (trailing Z; a caller-supplied
 *                offset is normalized to Z before it reaches here)
 *   - zoned    — a date-time carried by a TZID parameter
 */
type DateFrame = 'date' | 'floating' | 'utc' | 'zoned';

interface DatePropertyFrame {
  frame: DateFrame;
  /** TZID parameter value, unquoted. Set only when frame === 'zoned'. */
  tzid?: string;
  /** Where a `zoned` frame's TZID came from (#157); passed in, since a line cannot say. */
  tzidSource?: TzidSource;
  /**
   * Serialized iCal value (20260320 / 20260320T093000 / 20260320T093000Z).
   * Fixed-width within a frame, so lexical order is chronological order.
   */
  value: string;
  /** Human-readable rendering, for error messages. */
  display: string;
  /** For a side the caller passed: their value as given, and the instant it was read as. */
  input?: string;
  readAs?: string;
  moved?: string;
  /** For a stored side shown on the configured clock: the clock it is stored at, and its zone. */
  storedAs?: string;
}

/** A side the caller passed, as a refusal shows it (#257): what was passed and how it was read. */
function describeWrittenSide(formatted: FormattedDateProperty): DatePropertyFrame {
  return { ...describeDateProperty(formatted.line, undefined, formatted.tzidSource), input: formatted.input, readAs: formatted.readAs, moved: formatted.moved };
}

/** An end written in `zone`: in the second pass of a repeated hour it is on that zone's clock like any other, though its line is in UTC. */
function describeWrittenEnd(formatted: FormattedDateProperty, zone: string | undefined): DatePropertyFrame {
  const end = describeWrittenSide(formatted);
  return formatted.secondPass ? { ...end, frame: 'zoned', tzid: zone, tzidSource: formatted.tzidSource } : end;
}

/** A stored side left alone, as a refusal shows it (#257): by the display rule. `stored` is the line as stored, where `line` is the time it is listed at (`startLineOf`). */
function describeStoredSide(line: string, configuredZone: string, stored = line): DatePropertyFrame {
  const isoOf = ({ value }: DatePropertyFrame) => formatICalDate(value) ?? value;
  const d = describeDateProperty(line);
  const [iso, storedIso] = [isoOf(d), isoOf(describeDateProperty(stored))];
  const storedZone = d.frame === 'zoned' ? d.tzid : d.frame === 'floating' ? null : undefined;
  const display = displaySide(iso, displayFrame(iso, storedZone, configuredZone, false), configuredZone).shown;
  if (display === storedIso) return { ...d, display };
  // The frame named beside it is the stored line's, so the clock it was read from goes with it.
  const storedAs = d.frame === 'zoned' ? `${storedIso} in time zone "${describeUntrustedAt(d.tzid!, ZONE_ECHO_LIMIT)}"` : storedIso;
  return { ...d, display, storedAs };
}

/** One side in a refusal: the caller's value and how it was read, or the stored value as shown. */
function describeSideValue(label: 'start' | 'end', d: DatePropertyFrame): string {
  if (d.input === undefined) {
    return `the stored ${label} "${echoCallerText(d.display)}"${d.storedAs === undefined ? '' : ` (stored as ${d.storedAs})`}`;
  }
  return `${label} "${echoCallerText(d.input)}"${d.readAs === undefined ? '' : ` (${d.moved === undefined ? '' : `${d.moved}; `}read as ${d.readAs})`}`;
}

/**
 * Classify a DTSTART/DTEND property line into its time frame. Runs on the line that will be
 * WRITTEN, not the caller's input, so a plain value written into a stored TZID classifies
 * as `zoned`. The stored and the freshly formatted side go through this one classifier so the
 * comparison means something.
 *
 * @param displayOverride the caller's own input, echoed in errors instead of our rendering.
 * @param tzidSourceOverride see `DatePropertyFrame.tzidSource`; omitted for a stored line.
 */
export function describeDateProperty(rawLine: string, displayOverride?: string, tzidSourceOverride?: TzidSource): DatePropertyFrame {
  // Unfold first: a long TZID can push the line past the 75-octet fold width.
  const line = unfoldedLine(rawLine);
  const colonIdx = findValueBoundary(line);
  const params = colonIdx === -1 ? line : line.slice(0, colonIdx);
  const value = (colonIdx === -1 ? '' : line.slice(colonIdx + 1)).trim();
  const display = displayOverride ?? formatICalDate(value) ?? value;

  // The 8-digit shape is checked alongside VALUE=DATE because a third-party
  // client can write a bare `DTSTART:20260401`; it is still an all-day value.
  if (isDateOnlyProperty(line) || /^\d{8}$/.test(value)) {
    return { frame: 'date', value, display };
  }
  // Before the TZID test: a malformed `;TZID=X:...Z` line names a UTC instant, and the read
  // reports it as one, so every consumer here must too.
  if (/Z$/.test(value)) {
    return { frame: 'utc', value, display };
  }
  const storedTzid = extractTzidParam(params);
  if (storedTzid !== undefined) {
    return { frame: 'zoned', tzid: storedTzid.replace(/^"|"$/g, ''), tzidSource: tzidSourceOverride, value, display };
  }
  return { frame: 'floating', value, display };
}

function describeFrame(d: DatePropertyFrame): string {
  switch (d.frame) {
    case 'date': return 'a date-only (all-day) value';
    case 'floating': return 'a date-time with no time zone';
    case 'utc': return 'a UTC date-time';
    case 'zoned':
      // A `default` or `configured` TZID (#157) was chosen by this server; never word it as the
      // caller's.
      if (d.tzidSource === 'default' || d.tzidSource === 'configured') {
        return `a date-time in the account's configured time zone (${describeUntrustedAt(d.tzid!, ZONE_ECHO_LIMIT)}${etcGmtOffsetNote(d.tzid!)}), `
          + (d.tzidSource === 'default' ? 'applied because you named none' : 'where this event is written');
      }
      return `a date-time in time zone "${describeUntrustedAt(d.tzid!, ZONE_ECHO_LIMIT)}"${etcGmtOffsetNote(d.tzid!)}`;
  }
}

/**
 * Validate the DTSTART/DTEND pair that is about to be written: they must be in
 * the same time frame (RFC 5545 §3.6.1 value-type agreement) and in the right
 * order (RFC 5545 §3.8.2.2, "DTEND MUST be later than DTSTART").
 *
 * Ordering is judged only after the frames agree: a floating/UTC pair has no single duration.
 *
 * Every DTSTART/DTEND value these refusals render goes through `echoCallerText` inside DOUBLE
 * quotes (#190): a side the caller left alone is read verbatim from the stored VEVENT, so an
 * invitation wrote it. `describeFrame`'s TZID is quoted the same way.
 * `suggestion` needs no echo: `nextDay` constrains it to `^\d{4}-\d{2}-\d{2}$`.
 */
function validateDateConsistency(start: DatePropertyFrame, end: DatePropertyFrame, isOrdered?: boolean): void {
  if (start.frame !== end.frame) {
    throw new InvalidInputError(
      `start and end must use the same date/time form — ` +
      `${describeSideValue('start', start)} is ${start.input === undefined ? '' : 'written as '}${describeFrame(start)} ` +
      `but ${describeSideValue('end', end)} is ${end.input === undefined ? '' : 'written as '}${describeFrame(end)}. ` +
      `Pass start and end together, both date-only (2026-03-20) or both with no Z or offset ` +
      `(2026-03-20T09:30:00) and with timeZone, which writes the event in that zone.`
    );
  }

  // Two different zones (a flight) are legal; order them on INSTANTS, not text (#140). An
  // unresolvable vendor TZID (`AUS Eastern Standard Time`) has no instant, so the check stands
  // down rather than reject a record the account already holds. `isUsableTimezone` must run
  // first: `zoneOffsetMsAt` throws on a name it cannot resolve.
  let ordered: boolean;
  if (isOrdered !== undefined) {
    // Two clocks in a repeated hour say nothing of which comes first.
    ordered = isOrdered;
  } else if (start.frame === 'zoned' && start.tzid && end.tzid && !zoneNamesEqual(start.tzid, end.tzid)) {
    if (!isUsableTimezone(start.tzid) || !isUsableTimezone(end.tzid)) return;
    const startMs = resolveCalendarInstantMs(formatICalDate(start.value), start.tzid);
    const endMs = resolveCalendarInstantMs(formatICalDate(end.value), end.tzid);
    // An unplaceable value stands down the same way.
    if (Number.isNaN(startMs) || Number.isNaN(endMs)) return;
    ordered = startMs < endMs;
  } else {
    ordered = start.value < end.value;
  }

  if (ordered) return;

  if (start.frame === 'date') {
    const startDate = formatICalDate(start.value) ?? start.value;
    const suggestion = nextDay(startDate);
    throw new InvalidInputError(
      `end is the day after the last day — for a one-day event on "${echoCallerText(startDate)}", ` +
      (suggestion === undefined ? 'pass an end one day later.' : `pass end: "${suggestion}"`)
    );
  }
  throw new InvalidInputError(
    `end must be later than start — ${describeSideValue('start', start)} ` +
    `is not before ${describeSideValue('end', end)}. Pass an end later than the start.`
  );
}

/**
 * The TZID spelling of every usable zoned frame, as WRITTEN, not canonicalised: a reader looks
 * a block up by the spelling on the wire, so `US/Pacific` and `America/Los_Angeles` each need
 * their own block (#166). An unresolvable TZID contributes nothing, as in
 * `validateDateConsistency`.
 */
function referencedZoneTzids(frames: DatePropertyFrame[]): Set<string> {
  const tzids = new Set<string>();
  for (const frame of frames) {
    if (frame.frame === 'zoned' && frame.tzid && isUsableTimezone(frame.tzid)) tzids.add(frame.tzid);
  }
  return tzids;
}

/**
 * The UTC instant of each usable zoned frame, feeding ONE span shared by every zone the VEVENT
 * references (#166): a cross-zone event needs both zones' blocks to cover the same range.
 * An unresolvable value throws rather than being skipped: a span missing an endpoint is wrong.
 * An unresolvable TZID is skipped, not refused: it gets no block (docs/conventions.md, "The
 * VTIMEZONE residual", item 2), and no generated block needs its value.
 */
function collectZoneInstants(labeled: Array<{ label: string; frame: DatePropertyFrame }>): number[] {
  const instants: number[] = [];
  for (const { label, frame } of labeled) {
    if (frame.frame !== 'zoned' || !frame.tzid || !isUsableTimezone(frame.tzid)) continue;
    const ms = resolveCalendarInstantMs(formatICalDate(frame.value), frame.tzid);
    if (Number.isNaN(ms)) {
      throw new InvalidInputError(`Cannot place ${label} in time in its time zone.`);
    }
    instants.push(ms);
  }
  return instants;
}

/**
 * Every VTIMEZONE block in `lines`, with its TZID and inclusive line-index span. The one scan
 * every caller needing VTIMEZONE boundaries uses, so a malformed resource is refused the same
 * way on every path.
 *
 * Boundaries come from tracking nesting depth, not from scanning to the next END:VTIMEZONE.
 * Refused as too broken to edit: a VTIMEZONE not directly under the VCALENDAR; anything inside
 * one other than STANDARD/DAYLIGHT as direct children (RFC 5545 §3.6.5 allows no deeper
 * component); a BEGIN:/END: hidden behind a fold; and an unterminated block, which takes
 * precedence over "malformed". Component names compare case-insensitively
 * (#57, #111). Markers are read as `icalProperties` reads them, a bare `BEGIN:` included.
 */
function extractVTimezoneBlocks(lines: string[]): Array<{ tzid: string; start: number; end: number }> {
  refuseFoldedComponentMarkers(lines);

  const blocks: Array<{ tzid: string; start: number; end: number }> = [];
  const stack: string[] = [];
  // The VTIMEZONE being tracked. A second BEGIN:VTIMEZONE inside it marks it malformed rather
  // than becoming a second candidate.
  let candidateStart = -1;
  let candidateOpenDepth = -1;
  let malformed = false;

  for (let i = 0; i < lines.length; i++) {
    const marker = componentMarker(lines[i]);
    if (marker === null) continue;
    const name = marker.name;

    if (marker.begin) {
      const openDepth = stack.length;
      if (candidateStart === -1 && name === 'VTIMEZONE') {
        candidateStart = i;
        candidateOpenDepth = openDepth;
        malformed = openDepth !== 1;
      } else if (candidateStart !== -1) {
        const isDirectChild = openDepth === candidateOpenDepth + 1;
        if (!isDirectChild || !['STANDARD', 'DAYLIGHT'].includes(name)) {
          malformed = true;
        }
      }
      stack.push(name);
    } else {
      // A mismatched END: closes nothing.
      if (stack[stack.length - 1] === name) stack.pop();
      if (candidateStart !== -1 && stack.length === candidateOpenDepth) {
        if (malformed) {
          throw new InvalidInputError('The stored record has a malformed time zone definition.');
        }
        const tzid = (parseICalValue(lines.slice(candidateStart, i + 1).join('\n'), 'TZID') || '').trim();
        blocks.push({ tzid, start: candidateStart, end: i });
        candidateStart = -1;
      }
    }
  }
  if (candidateStart !== -1) {
    throw new InvalidInputError('The stored record has a time zone definition that is never closed.');
  }
  return blocks;
}

/**
 * Remove any existing VTIMEZONE block(s) spelled exactly `tzid`, so a stale one never sits
 * beside the replacement `regenerateVTimezones` inserts. Exact, not by zone identity: a
 * same-zone block under another spelling ('/America/New_York') may still be referenced by a
 * TZID nothing regenerates, and `removeOrphanedVTimezones` drops it once it is not.
 */
export function stripVTimezoneBlockFor(icalData: string, tzid: string): string {
  const lineEnding = detectLineEnding(icalData);
  const lines = icalData.split(/\r?\n/);
  const toRemove = extractVTimezoneBlocks(lines).filter(b => b.tzid === tzid);
  for (let i = toRemove.length - 1; i >= 0; i--) {
    lines.splice(toRemove[i].start, toRemove[i].end - toRemove[i].start + 1);
  }
  return lines.join(lineEnding);
}

/**
 * Insert a generated VTIMEZONE `block` right before the first VEVENT, where
 * `createCalendarEvent` places one.
 */
function insertVTimezoneBlock(icalData: string, block: string, lineEnding: string): string {
  const lines = icalData.split(/\r?\n/);
  const veventIdx = lines.findIndex(isVEventBegin);
  lines.splice(veventIdx === -1 ? lines.length : veventIdx, 0, ...block.split(/\r?\n/));
  return lines.join(lineEnding);
}

/**
 * The instants of one VEVENT's own zoned values: DTSTART, RECURRENCE-ID, and DTEND or the end a
 * DURATION gives, which shares DTSTART's zone (#166).
 */
function veventZoneInstants(vevent: string, startLabel: string): number[] {
  const startLine = parseAllICalProperties(vevent, 'DTSTART')[0];
  const endLine = parseAllICalProperties(vevent, 'DTEND')[0];
  const recurrenceIdLine = parseAllICalProperties(vevent, 'RECURRENCE-ID')[0];
  const startFrame = startLine ? describeDateProperty(startLine) : undefined;
  const labeled: Array<{ label: string; frame: DatePropertyFrame }> = [];
  if (startFrame) labeled.push({ label: startLabel, frame: startFrame });
  if (endLine) labeled.push({ label: 'end', frame: describeDateProperty(endLine) });
  if (recurrenceIdLine) labeled.push({ label: 'the date an edited occurrence replaces', frame: describeDateProperty(recurrenceIdLine) });
  const instants = collectZoneInstants(labeled);

  if (!endLine && startFrame?.frame === 'zoned' && startFrame.tzid && isUsableTimezone(startFrame.tzid)) {
    const durationLine = parseAllICalProperties(vevent, 'DURATION')[0];
    if (durationLine) {
      const colonIdx = findValueBoundary(durationLine);
      const durationValue = colonIdx === -1 ? '' : durationLine.slice(colonIdx + 1).trim();
      const startIso = formatICalDate(startFrame.value);
      const endMs = startIso ? resolveDurationEndMs(durationValue, startIso, startFrame.tzid) : undefined;
      if (endMs !== undefined) {
        if (Number.isNaN(endMs)) {
          throw new InvalidInputError('Cannot place the end the event\'s stored length gives in time.');
        }
        instants.push(endMs);
      }
    }
  }
  return instants;
}

/** Where the web app bounds the definition of a series with an UNTIL: that instant plus the length of its last occurrence. */
function untilEndMs({ rule, at }: SteppableSeries, last: LastOccurrence, lastEndMs: number): number | undefined {
  if (rule.until === undefined || last.kind !== 'last') return undefined;
  const until = DATE_ONLY_EVENT_VALUE.test(rule.until) ? `${rule.until}T23:59:59` : rule.until;
  return resolveCalendarInstantMs(until, at.untilZone ?? at.zone) + lastEndMs - resolveCalendarInstantMs(last.start, at.zone);
}

/** The first instant a stored definition gives an offset for: the earliest start of its parts. Undefined where one cannot be read. */
function definitionStartMs(definition: string): number | undefined {
  const starts = definition.split(/^BEGIN:(?:STANDARD|DAYLIGHT)[ \t]*$/im).slice(1).map(part => {
    const start = formatICalDate(parseICalValue(part, 'DTSTART')?.trim() ?? '');
    const offset = /^([+-])(\d{2})(\d{2})(\d{2})?$/.exec(parseICalValue(part, 'TZOFFSETFROM')?.trim() ?? '');
    if (!start || !offset) return NaN;
    const [sign, h, m, s] = [offset[1] === '-' ? -1 : 1, ...offset.slice(2).map(n => Number(n ?? 0))];
    return parseICalDateAsUTC(start).getTime() - sign * (h * 3600 + m * 60 + s) * 1000;
  });
  const first = Math.min(...starts);
  return Number.isFinite(first) ? first : undefined;
}

/**
 * Recompute the VTIMEZONE block(s) a record's current values need (#166): one span shared by
 * every zone, covering every VEVENT of the record. Must run after every other patch, so it reads
 * the FINAL values, and before `removeOrphanedVTimezones`.
 *
 * On a record that repeats (#146), a stored definition with no TZUNTIL is left as it is unless it
 * starts after the record's earliest instant. How far a generated one reaches, and what is assumed
 * of a stored one, is in docs/conventions.md, "The VTIMEZONE residual".
 *
 * `overlongRule` says what to do with a menu rule whose end lies past that span. `refuse` throws
 * `SeriesTooLongError`, for a rule the caller passed; `as-forever` treats it as having no end, for
 * a rule already stored, so that neither it nor a far edited occurrence blocks an unrelated change.
 * `isCutShort` is for a series this write gives an end: a definition with no TZUNTIL is then
 * replaced too, by the bounded one a series with an end has.
 */
export function regenerateVTimezones(icalData: string, lineEnding: string, overlongRule: 'refuse' | 'as-forever' = 'refuse', isCutShort = false): string {
  const vevents = extractVEventBlocks(icalData);
  // A plain Error: every tool refuses such a series before this, so reaching here is a server bug.
  if (vevents.some(vevent => hasICalProperty(vevent, 'RDATE'))) {
    throw new Error('Cannot work out the time zone span of a repeating event that lists its dates.');
  }

  const frames = vevents.flatMap(vevent => ['DTSTART', 'DTEND', 'RECURRENCE-ID']
    .flatMap(name => parseAllICalProperties(vevent, name).slice(0, 1)).map(line => describeDateProperty(line)));
  let zoneTzids = [...referencedZoneTzids(frames)];
  if (zoneTzids.length === 0) return icalData;

  const hasRule = vevents.some(vevent => hasICalProperty(vevent, 'RRULE'));
  // Blocks of a repeating event that this change leaves alone can keep an end that cannot be read, which is at no time to cover.
  const placeable = (vevent: string) => ((hasRule || vevents.length > 1) && unreadableSide(vevent) === 'end' ? removeAllICalProperties(vevent, 'DTEND') : vevent);
  const instants = vevents.flatMap(vevent => veventZoneInstants(placeable(vevent), hasRecurrenceId(vevent) ? 'the start of an edited occurrence' : 'start'));

  const master = vevents.find(vevent => !hasRecurrenceId(vevent));
  const masterStart = parseAllICalProperties(master ?? '', 'DTSTART')[0];
  const masterFrame = masterStart === undefined ? undefined : describeDateProperty(masterStart);
  // Measured from the earliest start, which an edited occurrence can put before the series' own.
  const earliestMs = Math.min(...instants);
  const longestEndMs = earliestMs + MAX_VTIMEZONE_SPAN_DAYS * 24 * 60 * 60 * 1000;
  const reachMs = Math.min(longestEndMs, MAX_SPAN_END_MS - 1000);
  let capped = hasRule && overlongRule === 'as-forever';
  let endless = false;
  // Occurrences of an all-day, floating or UTC series need no definition; its edited ones may.
  const steps = hasRule && masterFrame && referencedZoneTzids([masterFrame]).size > 0 ? seriesSteps(vevents, masterFrame.tzid!) : undefined;
  // A rule that ends before its start leaves only that start, which `instants` holds.
  if (steps && !steps.isEnded) {
    const zone = masterFrame!.tzid!;
    const series = steps.steppable;
    const last = series && lastOccurrence(series.rule, series.at);
    const lastEndMs = last?.kind === 'last' ? occurrenceEndMs(series!.master, last.start, zone) : undefined;
    const overlong = last?.kind === 'limit' || (lastEndMs !== undefined && lastEndMs > reachMs);
    if (overlong && overlongRule === 'refuse') throw new SeriesTooLongError(longestEndMs > reachMs ? 'year' : 'span');
    endless = lastEndMs === undefined || overlong;
    if (endless) capped = true;
    instants.push(lastEndMs === undefined || overlong ? reachMs : Math.min(reachMs, untilEndMs(series!, last!, lastEndMs) ?? lastEndMs));
  }

  if (hasRule || vevents.length > 1) {
    const lines = icalData.split(/\r?\n/);
    const stored = extractVTimezoneBlocks(lines).map(b => ({ tzid: b.tzid, text: lines.slice(b.start, b.end + 1).join('\n') }));
    zoneTzids = zoneTzids.filter(tzid => {
      const own = stored.filter(b => b.tzid === tzid);
      return own.length === 0 || (isCutShort && !endless) || own.some(b => hasICalProperty(b.text, 'TZUNTIL') || (definitionStartMs(b.text) ?? earliestMs) > earliestMs);
    });
  }

  const latestMs = Math.max(...instants);
  const spanMaxMs = capped ? Math.min(latestMs, reachMs) : latestMs;
  // A start in the last hours of 9999 can fall past the cap, in UTC.
  const spanMinMs = Math.min(earliestMs, spanMaxMs);

  let result = icalData;
  for (const tzid of zoneTzids) {
    result = stripVTimezoneBlockFor(result, tzid);
  }
  for (const tzid of zoneTzids) {
    result = insertVTimezoneBlock(result, generateVTimezone(tzid, spanMinMs, spanMaxMs, lineEnding, endless), lineEnding);
  }
  return result;
}

// Returns undefined unless the RESULT is a plain `YYYY-MM-DD`. The input may be any stored
// text, and valid arithmetic can still leave four-digit years: 9999-12-31 renders as
// `+010000-01-01T...`, and near the maximum date `toISOString` throws. So the check runs after
// the increment, on the WHOLE ISO string before slicing, where `^` is what rejects the `+`.
function nextDay(dateStr: string): string | undefined {
  const d = new Date(dateStr);
  d.setUTCDate(d.getUTCDate() + 1);
  if (Number.isNaN(d.getTime())) return undefined;
  const iso = d.toISOString();
  return /^\d{4}-\d{2}-\d{2}T/.test(iso) ? iso.slice(0, 10) : undefined;
}

/**
 * Parse an ISO-ish date/datetime string in a fixed UTC frame, so a naive datetime is not read
 * in the process's local zone. Only for comparing two values that both pass through here, as
 * `removeExceptionVEvents` does; never for placing an event against a window, which must use
 * `resolveCalendarInstantMs` (#162).
 */
export function parseICalDateAsUTC(iso: string): Date {
  if (/^\d{4}-\d{2}-\d{2}$/.test(iso)) return new Date(iso + 'T00:00:00Z');
  if (/Z$|[+-]\d{2}:?\d{2}$/.test(iso)) return new Date(iso);
  return new Date(iso + 'Z');
}

const DATE_ONLY_EVENT_VALUE = /^\d{4}-\d{2}-\d{2}$/;

/**
 * Which zone one of an event's values is written in: its own TZID where ICU can resolve it,
 * the configured zone otherwise (absent, floating, or an unresolvable name such as "AUS Eastern
 * Standard Time", on which `zoneOffsetMsAt` would throw and fail the whole read).
 *
 * NORMALISED BEFORE IT IS TESTED: the stored spelling can carry RFC 5545 §3.2.19's leading
 * slash ('/America/New_York'), which `isUsableTimezone` rejects, and the exact window filter
 * would then drop the event. Shared by the window filter and `sortEventsByStart` so they agree.
 */
function zoneForValue<Z extends string | undefined>(
  name: string | null | undefined,
  configuredZone: Z,
): string | Z {
  if (!name) return configuredZone;
  const normalized = normalizeZoneForComparison(name);
  return isUsableTimezone(normalized) ? normalized : configuredZone;
}

/**
 * The date-only value one calendar day after a date-only one. `Date.UTC` maps a two-digit year
 * to 19xx, so the arithmetic runs a whole 400-year Gregorian cycle away, where leap rules repeat.
 */
function nextDateOnly(dateOnly: string): string {
  const [y, mo, d] = dateOnly.split('-').map(Number);
  const shifted = new Date(Date.UTC(y + GREGORIAN_CYCLE_YEARS, mo - 1, d + 1));
  const year = shifted.getUTCFullYear() - GREGORIAN_CYCLE_YEARS;
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${String(year).padStart(4, '0')}-${pad(shifted.getUTCMonth() + 1)}-${pad(shifted.getUTCDate())}`;
}

/**
 * Whether a parsed event falls inside the requested window: EXACT, and authoritative for what
 * the caller is shown (#162). The margin for what the server withholds widens the REQUESTED
 * range in `getCalendarEvents`; a filter cannot keep what the server never sent.
 *
 * Every value is resolved by what it is:
 *   - a `Z` or offset value is the instant it names;
 *   - a date-only value is local midnight in its zone, and a date-only `end` is ALREADY
 *     exclusive (measured, docs/fastmail-action-availability.md);
 *   - a wall clock resolves via `zoneForValue`, never as UTC;
 *   - an event with nothing readable to judge is KEPT: a missing event is what #64 prevents.
 *
 * A master the server declined to expand still carries its ORIGINAL DTSTART; the recurrence
 * guard in `getCalendarEvents` keeps it, not this function.
 *
 * `zone` is REQUIRED so no call site falls through to the host zone.
 */
export function eventIntersectsWindow(
  event: Pick<ParsedCalendarEvent, 'start' | 'end' | 'timeZone' | 'endTimeZone'>,
  windowStartMs: number,
  windowEndMs: number,
  zone: string,
): boolean {
  const anchor = event.start || event.end;
  if (!anchor) return true;

  const startZone = zoneForValue(event.timeZone, zone);
  // `endTimeZone` is emitted ONLY when end's zone differs from start's, so `undefined` here
  // means "same as start" and must inherit start's zone rather than fall back to configured.
  const endZone = event.endTimeZone === undefined ? startZone : zoneForValue(event.endTimeZone, zone);
  const anchorZone = event.start ? startZone : endZone;

  const startMs = resolveCalendarInstantMs(anchor, anchorZone);
  if (Number.isNaN(startMs)) return true;

  const parsedEnd = event.end ? resolveCalendarInstantMs(event.end, endZone) : NaN;
  let endMs: number;
  if (!Number.isNaN(parsedEnd)) {
    endMs = Math.max(parsedEnd, startMs);
  } else if (event.start && DATE_ONLY_EVENT_VALUE.test(event.start.trim())) {
    // An all-day event with no end covers its whole day, reached in LOCAL days so a DST day
    // still ends at midnight. The NaN arm is only '9999-12-31', whose next day does not resolve;
    // a flat 24 hours there keeps the event at least as wide as its day.
    const nextMidnight = resolveCalendarInstantMs(nextDateOnly(event.start.trim()), anchorZone);
    endMs = Number.isNaN(nextMidnight) ? startMs + 24 * 60 * 60 * 1000 : nextMidnight;
  } else {
    // A missing or unreadable end makes the event a point in time, not an unbounded one.
    endMs = startMs;
  }

  // A zero-width instant (an event with no duration) has no interval to overlap, so it counts
  // as inside when the window contains it. `windowEnd` is exclusive, matching CalDAV.
  if (startMs === endMs) return startMs >= windowStartMs && startMs < windowEndMs;
  return startMs < windowEndMs && endMs > windowStartMs;
}

/**
 * Order events by the INSTANT their start names, ascending, in place. Not a string sort:
 * starts arrive as bare wall clocks, `Z` instants and bare dates, which interleave wrongly as
 * text, and `limit` then cuts a genuinely earlier event. Zones come from `zoneForValue`, shared
 * with the window filter (#139, #162).
 *
 * An unreadable or absent start sorts FIRST: last is where `limit` truncates.
 *
 * Rows sharing an instant (and the unreadable group) fall to `compareEventTiebreak`, so every
 * read orders them the same way and a page boundary cuts the same place each time (#169).
 */
export function sortEventsByStart(events: ParsedCalendarEvent[], zone: string | undefined): void {
  const instants = new Map<ParsedCalendarEvent, number>();
  for (const event of events) {
    instants.set(event, resolveCalendarInstantMs(event.start, zoneForValue(event.timeZone, zone)));
  }
  events.sort((a, b) => {
    const aMs = instants.get(a)!;
    const bMs = instants.get(b)!;
    const aNaN = Number.isNaN(aMs);
    const bNaN = Number.isNaN(bMs);
    if (aNaN !== bNaN) return aNaN ? -1 : 1;
    if (!aNaN && aMs !== bMs) return aMs - bMs;
    return compareEventTiebreak(a, b);
  });
}

// `url` separates one UID held in two calendars; `recurrenceId` (absent first) an override
// from the occurrence it shares an instant with; the raw `start` two spellings of one instant
// and the unreadable group. Rows equal on all four (a record's duplicated block) fall to their
// whole serialisation, so only identical rows tie, and those are interchangeable. Code-unit
// comparison throughout, so the order does not depend on the host's locale.
const EVENT_TIEBREAK_KEYS = ['url', 'id', 'recurrenceId', 'start'] as const;
type TiebreakFields = Pick<CalendarEvent, (typeof EVENT_TIEBREAK_KEYS)[number]>;

function compareEventTiebreak(a: TiebreakFields, b: TiebreakFields): number {
  for (const key of EVENT_TIEBREAK_KEYS) {
    const x = a[key];
    const y = b[key];
    if (x === y) continue;
    if (x === undefined) return -1;
    if (y === undefined) return 1;
    return x < y ? -1 : 1;
  }
  const [x, y] = [a, b].map((row) => JSON.stringify(row));
  return x === y ? 0 : x < y ? -1 : 1;
}

/**
 * How far a HALF-OPEN calendar window is allowed to run past the bound the caller gave.
 *
 * The window is also the range the SERVER EXPANDS OVER, one VEVENT per occurrence with no cap
 * in Cyrus, and `limit` bounds none of that work, so the missing half of a one-sided window
 * cannot be open-ended. A month is what a calendar client shows; Cyrus's JMAP
 * `CalendarEvent/query` and Microsoft Graph's `calendarView` both require an upper bound.
 *
 * 31 so the same date next month is always inside. Fixed 24-hour days; see `shiftIsoDays`.
 * Applies only to an INVENTED bound, and is disclosed through `windowClamp`.
 */
export const CALENDAR_OPEN_WINDOW_DAYS = 31;

/**
 * How many in-window occurrences ONE CalDAV resource may expand to before this server declines
 * to materialise it.
 *
 * The caller chooses the span but an invitation sender chooses the DENSITY: one
 * `FREQ=MINUTELY` series fills any window. 5000 passes dense-but-real cases:
 *
 *   10 years of a DAILY series            3,653   passes
 *   a month at every 10 minutes           4,464   passes
 *   a month at every 5 minutes            8,928   trips
 *   a month of FREQ=MINUTELY             44,640   trips
 *
 * It counts blocks returned for the widened request, so it can slightly exceed the in-window
 * count, accepted to avoid a per-block parse. A tripped resource fails the call with an
 * InvalidInputError naming the series.
 *
 * RESIDUAL: this bounds what this server parses and shows, never what Cyrus generates or
 * transfers. Cyrus's `expand_cb` has no limit and `CALDAV:max-instances` has no handler, and
 * tsdav's `fetchCalendarObjects` buffers the whole multistatus with no paging.
 */
export const CALENDAR_MAX_OCCURRENCES_PER_SERIES = 5000;

// The four-digit-year range. Past it `toISOString` emits `+010000-...`, which tsdav rejects
// with a plain Error, surfacing a caller-fixable argument as InternalError.
const LATEST_REPRESENTABLE_INSTANT = '9999-12-31T23:59:59Z';
const EARLIEST_REPRESENTABLE_INSTANT = '0000-01-01T00:00:00Z';

/**
 * Pull an already-resolved instant back inside the representable range. Applies to a
 * caller-named bound too: `endDate: "9999-12-31"` on a UTC-5 account resolves past year 9999.
 * Saturates rather than rejects, since `9999-12-31` is a fair question; a saturated caller
 * bound is named in the window clamp.
 */
function saturateInstant(iso: string): string {
  if (/^\d{4}-/.test(iso)) return iso;
  return iso.startsWith('-') ? EARLIEST_REPRESENTABLE_INSTANT : LATEST_REPRESENTABLE_INSTANT;
}

/**
 * Which end a value `saturateInstant` moved was pulled to. Only meaningful for a value that did
 * move.
 */
function saturationEdge(saturatedValue: string): 'earliest' | 'latest' {
  return saturatedValue === EARLIEST_REPRESENTABLE_INSTANT ? 'earliest' : 'latest';
}

/**
 * Shift an ISO-8601 UTC instant by whole days, saturating at the representable range.
 *
 * 24-hour days deliberately, NOT `coerceCalendarWindowEnd`'s local days: that advances a bound
 * the caller named, while this invents one nobody named, so a DST hour is not a wrong answer
 * and the note names the resulting instant.
 */
function shiftIsoDays(iso: string, days: number): string {
  return shiftIsoMs(iso, days * 24 * 60 * 60 * 1000);
}

/**
 * Shift an ISO-8601 UTC instant by milliseconds, saturating at the representable range: the
 * request margin below pushes `endDate: "9999-12-31"` past it.
 */
function shiftIsoMs(iso: string, ms: number): string {
  const shifted = new Date(Date.parse(iso) + ms)
    .toISOString()
    .replace(/\.\d{3}Z$/, 'Z');
  return saturateInstant(shifted);
}

// The widest UTC offset any IANA zone has used (+14:00), and so how far the range SENT TO THE
// SERVER runs past the caller's window at each edge (#162). Cyrus matches an all-day value on
// its UTC day and resolves a floating time as UTC, so a narrow window loses both server-side
// (scripts/probes/calendar-window-frames.probe.mjs). `eventIntersectsWindow` then judges
// exactly.
const MAX_UTC_OFFSET_MS = 14 * 60 * 60 * 1000;

// Calendar display names are server/user data of unbounded length, so a listing of them is
// capped the way every other echoed list in this server is.
export const CALENDAR_NAME_LIST_CAP = 20;

// A calendar URL in the not-found error is offered as a `calendarId` to paste back, so the bound
// leaves room for a real one: Fastmail's prefix alone is 47 characters before the address. A longer
// one is cut, and the message says so (`cutOrAltered`). Names keep the 60-char default.
export const CALENDAR_URL_ECHO_LIMIT = 200;

/**
 * The bound on ONE broken collection's path wherever it is echoed (#136). Not a share of
 * CALENDAR_URL_ECHO_LIMIT: that is a handle to pass back, this is a path the caller can
 * only recognise, not act on.
 */
export const BROKEN_COLLECTION_PATH_ECHO_LIMIT = 160;

/**
 * How many broken collections one message names before the rest are counted. A home listing
 * that failed wholesale would otherwise put every path it holds into the note.
 */
export const BROKEN_COLLECTION_LIST_CAP = 5;

/**
 * How many copies the ambiguity messages name before the rest are counted (#101). Higher than
 * `BROKEN_COLLECTION_LIST_CAP`: a copy that is not named cannot be chosen.
 */
export const AMBIGUOUS_COPY_LIST_CAP = 12;

/**
 * The bound on ONE copy's calendar and resource URL in the ambiguity report (#101). A resource
 * url is a collection url plus a UID-derived name (120 characters allowed here), and it is the
 * handle the caller must pass back; one that is cut is read whole elsewhere (`cutOrAltered`).
 */
export const AMBIGUOUS_COPY_URL_ECHO_LIMIT = 320;

/**
 * The bound on a stored UID echoed as an id to pass back. Nothing caps a UID's length, and
 * Exchange-generated ones run past 100 hex characters, so 320 keeps every real UID whole while
 * a hostile one still cannot fill the reply.
 */
export const CALENDAR_UID_ECHO_LIMIT = 320;

/**
 * Why `echoCallerText(value, limit)` is not `value` itself, or undefined where it is. A message
 * offers a value to pass back only where it is, since the caller pastes what it is shown; otherwise
 * it names the read that gives the value whole (#357).
 */
export function unshownReason(value: string, limit?: number) {
  const clean = echoCallerText(value, Infinity);
  if (echoCallerText(value, limit) !== clean) return 'is longer than an error message shows';
  return clean === value ? undefined : 'holds a character an error message does not show';
}

/**
 * An event's id or url quoted in a result, with a note after it where `describeUntrustedAt` does not
 * show the value whole, since the caller pastes what it is shown (#368). `read` names where to get it.
 */
function quotedHandle(what: 'id' | 'url', value: string, limit: number, read = ''): string {
  const shown = describeUntrustedAt(value, limit);
  if (shown === value) return `"${shown}"`;
  const reason = shown === describeUntrustedAt(value, Infinity) ? 'holds a character a result does not show' : 'is longer than a result shows';
  return `"${shown}" (not whole: the ${what} ${reason}${read})`;
}

/** What a message that lists values to choose from adds where one of `listed` is not shown whole; '' where all are. */
function cutOrAltered(listed: Array<{ text: string; limit?: number }>, what: string, instead: string): string {
  return listed.some(({ text, limit }) => unshownReason(text, limit) !== undefined)
    ? ` At least one ${what} listed here is cut or altered, so do not pass it as shown: ${instead}.` : '';
}

/**
 * The bound on tsdav's own text inside the login refusal (#182).
 *
 * Wider than `describeUntrusted`'s 64 default because the status code sits at the END of
 * `Invalid credentials: PROPFIND <url> returned 401 Unauthorized`.
 */
export const LOGIN_FAILURE_ECHO_LIMIT = 200;

/**
 * The bound on a tsdav call's rejection (#235). With the longest standard reason phrase, tsdav's
 * text up to the body, `Collection query failed: 511 Network Authentication Required. Raw response: `,
 * is 76 characters, so a standard phrase leaves 124 for the start of the body. The phrase is
 * the server's choice; a longer one leaves less.
 */
export const DAV_REJECTION_ECHO_LIMIT = 200;

/**
 * The bound on the zone a calendar write's success sentence names (#182). Outlook writes Windows
 * display names such as "(UTC+01:00) Belgrade, Bratislava, Budapest, Ljubljana, Prague" as TZIDs.
 * The success sentence is the only place the caller learns what was written, so it gets the wider
 * bound; the refusals that name a stored zone only explain a conflict, so they keep
 * `ZONE_ECHO_LIMIT`.
 */
export const WRITTEN_ZONE_ECHO_LIMIT = 100;

/**
 * Is this entry of the calendar-home listing BROKEN — i.e. did the server fail to describe it?
 *
 * Covers both forms in tsdav's output: a failed RESPONSE (non-2xx status, no props) and a
 * failed PROPSTAT (2xx element, but tsdav keeps props from 2xx propstats only, so
 * `resourcetype` is gone).
 *
 * A MISSING resourcetype is the test, NOT an empty one: `<resourcetype/>` parses to `{}`, an
 * ordinary resource. A non-number `status` is unconfirmed, as in assertDavOk.
 */
export function isBrokenCalendarHomeEntry(entry: DAVResponse): boolean {
  const status = entry?.status;
  if (typeof status !== 'number' || status < 200 || status >= 300) return true;
  return (entry?.props as Record<string, unknown> | undefined)?.resourcetype === undefined;
}

/** An href resolved against the calendar home, or undefined when it cannot be resolved at all. */
function resolveCollectionUrl(url: string, base: string): URL | undefined {
  try {
    return new URL(url, base);
  } catch {
    return undefined;
  }
}

/**
 * The comparable form of a collection path: its SEGMENTS, each decoded on its own. Decoded
 * because the two sides may spell the address's `@` differently (`%40`); per segment because a
 * decoded `%2F` would otherwise become a separator, making `/dav/.../probe%2Fwobbly/` read as a
 * child of `/dav/.../probe/`. The decoded text is encoded again, one way, so that a segment that
 * does not decode, kept as written, never equals one whose decoded text is spelled like it:
 * `x%FF.ics` and `x%25FF.ics` are two addresses.
 */
function collectionPathSegments(pathname: string): string[] {
  return pathname
    .split('/')
    .filter(segment => segment.length > 0)
    .map(segment => {
      try {
        return encodeURIComponent(decodeURIComponent(segment));
      } catch {
        // Compare the raw text rather than losing the entry.
        return segment;
      }
    });
}

/**
 * Is `entry` a path strictly BELOW `container`? Segment arrays, never a string prefix, which
 * would put `/dav/.../personal-archive/x.ics` under `/dav/.../personal` (#136, #137).
 */
function isPathStrictlyInside(container: string[], entry: string[]): boolean {
  if (entry.length <= container.length) return false;
  return container.every((segment, i) => entry[i] === segment);
}

/**
 * Where a new record goes: `home` is the collection's address with a last slash on its path, without
 * which the file name would take the place of the collection's own, and `url` the record's. Neither
 * keeps a query or fragment of the collection's.
 */
function newRecordAddress(collectionUrl: string, filename: string, base?: string): { home: string; url: string } {
  const home = collectionUrl.replace(/[?#].*/s, '').replace(/\/?$/, '/');
  return { home, url: new URL(filename, new URL(home, base)).href };
}

/**
 * The base a relative CalDAV url is resolved against for the confinement test below. NEVER a
 * request target: it puts both sides on one origin, and makes a bare `meeting.ics` resolve
 * outside every calendar. `.invalid` is RFC 2606 reserved.
 */
const CALDAV_URL_MATCH_BASE = 'https://caldav.invalid/';

/**
 * The calendars a caller-supplied URL-shaped event id sits inside, and the resource url to ask
 * each of them for (#137).
 *
 * THE CALLER'S STRING IS NEVER ITSELF A REQUEST TARGET. Every request carries the app password,
 * so a url-shaped id is MATCHED against discovered collections (origin, then path segments) and
 * only a match produces a fetch against that known collection; anything else is not-found.
 *
 * A list because nothing forbids two discovered collections from nesting.
 */
function resolveEventUrlTargets(
  eventId: string,
  calendars: DAVCalendar[],
): Array<{ calendar: DAVCalendar; objectUrl: string }> {
  const candidate = resolveCollectionUrl(eventId, CALDAV_URL_MATCH_BASE);
  if (candidate === undefined) return [];
  const candidateSegments = collectionPathSegments(candidate.pathname);
  const targets: Array<{ calendar: DAVCalendar; objectUrl: string }> = [];
  for (const calendar of calendars) {
    const collectionUrl = typeof calendar.url === 'string' ? calendar.url.trim() : '';
    if (collectionUrl.length === 0) continue;
    const collection = resolveCollectionUrl(collectionUrl, CALDAV_URL_MATCH_BASE);
    if (collection === undefined) continue;
    if (collection.origin !== candidate.origin) continue;
    if (!isPathStrictlyInside(collectionPathSegments(collection.pathname), candidateSegments)) continue;
    targets.push({ calendar, objectUrl: candidate.href });
  }
  return targets;
}

/**
 * A record's place, however its address spells it: its origin, then each path segment decoded on
 * its own, for the reasons at `collectionPathSegments`. An empty segment counts, so a last slash
 * makes another place. The rest of the address is left to `isAnswerFor`.
 */
function addressComparisonKey(url: string): string {
  const parsed = resolveCollectionUrl(url, CALDAV_URL_MATCH_BASE);
  if (parsed === undefined) return url;
  return comparisonState([parsed.origin, ...parsed.pathname.split('/').map(segment => collectionPathSegments(segment)[0] ?? '')]);
}

/**
 * Whether an answer at the address `answered` is the one asked for at `asked`, which is what a caller
 * passed; two addresses the server gave are compared by `writtenAddress`. The spelling may differ,
 * and a server may answer a query with the resource's own href; but a query or user name the answer
 * adds makes another address, since a write would carry it. A fragment is never sent.
 */
function isAnswerFor(asked: string, answered: string): boolean {
  if (addressComparisonKey(asked) !== addressComparisonKey(answered)) return false;
  const [from, to] = [asked, answered].map(url => resolveCollectionUrl(url, CALDAV_URL_MATCH_BASE));
  return (['search', 'username', 'password'] as const).every(part => !to?.[part] || to[part] === from?.[part]);
}

/**
 * A record's address as the server wrote it, less the fragment, which is never sent. Two records are
 * the same one only where these are equal: the server may hold one at each of two spellings.
 */
function writtenAddress(url: string): string {
  const parsed = resolveCollectionUrl(url, CALDAV_URL_MATCH_BASE);
  if (parsed === undefined) return url;
  parsed.hash = '';
  return parsed.href;
}

/**
 * Whether an answer under `href` is of the record at `url`, an address the server gave or this server
 * made. Only as written (see `writtenAddress`): an expansion leaves out a record with nothing in its
 * window, so a record at another spelling can be the only one listed.
 */
function isSameRecord(url: string, href: unknown, collectionUrl: string | undefined): boolean {
  return typeof href === 'string' && writtenAddress(resolveResponseHref(href, collectionUrl)) === writtenAddress(resolveResponseHref(url, collectionUrl));
}

/**
 * Taken from tsdav's own signature so an upgrade that changes the shape surfaces here.
 */
type CalendarQueryFilters = NonNullable<Parameters<DAVClient['fetchCalendarObjects']>[0]['filters']>;

/**
 * Which hrefs a calendar-object fetch will request. Passed by EVERY `fetchCalendarObjects`
 * call in this file, so that no read reaches a record another read reports as absent (#191).
 *
 * Replaces tsdav's default `url.includes('.ics')`, which judges KIND by NAME and so cannot reach
 * a `.ICS` or extensionless resource. The VEVENT comp-filter keeps other resources out of a
 * calendar-query. The url-form multiget sends none, so there `isResolvedCalendarObject`'s
 * VEVENT test is the only guard. The collection's own url must be excluded HERE: tsdav's
 * calendar branch does not.
 */
function calendarResourceUrlFilter(collectionUrl: string | undefined): (url: string) => boolean {
  return (url: string) => Boolean(url) && !urlEquals(url, collectionUrl);
}

/**
 * The CalDAV `calendar-query` filter that asks one collection for the resources whose VEVENT
 * carries exactly this UID (#137).
 *
 * MEASURED against the live account (scripts/probes/calendar-uid-query.probe.mjs): Cyrus
 * honours the CardDAV `match-type` attribute (RFC 6352 §10.5.1) on CalDAV, and with no
 * `collation` RFC 4791's default `i;ascii-casemap` makes `equals` case-INSENSITIVE. So the
 * caller's exact-equality check on the PARSED UID is LOAD-BEARING: a loose match would invent
 * an ambiguity and freeze the writes (#101).
 *
 * xml-js escapes only `<`, `>` and `&` in `_text`, so a UID cannot inject markup; characters
 * XML cannot carry are refused before this, see XML_UNSENDABLE_CHARS.
 */
function uidEqualsFilter(uid: string, component: 'VEVENT' | 'VTODO' = 'VEVENT'): CalendarQueryFilters {
  return componentFilter(component, {
    'prop-filter': {
      _attributes: { name: 'UID' },
      'text-match': { _attributes: { 'match-type': 'equals' }, _text: uid },
    },
  });
}

/** The filter that asks for the resources holding a component. A task read must pass one: tsdav's default asks for events. */
function componentFilter(component: 'VEVENT' | 'VTODO', conditions: object = {}): CalendarQueryFilters {
  return [{
    'comp-filter': {
      _attributes: { name: 'VCALENDAR' },
      'comp-filter': { _attributes: { name: component }, ...conditions },
    },
  }] as unknown as CalendarQueryFilters;
}

/**
 * One copy of an event that a lookup RESOLVED, and the label of the calendar it was found in.
 */
interface CalendarObjectMatch {
  object: DAVCalendarObject;
  /** The record as the server holds it, where `object.data` is `onSeriesClock`'s reading of it. */
  asHeld?: string;
  calendarLabel: string;
  calendar: DAVCalendar;
}

/** One object a lookup's read answered with, and the calendar read. */
interface LookupHit {
  calendar: DAVCalendar;
  obj: DAVCalendarObject;
}

/**
 * What a lookup hands back: every copy the id resolved to, whether the caller ADDRESSED one of
 * them, and what discovery could not search.
 *
 * `matches` IS ORDERED, and the order is contract: the ADDRESSED copy first, then UID matches.
 * `get_calendar_event` returns `matches[0]`. Every match came under an address its read asked for,
 * inside the calendar read; the writes go to that address with no check of their own.
 *
 * `addressed` means the caller's string was the resource url of `matches[0]`, not merely a UID.
 * It DECIDES AMBIGUITY: an invitation sender can mint a decoy whose UID is another event's url,
 * but addressing cannot be imitated, so an addressed record is the one the reads answer with.
 * At most one copy can be addressed.
 *
 * `collision` is set when another match's UID is the string: the listing shows that record's id
 * as this url, so the writes refuse rather than act on the addressed one. `addressedUid` is the
 * addressed record's UID only where that UID reaches it alone; otherwise no id does.
 *
 * `unreadable` (#239) is every hit for the id that `isReadableHit` rejects, and every misdirected
 * one (see `UnreadableHit`): the writes refuse on any, and `getCalendarEventById` discloses those
 * that may be copies and every misdirected one. `addressedUid` is set beside it on the url path, by the same
 * reach rule as `collision`.
 */
export interface CalendarObjectLookup {
  matches: CalendarObjectMatch[];
  addressed: boolean;
  collision?: { addressedUid: string | undefined };
  unreadable: UnreadableHit[];
  /** The read of the url passed as the id gave a record of any kind, usable or not. */
  isUrlAnswered?: boolean;
  addressedUid?: string;
  brokenCollections: BrokenCollections;
}

/** Only a dry run may take a lookup already made (`found`): a write always reads its event afresh. */
type DryRunOptions = { dryRun?: false; found?: undefined } | { dryRun: true; found?: CalendarObjectLookup };

/**
 * Every character XML 1.0's `Char` excludes that SURVIVES TO THE WIRE: C0 except tab, LF and
 * CR, plus the noncharacters U+FFFE and U+FFFF. xml-js copies them raw, the server answers 400,
 * and a plain Error would read as InternalError for a value only the caller can fix, so the
 * argument is refused instead.
 *
 * DELIBERATELY NOT HERE, because each is sendable: tab, CR and LF (legal `Char`: trimmed off the
 * ends of either form, inside a UID they come back not-found, and the url form's URL parser
 * strips them); U+FDD0-U+FDEF (admitted by XML 1.0); lone surrogates (MEASURED:
 * `TextEncoder` repairs them to U+FFFD).
 */
const XML_UNSENDABLE_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/u;

/**
 * Did this throw from an addressed multiget mean "there is no resource at that href"?
 *
 * tsdav collapses every failure into `Collection query failed: <status> <statusText>. ...`, so
 * the status is the ONLY signal: 404 and 410 name an absent resource, anything else rethrows.
 * A non-Error throw is not stringified into a match. See the call site for why a whole
 * collection answering 404 is still safe.
 */
function isAddressedResourceMissing(err: unknown): boolean {
  const message = err instanceof Error ? err.message : '';
  return /^Collection query failed: 4(?:04|10)\b/.test(message);
}

/**
 * A tsdav rejection as one redacted, neutralised, bounded line inside `"…"` (#235): tsdav builds
 * its text out of the server's answer, with the reason phrase mid-sentence, so bare it could end
 * a sentence and write the next. The server's own error classes pass through by class; anything
 * else it throws is kept out of reach by position, since `davCall` encloses only the tsdav call.
 */
function renderDavRejection(err: unknown): unknown {
  if (err instanceof InvalidInputError || err instanceof PathAccessError || err instanceof McpError) return err;
  if (err instanceof UnreadableDavAnswerError) return err;
  const said = typeof err === 'string' ? err : (err as { message?: unknown } | null | undefined)?.message;
  // Inspecting an Error would print its stack, with this machine's file paths.
  const text = err instanceof Error || typeof said === 'string' ? said : inspect(err, { depth: 0 });
  return new Error(`CalDAV request failed: "${describeUntrustedAt(text, DAV_REJECTION_ECHO_LIMIT)}"`);
}

/** Await one tsdav call, rendering its rejection. Wrap the call expression and nothing else. */
async function davCall<T>(call: () => Promise<T>): Promise<T> {
  try {
    return await call();
  } catch (err) {
    throw renderDavRejection(err);
  }
}

/** The calendar name a message shows, with the url as the handle that always exists. */
function calendarLabel(calendar: DAVCalendar): string {
  return unwrapDisplayName(calendar.displayName)
    ?? (typeof calendar.url === 'string' ? calendar.url.trim() : '');
}

/**
 * A calendar-object read answered 2xx with a body that is not a complete multistatus (#239).
 * Its text must never match `isAddressedResourceMissing`, or the url fetch would swallow it.
 */
class UnreadableDavAnswerError extends Error {
  constructor(calendar: DAVCalendar) {
    super(
      // At the url bound: a nameless calendar is labelled by its url (see describeEventCopies).
      `Calendar "${echoCallerText(calendarLabel(calendar), AMBIGUOUS_COPY_URL_ECHO_LIMIT)}": the calendar server answered a read with a success `
      + 'status but a body that is not a complete WebDAV multistatus, or was not sent as XML, so what this '
      + 'calendar holds is unknown. This call fails rather than read that answer as an empty calendar. '
      + 'Nothing was changed. Retry the call; a failure that persists is the calendar server, not this request.',
    );
    this.name = 'UnreadableDavAnswerError';
  }
}

/**
 * The `fetch` EVERY calendar-object read passes (#239): tsdav reads a 2xx answer it cannot parse,
 * or one cut short, as an empty calendar, so this throws `UnreadableDavAnswerError` on one. RFC
 * 4791 sections 7.8 and 7.9 require a multistatus, so an empty body fails too. A non-2xx answer
 * passes untouched, for tsdav's own throw and `isAddressedResourceMissing`. Always a function: an
 * explicit `undefined` would override the client's `fetchOverride`. `onAnswer` gets the parsed entries of each answer passed on.
 */
function checkedReadFetch(
  client: DAVClient, calendar: DAVCalendar, onAnswer?: (entries: DAVResponse[]) => void,
): typeof globalThis.fetch {
  const baseFetch = client.fetchOverride ?? globalThis.fetch;
  return async (input, init) => {
    const response = await baseFetch(input, init);
    if (response.status < 200 || response.status > 299) return response;
    // The original goes back to tsdav: a clone loses a `url` defined on it (see discovery).
    const body = await response.clone().text();
    const entries = await readMultistatus(body, response.status, response.headers.get('content-type'), calendar.url);
    if (entries === undefined || !multistatusClosesWhole(body)) throw new UnreadableDavAnswerError(calendar);
    onAnswer?.(entries);
    return response;
  };
}

/**
 * An answer already received, as tsdav's own `davRequest` reads it; undefined when it does not read
 * as a multistatus. `davRequest` returns one stand-in entry, with `raw` and no `props`, for a parse
 * that throws, no `multistatus`, an empty body or a content type without "xml". An empty
 * multistatus gives an entry with neither, and passes.
 */
async function readMultistatus(body: string, status: number, contentType: string | null, url: string): Promise<DAVResponse[] | undefined> {
  let entries: DAVResponse[];
  try {
    entries = await davRequest({
      url,
      init: { method: 'REPORT', body: undefined },
      convertIncoming: false,
      // The `Response` constructor throws on a body for a null-body status.
      fetch: async () => new Response(status === 204 || status === 205 ? null : body, {
        status,
        headers: contentType === null ? {} : { 'content-type': contentType },
      }),
    });
  } catch {
    return undefined;
  }
  return entries.some(entry => 'raw' in entry && !('props' in entry)) ? undefined : entries;
}

/**
 * The etag of a fetched object, given its parsed `getetag` (#274). tsdav makes it with `String()`,
 * so an element it parsed as an object (an empty one, or one whose text is in CDATA) arrives as
 * "[object Object]", which a write would send as `If-Match`. Any other value stays as tsdav gave it.
 */
function readEtag(raw: unknown, etag: string | undefined): string | undefined {
  if (![raw].flat().some(value => typeof value === 'object')) return etag;
  const text = (raw as { _cdata?: unknown })._cdata;
  return typeof text === 'string' ? text : undefined;
}

/**
 * EVERY `fetchCalendarObjects` read goes through here, for `checkedReadFetch` and `readEtag`.
 *
 * tsdav makes the objects from its last answer, one per entry in order. Only an expanded query
 * drops entries first, by the url filter on an absolute href as sent and on a relative one
 * resolved, so the same filter here leaves entry and object at the same index. Where the counts
 * differ, or an object's url is not its entry's, another tsdav has paired them some other way and
 * the object gets no etag, which the writes refuse. Exported for tests.
 */
export async function readCalendarObjects(
  client: DAVClient, calendar: DAVCalendar, options: Omit<Parameters<DAVClient['fetchCalendarObjects']>[0], 'calendar' | 'urlFilter' | 'fetch'>,
  onAnswer?: (entries: DAVResponse[]) => void,
): Promise<DAVCalendarObject[]> {
  const urlFilter = calendarResourceUrlFilter(calendar.url);
  // Stays undefined only for a stubbed client that never calls the fetch.
  let entries: DAVResponse[] | undefined;
  const objects = await client.fetchCalendarObjects({
    ...options,
    calendar,
    urlFilter,
    fetch: checkedReadFetch(client, calendar, (read) => { entries = read; onAnswer?.(read); }),
  });
  if (entries === undefined) return objects;
  const kept = options.expand && !options.objectUrls
    ? entries.filter(({ href = '' }) => urlFilter(href.startsWith('http') ? href : new URL(href, calendar.url).href))
    : entries;
  return objects.map((obj, i) => {
    const isPaired = kept.length === objects.length && resolveResponseHref(kept[i].href ?? '', calendar.url) === obj.url;
    return { ...obj, etag: isPaired ? readEtag((kept[i].props as { getetag?: unknown } | undefined)?.getetag, obj.etag) : undefined };
  });
}

interface AskedRead {
  objects: DAVCalendarObject[];
  wasAsked: (obj: DAVCalendarObject) => boolean;
}

/**
 * `readCalendarObjects`, with whether each object is one asked for. `objectUrls` are what a caller
 * passed, which the server may spell another way. A query asks for the addresses its own answer
 * named, which the library then reads; those are the server's, so they match only as written (see
 * `writtenAddress`). They are unknown only for a stubbed client that never calls the fetch, and then
 * every object passes.
 */
async function readAskedObjects(
  client: DAVClient, calendar: DAVCalendar, options: { objectUrls: string[] } | { filters: CalendarQueryFilters },
): Promise<AskedRead> {
  if ('objectUrls' in options) {
    const objects = await readCalendarObjects(client, calendar, options);
    return { objects, wasAsked: ({ url }) => options.objectUrls.some(passed => isAnswerFor(passed, url)) };
  }
  let named: Set<string> | undefined;
  const objects = await readCalendarObjects(client, calendar, options, (entries) => {
    // The first answer is the query's.
    named ??= new Set(entries.map(({ href }) => writtenAddress(resolveResponseHref(href ?? '', calendar.url))));
  });
  return { objects, wasAsked: ({ url }) => named?.has(writtenAddress(url)) ?? true };
}

/**
 * Whether the root element is a `multistatus` that closes, followed only by whitespace, comments
 * and processing instructions. xml-js recovers a body cut short as if it were whole, which the
 * parse cannot show. A depth-tracking scan, not a suffix match: CDATA (event text is
 * outside-authored), comments, processing instructions and quoted attribute values are skipped,
 * so nothing inside them passes for the root's end tag.
 */
function multistatusClosesWhole(body: string): boolean {
  let i = 0;
  let depth = 0;
  let root: string | undefined;
  let closed = false;
  const skipPast = (marker: string, from: number): boolean => {
    const at = body.indexOf(marker, from);
    if (at === -1) return false;
    i = at + marker.length;
    return true;
  };
  while (i < body.length) {
    if (body[i] !== '<') {
      if (closed && !/\s/.test(body[i])) return false;
      i++;
      continue;
    }
    if (body.startsWith('<!--', i)) {
      if (!skipPast('-->', i + 4)) return false;
      continue;
    }
    if (body.startsWith('<?', i)) {
      if (!skipPast('?>', i + 2)) return false;
      continue;
    }
    if (closed) return false;
    if (body.startsWith('<![CDATA[', i)) {
      if (!skipPast(']]>', i + 9)) return false;
      continue;
    }
    const isEnd = body.startsWith('</', i);
    let j = i + (isEnd ? 2 : 1);
    const nameStart = j;
    while (j < body.length && !/[\s/>]/.test(body[j])) j++;
    const name = body.slice(nameStart, j);
    let quote: string | undefined;
    for (; j < body.length; j++) {
      const c = body[j];
      if (quote !== undefined) {
        if (c === quote) quote = undefined;
      } else if (c === '"' || c === '\'') {
        quote = c;
      } else if (c === '>') {
        break;
      }
    }
    if (j >= body.length) return false;
    const selfClosed = !isEnd && body[j - 1] === '/';
    i = j + 1;
    // A DOCTYPE before the root has no end tag and nests nothing.
    if (name.startsWith('!')) {
      if (root !== undefined) return false;
      continue;
    }
    if (isEnd) {
      depth--;
      if (depth < 0) return false;
      if (depth === 0) {
        if (name !== root) return false;
        closed = true;
      }
      continue;
    }
    if (root === undefined) {
      if (name.slice(name.indexOf(':') + 1) !== 'multistatus') return false;
      root = name;
    }
    if (selfClosed) {
      if (depth === 0) closed = true;
    } else {
      depth++;
    }
  }
  return closed;
}

/** One resource the listing re-reads: the href to ASK about, and its expanded blocks and rows. */
interface StoredReadEntry {
  requestHref: string;
  blocks: string[];
  rows: ParsedCalendarEvent[];
  object: DAVCalendarObject;
}

/**
 * Read the STORED record of every resource a listing has to ask about (#155, #257), one request
 * per calendar, before the window filter. The expansion strips what only the stored record still
 * says: a series' first instance with no sibling in the window is indistinguishable from a
 * one-off (see `parseCalendarObjects`), and every value comes back as a `Z` instant with its
 * TZID or floating marker gone (`applyStoredRecord`). One occurrence at a start two share is not
 * in it at all (`hiddenOccurrences`).
 *
 * AN INCOMPLETE ANSWER FAILS THE WHOLE LISTING: an absent `isRecurring` claims the event does
 * not repeat, and a time with no frame is shown on the wrong clock. See docs/conventions.md.
 */
async function readStoredRecords(
  client: DAVClient,
  calendar: DAVCalendar,
  entries: Map<string, Pick<StoredReadEntry, 'requestHref'>>,
): Promise<Map<string, string>> {
  const stored = new Map<string, string>();
  if (entries.size === 0) return stored;

  const responses = await davCall(() => client.calendarMultiGet({
    url: calendar.url,
    props: { 'd:getetag': {}, 'c:calendar-data': {} },
    objectUrls: [...entries.values()].map(entry => entry.requestHref),
    depth: '1',
    fetch: checkedReadFetch(client, calendar),
  }));

  for (const res of responses) {
    const href = res.href;
    if (!href) continue;
    const url = resolveResponseHref(href, calendar.url);
    if (!entries.has(url) || stored.has(url)) continue;
    const ical = readCalendarData(res);
    if (ical === undefined) continue;
    // No readable VEVENT (an empty payload or VCALENDAR) has not answered: `readsAsRecurringSeries`
    // would return false, a positive "does not repeat".
    if (extractVEventBlocks(ical).length === 0) continue;
    stored.set(url, ical);
  }

  if (stored.size < entries.size) {
    // The label is server-authored, not caller-authored, and still goes through the echo.
    throw new Error(
      `Calendar "${echoCallerText(calendarLabel(calendar))}": the follow-up read of the stored events, ` +
      `which settles whether an event repeats and what zone its times are in, did not answer for ` +
      `${entries.size - stored.size} of the ${entries.size} resources it asked about, so this listing ` +
      'cannot say which of its rows repeat or which clock their times are on. It fails rather than ' +
      'report those rows on no evidence. Retry the call; a failure that persists is the calendar ' +
      'server not answering a multiget it accepted.',
    );
  }
  return stored;
}

/**
 * `leftoversIn`, as a listing takes them: `all` as they are, and `dropped` by place, but for one whose
 * date would have no row without it. An occurrence has its row where its edited block is in the answer
 * too, or `hiddenOccurrences` gives it, and needs none where each edited copy starts outside `range`,
 * which the server was asked for.
 */
function sortedLeftovers(blocks: string[], record: ClockReading, configuredZone: string, range: { start: string; end: string }): { dropped: Set<number>; all: Set<string> } {
  const leftovers = leftoversIn(blocks, record, range);
  const hidden = new Set(leftovers.length === 0 ? [] : hiddenOccurrences(record.data, configuredZone).map(({ key }) => key));
  const isKept = ({ isBesideEdited, name, starts }: Leftover) => !isBesideEdited && !hidden.has(name) && starts.some(start => Number.isNaN(start) || isStartIn(start, range));
  return {
    dropped: new Set(leftovers.filter(of => !isKept(of)).map(({ at }) => at)),
    all: new Set(leftovers.map(({ at }) => blocks[at])),
  };
}

/** In place, since the listing holds these rows already. Returns every leftover, those dropped too. */
function dropLeftovers({ blocks, rows }: Pick<StoredReadEntry, 'blocks' | 'rows'>, record: ClockReading, configuredZone: string, range: { start: string; end: string }): Set<string> {
  const { dropped, all } = sortedLeftovers(blocks, record, configuredZone, range);
  for (const at of [...dropped].reverse()) {
    blocks.splice(at, 1);
    rows.splice(at, 1);
  }
  return all;
}

/** The blocks `dropLeftovers` would keep; all of them where the stored record cannot be read. */
async function withoutLeftovers(client: DAVClient, calendar: DAVCalendar, object: DAVCalendarObject, blocks: string[], configuredZone: string, range: { start: string; end: string }): Promise<string[]> {
  if (!object.url) return blocks;
  const url = resolveResponseHref(object.url, calendar.url);
  const asked = new Map([[url, { requestHref: toRequestHref(object.url, calendar.url) }]]);
  const record = (await readStoredRecords(client, calendar, asked).catch(() => undefined))?.get(url);
  if (record === undefined) return blocks;
  const read = onSeriesClock(record, configuredZone);
  const { dropped } = sortedLeftovers(withClockNames(blocks, read.names), read, configuredZone, range);
  return blocks.filter((_, at) => !dropped.has(at));
}

/**
 * Label a resource's listing rows from its stored record: `isRecurring` (#155),
 * `malformedStructure` judged on the stored record (#237), and, for an expanded read, each
 * row's stored frame (#257).
 *
 * The frame comes from the stored block an expanded block was made from: the override whose
 * RECURRENCE-ID names the same occurrence, else the RDATE value that produced it, else the
 * master. Cyrus's expansion (`expand_cb`, imap/http_caldav.c) converts every value to UTC and
 * strips TZID; a floating value is relabelled as UTC without being shifted, so its `Z` value's
 * clock IS the floating clock (measured: scripts/probes/calendar-window-frames.probe.mjs). The
 * expanded end is on the start's frame (`get_mydtend`, imap/ical_support.c), except where the
 * stored DTEND names its own zone beside a start that is not floating. One of `leftovers` is made
 * from the master, though an override has its name.
 */
function applyStoredRecord(entry: Pick<StoredReadEntry, 'blocks' | 'rows'>, ical: string, expanded: boolean, configuredZone: string, leftovers?: Set<string>): void {
  if (readsAsRecurringSeries(ical)) for (const row of entry.rows) row.isRecurring = true;
  if (!walkICalComponents(ical)) for (const row of entry.rows) row.malformedStructure = true;
  // `parseVEventBlocks` makes one row per expanded block, in order.
  if (!expanded || entry.rows.length !== entry.blocks.length) return;
  const storedBlocks = extractVEventBlocks(ical);
  const master = storedBlocks.find(b => !hasRecurrenceId(b));
  // Read once, not once a row: a record can hold thousands of edited occurrences.
  const overrides = new Map<string, string>();
  for (const block of storedBlocks) {
    const line = parseAllICalProperties(block, 'RECURRENCE-ID')[0];
    const key = line === undefined ? undefined : occurrenceKey(describeDateProperty(line));
    if (key !== undefined && !overrides.has(key)) overrides.set(key, block);
  }
  const stored = { master, overrides, rdates: master === undefined ? new Map<string, DatePropertyFrame>() : rdateFrames(master) };
  entry.rows.forEach((row, i) => applyStoredFrame(row, entry.blocks[i], leftovers?.has(entry.blocks[i]) ? { ...stored, overrides: new Map() } : stored, configuredZone));
}

const UTC_EVENT_VALUE = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}Z$/;

/** The first DTSTART/DTEND line of a block, classified; undefined when it has none. */
function storedFrame(block: string, key: 'DTSTART' | 'DTEND'): DatePropertyFrame | undefined {
  const line = parseAllICalProperties(block, key)[0];
  return line === undefined ? undefined : describeDateProperty(line);
}

/**
 * A key on which an expanded RECURRENCE-ID and a stored one, or an RDATE value, name the same
 * occurrence: the instant, or the date for an all-day one. A floating value is keyed on its
 * clock read as UTC, the relabelling the expansion applies. Undefined for a value in a zone
 * ICU cannot resolve, which matches nothing.
 */
function occurrenceKey(frame: DatePropertyFrame): string | undefined {
  const iso = formatICalDate(frame.value);
  if (!iso) return undefined;
  if (frame.frame === 'date') return `date:${iso}`;
  let ms: number;
  if (frame.frame === 'zoned') {
    const zone = normalizeZoneForComparison(frame.tzid!);
    if (!isUsableTimezone(zone)) return undefined;
    ms = resolveCalendarInstantMs(iso, zone);
  } else {
    ms = Date.parse(frame.frame === 'floating' ? `${iso}Z` : iso);
  }
  return Number.isNaN(ms) ? undefined : `ms:${ms}`;
}

/** The frame each RDATE value of a master is written in, by occurrence key. */
function rdateFrames(master: string): Map<string, DatePropertyFrame> {
  const frames = new Map<string, DatePropertyFrame>();
  // Each line is already unfolded.
  for (const line of parseAllICalProperties(master, 'RDATE')) {
    const boundary = findValueBoundary(line);
    if (boundary === -1) continue;
    const params = line.slice(0, boundary);
    for (const value of line.slice(boundary + 1).split(',')) {
      // A PERIOD's occurrence starts at its first half.
      const frame = describeDateProperty(`${params}:${value.split('/')[0].trim()}`);
      const key = occurrenceKey(frame);
      if (key !== undefined && !frames.has(key)) frames.set(key, frame);
    }
  }
  return frames;
}

function applyStoredFrame(
  row: ParsedCalendarEvent, expandedBlock: string,
  { master, overrides, rdates }: { master?: string; overrides: Map<string, string>; rdates: Map<string, DatePropertyFrame> }, configuredZone: string,
): void {
  const ridLine = parseAllICalProperties(expandedBlock, 'RECURRENCE-ID')[0];
  const ridKey = ridLine === undefined ? undefined : occurrenceKey(describeDateProperty(ridLine));
  let start: DatePropertyFrame | undefined;
  let end: DatePropertyFrame | undefined;
  // What the occurrence's RECURRENCE-ID is written in: the stored override's own, else the
  // value that produced the occurrence.
  let ridFrame: DatePropertyFrame | undefined;
  const override = ridKey === undefined ? undefined : overrides.get(ridKey);
  if (override) {
    start = storedFrame(override, 'DTSTART');
    end = storedFrame(override, 'DTEND');
    ridFrame = describeDateProperty(parseAllICalProperties(override, 'RECURRENCE-ID')[0]);
  } else if (master) {
    const rdate = ridKey === undefined ? undefined : rdates.get(ridKey);
    if (rdate) {
      start = rdate;
    } else {
      start = storedFrame(master, 'DTSTART');
      end = storedFrame(master, 'DTEND');
    }
    ridFrame = start;
  }
  if (ridFrame?.frame === 'floating' && row.recurrenceId !== undefined && UTC_EVENT_VALUE.test(row.recurrenceId)) {
    row.recurrenceId = row.recurrenceId.slice(0, -1);
    row.recurrenceIdZone = null;
  }

  if (override && isDayStoredAsClock(override) && (!master || startsOnADate(master))) {
    const dated = withItsDates(override);
    row.start = formatICalDate(parseICalValue(dated, 'DTSTART'));
    row.end = parseICalDuration(parseICalValue(dated, 'DURATION')!, row.start!);
    return;
  }

  // A block whose start is not a `Z` value carries its own frame, and an all-day one has none.
  if (!start || !row.start || !UTC_EVENT_VALUE.test(row.start)) return;

  if (start.frame === 'floating') {
    row.start = row.start.slice(0, -1);
    row.timeZone = null;
    if (!row.end || !UTC_EVENT_VALUE.test(row.end)) return;
    // The expansion keeps an override's UTC or zoned DTEND as a true instant; a master's end is
    // derived from its relabelled start.
    if (override && end?.frame === 'utc') return;
    if (override && end?.frame === 'zoned' && isUsableTimezone(normalizeZoneForComparison(end.tzid!))) {
      row.endTimeZone = end.tzid!.trim();
      row.endOnZone = true;
    } else {
      row.end = row.end.slice(0, -1);
    }
    return;
  }
  if (start.frame === 'zoned' && !zoneNamesEqual(start.tzid!, configuredZone)) {
    row.timeZone = start.tzid!.trim();
    row.startOnZone = true;
  }
  if (!row.end || !UTC_EVENT_VALUE.test(row.end)) return;
  const startZone = start.frame === 'zoned' ? start.tzid! : configuredZone;
  if (end?.frame === 'zoned' && !zoneNamesEqual(end.tzid!, startZone)) {
    row.endTimeZone = end.tzid!.trim();
  }
  if (row.timeZone !== undefined || row.endTimeZone !== undefined) row.endOnZone = true;
}

/**
 * A resource url in one comparable form, resolved against the collection since a DAV server may
 * write a bare path. An unresolvable href is returned as it came: its counterpart was built from
 * the same base.
 */
function resolveResponseHref(href: string, collectionUrl: string | undefined): string {
  try {
    return new URL(href, collectionUrl).href;
  } catch {
    return href;
  }
}

/**
 * A resource url as a multiget `<D:href>`: path and query, no origin, as tsdav writes its own.
 */
function toRequestHref(url: string, collectionUrl: string | undefined): string {
  try {
    const resolved = new URL(url, collectionUrl);
    return resolved.pathname + resolved.search;
  } catch {
    return url;
  }
}

/** The iCalendar payload of a `calendar-data` prop, which tsdav hands back CDATA-wrapped or bare. */
function readCalendarData(res: DAVResponse): string | undefined {
  const data = (res.props as { calendarData?: unknown } | undefined)?.calendarData;
  if (typeof data === 'string') return data;
  const cdata = (data as { _cdata?: unknown } | undefined)?._cdata;
  return typeof cdata === 'string' ? cdata : undefined;
}

/** A resource's own UID, trimmed as the lookup compares it; undefined when it has none. */
function ownUid(obj: DAVCalendarObject): string | undefined {
  return parseICalValue(extractVEvent(obj.data || '') ?? '', 'UID')?.trim();
}

/**
 * The resolved copies as a caller sees them (#101). `object.url` is safe here because
 * `isResolvedCalendarObject` admitted only matches that carry one.
 */
function matchesToCopies(matches: CalendarObjectMatch[]): CalendarEventCopy[] {
  return matches.map(m => ({ calendar: m.calendarLabel, url: m.object.url }));
}

/**
 * Did this resource come back COMPLETE enough to be acted on?
 *
 * One rule for every tool and both resolution paths: a url (the write's address), a parseable
 * VEVENT (what the recurrence refusal reads; without it a series passes as "not recurring"),
 * and an etag (tsdav's `cleanupFalsy` drops an empty `If-Match`, so the delete would be
 * unconditional). Measured present on every live match
 * (`scripts/probes/calendar-uid-query.probe.mjs`, step 2). The VEVENT requirement is also what
 * keeps non-event resources out of the url-form path (see `calendarResourceUrlFilter`), so it
 * must not be relaxed for a read-only caller.
 */
function isResolvedCalendarObject(obj: DAVCalendarObject): boolean {
  if (typeof obj.url !== 'string' || obj.url.trim().length === 0) return false;
  if (typeof obj.etag !== 'string' || obj.etag.trim().length === 0) return false;
  if (typeof obj.data !== 'string') return false;
  return extractVEventBlocks(obj.data).length > 0;
}

/**
 * The writes' rule for a hit the server matched to the id (#239): READABLE only with its data
 * as a string (tsdav leaves it undefined for a failed `calendar-data` propstat and makes it `{}`
 * for an empty element), a VEVENT in it with a UID, its url and its etag. Update, delete
 * and respond refuse on any other hit.
 */
function isReadableHit(obj: DAVCalendarObject): boolean {
  const uid = isResolvedCalendarObject(obj) ? ownUid(obj) : undefined;
  return uid !== undefined && uid !== '';
}

/** A hit a lookup could not use, as the refusal names it. */
interface UnreadableHit extends CalendarEventCopy {
  /**
   * It would be a match, or is any record from the read of the caller's url, but came under an
   * address that was not asked for or is not strictly inside the calendar read (#347): an answer
   * that names a wrong address cannot be trusted about what the calendar holds, so it stands even
   * where another read returned that address whole. It is not the record at the url the caller
   * passed, so never `addressed`.
   */
  misdirected: boolean;
  /** The url the caller passed, fetched and not returned whole. */
  addressed: boolean;
  /** The hit sits at its calendar's own url, which names the collection, so it is not a record. */
  wholeAnswer: boolean;
  /** The UID its data holds, where that parses. */
  ownUid: string | undefined;
  /**
   * Its url lies under the calendar it was read from. The server chooses a response's href, so the
   * read names no url outside it, nor does the refusal of a misdirected record.
   */
  insideCalendar: boolean;
}

/**
 * Whether a non-blank `url` lies strictly under the collection `calendarUrl`. Nothing is under a blank
 * one: the library never gives one, but where a write goes does not rest on that.
 */
function isInsideCalendar(url: string, calendarUrl: unknown): boolean {
  if (typeof calendarUrl !== 'string' || calendarUrl.trim() === '') return false;
  const collection = resolveCollectionUrl(calendarUrl.trim(), CALDAV_URL_MATCH_BASE);
  if (collection === undefined) return false;
  const entry = resolveCollectionUrl(url, collection.href);
  return entry?.origin === collection.origin
    && isPathStrictlyInside(collectionPathSegments(collection.pathname), collectionPathSegments(entry.pathname));
}

/** See `UnreadableHit.wholeAnswer`. */
function isCalendarsOwnAddress(url: string, calendar: DAVCalendar): boolean {
  return addressComparisonKey(url) === addressComparisonKey(calendar.url);
}

/**
 * See `UnreadableHit.misdirected`. Asked only of an object that has a url, and of each answer by
 * itself, before any is dropped as already read.
 */
function isMisdirected(calendar: DAVCalendar, { wasAsked }: AskedRead, obj: DAVCalendarObject): boolean {
  return !wasAsked(obj) || !isInsideCalendar(obj.url, calendar.url);
}

function sortUidAnswers(answers: Array<{ calendar: DAVCalendar; read: AskedRead }>, uid: string) {
  const holders: LookupHit[] = [];
  // Matched by the server, but the exact check below cannot dismiss what it cannot read (#239).
  const unreadableHolders: LookupHit[] = [];
  const misdirectedHolders: LookupHit[] = [];
  for (const { calendar, read } of answers) {
    for (const obj of read.objects) {
      if (!isReadableHit(obj)) unreadableHolders.push({ calendar, obj });
      // LOAD-BEARING: the server matches case-insensitively; see `uidEqualsFilter`.
      else if (ownUid(obj) === uid) (isMisdirected(calendar, read, obj) ? misdirectedHolders : holders).push({ calendar, obj });
    }
  }
  return { holders, unreadableHolders, misdirectedHolders };
}

/** The misdirected records of a lookup's reads, one entry per calendar and address as written. */
function misdirectedHits(found: LookupHit[]): UnreadableHit[] {
  const hits = new Map<string, UnreadableHit>();
  for (const { calendar, obj } of found) {
    const entry = comparisonState([calendar.url, writtenAddress(obj.url)]);
    if (hits.has(entry)) continue;
    hits.set(entry, {
      calendar: calendarLabel(calendar),
      url: obj.url,
      misdirected: true,
      addressed: false,
      // Neither is read of a misdirected record.
      wholeAnswer: false,
      ownUid: undefined,
      insideCalendar: isInsideCalendar(obj.url, calendar.url),
    });
  }
  return [...hits.values()];
}

/** A copy `get_calendar_event` discloses; `url` is absent where it is not inside its calendar. */
export interface UnusableCopy {
  calendar: string;
  url?: string;
  /** Present on a misdirected record alone (see `UnreadableHit`). */
  misdirected?: true;
}

function toUnusableCopy({ calendar, url, insideCalendar, misdirected }: UnreadableHit): UnusableCopy {
  return { calendar, ...(insideCalendar ? { url } : {}), ...(misdirected ? { misdirected } : {}) };
}

/** The disclosed copies as `describeEventCopies` writes them, at the same bounds. */
export function describeUnusableCopies(copies: UnusableCopy[]): string {
  const unnamed = (c: UnusableCopy) => `(at an address ${c.misdirected ? 'not inside' : 'outside'} that calendar)`;
  const listed = copies
    .slice(0, AMBIGUOUS_COPY_LIST_CAP)
    .map(c => `"${echoCallerText(c.calendar, AMBIGUOUS_COPY_URL_ECHO_LIMIT)}" `
      + (c.url === undefined
        ? unnamed(c)
        : `("${echoCallerText(c.url, AMBIGUOUS_COPY_URL_ECHO_LIMIT)}")`))
    .join(', ');
  const more = copies.length > AMBIGUOUS_COPY_LIST_CAP ? `, …and ${copies.length - AMBIGUOUS_COPY_LIST_CAP} more` : '';
  return `${listed}${more}`;
}

/** What is true of every misdirected record, after "the" and before a full stop. */
export function describeMisdirected(copies: UnusableCopy[]): string {
  const what = copies.length === 1
    ? 'server answered the read of a calendar with a record at an address that was not asked for or is not inside that calendar'
    : `server answered the reads of its calendars with ${copies.length} records, each at an address that was not asked for or is not inside the calendar read`;
  return `${what}: ${describeUnusableCopies(copies)}`;
}

/**
 * The collections inside `homeUrl`'s own PROPFIND answer that failed to list (#136).
 *
 * An entry qualifies when its href is strictly UNDER the home (origin and path) and
 * `isBrokenCalendarHomeEntry` says so. The positional test keeps a REQUEST-level failure, whose
 * pseudo-entry carries the request URL or no href, out of this list: that is a whole-discovery
 * failure (#100), reported by `discoverCalendars`. The origin test stops a foreign absolute href
 * being echoed as the caller's.
 */
export function findBrokenCalendarHomeCollections(entries: DAVResponse[], homeUrl: string): BrokenCollections {
  const home = resolveCollectionUrl(homeUrl, homeUrl);
  // Silence is the safe direction: a missed disclosure, never a healthy collection reported.
  if (home === undefined) return [];
  const homeSegments = collectionPathSegments(home.pathname);
  const broken: string[] = [];
  const seen = new Set<string>();
  for (const entry of entries) {
    const href = typeof entry?.href === 'string' ? entry.href.trim() : '';
    if (href.length === 0) continue;
    const resolved = resolveCollectionUrl(href, homeUrl);
    if (resolved === undefined) continue;
    if (resolved.origin !== home.origin) continue;
    if (!isPathStrictlyInside(homeSegments, collectionPathSegments(resolved.pathname))) continue;
    if (!isBrokenCalendarHomeEntry(entry)) continue;
    if (seen.has(resolved.href)) continue;
    seen.add(resolved.href);
    broken.push(resolved.href);
  }
  return broken;
}

/**
 * The result field, ABSENT when nothing broke, as the window clamp is.
 */
function asBrokenCollectionsField(broken: BrokenCollections): BrokenCollections | undefined {
  return broken.length > 0 ? broken : undefined;
}

/** What discovery hands back internally: the library's list, plus what failed beside it. */
interface DiscoveredCalendars {
  calendars: DAVCalendar[];
  brokenCollections: BrokenCollections;
}

/**
 * The bytes of one DAV answer, kept so the detection can re-read exactly what tsdav parsed.
 * No `statusText`: nothing reads it, and the `Response` constructor throws on a malformed one.
 */
interface CapturedDavAnswer {
  body: string;
  status: number;
  contentType: string | null;
}

/**
 * Re-parse a captured calendar-home answer and report its broken collections (#136).
 *
 * TSDAV'S OWN parse, via a `fetch` override that replays the captured bytes, so the detection
 * sees exactly what `fetchCalendars` saw. A parse that fails reports nothing broken rather than
 * throwing: most likely it was never a multistatus, which `discoverCalendars` already reports.
 */
async function brokenCollectionsInAnswer(captured: CapturedDavAnswer, homeUrl: string): Promise<BrokenCollections> {
  let entries: DAVResponse[];
  try {
    entries = await davRequest({
      url: homeUrl,
      // Nothing is sent; `convertIncoming: false` stops the builder serialising an absent body.
      init: { method: 'PROPFIND', body: undefined },
      convertIncoming: false,
      fetch: async () => new Response(captured.body, {
        status: captured.status,
        headers: captured.contentType === null ? {} : { 'content-type': captured.contentType },
      }),
    });
  } catch {
    return [];
  }
  return findBrokenCalendarHomeCollections(entries, homeUrl);
}

/**
 * The part of the broken-collection disclosure TRUE OF EVERY COUNT (#136), exported so the tool
 * descriptions quote a string that always prints; the subject before it varies with the count.
 */
export const BROKEN_COLLECTION_PHRASE = 'in the calendar list failed to list';

/** The count-dependent pieces of the disclosure, built once for both places that write it. */
export interface BrokenCollectionSummary {
  /** "a collection in the calendar list failed to list" / "3 collections in the calendar …". */
  subject: string;
  /** The capped, echoed path list: `"a", "b", …and 2 more`. */
  paths: string;
  /** The sentence bounding what the disclosure may claim, agreeing in number with `subject`. */
  disclaimer: string;
  /** Whether more than one collection is named — every pronoun beside this follows it. */
  plural: boolean;
}

/**
 * The shared half of the broken-collection disclosure: the subject, the capped path list, and
 * the sentence bounding what may be claimed (#136).
 *
 * ONE BUILDER for both surfaces, the returned note (response-formatters.ts) and a THROWN clause,
 * so the count-dependent wording cannot drift. Neither may upgrade "collection" to "calendar"
 * (see `BrokenCollections`). Each path is echoed as a value, never the finished sentence
 * (docs/conventions.md).
 */
export function summariseBrokenCollections(broken: BrokenCollections, noun: 'calendar' | 'task list' = 'calendar'): BrokenCollectionSummary {
  const shown = broken
    .slice(0, BROKEN_COLLECTION_LIST_CAP)
    .map(p => `"${echoCallerText(p, BROKEN_COLLECTION_PATH_ECHO_LIMIT)}"`)
    .join(', ');
  const more = broken.length > BROKEN_COLLECTION_LIST_CAP
    ? `, …and ${broken.length - BROKEN_COLLECTION_LIST_CAP} more`
    : '';
  const plural = broken.length !== 1;
  const phrase = noun === 'calendar' ? BROKEN_COLLECTION_PHRASE : 'in the account failed to list';
  return {
    subject: plural
      ? `${broken.length} collections ${phrase}`
      : `a collection ${phrase}`,
    paths: `${shown}${more}`,
    disclaimer: plural
      ? `The failure destroyed their names and their types, so it cannot be said whether they were ${noun}s.`
      : `The failure destroyed its name and its type, so it cannot be said whether it was a ${noun}.`,
    plural,
  };
}

/**
 * The clause naming broken collections inside a THROWN message (#136), worded as an aside: the
 * caller's own problem in front of it may well be the real one.
 */
function describeBrokenCollections(broken: BrokenCollections | undefined, noun?: 'task list'): string {
  if (!broken || broken.length === 0) return '';
  const s = summariseBrokenCollections(broken, noun);
  return ` Separately, ${s.subject}, so nothing in ${s.plural ? 'them' : 'it'} could be read: `
    + `${s.paths}. ${s.disclaimer}`;
}

/**
 * The display name of Fastmail's hidden task collection, which `list_calendars` and the
 * not-found error both hide.
 */
const HIDDEN_TASK_CALENDAR_NAME = 'DEFAULT_TASK_CALENDAR_NAME';

/**
 * The one place a DAV `displayName` is turned into a name: tsdav types it `string`, but hands
 * through whatever xml-js produced (`fetchCalendars`, tsdav 2.3.1). MEASURED shapes:
 *
 *   <displayname>Work</displayname>                 "Work"          a plain string
 *   <displayname>2026</displayname>                 2026            a NUMBER
 *   <displayname>true</displayname>                 true            a BOOLEAN
 *   <displayname><![CDATA[2026]]></displayname>     "2026"          a STRING, not a number
 *   <displayname/>  or  <displayname></displayname> {}              an EMPTY OBJECT
 *   <D:displayname xml:lang="en"/>                  {_attributes:…} an OBJECT
 *   <displayname>A</displayname> twice              ['A','B']       an ARRAY
 *   (property absent)                               undefined
 *
 * `{_cdata}` and `{_text}` are DEFENSIVE only: tsdav flattens both today, so do not build a
 * fixture believing them reachable.
 *
 * tsdav's `nativeType` coerces numeric or boolean TEXT (not CDATA), lossily: `1e3` arrives as
 * 1000. The invariant kept is that the returned name resolves when passed back as `calendarId`,
 * since both sides come through here. `String({})` is a truthy "[object Object]", which is why
 * this exists. An ARRAY (duplicate elements) is deliberately undefined, not "A,B". No fallback
 * lives here: each call site degrades differently.
 */
export function unwrapDisplayName(raw: unknown): string | undefined {
  const scalar =
    typeof raw === 'object' && raw !== null
      ? (raw as { _cdata?: unknown; _text?: unknown })._cdata ??
        (raw as { _text?: unknown })._text
      : raw;
  if (typeof scalar === 'string') {
    const trimmed = scalar.trim();
    return trimmed.length > 0 ? trimmed : undefined;
  }
  // A parser-typed name is still the user's name for the calendar.
  if (typeof scalar === 'number' && Number.isFinite(scalar)) return String(scalar);
  if (typeof scalar === 'boolean') return String(scalar);
  return undefined;
}

/**
 * The collections the event tools read, write and name: not one that declares a component set
 * without events (a task list), nor the one hidden by name. A collection that declares no set is
 * kept, since CalDAV lets it hold any component, events included.
 */
function selectableCalendars(calendars: DAVCalendar[]): DAVCalendar[] {
  return calendars.filter(({ displayName, components }) =>
    unwrapDisplayName(displayName) !== HIDDEN_TASK_CALENDAR_NAME && (!components?.length || components.includes('VEVENT')));
}

/**
 * The task lists: the collections that declare they hold tasks (#197). One that declares no set is
 * not one, though CalDAV lets it hold any component; the event tools offer it.
 */
function taskLists(collections: DAVCalendar[]): DAVCalendar[] {
  return collections.filter(({ components }) => components?.includes('VTODO'));
}

const CALENDAR_ID_READ = 'call list_calendars and pass that calendar\'s `id` as calendarId';
const TASK_LIST_URL_READ = 'call list_task_lists and pass that list\'s `url` as listId';

/** Collections as a refusal offers them, quoted and capped, '' for none; `unshown` is what `cutOrAltered` adds. */
function namedCollections(collections: DAVCalendar[], instead: string): { names: string; unshown: string } {
  // A nameless collection is listed by its URL, an id that works, at the URL bound.
  const entries = collections
    .map(c => {
      const name = unwrapDisplayName(c.displayName);
      if (name !== undefined) return { text: name, limit: undefined };
      const url = typeof c.url === 'string' ? c.url.trim() : '';
      return url.length > 0 ? { text: url, limit: CALENDAR_URL_ECHO_LIMIT } : undefined;
    })
    .filter((e): e is { text: string; limit: number | undefined } => e !== undefined);
  const listed = entries.slice(0, CALENDAR_NAME_LIST_CAP);
  const shown = listed
    .map(e => `"${echoCallerText(e.text, e.limit)}"`)
    .join(', ');
  const more = entries.length > CALENDAR_NAME_LIST_CAP ? `, …and ${entries.length - CALENDAR_NAME_LIST_CAP} more` : '';
  return { names: `${shown}${more}`, unshown: cutOrAltered(listed, 'name or url', instead) };
}

/**
 * The one "no calendar matched that id" error, raised by BOTH the read and the write path.
 *
 * Names are matched CASE-SENSITIVELY, so the available names are listed for the caller to fix
 * the spelling. The listing is filtered HERE so neither path can advertise the hidden task
 * collection.
 *
 * `broken` (#136): a collection that failed to list has no name and no calendar entry, so any
 * id aimed at it lands here; naming the broken paths stops the miss reading as proof the
 * calendar does not exist.
 */
function calendarNotFoundError(
  calendarId: unknown,
  available: DAVCalendar[],
  broken?: BrokenCollections,
): InvalidInputError {
  const { names, unshown } = namedCollections(selectableCalendars(available), CALENDAR_ID_READ);
  const listing = names === '' ? '' : ` Available calendars: ${names}.${unshown}`;
  // Quoted so an empty or blank value is visible; at the URL bound because the rejected value is
  // often a mistyped URL, which 60 characters would not distinguish.
  return new InvalidInputError(
    `Calendar not found: "${echoCallerText(calendarId, CALENDAR_URL_ECHO_LIMIT)}". calendarId takes either a calendar's URL ` +
    '(its `id` from list_calendars) or its display name, and the name is matched case-sensitively; ' +
    'surrounding whitespace is ignored on both sides, and list_calendars reports the trimmed name.' +
    `${listing}${describeBrokenCollections(broken)}`,
  );
}

/**
 * The refusal BOTH calendar paths raise when a `calendarId` NAMES more than one calendar
 * (#173), written once so a read and a write state a single rule.
 *
 * A display name is not unique per account (a shared calendar is named by its owner), and
 * neither a union nor a first pick says which calendar was meant.
 *
 * THE WAY OUT IS THE URL, which cannot be made ambiguous: the resolver tries the url form FIRST,
 * so a decoy calendar whose NAME spells another's url cannot make the remedy circular. Same
 * rule as `ambiguousEventIdError` (#101); see docs/conventions.md.
 */
function ambiguousCalendarNameError(
  calendarId: unknown,
  matches: DAVCalendar[],
  broken?: BrokenCollections,
): InvalidInputError {
  // The same caps and bounds as `calendarNotFoundError`. Deliberately NOT
  // `AMBIGUOUS_COPY_URL_ECHO_LIMIT`: these are COLLECTION urls, which `list_calendars` always
  // hands back whole. A name is not checked by `cutOrAltered`: its url is offered beside it.
  const listed = matches.slice(0, CALENDAR_NAME_LIST_CAP);
  const shown = listed
    .map(c => `"${echoCallerText(unwrapDisplayName(c.displayName), undefined)}" ("${echoCallerText(c.url, CALENDAR_URL_ECHO_LIMIT)}")`)
    .join(', ');
  const more = matches.length > CALENDAR_NAME_LIST_CAP
    ? `, …and ${matches.length - CALENDAR_NAME_LIST_CAP} more`
    : '';
  // Double-quoted because the echo's neutralisation protects only double-quoted spans.
  //
  // THE BROKEN-COLLECTION CLAUSE IS NOT OPTIONAL (#136): an unsearched collection may hold one
  // more calendar of that name, so the account-wide count would read as complete.
  return new InvalidInputError(
    `The calendarId "${echoCallerText(calendarId, CALENDAR_URL_ECHO_LIMIT)}" names ${matches.length} calendars ` +
    'in this account, and this server will not guess which one you mean. ' +
    `The calendars are: ${shown}${more}. ` +
    "Pass that calendar's URL (its `id` from list_calendars) as calendarId instead — a calendar URL " +
    'addresses exactly one collection, whatever else carries that display name, and this parameter ' +
    `accepts a URL wherever it accepts a name.${cutOrAltered(listed.map(c => ({ text: c.url, limit: CALENDAR_URL_ECHO_LIMIT })), 'url', CALENDAR_ID_READ)}`
    + describeBrokenCollections(broken),
  );
}

/**
 * Resolve a `calendarId` to EXACTLY ONE calendar, or refuse: the one rule for the read and
 * write paths (#173). The read path's read-everything branch is deliberately outside it.
 *
 * FAIL-CLOSED ON AN EMPTY VALUE. The name arm cannot match a blank, but the URL comparison is
 * raw, so it is GUARDED: a calendar with an empty url would otherwise be addressed by an empty
 * `calendarId`. The read path's presence test must also stop an empty value reaching here.
 */
function resolveCalendarTarget(
  calendarId: unknown,
  selectable: DAVCalendar[],
  broken?: BrokenCollections,
): DAVCalendar {
  const matched = matchCollections(calendarId, selectable);
  // A miss must throw: an empty read would answer "you are free" because of a typo.
  if (matched.length === 0) throw calendarNotFoundError(calendarId, selectable, broken);
  if (matched.length > 1) throw ambiguousCalendarNameError(calendarId, matched, broken);
  return matched[0]!;
}

/** `resolveCalendarTarget`'s match, for a task list too: the one collection the id is the url of, else every one it names. */
function matchCollections(id: unknown, selectable: DAVCalendar[]): DAVCalendar[] {
  const requested = typeof id === 'string' ? id.trim() : id;
  // BOTH SIDES through the same normaliser: tsdav delivers a calendar called "2026" as a number.
  const requestedName = unwrapDisplayName(requested);

  // ADDRESSED BEATS NAMED, in a SEPARATE PASS (see ambiguousCalendarNameError).
  const addressed = selectable.find(
    c => typeof c.url === 'string' && c.url.length > 0 && c.url === requested,
  );
  if (addressed) return [addressed];
  return requestedName === undefined
    ? []
    : selectable.filter(c => unwrapDisplayName(c.displayName) === requestedName);
}

// ---- Task lists and tasks as the server holds them (#197) ----
//
// What a stored task means is decided in task-record.ts. Every message here speaks of tasks: the
// event tools' own refusals name calendarId, eventId and list_calendar_events.

/** A task list. `name` is its url where it has no name of its own, so either is a `listId`. */
export interface TaskList {
  name: string;
  url: string;
}

/** A task as the server gave it. `data` or `version` is absent where the server sent none, and then it is not written. */
export interface TaskRecord {
  list: TaskList;
  url: string;
  version?: string;
  data?: string;
}

const asTaskList = (list: DAVCalendar): TaskList => ({ name: calendarLabel(list), url: list.url });

function asTaskRecord(list: DAVCalendar, { url, etag, data }: DAVCalendarObject): TaskRecord {
  const text = (value: unknown) => (typeof value === 'string' && value.trim() !== '' ? value : undefined);
  const [version, stored] = [text(etag), text(data)];
  return { list: asTaskList(list), url, ...(version !== undefined && { version }), ...(stored !== undefined && { data: stored }) };
}

/**
 * A name as these tools would show it once stored, by the library's own writer and parser: text
 * that looks like a number or a boolean, or that holds an entity, comes back as something else.
 */
async function nameAsShown(name: string): Promise<string | undefined> {
  const [entry] = await davRequest({
    url: CALDAV_URL_MATCH_BASE,
    init: { method: 'PROPFIND', namespace: 'd', body: { multistatus: { response: { propstat: { prop: { displayname: name } } } } } },
    fetch: async (_url, init) => new Response(init?.body, { status: 207, headers: { 'content-type': 'application/xml' } }),
  });
  return unwrapDisplayName(entry.props?.displayname);
}

const quotedList = ({ name, url }: TaskList) => `"${echoCallerText(name, CALENDAR_URL_ECHO_LIMIT)}" ("${echoCallerText(url, CALENDAR_URL_ECHO_LIMIT)}")`;

function capped<T>(items: T[], cap: number, show: (item: T) => string): string {
  return `${items.slice(0, cap).map(show).join(', ')}${items.length > cap ? `, …and ${items.length - cap} more` : ''}`;
}

function resolveTaskListTarget(listId: unknown, lists: DAVCalendar[], broken: BrokenCollections): DAVCalendar {
  const matched = matchCollections(listId, lists);
  if (matched.length === 1) return matched[0];
  const asked = `"${echoCallerText(listId, CALENDAR_URL_ECHO_LIMIT)}"`;
  const brokenClause = describeBrokenCollections(broken, 'task list');
  if (matched.length > 1) {
    const unshown = cutOrAltered(matched.slice(0, CALENDAR_NAME_LIST_CAP).map(c => ({ text: c.url, limit: CALENDAR_URL_ECHO_LIMIT })), 'url', TASK_LIST_URL_READ);
    throw new InvalidInputError(
      `The listId ${asked} names ${matched.length} task lists, and this server will not guess which one you mean: `
      + `${capped(matched.map(asTaskList), CALENDAR_NAME_LIST_CAP, quotedList)}. Pass the url of the one you mean as listId.${unshown}${brokenClause}`,
    );
  }
  const { names, unshown } = namedCollections(lists, TASK_LIST_URL_READ);
  throw new InvalidInputError(
    `Task list not found: ${asked}. listId takes a task list's url or its name, both from list_task_lists, and a name is matched case-sensitively.`
    + `${names === '' ? ' There are no task lists; create_task_list makes one.' : ` The task lists are: ${names}.${unshown}`}${brokenClause}`,
  );
}

function taskReadError(err: unknown, list: DAVCalendar): unknown {
  if (!(err instanceof UnreadableDavAnswerError)) return renderDavRejection(err);
  return new Error(
    `The server answered a read of the task list "${echoCallerText(calendarLabel(list), CALENDAR_URL_ECHO_LIMIT)}" with a success status but not with a whole `
    + 'answer, so what the list holds is unknown. Nothing was changed. Try the call again; a failure that persists is the server, not this request.',
  );
}

/**
 * EVERY read of stored tasks: the records one list answers with, those that `isTaskRecord` leaves
 * out included. A write goes to the address a record came under, so a record from any address but
 * those asked for, or outside the list, fails the read. A url with nothing at it gives none.
 */
async function readTaskRecords(client: DAVClient, list: DAVCalendar, options: { objectUrls: string[] } | { filters: CalendarQueryFilters }): Promise<TaskRecord[]> {
  let read: AskedRead;
  try {
    read = await readAskedObjects(client, list, options);
  } catch (err) {
    if ('objectUrls' in options && isAddressedResourceMissing(err)) return [];
    throw taskReadError(err, list);
  }
  const { objects, wasAsked } = read;
  if (!objects.every(obj => wasAsked(obj) && resolveEventUrlTargets(obj.url, [list]).length > 0)) {
    throw new Error(
      `The server answered a read of the task list "${echoCallerText(calendarLabel(list), CALENDAR_URL_ECHO_LIMIT)}" with an address it was not asked for, `
      + 'so nothing was changed. Try the call again, with any task\'s url spelled as list_tasks gives it.',
    );
  }
  return objects.map(obj => asTaskRecord(list, obj));
}

/** False only for a record that holds an event and no task. */
const isTaskRecord = ({ data }: TaskRecord) => countBlocks(data, 'VTODO') > 0 || countBlocks(data, 'VEVENT') === 0;

const quotedTask = ({ url }: TaskRecord) => `The task at "${echoCallerText(url, AMBIGUOUS_COPY_URL_ECHO_LIMIT)}"`;

/**
 * The version a write of this task presents. Refused without one: tsdav drops an empty condition,
 * and `*` holds for any record, so the write would replace whatever is there.
 */
function taskVersion(task: TaskRecord): string {
  if (task.version !== undefined && !['', '*'].includes(task.version.trim())) return task.version;
  throw new Error(`${quotedTask(task)} was read without the version that shows whether it has changed since, so it cannot be written safely and nothing was changed. Try the call again.`);
}

/**
 * Send one write of a task or a task list: undefined once the server has accepted it, else what
 * went wrong. `none` closes the message of a write the server refused, and `unsure` that of one it
 * may yet have done. `refusals` words a status of its own. A 207 is one it may have done: it should
 * list what failed, but a server can send one after doing the write.
 */
async function taskWriteFailure(
  action: string, send: () => Promise<unknown>, { none, unsure, refusals = {} }: { none: string; unsure: string; refusals?: Record<number, string> },
): Promise<string | undefined> {
  let answer: unknown;
  try {
    answer = await davCall(send);
    assertDavOk(answer, action);
    if (![answer].flat().some(result => (result as { status?: unknown }).status === 207)) return undefined;
    return `Failed to ${action}: the server answered with a list of results (207), which does not settle whether it was done. ${unsure}`;
  } catch (err) {
    const status = ([answer].flat()[0] as { status?: unknown } | undefined)?.status;
    const { message } = err as Error;
    if (typeof status !== 'number' || status < 300 || status >= 500) return `${message}. ${unsure}`;
    return refusals[status] ?? `${message}. ${none}`;
  }
}

const LOOK_FIRST = 'Look at it with list_tasks before trying again.';

const changedSince = (task: TaskRecord, undone: string): Record<number, string> => {
  const gone = `${quotedTask(task)} is no longer there, so ${undone}. List the tasks again.`;
  return { 412: `${quotedTask(task)} has changed since it was read, so ${undone}. Read it again with list_tasks, then repeat the call.`, 404: gone, 410: gone };
};

/**
 * The one "no event matched that id" error, raised by get/update/delete/respond alike.
 *
 * Carries the broken-collection clause (#136): an unsearched collection may hold the record.
 *
 * `eventId` is echoed so it cannot forge a " Separately, a collection ..." clause of its own:
 * the echo, not the quotes, keeps it inside the one quote pair. At the URL bound because the
 * id is often a resource url.
 */
function eventNotFoundError(eventId: string, broken?: BrokenCollections): InvalidInputError {
  return new InvalidInputError(
    `Calendar event not found: "${echoCallerText(eventId, CALENDAR_URL_ECHO_LIMIT)}"${describeBrokenCollections(broken)}`,
  );
}

/**
 * `get_calendar_event`'s answer where the id matched only records it could not use (#239): a
 * record is there, so "not found" would be false. "Could not use as this event" because the hits
 * include records read whole but unusable, a task among them. Misdirected records are told apart,
 * since their fault is the address, whatever else they lack.
 */
function unusableMatchError(eventId: string, hits: UnusableCopy[], broken?: BrokenCollections): Error {
  const lead = `The event id "${echoCallerText(eventId, CALENDAR_URL_ECHO_LIMIT)}"`;
  const misdirected = hits.filter(h => h.misdirected);
  const unusable = hits.filter(h => !h.misdirected);
  const elsewhere = misdirected.length > 0 && `${describeMisdirected(misdirected)}. A retry helps only if the server then answers otherwise.`;
  const matched = unusable.length > 0 && `${lead} matched `
    + `${unusable.length === 1 ? 'a record' : `${unusable.length} records`} this server could not use as this event: `
    + `${describeUnusableCopies(unusable)}. A retry helps only if the server failed to send the record whole.`;
  const alone = matched || `${lead} found no record this server could use as this event: the ${elsewhere}`;
  const text = matched && elsewhere ? `${matched} Also, the ${elsewhere}` : alone;
  return new Error(text + describeBrokenCollections(broken));
}

/**
 * One copy of an event as a CALLER sees it. The url is the point: it is the only thing that
 * picks out one copy of a duplicated id.
 */
export interface CalendarEventCopy {
  /** The calendar's display name, falling back to its url where the collection has none. */
  calendar: string;
  /** This copy's own resource url — the handle that names it and no other. */
  url: string;
}

/**
 * The copies an id resolved to, for the write refusal and the read disclosure alike. Every
 * value is untrusted, so each is echoed inside DOUBLE quotes (#190).
 */
export function describeEventCopies(copies: CalendarEventCopy[]): string {
  const listed = copies
    .slice(0, AMBIGUOUS_COPY_LIST_CAP)
    // BOTH fields at the url bound: `calendar` may be a nameless collection's url, and at 60
    // characters every such calendar would render identically.
    .map(c => `"${echoCallerText(c.calendar, AMBIGUOUS_COPY_URL_ECHO_LIMIT)}" ("${echoCallerText(c.url, AMBIGUOUS_COPY_URL_ECHO_LIMIT)}")`)
    .join(', ');
  const more = copies.length > AMBIGUOUS_COPY_LIST_CAP
    ? `, …and ${copies.length - AMBIGUOUS_COPY_LIST_CAP} more`
    : '';
  return `${listed}${more}`;
}

/** What `cutOrAltered` adds for the copies `describeEventCopies` lists. */
export function cutCopyUrls(copies: CalendarEventCopy[], instead: string): string {
  return cutOrAltered(copies.slice(0, AMBIGUOUS_COPY_LIST_CAP).map(c => ({ text: c.url, limit: AMBIGUOUS_COPY_URL_ECHO_LIMIT })), 'url', instead);
}

// get_calendar_event answers every id these refusals are raised for: the addressed record first
// where there is one, and every other match in `otherCopies`.
const EVENT_READ = 'call get_calendar_event with this same eventId and pass';
const COPY_URL_READ = `${EVENT_READ} the whole url from the event's \`url\` or from \`otherCopies\` as eventId`;
// Where the url passed is the event's own, passing that again meets the same refusal.
const OTHER_COPY_URL_READ = `${EVENT_READ} the whole url from \`otherCopies\` as eventId`;
const OWN_ID_READ = `${EVENT_READ} the \`id\` it returns as eventId`;

/**
 * The refusal the calendar write tools raise when an id names more than one record (#101),
 * written once so they read as a single rule.
 *
 * A UID is unique per COLLECTION, not per account; acting on the first copy found would patch or
 * destroy a record the caller did not choose.
 *
 * RAISED BEFORE THE REPEATING-SERIES REFUSAL, so the caller learns a second record exists.
 *
 * ACCEPTED: an invitation sender can mint a duplicate UID to freeze writes, which is why the
 * url, which ADDRESSES one record, is the offered way out; where another record's UID spells
 * that url, `addressCollisionError` names the addressed record's UID instead. Word it
 * "addresses", not "names": the copies listed beside it may all name the url-shaped id.
 */
export function ambiguousEventIdError(
  eventId: string,
  action: EventWriteAction,
  copies: CalendarEventCopy[],
  broken?: BrokenCollections,
): InvalidInputError {
  return new InvalidInputError(
    // Bounded as eventNotFoundError bounds the same value.
    `The event id "${echoCallerText(eventId, CALENDAR_URL_ECHO_LIMIT)}" names ${copies.length} records `
    + `in this account, and this server will not ${actionVerb(action)} one of them without being told which. `
    + `The copies are: ${describeEventCopies(copies)}. `
    + 'Pass the `url` of the copy you mean as eventId instead — a resource url addresses exactly '
    + 'one record, and this tool accepts it wherever it accepts an id, unless another record\'s id is that same url. '
    + 'get_calendar_event still works on this id: it returns the first copy and lists the others.'
    + cutCopyUrls(copies, COPY_URL_READ)
    // The count is account-wide; an unsearched collection may hold another copy (#136).
    + describeBrokenCollections(broken),
  );
}

/**
 * The refusal update, delete and respond raise on `CalendarObjectLookup.unreadable` (#239): the first
 * check each makes on the lookup's result, so the handlers' argument checks, the eventId's own
 * checks and any failed request come first. An InvalidInputError where it offers a handle that
 * reaches a readable record; a plain Error, asking for a retry, otherwise.
 *
 * The handle is a readable copy's url only where no record came back for the id's url form (a url
 * as eventId makes the UID query ask for that url, so the unreadable hit is not met again), and
 * the addressed record's own UID only where that record was read whole and the UID reaches it
 * alone. A record the caller's url addresses that did not come back whole gets no handle: no other
 * record is a way to it. Any record at all from the url read holds back the copy's url, since a copy
 * matched to a url by its id alone can be one whose id an inviter chose; a misdirected one does not
 * hold back the addressed record's own UID.
 */
function refuseUnreadableMatches(eventId: string, action: EventWriteAction, lookup: CalendarObjectLookup): void {
  const { unreadable, matches, addressed, isUrlAnswered, addressedUid, brokenCollections } = lookup;
  if (unreadable.length === 0) return;
  const records = (hits: UnreadableHit[]) => hits.filter(h => !h.wholeAnswer);
  const answers = (hits: UnreadableHit[]) => hits.filter(h => h.wholeAnswer);
  const misdirected = unreadable.filter(h => h.misdirected);
  const unusable = unreadable.filter(h => !h.misdirected);
  const atUrl = unusable.filter(h => h.addressed);
  const byUid = unusable.filter(h => !h.addressed);
  const parts: string[] = [];
  if (records(atUrl).length > 0) {
    parts.push('The record at that url came back missing its event data, an event with an id, '
      + `or its entity tag: ${describeEventCopies(records(atUrl))}.`);
  }
  if (answers(atUrl).length > 0) {
    parts.push(`The answer from ${describeCalendars(answers(atUrl))} for that url could not be read.`);
  }
  const matched = records(byUid);
  if (matched.length > 0) {
    parts.push((matched.length === 1
      ? 'It matched a record that came back missing its url, '
      : `It matched ${matched.length} records, each of which came back missing its url, `)
      + `its event data, an event with an id, or its entity tag: ${describeEventCopies(matched)}.`);
  }
  if (answers(byUid).length > 0) {
    parts.push(`The answer from ${describeCalendars(answers(byUid))} to the search for it could not be read.`);
  }
  if (misdirected.length > 0) parts.push(`The ${describeMisdirected(misdirected.map(toUnusableCopy))}.`);
  const lead = `This server will not ${actionVerb(action)} anything for the event id `
    + `"${echoCallerText(eventId, CALENDAR_URL_ECHO_LIMIT)}". Nothing was changed. ${parts.join(' ')}`;
  const broken = describeBrokenCollections(brokenCollections);
  if (!isUrlAnswered && !addressed && matches.length > 0) {
    const copies = matchesToCopies(matches);
    throw new InvalidInputError(
      `${lead} To act on a copy this server could read, pass its url as eventId, unless another record's id is that same url: `
      + `${describeEventCopies(copies)}.${cutCopyUrls(copies, COPY_URL_READ)}${broken}`,
    );
  }
  if (addressedUid !== undefined) {
    const unshown = unshownReason(addressedUid, CALENDAR_UID_ECHO_LIMIT);
    throw new InvalidInputError(
      `${lead} To act on the record at that url, ${describeEventCopies(matchesToCopies(matches.slice(0, 1)))}, `
      + (unshown === undefined
        ? `pass its own id "${echoCallerText(addressedUid, CALENDAR_UID_ECHO_LIMIT)}" as eventId; it reaches that record alone.`
        : `${OWN_ID_READ}; that id reaches that record alone but ${unshown}.`)
      + broken,
    );
  }
  const answersRight = 'the server answers with no record at such an address';
  if (unusable.length === 0) throw new Error(`${lead} Retry the call: this refusal lifts if ${answersRight}.${broken}`);
  throw new Error(`${lead} Retry the call: this refusal lifts ${misdirected.length > 0
    ? `only if what was missing comes back and ${answersRight}. A record stored without what was missing`
    : 'if what was missing comes back. A record stored without it'} `
    + `cannot be ${action === 'respond' ? 'answered' : 'updated or deleted'} through this server.${broken}`);
}

/** The calendars whose answer is described, each echoed as `describeEventCopies` echoes one. */
function describeCalendars(hits: UnreadableHit[]): string {
  const names = hits.slice(0, AMBIGUOUS_COPY_LIST_CAP)
    .map(h => `"${echoCallerText(h.calendar, AMBIGUOUS_COPY_URL_ECHO_LIMIT)}"`)
    .join(', ');
  const more = hits.length > AMBIGUOUS_COPY_LIST_CAP ? `, …and ${hits.length - AMBIGUOUS_COPY_LIST_CAP} more` : '';
  return `${hits.length === 1 ? 'the calendar' : 'the calendars'} ${names}${more}`;
}

/**
 * The refusal update, delete and respond raise on `CalendarObjectLookup.collision`. The url cannot be the
 * way out here, so each record is named with the handle that reaches it alone, if any.
 */
export function addressCollisionError(
  eventId: string,
  action: EventWriteAction,
  copies: CalendarEventCopy[],
  addressedUid: string | undefined,
  broken?: BrokenCollections,
): InvalidInputError {
  const [addressed, ...others] = copies;
  const unshown = addressedUid && unshownReason(addressedUid, CALENDAR_UID_ECHO_LIMIT);
  const offer = unshown
    ? `its own id reaches it alone but ${unshown}, so to act on it ${OWN_ID_READ}`
    : `pass its own id "${echoCallerText(addressedUid, CALENDAR_UID_ECHO_LIMIT)}" as eventId to act on it`;
  const reach = addressedUid ? offer : 'no event id reaches that record alone through this server';
  return new InvalidInputError(
    `The event id "${echoCallerText(eventId, CALENDAR_URL_ECHO_LIMIT)}" is the url of one record and the id of `
    + `another, and this server will not ${actionVerb(action)} either without being told which. `
    + `The record at that url is ${describeEventCopies([addressed])}; ${reach}. `
    + `Other records it names: ${describeEventCopies(others)}; pass the url of the one you mean as eventId, unless another record's id is that same url.`
    + cutCopyUrls(others, OTHER_COPY_URL_READ)
    + describeBrokenCollections(broken),
  );
}

/**
 * Reorder VEVENT blocks so the master (no RECURRENCE-ID) comes first. RFC 5545/4791 do not fix
 * component order, and every in-place patch helper targets the first VEVENT.
 */
export function normalizeMasterVEventFirst(icalData: string): string {
  const vevents = extractAllVEvents(icalData);
  if (vevents.length < 2) return icalData;
  const first = vevents[0];
  if (!first || !hasRecurrenceId(first)) return icalData;
  const master = vevents.find(v => !hasRecurrenceId(v));
  if (!master) return icalData;
  // Swap the two blocks. Function replacements avoid `$`-pattern expansion.
  const SENTINEL = '\u0000MASTER-VEVENT\u0000';
  let out = icalData.replace(master, () => SENTINEL);
  out = out.replace(first, () => master);
  out = out.replace(SENTINEL, () => first);
  return out;
}

/**
 * Assert a tsdav write actually succeeded: tsdav returns raw Responses without throwing on
 * 4xx/5xx. Fails on any status outside 2xx, on a missing numeric status (even `{ ok: true }`),
 * and on an empty array: an outcome nothing confirmed is not a success.
 */
function assertDavOk(resp: unknown, action: string): void {
  const responses = Array.isArray(resp) ? resp : [resp];
  if (responses.length === 0) {
    throw new Error(`Failed to ${action}: server returned no status`);
  }
  for (const r of responses) {
    const status = (r as any)?.status;
    const ok = (r as any)?.ok;
    if (typeof status !== 'number') {
      throw new Error(`Failed to ${action}: server returned no status`);
    }
    if (status < 200 || status >= 300) {
      // Remote-authored, so quoted: bare, a full stop in it ends this sentence and writes the
      // next. The default bound, since nobody pastes a reason phrase back.
      const reason = (r as any)?.statusText;
      const phrase = typeof reason === 'string' && reason.trim().length > 0
        ? ` "${echoCallerText(reason)}"`
        : '';
      throw new Error(`Failed to ${action}: server returned ${status}${phrase}`);
    }
    if (ok === false) {
      throw new Error(`Failed to ${action}: server rejected the request`);
    }
  }
}

// ---- write-side time zone result (#157) ----
//
// What create/update actually put on the wire for `start`/`end`, computed from the WRITTEN
// line, never the caller's input, so a stored or defaulted zone is reported truthfully.
export interface CalendarZoneWriteInfo {
  /**
   * 'zoned'    — a TZID was written (from `timeZone`, the event's stored zone, or the
   *              configured zone).
   * 'utc'      — the value carries Z: an instant with no clock of its own in the zone it was
   *              written for (the second pass of a repeated hour, #257).
   * 'floating' — no TZID, no Z: a floating event kept floating (update only).
   * 'allday'   — date-only; there is no time component and so no zone to report.
   */
  kind: 'zoned' | 'utc' | 'floating' | 'allday';
  /** The IANA zone name written. Set only when kind === 'zoned'. */
  zone?: string;
  /** On a create or update (#257): the value written, as a read shows it. */
  time?: string;
  /** The clock written, where it is in a zone other than the configured one, or one its zone skips that day. */
  native?: string;
}

export interface CreateCalendarEventResult {
  eventId: string;
  start: CalendarZoneWriteInfo;
  end: CalendarZoneWriteInfo;
  /** See `describeFixedLength` (#146). */
  lengthNote?: string;
  /** Absent when the event has no guests. */
  scheduling?: SchedulingOutcome;
  /** Collections that failed to list at discovery, so were no possible target here (#136). */
  brokenCollections?: BrokenCollections;
}

/** What of a repeating event already has every value a call passes. */
interface NoChange {
  of: 'series' | 'occurrence' | 'event';
  /** The zone one side is stored in, where the call read that side in another. */
  keptZone?: string;
}

export interface UpdateCalendarEventResult {
  eventId: string;
  /** Present only when this call actually wrote (touched) that side. */
  start?: CalendarZoneWriteInfo;
  end?: CalendarZoneWriteInfo;
  /** Absent when the event has neither an organizer nor guests. */
  scheduling?: SchedulingOutcome;
  /** Set when this call changed the event's reminders (#200). */
  reminders?: ReminderOutcome;
  /** Set, and nothing written, on a dry run. */
  plan?: WritePlan;
  /** Set, and nothing written, where what the call names already has every value passed (#146). */
  unchanged?: NoChange;
  /** Set when a change to one occurrence landed but was not shown to have done what was asked, or one to a whole series, or to an occurrence and every later one, could not be shown to have landed (#146). */
  unconfirmed?: {
    /** The sentence that leads the result, starting `Not confirmed:` or `Not as asked:`. */
    failure: string;
    previousICalendar: string;
  };
  stoppedRepeating?: {
    /** The start of the one event left, as a read shows it. */
    start: string;
    dropped: DroppedParts;
    previousICalendar: string;
  };
  /** Set when one occurrence and every later one became a series of their own (#146); `start`, `end` and `series` are then that one's. */
  split?: FromOccurrence & { newEventId: string };
  /** See `describeFixedLength` (#146); set where this call gave a repeating event times or a rule. */
  lengthNote?: string;
  /** Set when a whole-series change gave the occurrences another length or moved the rule's end (#146). */
  series?: SeriesShift;
  /** Set where one occurrence was moved to a start another one has. */
  sharesStart?: true;
  putOnFloating?: PutOnFloating;
  /** Collections that failed to list, so were not searched for another copy (#136). */
  brokenCollections?: BrokenCollections;
}

/**
 * `organised` when the ORGANIZER is one of this account's scheduling addresses, `received` when
 * it is anyone else's, `none` when there is no ORGANIZER address (Cyrus schedules nothing then),
 * and `unknown` on a read whose address set could not be fetched.
 */
export type SchedulingRole = 'organised' | 'received' | 'none' | 'unknown';

/** What the notify default (#271) is computed from, read off a stored event. */
export interface SchedulingFacts {
  role: SchedulingRole;
  /** Attendees other than the organizer and this account, by whether the server mails them. */
  mailed: Participant[];
  silent: Participant[];
  /** A received copy whose ORGANIZER carries a SCHEDULE-AGENT other than SERVER, so Cyrus sends no reply. */
  organizerSilent?: true;
  /** Another block of the record has a guest who is on neither list, or some block one that cannot be read. */
  hasOtherGuests?: true;
  /** The event's end instant, when it can be placed. */
  endMs?: number;
  ended: boolean;
}

export type SchedulingReason = 'create' | 'mailed-guests' | 'no-mailed-guests' | 'ended' | 'received' | 'organizer-silent' | 'own-copy'
  /** Of a repeating event (#146): what the call names has ended, had not before the call, or changes in reminders and free/busy alone. */
  | 'series-ended' | 'occurrence-ended' | 'was-running' | 'quiet-fields'
  /** Of a delete of a repeating invitation, whole or of one occurrence. */
  | 'answered' | 'answered-end-unknown' | 'unanswered' | 'occurrence-answered' | 'no-occurrence-answered' | 'occurrence-received' | 'occurrence-end-unknown' | 'cancelled' | 'no-reply';

/** What a write asked of the server's scheduling, as its result reports it. Never that mail went. */
export interface SchedulingOutcome {
  notify: boolean;
  source: 'caller' | 'default';
  /** Set when `source` is `default`. */
  reason?: SchedulingReason;
  role: 'organised' | 'received';
  /** Guests this write wrote with SCHEDULE-AGENT=NONE. */
  silentGuests?: number;
  /** Silent guests whose SCHEDULE-AGENT this write removed, which invites them. */
  unsilenced?: number;
  /** Guests who had answered and whose answer this write took back (`withAnswersReset`). */
  answersReset?: number;
}

// The widest offset from UTC any zone uses.
const MAX_ZONE_OFFSET_MS = 14 * 60 * 60 * 1000;

/**
 * Whether a VEVENT has ended by `nowMs`, and its end instant where that can be placed. The end is
 * DTEND, else DTSTART plus DURATION, else DTSTART, or the day after a date-only one (RFC 5545
 * §3.6.1). A date or floating value is read in `configuredZone`. A wall clock in a zone ICU cannot
 * resolve (an Outlook name) has ended once it is more than the widest zone offset behind now; an
 * end that still cannot be judged counts as not ended.
 */
function veventEnd(vevent: string, configuredZone: string, nowMs: number): { endMs?: number; ended: boolean } {
  // `zone` null: a TZID that cannot be resolved.
  const sideOf = (line: string) => {
    const d = describeDateProperty(line);
    const iso = formatICalDate(d.value) ?? d.value;
    const zone = d.frame === 'utc' ? 'UTC' : d.frame !== 'zoned' ? configuredZone
      : /[\x00-\x1F\x7F]/.test(d.tzid!) || !isUsableTimezone(d.tzid!) ? null : d.tzid!;
    return { iso, zone, zoned: d.frame === 'zoned' };
  };
  let end: { iso: string; zone: string | null } | undefined;
  const dtend = parseAllICalProperties(vevent, 'DTEND')[0];
  const dtstart = startLineOf(vevent);
  const start = dtstart === undefined ? undefined : sideOf(dtstart);
  if (dtend !== undefined) {
    end = sideOf(dtend);
  } else if (start !== undefined) {
    const duration = parseICalValue(vevent, 'DURATION')?.trim();
    if (duration) {
      const iso = parseICalDuration(duration, start.iso, start.zoned && start.zone !== null ? start.zone : undefined);
      end = iso === undefined ? undefined : { iso, zone: /Z$/.test(iso) ? 'UTC' : start.zone };
    } else {
      end = DATE_ONLY_EVENT_VALUE.test(start.iso) ? { iso: nextDateOnly(start.iso), zone: start.zone } : start;
    }
  }
  if (end === undefined) return { ended: false };
  // An end before the start (a backwards DTEND, a negative DURATION) is read as the start, as
  // respond's `eventEndMs` reads it.
  const latest = (a: number, b: number | undefined) => (b !== undefined && Number.isFinite(b) ? Math.max(a, b) : a);
  if (end.zone === null) {
    // Only a TZID'd date-time has no zone, so its iso is a wall clock with no Z.
    const wall = (side: { iso: string }) => Date.parse(`${side.iso}Z`);
    const wallMs = latest(wall(end), start?.zone === null ? wall(start) : undefined);
    return { ended: Number.isFinite(wallMs) && wallMs + MAX_ZONE_OFFSET_MS < nowMs };
  }
  const instant = (side: { iso: string; zone: string }) =>
    (/Z$/.test(side.iso) ? Date.parse(side.iso) : resolveCalendarInstantMs(side.iso, side.zone));
  const ms = latest(instant({ iso: end.iso, zone: end.zone }),
    start !== undefined && start.zone !== null ? instant({ iso: start.iso, zone: start.zone }) : undefined);
  return Number.isFinite(ms) ? { endMs: ms, ended: ms < nowMs } : { ended: false };
}

/** A series' DTSTART as the menu-rule stepper takes it. */
function seriesStart(d: DatePropertyFrame): SeriesStart {
  return { start: (formatICalDate(d.value) ?? '').replace(/Z$/, ''), zone: d.frame === 'utc' ? 'UTC' : d.tzid };
}

interface SteppableSeries {
  master: string;
  rule: CalendarRecurrenceRule;
  at: SeriesStart;
}

/**
 * A record's series block with its rule, when the menu-rule stepper can take it. Undefined for
 * anything else that repeats: a rule outside the menu, a second rule, extra dates, an exclusion
 * rule, an edited occurrence that applies to a range or repeats on its own, or a start that
 * cannot be read. `floatingZone` is the zone a floating or all-day series is read in.
 */
function steppableSeries(vevents: string[], floatingZone: string): SteppableSeries | undefined {
  return seriesSteps(vevents, floatingZone).steppable;
}

/** `steppableSeries` and `ruleEnded` together, for reading every block of the record once. */
function seriesSteps(vevents: string[], floatingZone: string): { steppable?: SteppableSeries; isEnded: boolean } {
  const series = seriesOfOneRule(vevents, floatingZone);
  return {
    steppable: series && !menuRuleProblem(series.rule, series.at) ? series : undefined,
    isEnded: series !== undefined && endsBeforeStart(series.rule, series.at),
  };
}

/** Whether a record is a series whose rule ends before its start, as a move of the start past that end leaves one. */
function ruleEnded(vevents: string[], floatingZone: string): boolean {
  return seriesSteps(vevents, floatingZone).isEnded;
}

/** `steppableSeries` for any rule that can be read, one outside the menu included. */
function seriesOfOneRule(vevents: string[], floatingZone: string): SteppableSeries | undefined {
  const masters = vevents.filter(vevent => !hasRecurrenceId(vevent));
  const master = masters[0];
  if (masters.length !== 1 || vevents.some(vevent => hasICalProperty(vevent, 'RDATE') || hasICalProperty(vevent, 'EXRULE'))) return undefined;
  const reachesFurther = (vevent: string) => hasICalProperty(vevent, 'RRULE') || appliesToRange(vevent);
  if (vevents.some(vevent => vevent !== master && reachesFurther(vevent))) return undefined;

  const rules = parseAllICalProperties(master, 'RRULE');
  const startLine = parseAllICalProperties(master, 'DTSTART')[0];
  if (rules.length !== 1 || startLine === undefined) return undefined;
  const d = describeDateProperty(startLine);
  const { start, zone } = seriesStart(d);
  if (zone !== undefined && !isUsableTimezone(zone)) return undefined;
  const untilZone = zone ?? floatingZone;
  const rule = parseRecurrenceRule(parseICalValue(master, 'RRULE')?.trim() ?? '', untilZone, d.frame);
  return rule && { master, rule, at: { start, zone, untilZone } };
}

/**
 * The end instant of the occurrence of `master` that starts at `start`, a clock or date in the
 * form its DTSTART has: that start plus the series' length, which a DTEND states as elapsed time
 * for a timed series and as whole days for an all-day one. Undefined when it cannot be placed.
 */
function occurrenceEndMs(master: string, start: string, configuredZone: string): number | undefined {
  const endOf = (...lines: string[]) => veventEnd(['BEGIN:VEVENT', ...lines, 'END:VEVENT'].join('\n'), configuredZone, 0).endMs;
  const startLine = parseAllICalProperties(master, 'DTSTART')[0];
  const endLine = parseAllICalProperties(master, 'DTEND')[0];
  const stored = describeDateProperty(startLine);
  const moved = `${startLine.slice(0, findValueBoundary(startLine))}:${start.replace(/[-:]/g, '')}${stored.frame === 'utc' ? 'Z' : ''}`;
  if (endLine === undefined) return endOf(moved, ...parseAllICalProperties(master, 'DURATION').slice(0, 1));
  if (stored.frame === 'date') {
    const dayMs = (value: string) => Date.parse(formatICalDate(value) ?? '');
    const days = (dayMs(describeDateProperty(endLine).value) - dayMs(stored.value)) / (24 * 60 * 60 * 1000);
    return Number.isInteger(days) && days > 0 ? endOf(moved, `DURATION:P${days}D`) : endOf(moved);
  }
  const [movedMs, startMs, endMs] = [endOf(moved), endOf(startLine), endOf(startLine, endLine)];
  return movedMs === undefined || startMs === undefined || endMs === undefined ? undefined : movedMs + endMs - startMs;
}

/**
 * The instant after which a stored record, repeating or not, counts as ended (#146): the latest
 * of its rule's last occurrence and every edited occurrence, each judged as `veventEnd` judges
 * one event. A rule that ends before its start leaves only that start. Undefined when it never
 * does: a rule with no end or that the stepper cannot take, or an end that cannot be placed.
 */
export function seriesEndMs(icalData: string, configuredZone: string): number | undefined {
  const vevents = extractVEventBlocks(icalData);
  const ends = vevents.map(vevent => veventEnd(withItsDates(vevent), configuredZone, 0).endMs);
  const repeats = vevents.some(vevent => ['RRULE', 'RDATE'].some(name => hasICalProperty(vevent, name)));
  const { steppable: series, isEnded } = repeats ? seriesSteps(vevents, configuredZone) : { steppable: undefined, isEnded: true };
  if (!isEnded) {
    const last = series && lastOccurrence(series.rule, series.at);
    if (last?.kind !== 'last') return undefined;
    ends.push(occurrenceEndMs(series!.master, last.start, configuredZone));
  }
  let latest: number | undefined;
  for (const end of ends) {
    if (end === undefined) return undefined;
    latest = Math.max(latest ?? end, end);
  }
  return latest;
}

/** `wasRunning`: a series over once the call is done, and not before it, so that its guests still hold an occurrence to come. */
type ScopeEnd = { endMs?: number; ended: boolean; wasRunning?: true; /** Neither that it is over nor that it is not can be told. */ isUnknown?: true };

/** Whether every one of the records a call leaves of the one it is `stored` as is over by `nowMs`, by `seriesEndMs`. */
function seriesOver(stored: string, left: string[], configuredZone: string, nowMs: number): ScopeEnd {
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
function invitationOver(stored: string, reading: string, configuredZone: string, nowMs: number): ScopeEnd {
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

/** The `timeZone` that asks for times with no zone; no zone has this name. */
const FLOATING = 'floating';
const asksFloating = (timeZone: unknown) => typeof timeZone === 'string' && asciiLower(timeZone.trim()) === FLOATING;

/** Whether a block's start and end are both clocks with no zone; one that states no end ends as it starts. */
function hasNoZone(block: string): boolean {
  const [start, end] = ['DTSTART', 'DTEND'].map(name => parseAllICalProperties(block, name)[0]);
  return [start ?? 'DTSTART:', end ?? start ?? 'DTEND:'].every(line => describeDateProperty(line).frame === 'floating');
}

/** The zone a change names for an event: `FLOATING` where it takes the event's zone off, and undefined where that asks for what the event already is. */
function changedEventCallerZone(timeZone: unknown, vevent: string): string | undefined {
  if (!asksFloating(timeZone)) return validateCallerTimezone(timeZone);
  return hasNoZone(vevent) ? undefined : FLOATING;
}

/**
 * The fields of a call whose `timeZone` takes the zone off `block`, with the times to write: the
 * ones given, or the clocks `block` has, as the web app keeps them (measured,
 * docs/fastmail-action-availability.md, "Taking the time zone off an event"). It shows a single event stored in UTC on
 * the account's clock, given as `utcZone`, and a series on UTC's. A stored length stands for the end.
 */
function withClocksKept(fields: UpdateEventFields, block: string, utcZone = 'UTC'): UpdateEventFields {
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

/** Times a single event may have and a series may not. */
class SeriesTimesError extends InvalidInputError {}

type NewEventTimes = { start: string; end: string; timeZone?: string | null };

/**
 * Keep a start daylight saving skips as the clock given, which every other occurrence has; a
 * single event's is moved forward. Refuse one that is written in another zone than it was read
 * in, where no clock is the one given; a start no clock in its zone names; and a skipped end.
 */
function settleSeriesClock(sides: WrittenSides, what: string, readZone: string, zoneOf: (label: 'start' | 'end') => string, target: WriteTarget | undefined): void {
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

/**
 * Create's refusals for the times of an event about to repeat, read off the block as it will be
 * stored, whichever call wrote them. An event stored in UTC is refused too: create never makes a
 * series there, whose occurrences would change clock time when daylight saving does. `keptEnd` is
 * the stored end line whose instant the call kept, where it had one.
 */
function refuseStoredSeriesTimes(vevent: string, keptEnd: string | undefined): void {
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
function toldSkippedStart(startLine: string | undefined, configuredZone: string): { skippedStart?: SkippedStart } {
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
function planNewTimes(event: NewEventTimes, rule: CalendarRecurrenceRule | undefined) {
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
function ruleOnClockOf(rule: CalendarRecurrenceRule, zone: string | undefined, configuredZone: string): { rule: CalendarRecurrenceRule; untilZone?: string } {
  if (rule.until === undefined || zone === undefined || DATE_ONLY_EVENT_VALUE.test(rule.until)) return { rule };
  const until = displayInstant(resolveCalendarInstantMs(rule.until, configuredZone), zone);
  return { rule: { ...rule, until }, ...(WALL_CLOCK_ISO_RE.test(until) ? { untilZone: zone } : {}) };
}

/** A property's first SCHEDULE-AGENT parameter, whole: the one Cyrus reads. */
const firstScheduleAgent = (head: string[]) => head.slice(1).find(p => paramName(p) === 'SCHEDULE-AGENT');

/** Whether a SCHEDULE-AGENT parameter keeps the server from mailing (RFC 6638 §7.1). */
const agentSilences = (param: string | undefined) => param !== undefined && asciiLower(paramValue(param)) !== 'server';

/**
 * Who a stored event's scheduling reaches and whether it has ended (#271). `isOwn` tests a
 * `calendarAddressKey` against this account's scheduling address set, which Cyrus matches the
 * ORGANIZER against; undefined when the set could not be read, which only a read tolerates.
 * Attendee lines for the organizer and for this account are not guests: the Fastmail web app lists
 * the organizer among the attendees, and the server never mails the organizer about their event.
 */
export function eventSchedulingFacts(
  data: string, isOwn: ((key: string) => boolean) | undefined, configuredZone: string, nowMs: number,
): SchedulingFacts & { isSelf: (key: string) => boolean } {
  const vevent = extractVEvent(normalizeMasterVEventFirst(data)) ?? '';
  const organizerLine = parseAllICalProperties(vevent, 'ORGANIZER')[0];
  const organizerSplit = organizerLine === undefined ? undefined : splitPropertyLine(organizerLine);
  const organizerAt = organizerSplit && organizerAddress(organizerSplit.value);
  const organizerKey = organizerAt === undefined ? undefined : asciiLower(organizerAt);
  const role: SchedulingRole = organizerKey === undefined ? 'none'
    : isOwn === undefined ? 'unknown' : isOwn(organizerKey) ? 'organised' : 'received';
  // Cyrus reads the ORGANIZER's agent only to decide whether to reply (itip_support.c
  // get_organizer); an organiser's own copy schedules whatever it says.
  const organizerSilent = role === 'received' && !!organizerSplit && agentSilences(firstScheduleAgent(organizerSplit.head));
  const own = (key: string) => isOwn?.(key) ?? false;
  const isSelf = (key: string) => key === organizerKey || own(key);
  const guests = [...attendeesByAddress(vevent)].filter(([key]) => !isSelf(key)).map(([, entry]) => entry.guest);
  const scheduled = role !== 'none' && !organizerSilent;
  const { endMs, ended } = veventEnd(withItsDates(vevent), configuredZone, nowMs);
  const blocks = extractVEventBlocks(data);
  const others = guestsOn(blocks, isSelf).length > guests.length || unreadableGuestsOn(blocks) > 0;
  return {
    role,
    mailed: scheduled ? guests.filter(g => !g.silent) : [],
    silent: guests.filter(g => g.silent),
    ...(organizerSilent ? { organizerSilent: true as const } : {}),
    ...(others ? { hasOtherGuests: true as const } : {}),
    ...(endMs === undefined ? {} : { endMs }),
    ended,
    isSelf,
  };
}

/**
 * A VEVENT's attendees, one entry per address (`calendarAddressKey`). Where an address has
 * several lines, a mailed one (no SCHEDULE-AGENT, or SERVER) speaks for it, since the server
 * mails the address through that line; the facts, the write and the plan all read this map.
 */
function attendeesByAddress(vevent: string): Map<string, { line: string; guest: Participant }> {
  const byAddress = new Map<string, { line: string; guest: Participant }>();
  for (const line of parseAllICalProperties(vevent, 'ATTENDEE')) {
    const split = splitPropertyLine(line);
    if (!split) continue;
    const key = calendarAddressKey(split.value);
    const guest = parseAttendee(line);
    const held = byAddress.get(key);
    if (!held || (held.guest.silent && !guest.silent)) byAddress.set(key, { line, guest });
  }
  return byAddress;
}

const ONLY_OWN_COPY = 'only its transparency and reminders can be changed, in a call that passes nothing else';

/** The update parameters that change only this account's copy of an invitation someone else organised (#287). */
const OWN_COPY_FIELDS = new Set(['transparency', 'reminders', 'replaceReminders', 'clearFields']);

/**
 * Whether an update passes only what changes this account's copy of an invitation. Judged on the
 * keys passed, so a field added to the tool later is refused there until it is allowed here.
 */
function changesOwnCopyOnly(fields: UpdateEventFields): boolean {
  const { clearFields = [], transparency, reminders } = fields;
  return Object.entries(fields).every(([key, value]) => value === undefined || OWN_COPY_FIELDS.has(key))
    && clearFields.every(field => field === 'transparency')
    && (transparency !== undefined || reminders !== undefined || clearFields.length > 0);
}

/** `changesOwnCopyOnly`, for a call that names a part of a repeating invitation. */
const changesOwnCopyOfPart = (fields: UpdateEventFields) => changesOwnCopyOnly({ ...fields, occurrence: undefined, series: undefined });

/**
 * A calendar write refused because this account cannot be shown to organise the event (#278);
 * the approval preview shows `why`.
 */
export class UpdateNotOrganisedError extends InvalidInputError {
  /** The reason without the event's title, which the preview already shows. */
  readonly why: string;
  constructor(message: string, why: string) {
    super(message);
    this.why = why;
  }
}

/**
 * An update writes an event this account organises, or one with neither an ORGANIZER nor an
 * ATTENDEE line, and refuses every field of any other (#278), except that on one whose readable
 * organizer is someone else `ownCopyOnly` is accepted, and true is returned (#287).
 */
function refuseUpdateNotOrganised(data: string, eventId: string, role: SchedulingRole, ownCopyOnly: boolean): boolean {
  const vevent = extractVEvent(normalizeMasterVEventFirst(data)) ?? '';
  const hasOrganizer = parseAllICalProperties(vevent, 'ORGANIZER').length > 0;
  if (role === 'organised' || (!hasOrganizer && parseAllICalProperties(vevent, 'ATTENDEE').length === 0)) return false;
  const name = `"${echoCallerText(calendarObjectTitle(data, eventId))}"`;
  if (!hasOrganizer) {
    const why = 'has guests but no organizer, so it cannot be edited. Remove it with delete_calendar_event.';
    throw new UpdateNotOrganisedError(`${name} ${why}`, why);
  }
  if (writtenOrganizerKey(vevent) === undefined) {
    const why = 'its organizer cannot be read, so it cannot be edited. Remove it with delete_calendar_event.';
    throw new UpdateNotOrganisedError(`${name}: ${why}`, why);
  }
  if (ownCopyOnly) return true;
  throw notYoursToChange(name);
}

/** The refusal of a change to anything but this account's copy of an invitation, `name` as it is quoted. */
function notYoursToChange(name: string): UpdateNotOrganisedError {
  const why = `is organised by someone else, so ${ONLY_OWN_COPY}. `
    + 'Answer it with respond_to_calendar_event or remove it with delete_calendar_event.';
  return new UpdateNotOrganisedError(`${name} ${why}`, why);
}

const LOGIN_NOT_ORGANIZER =
  'Guests cannot be added: the CalDAV login is not one of this account\'s calendar addresses, so it cannot be the organizer.';

/**
 * The guests a write puts on an event: one entry per address (`calendarAddressKey`), the first
 * kept, and none of this account's own addresses.
 */
function invitedGuests<T extends { email: string }>(participants: T[], isOwn: (key: string) => boolean): T[] {
  const seen = new Set<string>();
  return participants.filter(p => {
    const key = calendarAddressKey(p.email);
    if (seen.has(key) || isOwn(key)) return false;
    seen.add(key);
    return true;
  });
}

/** `planCalendarCreate` could not read this account's calendar addresses, so cannot tell who is a guest. */
export class AddressSetUnreadableError extends Error {}

/** Refuses unless the CalDAV login, which a write with guests makes the organizer, is in `addresses` (#278). */
function assertLoginIn(addresses: Map<string, string>, username: string | undefined): void {
  const login = organizerAddress(`mailto:${username}`);
  if (login === undefined || !addresses.has(asciiLower(login))) {
    throw new UpdateNotOrganisedError(LOGIN_NOT_ORGANIZER, LOGIN_NOT_ORGANIZER);
  }
}

function writtenOrganizerKey(data: string): string | undefined {
  const line = parseAllICalProperties(extractVEvent(data) ?? '', 'ORGANIZER')[0];
  const split = line === undefined ? undefined : splitPropertyLine(line);
  const at = split && organizerAddress(split.value);
  return at === undefined ? undefined : asciiLower(at);
}

/** What a write will ask of the server for one attendee (#271). */
export type GuestFate = 'invited' | 'told' | 'cancelled' | 'silent' | 'not mailed';

export interface GuestPlan {
  email: string;
  name?: string;
  /** What the call does to the list it names; `elsewhere`, a guest who is on another occurrence alone. */
  change: 'added' | 'kept' | 'removed' | 'elsewhere';
  fate: GuestFate;
}

/**
 * What an update or delete will ask of the server, computed by the write itself just before its
 * request (`dryRun`), so the approval preview shows exactly what the write sends.
 */
export interface WritePlan {
  notify: boolean;
  outcome?: SchedulingOutcome;
  /** The role the fates are judged on: an update giving an event with no ORGANIZER one makes it organised. */
  role: SchedulingRole;
  ended: boolean;
  /** The end could be placed as an instant. */
  endKnown: boolean;
  guests: GuestPlan[];
  /** ATTENDEE lines `guests` leaves out because this server cannot read them; the calendar server may still mail them. */
  unreadableGuests: number;
  /** Set when the call passed `reminders`. */
  reminders?: ReminderChanges;
  /**
   * The one occurrence the write is for: the start the series gives it, its own title, and its
   * current start where a change has moved it, times as a read shows them.
   */
  occurrence?: { on: string; title: string; now?: string; /** Another occurrence starts at the new start too. */ sharesStart?: true; /** It is stored as declined, not removed. */ isDeclined?: true };
  /** Occurrences that keep the answer given to them alone, where the write answers the whole invitation. */
  keptAnswers?: number;
  /** Set when the write is for every occurrence of a series (#146); the times are as a read shows them. */
  series?: {
    firstStart: { before: string; after: string };
    stopsRepeating?: true;
    dropped?: DroppedParts;
    notRemakeable?: true;
    /** The write is for one occurrence and every later one: `firstStart` is that one's, and `now` where it is, if a change has moved it. */
    from?: FromOccurrence & { now?: string };
  } & SeriesShift;
  unchanged?: NoChange;
  putOnFloating?: PutOnFloating;
  /** The repeat rule the call sets, a time in `until` on the event's own clock, in `untilZone`. */
  repeats?: { rule: CalendarRecurrenceRule; untilZone?: string };
  /** The call sets a start, or the rule that repeats it, whose clock daylight saving skips on its day (#146). */
  skippedStart?: SkippedStart;
}

/** An event, or one occurrence, that goes on floating time (#328): its times as they will be stored, and the start it had as a read shows it. */
export interface PutOnFloating { start: string; end?: string; was: string; /** It had a time zone, not dates alone. */ losesZone?: true }

function putOnFloating(timeZone: unknown, before: string, after: string, configuredZone: string): PutOnFloating | undefined {
  if (!asksFloating(timeZone) || hasNoZone(before)) return undefined;
  const start = shownStart(after, configuredZone);
  const lengthMs = blockTimes(after)?.lengthMs;
  return {
    start, ...(lengthMs ? { end: formatWallClockIso(Date.parse(`${start}Z`) + lengthMs) } : {}),
    was: shownStart(before, configuredZone), ...(startsOnADate(before) ? {} : { losesZone: true as const }),
  };
}

/** A skipped start: when it really falls, as a read shows it, and the clock stored, in its zone. */
export interface SkippedStart { falls: string; clock: string; zone: string }

/**
 * Each attendee's fate from the stored VEVENT and the one the write sends (`after` undefined for a
 * delete). An attendee was invited when the stored event was organised and their line mailed;
 * a write that leaves the event anything but organised mails no attendee.
 */
function planGuests(
  before: string, after: string | undefined, storedRole: SchedulingRole, role: SchedulingRole, notify: boolean,
  facts: { isSelf: (key: string) => boolean },
): Pick<WritePlan, 'guests' | 'unreadableGuests'> {
  // The stored event's: a write neither adds such a line nor takes one away.
  const unreadableGuests = parseAllICalProperties(before, 'ATTENDEE').filter(line => !splitPropertyLine(line)).length;
  const was = attendeesByAddress(before);
  const now = after === undefined ? new Map<string, { line: string; guest: Participant }>() : attendeesByAddress(after);
  const guests: GuestPlan[] = [];
  for (const key of new Set([...now.keys(), ...was.keys()])) {
    const b = was.get(key);
    const e = now.get(key);
    if (facts.isSelf(key)) continue;
    const invited = storedRole === 'organised' && !!b && !b.guest.silent;
    const mailed = (yes: GuestFate): GuestFate => (notify ? yes : 'not mailed');
    let fate: GuestFate;
    if (role !== 'organised') fate = 'not mailed';
    // Marking an invited attendee silent itself sends them a cancel (probe case O7).
    else if (e?.guest.silent) fate = invited ? mailed('cancelled') : 'silent';
    else if (e) fate = mailed(invited ? 'told' : 'invited');
    else fate = invited ? mailed('cancelled') : 'not mailed';
    const { email, name } = (e ?? b)!.guest;
    guests.push({ email, ...(name ? { name } : {}), change: b && e ? 'kept' : e ? 'added' : 'removed', fate });
  }
  return { guests, unreadableGuests };
}

/**
 * The notify default for an update or delete (#271): on unless the event has ended or its
 * organizer is silent, and for an organised event only when some guest is one the server mails.
 * The ended test is ours because the server keeps scheduling for about a week after the end
 * (`caldav_historical_age` in Cyrus).
 */
export function defaultNotify(facts: { role: SchedulingRole; mailed: number; ended: boolean; organizerSilent?: boolean }): boolean {
  if (facts.ended || facts.organizerSilent) return false;
  if (facts.role === 'received') return true;
  return facts.role === 'organised' && facts.mailed > 0;
}

function decideNotify(
  facts: SchedulingFacts, notifyArg: boolean | undefined,
): { notify: boolean; outcome?: SchedulingOutcome } {
  const notify = notifyArg ?? defaultNotify({ ...facts, mailed: facts.mailed.length });
  if (facts.role !== 'organised' && facts.role !== 'received') return { notify };
  const reason: SchedulingReason = facts.ended ? 'ended'
    : facts.organizerSilent ? 'organizer-silent'
      : facts.role === 'received' ? 'received'
        : facts.mailed.length > 0 ? 'mailed-guests' : 'no-mailed-guests';
  return {
    notify,
    outcome: notifyArg === undefined
      ? { notify, source: 'default', reason, role: facts.role }
      : { notify, source: 'caller', role: facts.role },
  };
}

/** The outcome of a call that leaves a series over which was not over before it. */
const becauseItWasRunning = <T extends SchedulingOutcome | undefined>(outcome: T): T =>
  (outcome?.reason === 'mailed-guests' ? { ...outcome, reason: 'was-running' } : outcome);

const SCHEDULING_REASON_TEXT: Record<SchedulingReason, string> = {
  'create': ', by default',
  'mailed-guests': ', by default, because the event has a guest the server mails and has not ended',
  'no-mailed-guests': ', by default, because no guest on the event is one the server mails',
  'ended': ', by default, because the event has ended',
  'received': ', by default, because this is an invitation you received and it has not ended, so the organizer can be sent your reply (on a delete, a decline)',
  'organizer-silent': ', by default, because the organizer line tells the server to leave this event\'s mail to another client',
  'own-copy': ', as always for a change to your own copy of an invitation you received',
  'series-ended': ', by default, because the last occurrence has ended',
  'occurrence-ended': ', by default, because that occurrence has ended',
  'was-running': ', by default, because the event has a guest the server mails and had not ended before this change',
  'quiet-fields': ', as always for a change to nothing but the reminders or free/busy of a repeating event, or of one occurrence',
  'answered': ', by default, because you have answered this invitation and its last occurrence has not ended',
  'answered-end-unknown': ', by default, because you have answered this invitation, and whether its last occurrence has ended cannot be told',
  'unanswered': ', by default, because you have not answered this invitation as a whole',
  'occurrence-answered': ', by default, because you have answered an occurrence of this invitation that is neither cancelled nor known to have ended',
  'no-occurrence-answered': ', by default, because you have answered no occurrence of this invitation that is neither cancelled nor ended',
  'occurrence-received': ', by default, because that occurrence is of an invitation you received and has not ended',
  'occurrence-end-unknown': ', by default, because that occurrence is of an invitation you received, and whether it has ended cannot be told',
  'cancelled': ', by default, because its organizer has cancelled it',
  'no-reply': ', as always where an invitation does not list you, or leaves your replies to another client',
};

/** For a write not shown to be stored as sent, which cannot say what became of the answers. */
const withoutReset = ({ answersReset: _, ...outcome }: SchedulingOutcome): SchedulingOutcome => outcome;

/** The sentence a calendar write's result carries about scheduling; '' when it has nothing to say. */
export function describeScheduling(outcome: SchedulingOutcome | undefined): string {
  if (!outcome) return '';
  const why = outcome.source === 'caller' ? ', as you asked' : SCHEDULING_REASON_TEXT[outcome.reason!];
  const plural = (n: number, one: string, many: string) => `${n} ${n === 1 ? one : many}`;
  let text = outcome.notify
    ? `Scheduling was left on${why}: the calendar server decides what to mail.`
    : `Scheduling was suppressed${why} (Scheduling-Enabled: F): the calendar server was asked to mail no one about this write.`;
  if (outcome.silentGuests) {
    text += ` ${plural(outcome.silentGuests, 'guest was', 'guests were')} written silent, so later changes do not mail them either; notify: true on an update invites them.`;
  }
  if (outcome.unsilenced) {
    text += ` ${plural(outcome.unsilenced, 'silent guest', 'silent guests')} had the silent mark removed, which asks the server to invite them.`;
  }
  if (outcome.answersReset) {
    text += ` ${plural(outcome.answersReset, 'guest\'s answer was', 'guests\' answers were')} reset to not answered, because the start changed.`;
  }
  return text;
}

/** The scheduling part of the plan for a write to a series with no guests. */
const NO_ONE_MAILED = { notify: false, role: 'none', ended: false, endKnown: true, guests: [], unreadableGuests: 0 } satisfies WritePlan;

const SUPPRESS_SCHEDULING = { 'Scheduling-Enabled': 'F' } as const;
// On a received copy, a DELETE also sends the organizer a decline unless Schedule-Reply is off.
const SUPPRESS_SCHEDULING_DELETE = { 'Scheduling-Enabled': 'F', 'Schedule-Reply': 'F' } as const;

// ---- the guests of a repeating event (#146) ----

/** What a call on a repeating event asks of its guests, with what the record's people are judged by. */
interface SeriesPeopleRequest {
  /** This account's scheduling addresses, read where the record names an organizer or the call gives it guests. */
  own?: Map<string, string>;
  /** The record names an organizer, one of `own`. */
  isOrganised: boolean;
  participants?: Array<{ email: string; name?: string }>;
  notifyArg?: boolean;
  /** The organizer an event with none gets. */
  organizer: { cn: string; login: string };
  /** Refuses a guest line that cannot be read, where the list is replaced. */
  unreadable: () => InvalidInputError;
}

/** What one call on a series asks of the server's scheduling, for every request it makes. */
interface SeriesMail {
  /** The requests go with scheduling on, so that nothing may be written back after the first of them. */
  isOn: boolean;
  outcome?: SchedulingOutcome;
  /** The ORGANIZER line for each block without one: the server mails for a record only if its first block has it (derived from the Cyrus source, `add_attendees`). */
  organizer?: string;
  plan: Omit<WritePlan, 'reminders'>;
  /** The series is an invitation, so that its organizer is the one who can be mailed. */
  isReceived?: true;
}

const NO_MAIL: SeriesMail = { isOn: false, plan: NO_ONE_MAILED };

/** What a call names of a series: the blocks its guests are read from, and what they are judged by. */
interface MailScope {
  of: 'occurrence' | 'series' | 'fromOccurrence';
  /** The stored blocks whose guests the call reaches. */
  stored: string[];
  /** Blocks the call leaves, which a guest it takes off `stored` can still be on. */
  others?: string[];
  /** When what the call names is over, once the call is done. */
  end: (next: string[]) => ScopeEnd;
}

/** The people lines of `blocks` as one block's, for what reads the people of one. */
const peopleAsOne = (blocks: string[]) =>
  ['BEGIN:VEVENT', ...blocks.flatMap(block => ['ORGANIZER', 'ATTENDEE'].flatMap(name => parseAllICalProperties(block, name))), 'END:VEVENT'].join('\n');

const guestsOn = (blocks: string[], isSelf: (key: string) => boolean) => [...attendeesByAddress(peopleAsOne(blocks))].filter(([key]) => !isSelf(key));

const unreadableGuestsOn = (blocks: string[]) => blocks.flatMap(block => parseAllICalProperties(block, 'ATTENDEE')).filter(line => !splitPropertyLine(line)).length;

const organizerOn = (blocks: string[]): string | undefined => parseAllICalProperties(peopleAsOne(blocks), 'ORGANIZER')[0];

const organisedBlocks = (data: string, { organizer }: SeriesMail) => (organizer === undefined ? data
  : editVEvents(data, block => (hasICalProperty(block, 'ORGANIZER') ? block : replaceICalProperty(block, 'ORGANIZER', foldICalLine(organizer, detectLineEnding(data))))));

const seriesHeaders = (mail: SeriesMail) => (mail.isOn ? {} : SUPPRESS_SCHEDULING);
const seriesDeleteHeaders = (mail: SeriesMail) => (mail.isOn ? {} : SUPPRESS_SCHEDULING_DELETE);

/** What a failure says of a call whose requests may have mailed someone; nothing is written back after one. */
const mayHaveMailed = (mail: SeriesMail) => (mail.isOn ? ` The ${mail.isReceived ? 'organizer' : 'guests'} may already have been mailed about it, and another try can mail them again.` : '');

/** The guests' fates over a call that leaves `next` of `stored`, of which `others` stay as they are; `named` is the block whose list the call names. */
function seriesGuests(request: SeriesPeopleRequest, notify: boolean, { stored, others = [] }: MailScope, next: string[], named?: { was: string; is: string }): Pick<WritePlan, 'guests' | 'unreadableGuests'> {
  const isSelf = (key: string) => request.own?.has(key) ?? false;
  const storedRole = request.isOrganised ? 'organised' : 'none';
  const planned = planGuests(peopleAsOne(stored), peopleAsOne(next), storedRole, 'organised', notify, { isSelf });
  const elsewhere = new Set(guestsOn(others, isSelf).map(([key]) => key));
  // One still on another part of the series is sent the series as it now is, not a cancellation.
  const guests = planned.guests.map(g => (g.fate === 'cancelled' && elsewhere.has(calendarAddressKey(`mailto:${g.email}`)) ? { ...g, fate: 'told' as const } : g));
  if (named) {
    const [was, is] = [named.was, named.is].map(block => new Set(guestsOn([block], isSelf).map(([key]) => key)));
    for (const guest of guests) {
      const key = calendarAddressKey(`mailto:${guest.email}`);
      guest.change = was.has(key) ? (is.has(key) ? 'kept' : 'removed') : is.has(key) ? 'added' : 'elsewhere';
    }
  }
  return { guests, unreadableGuests: Math.max(planned.unreadableGuests, unreadableGuestsOn(stored)) };
}

/** Whether the server's scheduling is left on for a call on a series, as `notify` decides on a single event. */
function decideSeriesNotify(request: SeriesPeopleRequest, scope: MailScope, next: string[], gainsFirst: boolean) {
  const { notifyArg } = request;
  const { endMs, ended, wasRunning } = scope.end(next);
  const guests = guestsOn(scope.stored, key => request.own?.has(key) ?? false).map(([, { guest }]) => guest);
  const facts: SchedulingFacts = { role: 'organised', mailed: guests.filter(g => !g.silent), silent: guests.filter(g => g.silent), endMs, ended: ended && !wasRunning };
  const { notify, outcome: decided } = gainsFirst
    ? { notify: notifyArg ?? true, outcome: notifyArg === undefined ? { notify: true, source: 'default' as const, reason: 'create' as const, role: 'organised' as const } : { notify: notifyArg, source: 'caller' as const, role: 'organised' as const } }
    : decideNotify(facts, notifyArg);
  const outcome = wasRunning ? becauseItWasRunning(decided) : decided;
  const reason = outcome?.reason === 'ended' ? (scope.of === 'occurrence' ? 'occurrence-ended' as const : 'series-ended' as const) : outcome?.reason;
  return {
    notify, outcome: { ...outcome!, ...(reason ? { reason } : {}) },
    ended: { ended, endKnown: endMs !== undefined },
  };
}

/** What a delete asks of the server's scheduling, `next` being the blocks it leaves of those it names. */
function seriesDeleteMail(request: SeriesPeopleRequest, scope: MailScope, next: string[] = []): SeriesMail {
  if (guestsOn(scope.stored, key => request.own?.has(key) ?? false).length + unreadableGuestsOn(scope.stored) === 0) return NO_MAIL;
  const { notify, outcome, ended } = decideSeriesNotify(request, scope, next, false);
  return {
    isOn: notify, outcome, ...(notify ? { organizer: organizerOn([...scope.stored, ...(scope.others ?? [])]) } : {}),
    plan: { notify, outcome, role: 'organised', ...ended, ...seriesGuests(request, notify, scope, next) },
  };
}

/** Whether a call that turns `was` into `next` changes at most reminders and free/busy, which the server mails no one about (measured). */
const isQuietChange = (was: string[], next: string[]) => !next.some((block, i) => raisesNumber(was[i], block));

/**
 * The guest lists a change leaves on `next`, the blocks `was` became, and what it asks of the
 * server's scheduling. A new list goes to the blocks that had the one on `was[main]`, as the web
 * app's does (docs/fastmail-action-availability.md, "A series with guests"); a guest who stays keeps
 * their stored line, answer included unless the call `resetsAnswers`. `left` picks the blocks the
 * call leaves in the record.
 */
function changeSeriesPeople(
  request: SeriesPeopleRequest, scope: MailScope, was: string[], next: string[], main: number, resetsAnswers: boolean, left: (next: string[]) => string[] = blocks => blocks,
): { next: string[]; mail: SeriesMail } {
  const isSelf = (key: string) => request.own?.has(key) ?? false;
  const { participants, notifyArg } = request;
  const unreadable = unreadableGuestsOn(scope.stored);
  if (participants && unreadable > 0) throw request.unreadable();
  const wanted = participants && invitedGuests(participants, isSelf);
  const stored = guestsOn(scope.stored, isSelf);
  if (stored.length + unreadable + (wanted?.length ?? 0) === 0) return { next, mail: NO_MAIL };

  const gainsFirst = stored.length + unreadable === 0;
  const decided = decideSeriesNotify(request, scope, left(next), gainsFirst);
  const { cn, login } = request.organizer;
  const organizer = organizerOn([...scope.stored, ...(scope.others ?? [])]) ?? `ORGANIZER${cn}:mailto:${login}`;
  const listOf = (block: string) => comparisonState(guestsOn([block], isSelf).map(([key]) => key).sort());
  const list = listOf(was[main]);
  const [silenced, unsilenced] = [new Set<string>(), new Set<string>()];

  const listed = next.map((block, i) => {
    const lineEnding = detectLineEnding(block);
    const byAddress = attendeesByAddress(block);
    const lines = parseAllICalProperties(block, 'ATTENDEE');
    let after = lines;
    if (wanted && listOf(was[i]) === list) {
      const own = lines.filter(line => isSelf(calendarAddressKey(splitPropertyLine(line)!.value)));
      const split = splitPropertyLine(organizer)!;
      const cnParam = split.head.slice(1).find(param => paramName(param) === 'CN');
      const accepted = own.length === 0 && byAddress.size === 0 && wanted.length > 0 && decided.notify
        ? [`ATTENDEE${cnParam ? `;${cnParam}` : ''};PARTSTAT=ACCEPTED:${split.value}`] : [];
      after = [...own, ...accepted, ...wanted.map((guest) => {
        const key = calendarAddressKey(guest.email);
        const held = byAddress.get(key);
        if (held) return keptGuestLine(held, guest.name);
        if (!decided.notify) silenced.add(key);
        return newGuestLine(guest, !decided.notify);
      })];
    }
    if (notifyArg === true) {
      after = after.map((line) => {
        const invited = unsilencedLine(line, isSelf);
        if (invited) unsilenced.add(invited.key);
        return invited?.line ?? line;
      });
    }
    if (after.join('\n') === lines.join('\n')) return block;
    let out = removeAllICalProperties(block, 'ATTENDEE');
    if (after.length > 0) out = insertBeforeEndVEvent(out, after.map(line => foldICalLine(line, lineEnding)).join(lineEnding));
    return hasICalProperty(out, 'ORGANIZER') ? out : replaceICalProperty(out, 'ORGANIZER', foldICalLine(organizer, lineEnding));
  });
  const reset = new Set<string>();
  const stays = new Set(left(listed));
  const changed = !resetsAnswers ? listed : listed.map((block, i) => {
    if (!stays.has(block)) return block;
    const { data, answered } = withAnswersReset(was[i], block, isSelf);
    for (const key of answered) reset.add(key);
    return data;
  });

  // A split is mailed to every guest of both series whatever it changes (measured).
  const isQuiet = scope.of !== 'fromOccurrence' && isQuietChange(was, changed);
  const notify = decided.notify && !isQuiet;
  const outcome: SchedulingOutcome = isQuiet ? { notify: false, source: 'default', reason: 'quiet-fields', role: 'organised' }
    : { ...decided.outcome, ...(silenced.size ? { silentGuests: silenced.size } : {}), ...(unsilenced.size ? { unsilenced: unsilenced.size } : {}), ...(reset.size ? { answersReset: reset.size } : {}) };
  return {
    next: changed,
    mail: {
      isOn: notify, outcome, ...(notify || !request.isOrganised ? { organizer } : {}),
      plan: { notify, outcome, role: 'organised', ...decided.ended, ...seriesGuests(request, notify, scope, left(changed), { was: was[main], is: changed[main] }) },
    },
  };
}

// ---- a repeating invitation (#146) ----

const OWN_COPY_OUTCOME: SchedulingOutcome = { notify: false, source: 'default', reason: 'own-copy', role: 'received' };

/** Whether every block of a record names the one organizer, whose keys all its ORGANIZER lines gave are `organizers`; a line outside the blocks can name it as well. */
const isOneOrganizers = (data: string, organizers: string[]) =>
  new Set(organizers).size === 1 && extractVEventBlocks(data).every(block => parseAllICalProperties(block, 'ORGANIZER').length === 1);

const isWhollyOrganisedBy = (data: string, organizers: string[]) => isOneOrganizers(data, organizers) && organizers.length === extractVEventBlocks(data).length;

type IsOwn = (key: string) => boolean;

const calendarTitleOf = (block: string) => unescapeICalText(parseICalValue(block, 'SUMMARY') ?? '');

/** The record with `block` in place of the occurrence's own, or after the last where it had none, and every other block as `other` leaves it. */
function withBlock(icalData: string, { editedAt }: ProvenOccurrence, block: string, other: (block: string) => string = b => b): string {
  const last = extractVEventBlocks(icalData).length - 1;
  return editVEvents(icalData, (b, at) => (at === editedAt ? block : editedAt === undefined && at === last ? `${other(b)}${detectLineEnding(icalData)}${block}` : other(b)));
}

/** This account's answer on a block, by address, as `carriesPartstat` reads one; an address has the answer of its first line. */
function answersOn(block: string, isOwn: IsOwn): Map<string, string> {
  const answers = new Map<string, string>();
  for (const { address, head } of ownAttendeeLines(block, isOwn)) {
    const answer = head.slice(1).find(p => paramName(p) === 'PARTSTAT');
    if (!answers.has(address)) answers.set(address, answer === undefined ? 'needs-action' : asciiLower(paramValue(answer)));
  }
  return answers;
}

/** A block with this account's answer on it, its line carrying what the web app writes with one (docs/fastmail-action-availability.md, "A repeating invitation"). */
const answeredBlock = (block: string, isOwn: IsOwn, partstat: string, at: string) =>
  setAttendeePartstat(block, isOwn, partstat, { 'RSVP': 'FALSE', 'X-SEQUENCE': /^\+?(\d+)$/.exec(parseICalValue(block, 'SEQUENCE')?.trim() ?? '')?.[1] ?? '0', 'X-DTSTAMP': at });

/** A block with no reminder, the calendar's defaults included. */
function withoutReminders(block: string): string {
  const lines = block.split(/\r?\n/);
  refuseFoldedComponentMarkers(lines);
  for (const { start, end } of scanAlarmBlocks(lines).blocks.reverse()) lines.splice(start, end - start + 1);
  const data = lines.join(detectLineEnding(block));
  return followsDefaultReminders(block) ? replaceICalProperty(data, 'X-JMAP-USEDEFAULTALERTS', OWN_REMINDERS_FLAG) : data;
}

const isCancelled = (block: string) => asciiLower(parseICalValue(block, 'STATUS')?.trim() ?? '') === 'cancelled';

/** Whether the calendar server could mail the organizer a reply from this account about a block (derived from the Cyrus source). */
const canReply = (block: string, isOwn: IsOwn) => parseAllICalProperties(block, 'ORGANIZER').every((line) => {
  const split = splitPropertyLine(line);
  return split !== undefined && !agentSilences(firstScheduleAgent(split.head));
}) && ownAttendeeLines(block, isOwn).some(({ head }) => nonServerAgent(head.slice(1)) === undefined);

/** The part of a plan that says who is on an invitation; its organizer is the only one a write to it can mail. */
const receivedPlan = (blocks: string[], isOwn: IsOwn, outcome: SchedulingOutcome, { ended, endMs }: ScopeEnd): Omit<WritePlan, 'reminders'> => {
  const organizer = writtenOrganizerKey(blocks[0]);
  return {
    notify: outcome.notify, outcome, role: 'received', ended, endKnown: endMs !== undefined,
    ...planGuests(peopleAsOne(blocks), undefined, 'received', 'received', false, { isSelf: key => key === organizer || isOwn(key) }),
  };
};

/**
 * What a delete of an invitation, whole or of one occurrence, asks of the server's scheduling:
 * the organizer may be mailed a decline of `blocks`. By default a whole one mails no one where the
 * series itself is not answered, as in the web app, which was measured; the default for one
 * answered tentative or declined is derived. A series that does not list this account goes by the
 * occurrences that do and are neither cancelled nor over.
 */
function receivedDeleteMail(
  of: 'occurrence' | 'series', blocks: string[], master: string, isOwn: IsOwn, notifyArg: boolean | undefined, end: ScopeEnd, hasEnded: (block: string) => boolean,
): SeriesMail {
  const reaches = blocks.some(block => canReply(block, isOwn));
  const listing = blocks.filter(block => answersOn(block, isOwn).size > 0);
  const isByOccurrence = of === 'series' && !listing.includes(master);
  const judged = isByOccurrence ? listing.filter(block => !isCancelled(block) && !hasEnded(block)) : of === 'series' ? [master] : blocks;
  const isAnswered = judged.some(block => [...answersOn(block, isOwn).values()].some(answer => answer !== 'needs-action'));
  const received: SchedulingReason = of === 'occurrence' ? (end.endMs === undefined ? 'occurrence-end-unknown' : 'occurrence-received')
    : isByOccurrence ? (isAnswered ? 'occurrence-answered' : 'no-occurrence-answered')
    : !isAnswered ? 'unanswered' : end.isUnknown ? 'answered-end-unknown' : 'answered';
  const reason: SchedulingReason = !reaches ? 'no-reply' : end.ended ? `${of}-ended` : isCancelled(master) || (of === 'occurrence' && blocks.every(isCancelled)) ? 'cancelled' : received;
  const outcome: SchedulingOutcome = reaches && notifyArg !== undefined ? { notify: notifyArg, source: 'caller', role: 'received' }
    : { notify: reason === received && (of === 'occurrence' || isAnswered), source: 'default', reason, role: 'received' };
  return { isOn: outcome.notify, outcome, isReceived: true, plan: receivedPlan(blocks, isOwn, outcome, end) };
}

/** Whether an edited block says only what `series` gives its occurrence: its start, the length, and what `contentOf` reads. */
function saysAsSeries(block: string, series: string, contentOf: (block: string) => string): boolean {
  const [start, name] = ['DTSTART', 'RECURRENCE-ID'].map(property => parseAllICalProperties(block, property)[0]);
  return isWrittenAlike(start, name) && sameLength(block, series) && contentOf(block) === contentOf(series);
}

/**
 * Whether a record read back holds what a write to an invitation changed, and the rest of the
 * event. Judged by this account's answer and not by the whole of its line: the server and the web
 * app keep other parameters there, and have dropped them again. A block that says what the series
 * does may be gone, which the web app's saves have done too (both measured,
 * docs/fastmail-action-availability.md, "A repeating invitation"; that this server's own writes
 * can meet either is derived).
 */
const holdsInvitation = (isOwn: IsOwn) => (held: string, written: string, login: string): boolean => {
  const texts = (block: string) => ['SUMMARY', 'DESCRIPTION', 'LOCATION'].map(name => fieldValue(block, name));
  const ownPart = (block: string) => comparisonState([texts(block), [...answersOn(block, isOwn)].map(comparisonState).sort(), quietState(block, login)]);
  const state = (block: string) => comparisonState([timesState(block), ownPart(block), linesState(block, 'RRULE', ruleState(block)), [...new Set(exclusionLines(block).map(occurrenceNameKey))].sort()]);
  const isSame = (is: string, block: string) => state(is) === state(block);
  /** The edited blocks by name, in their order: two can share a name, or have none but in an alarm. */
  const editedByName = (blocks: string[]) => {
    const byName = new Map<string, string[]>();
    for (const block of blocks.filter(hasRecurrenceId)) {
      const line = parseAllICalProperties(block, 'RECURRENCE-ID')[0];
      const name = line === undefined ? '' : occurrenceNameKey(line);
      byName.set(name, [...byName.get(name) ?? [], block]);
    }
    return byName;
  };
  const [is, sent] = [held, written].map(data => extractVEventBlocks(readOnSeriesClock(data)));
  const series = is.find(block => !hasRecurrenceId(block));
  if (series === undefined || !sent.every(block => hasRecurrenceId(block) || isSame(series, block))) return false;
  const kept = editedByName(is);
  return [...editedByName(sent)].every(([name, blocks]) => {
    const now = kept.get(name) ?? [];
    return now.length <= blocks.length && blocks.every((block, at) => (at < now.length ? isSame(now[at], block) : saysAsSeries(block, series, ownPart)));
  });
};

/** What a change to this account's own copy leaves of the blocks of a repeating invitation. */
interface OwnCopyChange { next: string[]; outcome?: ReminderOutcome; changes?: ReminderChanges }

/**
 * Free/busy and reminders set on every occurrence of an invitation, as the web app leaves them
 * (docs/fastmail-action-availability.md, "A repeating invitation"): free/busy reaches each edited
 * occurrence that had the series', and a changed list of reminders each that had the series' or
 * none of its own, one reminder under one id throughout.
 */
function changeOwnCopy(blocks: string[], fields: UpdateEventFields, asked: Pick<WholeSeriesRequest, 'reminders' | 'replaceReminders'>, login: string, configuredZone: string): OwnCopyChange {
  const master = blocks.find(block => !hasRecurrenceId(block))!;
  const { data, lineEnding } = patchEventFields(master, fields, configuredZone, 'series');
  const { reminders, replaceReminders } = asked;
  const ids = new Map<WritableReminderSpec, string>();
  const idOf = (spec: WritableReminderSpec) => { if (!ids.has(spec)) ids.set(spec, randomUUID()); return ids.get(spec)!; };
  const withList = (stored: string, block: string) => patchBlockReminders(stored, block, reminders!, replaceReminders, login, lineEnding, idOf);
  const patched = reminders && withList(master, data);
  const outcome = patched?.outcome;
  if (outcome) outcome.of = 'series';
  const [was, is] = [master, data].map(readTransparency);
  const hasNone = (block: string) => storedReminders(block, login).stored.length === 0 && !followsDefaultReminders(block);
  const line = parseAllICalProperties(data, 'TRANSP')[0];
  const next = blocks.map((block) => {
    if (block === master) return patched?.data ?? data;
    const edited = was !== is && readTransparency(block) === was ? replaceICalProperty(block, 'TRANSP', line ?? null) : block;
    const follows = startsOnADate(block) === startsOnADate(master) && (hasNone(block) || reminderState(block, login) === reminderState(master, login));
    if (!outcome || !follows) return edited;
    const given = withList(block, edited);
    if (given.outcome) outcome.removed = [...new Set([...outcome.removed, ...given.outcome.removed])];
    return given.data;
  });
  return { next, outcome, changes: patched?.changes };
}

/**
 * The line of a guest new to an event, as the web app stores one (docs/fastmail-action-availability.md,
 * "The guest lines"). NONE keeps a silent one silent through every later write too, which the
 * request header alone would not.
 */
const newGuestLine = (guest: { email: string; name?: string }, isSilent: boolean) =>
  `ATTENDEE${guest.name ? `;CN=${quoteParamValue(guest.name)}` : ''};RSVP=TRUE;PARTSTAT=NEEDS-ACTION${isSilent ? ';SCHEDULE-AGENT=NONE' : ''}:mailto:${guest.email}`;

/** The line of a guest who stays on an event: as stored, answer included, but for a name that is new. */
const keptGuestLine = (held: { line: string; guest: Participant }, name: string | undefined) =>
  (name === undefined || name === held.guest.name ? held.line : withCommonName(held.line, name));

/** A silent guest's line with the mark off, or undefined for any other line, one that cannot be read included. */
function unsilencedLine(line: string, isSelf: (key: string) => boolean): { key: string; line: string } | undefined {
  const split = splitPropertyLine(line);
  const key = split && calendarAddressKey(split.value);
  return split && key !== undefined && parseAttendee(line).silent && !isSelf(key) ? { key, line: withoutScheduleAgent(split) } : undefined;
}

/**
 * Whether a write stores a block's start in another zone, or at another clock or date, or in
 * another form, the same moment included, as the web app counts it.
 */
function changesStart(was: string, is: string): boolean {
  const [from, to] = [was, is].map(block => startLineOf(withItsDates(block)));
  if (from === undefined) return to !== undefined;
  // No write takes a stored start off.
  const [stored, written] = [from, to!].map(line => `${zoneState(line)}:${describeDateProperty(line).value}`);
  return stored !== written;
}

/**
 * The event with every guest set back to not answered, as the web app stores a change of start
 * (docs/fastmail-action-availability.md, "Which changes reset them"), and who had answered on any
 * line of `was`, the block before the call: a new guest list keeps one line of a guest who has two.
 */
function withAnswersReset(was: string, data: string, isSelf: (key: string) => boolean): { data: string; answered: Set<string> } {
  const had = new Set(parseAllICalProperties(was, 'ATTENDEE').map(splitPropertyLine).filter((split) => {
    const answer = split?.head.slice(1).find(p => paramName(p) === 'PARTSTAT');
    return answer !== undefined && asciiLower(paramValue(answer)) !== 'needs-action';
  }).map(split => calendarAddressKey(split!.value)));
  const answered = new Set<string>();
  const reset = mapICalProperties(data, 'ATTENDEE', (line) => {
    const split = splitPropertyLine(line);
    if (!split) return line;
    const key = calendarAddressKey(split.value);
    if (isSelf(key)) return line;
    if (had.has(key)) answered.add(key);
    return `${withParams(split.head, { RSVP: 'TRUE', PARTSTAT: 'NEEDS-ACTION' }).join(';')}:${split.value}`;
  });
  return { data: reset, answered };
}

function withCommonName(line: string, name: string): string {
  const split = splitPropertyLine(line)!;
  return `${[split.head[0], ...(name ? [`CN=${quoteParamValue(name)}`] : []), ...split.head.slice(1).filter(p => paramName(p) !== 'CN')].join(';')}:${split.value}`;
}

/** Whether `notify: true` by itself is a change to `blocks`: it invites a guest marked silent. */
const invitesSilent = ({ notifyArg, own }: SeriesPeopleRequest, blocks: string[]) =>
  notifyArg === true && guestsOn(blocks, key => own?.has(key) ?? false).some(([, { guest }]) => guest.silent);

const NOTIFY_ALONE = 'notify by itself is a change only when it is true and a guest is marked silent.';

/** Ends a sentence on a write that is stored otherwise than asked and is not undone. */
const LEFT_AS_WRITTEN = 'What was written was left in place, since putting the series back could mail its guests as well; check it with list_calendar_events.';
const LEFT_AS_ANSWERED = 'What was written was left in place, since putting the series back could mail its organizer as well; check it with get_calendar_event and occurrence.';
const CHECK_OCCURRENCE = 'check it with get_calendar_event and occurrence';

/** Why a write may not be made, or this account's addresses where the record names an organizer. */
type PeopleGate = { reason: string } | { own?: Map<string, string>; /** One other person organises the whole of it. */ isReceived?: true };

/** What a call asks of a series, before its record is read. */
type AskedOfSeries = Pick<WholeSeriesRequest, 'rule' | 'endsRepeat' | 'moveSeriesTo' | 'reminders' | 'replaceReminders'> & { notify: boolean | undefined };

/**
 * Refuses a write to one occurrence that could mail, where the stored definition of the series'
 * zone does not have the offset the write goes by: the server could then change another occurrence,
 * which a write that mails no one finds out afterwards and undoes.
 */
function refuseContradictedZone(icalData: string, { series, resolved }: ProvenOccurrence, action: EventWriteAction, title: string, whom = 'its guests'): void {
  if (series.zone === undefined || resolved.target.kind !== 'instant' || definitionHasOffset(icalData, series.zone, resolved.target.ms)) return;
  throw occurrenceSeriesRefusal(action, title, `the time zone definition stored on it does not agree with "${describeUntrustedAt(series.zone, ZONE_ECHO_LIMIT)}", so the calendar server could take the change for another occurrence and mail ${whom} about that`
    + (action === 'respond' ? '' : '. With notify: false it is made, checked, and undone if it went wrong'));
}

/** Whether every stored definition of the series' time zone gives, at `ms`, the offset this server reads it at; true where none is stored. */
function definitionHasOffset(icalData: string, zone: string, ms: number): boolean {
  const lines = icalData.split(/\r?\n/);
  return extractVTimezoneBlocks(lines).filter(b => zoneNamesEqual(b.tzid, zone))
    .every(({ start, end }) => definitionOffsetMs(unfoldedICalLines(lines.slice(start, end + 1).join('\n')).join('\n'), ms) === zoneOffsetMsAt(ms, zone));
}

/** The offset a time zone definition gives at `ms`: that of its last change by then. Undefined where one of its changes cannot be placed, two at that moment differ, or a part states its start or an offset twice or leaves a change out. */
export function definitionOffsetMs(definition: string, ms: number): number | undefined {
  let latest: { atMs: number; offsetMs: number | undefined } | undefined;
  for (const part of definition.split(/^BEGIN:(?:STANDARD|DAYLIGHT)[ \t]*$/im).slice(1)) {
    const isStatedTwice = ['TZOFFSETFROM', 'TZOFFSETTO', 'DTSTART'].some(name => parseAllICalProperties(part, name).length > 1);
    if (isStatedTwice || hasICalProperty(part, 'EXDATE')) return undefined;
    const [from, to] = ['TZOFFSETFROM', 'TZOFFSETTO'].map(name => utcOffsetMs(parseICalValue(part, name)));
    if (from === undefined || to === undefined) return undefined;
    const clockMs = (value: string | undefined) => {
      const m = /^(\d{4})(\d{2})(\d{2})T(\d{2})(\d{2})(\d{2})$/.exec(value?.trim() ?? '');
      return m ? Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +m[6]) : NaN;
    };
    const startMs = clockMs(parseICalValue(part, 'DTSTART'));
    const listed = parseAllICalProperties(part, 'RDATE').flatMap(line => line.slice(findValueBoundary(line) + 1).split(',')).map(clockMs);
    const rules = parseAllICalProperties(part, 'RRULE');
    const ruled = rules.map(line => lastYearlyChange(line.slice(findValueBoundary(line) + 1), startMs, from, ms));
    if ([startMs, ...listed].some(Number.isNaN) || rules.length > 1 || ruled.includes('unknown')) return undefined;
    for (const clock of [startMs, ...listed, ...ruled as Array<number | undefined>]) {
      if (clock === undefined || clock - from > ms || (latest && clock - from < latest.atMs)) continue;
      const isContradicted = latest?.atMs === clock - from && latest.offsetMs !== to;
      latest = { atMs: clock - from, offsetMs: isContradicted ? undefined : to };
    }
  }
  return latest?.offsetMs;
}

function utcOffsetMs(value: string | undefined): number | undefined {
  const m = /^([+-])(\d{2})(\d{2})(\d{2})?$/.exec(value?.trim() ?? '');
  return m ? (m[1] === '-' ? -1 : 1) * (+m[2] * 3600 + +m[3] * 60 + +(m[4] ?? 0)) * 1000 : undefined;
}

/**
 * The last change by `ms` that a definition's yearly rule makes, as its clock before the change
 * read as UTC; undefined for none. `unknown` for a rule that is not one day of one month a year.
 */
function lastYearlyChange(rule: string, startMs: number, fromMs: number, ms: number): number | undefined | 'unknown' {
  const parts = new Map(rule.trim().toUpperCase().split(';').map(part => part.split('=') as [string, string]));
  const day = /^([+-]?[1-5])?(SU|MO|TU|WE|TH|FR|SA)$/.exec(parts.get('BYDAY') ?? '');
  const monthDays = parts.get('BYMONTHDAY')?.split(',').map(Number);
  const month = Number(parts.get('BYMONTH'));
  const until = /^(\d{4})(\d{2})(\d{2})(?:T(\d{2})(\d{2})(\d{2})(Z)?)?$/.exec(parts.get('UNTIL') ?? '');
  const isRead = parts.get('FREQ') === 'YEARLY' && (parts.get('INTERVAL') ?? '1') === '1' && month >= 1 && month <= 12
    && (day ? day[1] !== undefined || monthDays !== undefined : !parts.has('BYDAY') && monthDays?.length === 1)
    && (monthDays ?? []).every(n => n >= 1 && n <= 31) && (until !== null || !parts.has('UNTIL'))
    && [...parts.keys()].every(name => ['FREQ', 'INTERVAL', 'BYMONTH', 'BYDAY', 'BYMONTHDAY', 'UNTIL', 'WKST'].includes(name));
  if (!isRead) return 'unknown';
  const untilMs = !until ? Infinity
    : until[4] === undefined ? Date.UTC(+until[1], +until[2] - 1, +until[3] + 1) - 1 - fromMs
      : Date.UTC(+until[1], +until[2] - 1, +until[3], +until[4], +until[5], +until[6]) - (until[7] ? 0 : fromMs);
  const limitMs = Math.min(ms, untilMs) + fromMs;
  const nth = Number(day?.[1] ?? 0);
  for (let year = new Date(limitMs).getUTCFullYear(); year >= new Date(startMs).getUTCFullYear(); year--) {
    const length = new Date(Date.UTC(year, month, 0)).getUTCDate();
    const days = Array.from({ length }, (_, i) => i + 1).filter(d => (!monthDays || monthDays.includes(d))
      && (!day || new Date(Date.UTC(year, month - 1, d)).getUTCDay() === ['SU', 'MO', 'TU', 'WE', 'TH', 'FR', 'SA'].indexOf(day[2]))
      && (nth === 0 || nth === (nth > 0 ? Math.ceil(d / 7) : -Math.ceil((length - d + 1) / 7))));
    const changes = days.map(d => Date.UTC(year, month - 1, d) + (startMs % 86_400_000 + 86_400_000) % 86_400_000).filter(at => at >= startMs && at <= limitMs);
    if (changes.length > 0) return Math.max(...changes);
  }
  return undefined;
}

function withoutScheduleAgent(split: { head: string[]; value: string }): string {
  return `${split.head.filter((p, i) => i === 0 || paramName(p) !== 'SCHEDULE-AGENT').join(';')}:${split.value}`;
}

export interface RespondToCalendarEventResult {
  /** This account's addresses whose status was written, as its address set spells them. */
  answered?: string[];
  /** Every own line already carried the answer, so nothing was written and no mail went. */
  unchanged?: true;
  /** How many occurrences of a repeating invitation keep another answer, given to them alone (#146). */
  keptAnswers?: number;
  /** Set when an answer to a repeating invitation was sent but not shown to be stored as asked (#146). */
  unconfirmed?: NonNullable<UpdateCalendarEventResult['unconfirmed']>;
  /** Set, and nothing written, on a dry run of an answer to a repeating invitation. */
  plan?: WritePlan;
  /** Collections that failed to list, so were not searched for another copy (#136). */
  brokenCollections?: BrokenCollections;
}

const asList = (value: unknown): any[] => (Array.isArray(value) ? value : value === undefined || value === null ? [] : [value]);

/**
 * An href as compared with the collection's url: resolved against it, each path segment decoded on
 * its own, for the reasons at `collectionPathSegments`, and trailing slashes dropped. An empty
 * segment inside the path counts.
 */
function collectionHrefKey(href: string, collectionUrl: string): string {
  const base = resolveCollectionUrl(collectionUrl, CALDAV_URL_MATCH_BASE)?.href ?? CALDAV_URL_MATCH_BASE;
  const url = resolveCollectionUrl(href, base);
  if (url === undefined) return href;
  const path = url.pathname.split('/').map(segment => collectionPathSegments(segment)[0] ?? '').join('/');
  return `${url.origin}${path.replace(/\/+$/, '')}`;
}

/**
 * The collection's own calendar-user-address-set from a Depth-0 PROPFIND answer: its hrefs when
 * the collection's response holds the property in a 200 propstat, 'absent' when it holds it in a
 * 404 propstat, and undefined for any other answer, which the caller refuses. Read off the parse
 * tsdav keeps in `raw`, because its `props` drop a failed propstat whatever its status, and its
 * `ok` reflects the HTTP status, so a 2xx it could not parse still reads as ok.
 */
function collectionAddressSet(responses: unknown, collectionUrl: string): string[] | 'absent' | undefined {
  const list = asList(responses);
  if (list.length === 0 || list.some(r => !r?.ok)) return undefined;
  const wanted = collectionHrefKey(collectionUrl, collectionUrl);
  const ours = asList(list[0]?.raw?.multistatus?.response)
    .filter(r => typeof r?.href === 'string' && collectionHrefKey(r.href, collectionUrl) === wanted);
  if (ours.length !== 1) return undefined;
  const holding = asList(ours[0].propstat)
    .filter(ps => ps?.prop !== null && typeof ps?.prop === 'object' && 'calendarUserAddressSet' in ps.prop);
  if (holding.length !== 1) return undefined;
  const status = /^\S+\s+(\d{3})/.exec(String(holding[0].status ?? ''))?.[1];
  if (status === '404') return 'absent';
  if (status !== '200') return undefined;
  // An href element tsdav did not keep as text (a number, an empty one) stays as '', so a set of
  // only those is refused as holding no mail address rather than read as absent.
  return asList(holding[0].prop.calendarUserAddressSet?.href).map(h => (typeof h === 'string' ? h : ''));
}

/**
 * When an event ends, by the read path's rules (`eventIntersectsWindow`), or undefined where its
 * start, or an end it states, cannot be read: such an event cannot be judged ended or not.
 */
function eventEndMs(event: Pick<ParsedCalendarEvent, 'start' | 'end' | 'timeZone' | 'endTimeZone'>, zone: string): number | undefined {
  if (!event.start) return undefined;
  const startZone = zoneForValue(event.timeZone, zone);
  const endZone = event.endTimeZone === undefined ? startZone : zoneForValue(event.endTimeZone, zone);
  const startMs = resolveCalendarInstantMs(event.start, startZone);
  if (Number.isNaN(startMs)) return undefined;
  if (event.end) {
    const endMs = resolveCalendarInstantMs(event.end, endZone);
    return Number.isNaN(endMs) ? undefined : Math.max(endMs, startMs);
  }
  if (DATE_ONLY_EVENT_VALUE.test(event.start.trim())) {
    const nextMidnight = resolveCalendarInstantMs(nextDateOnly(event.start.trim()), startZone);
    return Number.isNaN(nextMidnight) ? startMs + 24 * 60 * 60 * 1000 : nextMidnight;
  }
  return startMs;
}

const RESPONSE_PARTSTATS: Record<string, string> ={ accepted: 'ACCEPTED', declined: 'DECLINED', tentative: 'TENTATIVE' };

const CANCELLED_UNANSWERED = 'has been cancelled by its organizer, and the calendar server sends no reply to a cancelled event, so an answer written here would email nobody.';
const ENDED_UNANSWERED = 'has already ended, and this server does not answer an event that has ended.';

function respondPartstat(response: unknown): string {
  const key = typeof response === 'string' ? response.trim().toLowerCase() : undefined;
  if (key === undefined || !Object.hasOwn(RESPONSE_PARTSTATS, key)) {
    const received = typeof response === 'string' ? `"${echoCallerText(response)}"` : response === null ? 'null' : typeof response;
    throw new InvalidInputError(`response must be one of accepted, declined or tentative; received ${received}. Nothing was changed.`);
  }
  return RESPONSE_PARTSTATS[key];
}

function classifyWrittenLine(line: string, configuredZone: string): CalendarZoneWriteInfo {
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

/** `classifyWrittenLine` for a side as given, whose second pass through a repeated hour a repeating event's length can end in. */
function classifyWrittenSide({ formatted, zone }: WrittenSides[number], configuredZone: string): CalendarZoneWriteInfo {
  if (!formatted.secondPass || zone === undefined) return classifyWrittenLine(formatted.line, configuredZone);
  const time = displayInstant(formatted.ms!, configuredZone);
  return { kind: 'zoned', zone, time, ...(zoneNamesEqual(zone, configuredZone) ? {} : { native: displayInstant(formatted.ms!, zone) }) };
}

/** An excluded occurrence as the caller reads it, then where and as what it was written. */
function describeExcludedOccurrence(excluded: string, written: CalendarZoneWriteInfo, writtenAs: string | undefined): string {
  if (written.kind === 'allday') return `${excluded} (all-day, no time component)`;
  if (written.kind === 'floating') return `${excluded} (floating, no time zone)`;
  return `${excluded} (written in ${describeCalendarZoneWrite(written)}${writtenAs === undefined ? '' : ` as ${writtenAs}`})`;
}

function describeCalendarZoneWrite(info: CalendarZoneWriteInfo): string {
  switch (info.kind) {
    case 'zoned': return `zone "${describeUntrustedAt(info.zone, WRITTEN_ZONE_ECHO_LIMIT)}"${etcGmtOffsetNote(info.zone ?? '')}`;
    case 'utc': return 'UTC';
    case 'floating': return 'floating (no zone)';
    case 'allday': return 'all-day (no time component)';
  }
}

/** Refuse a present, non-string text field by its type; escapeICalText throws a TypeError on one. */
export function assertTextType(name: string, value: unknown): void {
  if (value != null && typeof value !== 'string') {
    throw new InvalidInputError(`${name} must be a string; received ${Array.isArray(value) ? 'array' : typeof value}.`);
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

/** The times a create or update wrote (#257): each as a read shows it, then where it was written. */
function describeWrittenTimes(sides: Array<['start' | 'end', CalendarZoneWriteInfo | undefined]>): string {
  const parts: string[] = [];
  for (const [label, info] of sides) {
    if (!info) continue;
    const time = info.time === undefined ? '' : ` ${info.time}`;
    parts.push(info.kind === 'allday' ? `${label}${time} (all-day, no time component)`
      : info.kind === 'floating' ? `${label}${time} (written floating, with no zone)`
        : `${label}${time} (written in ${describeCalendarZoneWrite(info)}${info.native === undefined ? '' : ` as ${info.native}`})`);
  }
  const text = parts.join('; ');
  return text === '' ? '' : `${text[0].toUpperCase()}${text.slice(1)}.`;
}

// The sentence create_calendar_event appends, from the written result only (#157).
export function describeCreateCalendarEventResult(result: CreateCalendarEventResult): string {
  const scheduling = describeScheduling(result.scheduling);
  return ` ${[describeWrittenTimes([['start', result.start], ['end', result.end]]), scheduling, result.lengthNote].filter(Boolean).join(' ')}`;
}

// As above, for the sides the update wrote.
export function describeUpdateCalendarEventResult(result: UpdateCalendarEventResult): string {
  const { putOnFloating: floating } = result;
  const was = floating && `${floating.losesZone ? 'The time zone was taken off, and the' : 'The'} start was ${floating.was}.`;
  const text = [describeStoppedRepeating(result.stoppedRepeating), describeSeriesShift(result.series, result.stoppedRepeating !== undefined), was, describeWrittenTimes([['start', result.start], ['end', result.end]]), result.sharesStart && 'Another occurrence of the series starts at that time too.', result.lengthNote, result.split ? '' : describeScheduling(result.scheduling), describeReminderOutcome(result.reminders)]
    .filter(Boolean).join(' ');
  if (result.split) return `. ${[describeSplit(result.split), text && `In the new series: ${text}`, describeScheduling(result.scheduling)].filter(Boolean).join(' ')}`;
  return text === '' ? '' : `. ${text}`;
}

const counted = (n: number, one: string) => `${n} ${n === 1 ? one : `${one}s`}`;

export function describeDropped({ exclusions, edited }: DroppedParts): string | undefined {
  const parts = [...(edited ? [counted(edited, 'edited occurrence')] : []), ...(exclusions ? [`${counted(exclusions, 'exclusion')} for deleted occurrences`] : [])];
  return parts.length ? parts.join(' and ') : undefined;
}

export const describeEnds = (ends: SeriesEnd) => ('count' in ends ? `after ${counted(ends.count, 'occurrence')}, deleted ones counted` : `on ${ends.until}`);

/** What an occurrence edited on its own has after a change to it and every later one that did not all reach it. */
export function describeKeeps({ what, now = {} }: NonNullable<FromOccurrence['keeps']>, tense: 'done' | 'planned'): string {
  const [starts, lasts] = tense === 'done' ? ['starts', 'lasts'] : ['start', 'last'];
  const times = [now.start && `${starts} at ${now.start}`, now.length && `${lasts} ${now.length}`].filter(Boolean).join(' and ');
  return `was edited on its own and ${[
    what.length ? `keeps its own ${what.length > 1 ? `${what.slice(0, -1).join(', ')} and ` : ''}${what[what.length - 1]}` : '',
    times && `${tense === 'done' ? 'now' : 'will'} ${times}`,
  ].filter(Boolean).join(', and ')}`;
}

export const describeBothOn = ({ count, first }: NonNullable<FromOccurrence['bothOn']>) => `${first.join(', ')}${count > first.length ? `, …and ${count - first.length} more` : ''}`;

function describeSplit({ at, newEventId, ends, parts, remaining, keeps, bothOn }: NonNullable<UpdateCalendarEventResult['split']>): string {
  const went = describeDropped(parts);
  return `The occurrence of ${at} and every later one are now a series of their own, event ID "${newEventId}"${keeps ? '' : ', which has the change'}. `
    + (keeps ? `The later ones have the change. The one of ${at} ${describeKeeps(keeps, 'done')}. To change it, pass that event ID with occurrence "${keeps.under}". ` : '')
    + `The original series keeps the earlier ones and now ends ${describeEnds(ends)}.`
    + (remaining === undefined ? '' : ` The new series has the ${counted(remaining, 'occurrence')} that were left, deleted ones counted.`)
    + (went === undefined ? '' : ` Moved to the new series: ${went}.`)
    + (bothOn === undefined ? '' : ` Both series now have an occurrence on ${describeBothOn(bothOn)}.`);
}

function describeStoppedRepeating(stopped: UpdateCalendarEventResult['stoppedRepeating']): string {
  if (!stopped) return '';
  const left = describeEventLeft(stopped.dropped, 'was');
  return `One event is left, ${stopped.start === UNREADABLE_START ? 'with a start that cannot be read' : `starting ${stopped.start}`}. Dropped with the repeat rule: ${describeDropped(stopped.dropped) ?? 'no edited or deleted occurrences'}.`
    + (left ? ` ${stopped.dropped.firstWas === 'unknown' ? `${left[0].toUpperCase()}${left.slice(1)}` : `It is ${left}`}.` : '');
}

/** Which occurrence the one event left is, where the calendar did not show it as it now stands. */
export function describeEventLeft({ firstWas }: DroppedParts, is: 'is' | 'was'): string | undefined {
  if (firstWas === undefined) return undefined;
  return {
    deleted: 'the series\' original first occurrence, which had been deleted on its own',
    edited: 'the series\' original first occurrence, not the edited one that stood in its place',
    unknown: `an exclusion or edited occurrence ${is} stored in a form that cannot be read, so whether the first occurrence had been deleted or edited is not known`,
  }[firstWas];
}

/** Why a call writes nothing. An edited occurrence may still hold another value than the series does. */
export const describeNoChange = ({ of, keptZone }: NoChange) => `${{ series: 'the series', occurrence: 'this occurrence', event: 'this event' }[of]} already has every value passed`
  + (keptZone === undefined ? '' : `. It is still stored in time zone "${describeUntrustedAt(keptZone, ZONE_ECHO_LIMIT)}"; to store it in another, pass both start and end with timeZone`);

export const describeOwnLengths = (n: number) => `${counted(n, 'edited occurrence')} ${n === 1 ? 'keeps its' : 'keep their'} own length`;

/**
 * What a move of a series did that its caller may not expect, by the names the approval prompt
 * gives them.
 */
export function describeMoveEffects({ move, recount, ruleEnd, zone, tookAlong, switched, pastEnd }: SeriesShift): { otherDates?: string; retimed?: string; tookAlong?: string; keepStart?: string; undeleted?: string; extra?: string; fewer?: string; more?: string; pastEnd?: string } {
  const { undeleted, extra, fewer, more }: Partial<DateMove> = move ?? recount ?? {};
  const endWas = ruleEnd?.before.slice(0, 10);
  // An end that went to the end of its own day is still on that date.
  const recounted = ({ until, before, after }: Recount) => `The rule ${(endWas ?? until.slice(0, 10)) === until.slice(0, 10) ? 'still' : 'now'} ends on ${endWas === until.slice(0, 10) ? endWas : until}, up to which it now gives ${counted(after, 'occurrence')}, not ${before}`;
  const { retimed, keepStart } = zone ?? {};
  const [one, edited] = [undeleted?.length === 1, pastEnd?.edited];
  const otherDates = ({ count, atLeast, first, isMoved }: OtherDates) => `${atLeast ? 'At least ' : ''}${counted(count, 'occurrence')} `
    + `${isMoved ? 'moved by another number of days than the first' : `${count === 1 ? 'is' : 'are'} now on another date than list_calendar_events showed`}: `
    + `${describeStarts(first)}${count > first.length ? `, …and ${count - first.length} more` : ''}${atLeast ? ', …and later ones' : ''}`;
  return {
    ...(switched?.otherDates && { otherDates: otherDates(switched.otherDates) }),
    ...(retimed && { retimed: `${counted(retimed.length, 'edited occurrence')} now ${retimed.length === 1 ? 'starts' : 'start'} at another time: `
      + describeStarts(retimed) }),
    ...(tookAlong && { tookAlong: `${counted(tookAlong.length, 'edited occurrence')} stored in another time zone than the series, in none, or at the later clock of an hour its zone skips, moved with it: ${describeStarts(tookAlong)}` }),
    ...(keepStart && { keepStart: `${counted(keepStart.length, 'edited occurrence')} ${keepStart.length === 1 ? 'keeps its own start, which is' : 'keep their own starts, which are'} not in the series' old time zone: ${describeStarts(keepStart)}` }),
    ...(undeleted && { undeleted: `${counted(undeleted.length, 'deleted occurrence')} ${one ? 'is' : 'are'} no longer left out, because ${one ? 'its exclusion does' : 'their exclusions do'} not fall on a date the rule now gives: `
      + `${one ? 'it was' : 'they were'} deleted from ${joinCapped(undeleted, ', ', LISTED_OCCURRENCES)}` }),
    ...(extra && { extra: `${counted(extra, 'edited occurrence')} no longer ${extra === 1 ? 'stands in for one the rule gives, so it is an extra one' : 'stand in for ones the rule gives, so they are extra ones'}` }),
    ...(fewer && { fewer: recounted(fewer) }),
    ...(more && { more: recounted(more) }),
    ...(pastEnd && { pastEnd: `The end of the repeat rule, ${pastEnd.until}, is now before the first start. The calendar server lists no occurrence of the series`
      + `${edited ? ` except its ${counted(edited, 'edited one')}` : ''}. The series can still be read by its id${pastEnd.firstGone ? '' : ', and Fastmail shows it once, on its first date'}` }),
  };
}

/** A time zone as a result names it, `quote` marking one that has a name. */
export const zoneInWords = (name: string | null, quote = '') => (name === null ? 'none (floating time)' : `${quote}${describeUntrustedAt(name, ZONE_ECHO_LIMIT)}${quote}`);

export const describeKind = ({ to, zone }: Pick<KindSwitch, 'to' | 'zone'>) => (zone === null ? `${to}, on floating time` : to);

export const describeEndsFreed = ({ edited }: NonNullable<SeriesShift['endZone']>) => (edited ? `, and off the end of ${counted(edited, 'edited occurrence')}` : '');

export const describeWhatIsLeft = ({ isWhole }: NonNullable<KindSwitch['left']>) => (isWhole ? 'left as stored' : 'whose start and end stay as stored');

export const describeLeft = ({ left }: Pick<KindSwitch, 'left'>) => (left ? `, except ${counted(left.count, 'edited occurrence')} ${describeWhatIsLeft(left)}` : '');

export const describeSharedStarts = (count: number) => (count === 1 ? '1 start now has' : `${count} starts now have`) + ' more than one occurrence';

/** Edited occurrences, each by the one it stood for, with where it now starts. */
export const describeStarts = (list: Array<{ of: string; start: string }>) =>
  joinCapped(list.map(({ of, start }) => `the one of ${of} at ${start}`), ', ', LISTED_OCCURRENCES);

/** The most occurrences one sentence names. */
const LISTED_OCCURRENCES = 20;

/** A length, which a mistaken `end` can make days long, and a rule end the call did not name, each before and after; and what a move did beside. */
function describeSeriesShift(shift: SeriesShift = {}, oneLeft: boolean): string {
  const { length, ruleEnd, move, zone, endZone, switched, sharedStarts } = shift;
  const from = zone?.from ?? switched?.from ?? move?.from;
  const newRule = move?.rule ?? switched?.rule;
  return [
    switched && `Every occurrence is now ${describeKind(switched)}${switched.byDefault ? ` and shown as ${switched.transparency}` : ''}${describeLeft(switched)}.`,
    from && `The first start was ${from}.`,
    zone && `The series' time zone changed from ${zoneInWords(zone.before, '"')} to ${zoneInWords(zone.after, '"')}.`,
    endZone && `The series' end was stored in time zone ${zoneInWords(endZone.name, '"')}, which was taken off${describeEndsFreed(endZone)}.`,
    zone?.clock && `On the series' own clock the first start moved from ${zone.clock.before} to ${zone.clock.after}.`,
    newRule && `The repeat rule changed from ${newRule.before} to ${newRule.after}.`,
    length && (oneLeft ? `The event left runs for ${length.after}; the series' occurrences ran for ${length.before}.`
      : `The series' length changed from ${length.before} to ${length.after}.`),
    length?.keepOwn && `${describeOwnLengths(length.keepOwn)}.`,
    switched?.midnight && `${counted(switched.midnight.length, 'edited occurrence')} now ${switched.midnight.length === 1 ? 'starts' : 'start'} at midnight${switched.zone ? ` in time zone ${zoneInWords(switched.zone, '"')}` : ''}: ${describeStarts(switched.midnight)}.`,
    switched?.redated && `${counted(switched.redated.length, 'edited occurrence')} ${switched.redated.length === 1 ? 'is' : 'are'} now on another date than list_calendar_events showed: ${describeStarts(switched.redated)}.`,
    sharedStarts && `${describeSharedStarts(sharedStarts)}.`,
    ruleEnd && `The end of the repeat rule moved from ${ruleEnd.before} to ${ruleEnd.after}.`,
    ...Object.values(describeMoveEffects(shift)).map(effect => `${effect}.`),
  ].filter(Boolean).join(' ');
}

/** Longer than any reminder in words but for the stored text of one this server cannot write. */
const REMINDER_ECHO_LIMIT = 120;

export function describeDefaults({ defaultsFor, keptTimed, keptOwn }: Pick<ReminderChanges, 'defaultsFor' | 'keptTimed' | 'keptOwn'>): string | undefined {
  if (!defaultsFor) return undefined;
  const but = keptTimed ? ` (for timed events on ${counted(keptTimed, 'edited occurrence')} stored with a time)`
    : keptOwn ? ` (except ${counted(keptOwn, 'edited occurrence')}, which ${keptOwn === 1 ? 'keeps its' : 'keep their'} own)` : '';
  return `the calendar's default reminders for ${defaultsFor} events${but}`;
}

// Only what the caller could not work out: that the calendar's defaults stopped applying, and
// what a removal left behind.
function describeReminderOutcome(outcome: ReminderOutcome | undefined): string {
  if (!outcome) return '';
  const { replaced = [] } = outcome;
  const defaults = describeDefaults(outcome);
  // A reminder this server cannot write is shown with its stored text, which whoever made the event chose.
  const old = joinCapped(replaced.map(reminder => describeUntrustedAt(describeReminder(reminder), REMINDER_ECHO_LIMIT)), '; ');
  return [
    defaults && `Every occurrence now has ${defaults}${old && `, in place of: ${old}`}.`,
    !defaults && old && `The reminders replaced were: ${old}.`,
    !outcome.leftDefaults ? ''
      : `${outcome.of ? { occurrence: 'This occurrence', series: 'The series' }[outcome.of] : 'The event'} no longer follows its calendar\'s default reminders: its reminders are now the ones stored on it.`,
    outcome.unsupportedKept > 0
      ? `${outcome.unsupportedKept === 1 ? 'One reminder' : `${outcome.unsupportedKept} reminders`} this server cannot write ${outcome.unsupportedKept === 1 ? 'was' : 'were'} kept; remove ${outcome.unsupportedKept === 1 ? 'it' : 'them'} in Fastmail.`
      : '',
  ].filter(Boolean).join(' ');
}

/**
 * update_calendar_event's result content: the confirmation sentence with `brokenNote` appended,
 * and for a reminders removal, a repeat rule taken off, or a change to a series, in whole or in part,
 * not shown to have worked, a second item carrying the removed alarms or the pre-write resource raw, as data
 * (docs/conventions.md, "Writing a record the tool can only partly see").
 */
export function updateCalendarEventContent(
  result: UpdateCalendarEventResult,
  brokenNote: string,
): Array<{ type: 'text'; text: string }> {
  const text = `${result.unconfirmed?.failure ?? (result.unchanged ? `Nothing was written: ${describeNoChange(result.unchanged)}.` : 'Calendar event updated.')} Event ID: ${quotedHandle('id', result.eventId, CALENDAR_UID_ECHO_LIMIT, '; get_calendar_event with the eventId passed here returns it as `id`')}${describeUpdateCalendarEventResult(result)}${brokenNote}`;
  const removed = result.reminders?.removed ?? [];
  const before = result.unconfirmed ?? result.stoppedRepeating;
  const extra = {
    ...(removed.length === 0 ? {} : { removedReminders: removed }),
    ...(before && { previousICalendar: before.previousICalendar }),
  };
  return Object.keys(extra).length === 0 ? [{ type: 'text', text }] : [{ type: 'text', text }, { type: 'text', text: toolJson(extra) }];
}

const toldOrganizer = (scheduling: SchedulingOutcome | undefined) => (scheduling?.notify ? ' Its organizer may be mailed that you declined.' : '');

/**
 * delete_calendar_event's result content (#146): the confirmation sentence, with `brokenNote`
 * appended, and for an excluded occurrence or a whole series a second item carrying the pre-write
 * resource raw, as data rather than prose (docs/conventions.md, "Writing a record the tool can only partly see").
 * A write whose outcome was not shown leads with its failure sentence instead of the success one.
 */
export function deleteCalendarEventContent(
  result: DeleteCalendarEventResult,
  brokenNote: string,
): Array<{ type: 'text'; text: string }> {
  const ids = `Event ID: ${quotedHandle('id', result.eventId, CALENDAR_UID_ECHO_LIMIT)}, resource url: ${quotedHandle('url', result.url, CALENDAR_URL_ECHO_LIMIT)}`;
  const scheduling = describeScheduling(result.scheduling);
  const mail = scheduling && ` ${scheduling}`;
  if (result.series) {
    const { previousICalendar, remakeable, failure } = result.series;
    const isReceived = result.scheduling?.role === 'received';
    const lost = isReceived ? ' It was an invitation, which only its organizer can send again.' : remakeable ? '' : ' create_calendar_event cannot make a series with this one\'s times and repeat rule, so it cannot be made again in full from previousICalendar.';
    return [{ type: 'text', text: `${failure ?? 'Repeating event deleted, every occurrence of it.'} ${ids}.${lost}${isReceived && failure === undefined ? toldOrganizer(result.scheduling) : ''}${mail}${brokenNote}` }, { type: 'text', text: toolJson({ previousICalendar }) }];
  }
  if (result.from) {
    const { at, ends, parts, previousICalendar, failure } = result.from;
    const text = failure !== undefined ? `${failure} ${ids}.`
      : `Deleted the occurrence of ${at} and every later one from a repeating event. ${ids}. The series now ends ${describeEnds(ends)}. `
        + `Edited and deleted occurrences dropped with them: ${describeDropped(parts) ?? 'none'}.`;
    return [{ type: 'text', text: `${text}${mail}${brokenNote}` }, { type: 'text', text: toolJson({ previousICalendar }) }];
  }
  if (!result.occurrence) {
    return [{ type: 'text', text: `Calendar event deleted. ${ids}${scheduling ? `. ${scheduling}` : ''}${brokenNote}` }];
  }
  const { excluded, written, writtenAs, wasEdited, isDeclined, previousICalendar, failure } = result.occurrence;
  if (isDeclined) {
    const done = `One occurrence of a repeating invitation declined; the other occurrences and your answer to the series are unchanged. ${ids}. `
      + `Declined occurrence: ${excluded}. It is still stored, so list_calendar_events goes on listing it; the Fastmail app hides it.${toldOrganizer(result.scheduling)}`;
    return [{ type: 'text', text: `${failure === undefined ? done : `${failure} ${ids}.`}${mail}${brokenNote}` }, { type: 'text', text: toolJson({ previousICalendar }) }];
  }
  const lost = wasEdited ? ' It had been edited on its own, and what it had of its own is only in previousICalendar.' : '';
  const text = failure !== undefined
    ? `${failure} ${ids}.${lost}${mail}${brokenNote}`
    : `One occurrence deleted from a repeating event; the rest of the series is unchanged. ${ids}. `
      + `Excluded occurrence: ${describeExcludedOccurrence(excluded, written, writtenAs)}.${lost}${mail}${brokenNote}`;
  return [{ type: 'text', text }, { type: 'text', text: toolJson({ previousICalendar }) }];
}

/** The tool result of a `SeriesWriteError`: `message`, which the caller has redacted, and the record as data. */
export function seriesWriteErrorResult(message: string, err: SeriesWriteError): { isError: true; content: Array<{ type: 'text'; text: string }> } {
  return { isError: true, content: [{ type: 'text', text: message }, { type: 'text', text: toolJson({ previousICalendar: err.previousICalendar }) }] };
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

export interface UpdateEventFields {
  title?: string;
  description?: string;
  start?: string;
  end?: string;
  location?: string;
  participants?: Array<{ email: string; name?: string }>;
  clearFields?: string[];
  // The zone a designator-less start/end is read in (#157, #257); omitted, the configured zone,
  // or floating on a floating event. With both sides it also re-zones the event; with one, the
  // value is still written in the event's own zone (`writeUpdatedTimes`).
  timeZone?: string | null;
  /**
   * Free/busy (#194). Omitted leaves the stored value alone; exclusive with
   * `clearFields: ['transparency']`.
   */
  transparency?: string;
  /** Whether the server's scheduling runs for this write (#271); coerced leniently. */
  notify?: unknown;
  /** The whole reminder list (#200); omitted leaves the stored reminders alone. */
  reminders?: unknown;
  /** Allows `reminders` to remove a stored reminder; coerced leniently. */
  replaceReminders?: unknown;
  /** One occurrence of a repeating event (#146), as `deleteCalendarEvent` takes it. */
  occurrence?: unknown;
  /** One occurrence of a repeating event and every later one (#146), named as `occurrence` is. */
  fromOccurrence?: unknown;
  /** Every occurrence of a repeating event (#146); coerced leniently, and exclusive with `occurrence` and `fromOccurrence`. */
  series?: unknown;
  /** Beside `series`, lets `start` move the first occurrence to another date; coerced leniently. */
  moveSeriesTo?: unknown;
  /**
   * A `CalendarRecurrenceRule` (#146): the new rule of a whole series, or one for an event that has
   * none, which takes no `series`. `clearFields: ['recurrenceRule']` beside `series` takes it off.
   */
  recurrenceRule?: unknown;
}

/** `changedEventCallerZone` for a call, refused beside times it cannot qualify, or with none. */
function checkedCallerZone({ timeZone, start, end }: UpdateEventFields, vevent: string): string | undefined {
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

/**
 * Validate an update's own fields and patch them into the first VEVENT of `stored`: everything but
 * guests, reminders and the timestamps. `ofSeries` marks the times of a repeating event, which
 * are held to what create holds a series' times to.
 */
function patchEventFields(stored: string, fields: UpdateEventFields, configuredZone: string, ofSeries?: SeriesTimes) {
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
  // the shape the Fastmail client writes for a busy event, a change to the record, not the state.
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

/**
 * Whether new times on an occurrence of a floating series have no zone either, which they have
 * unless it was edited to a start in one. An all-day one given a time takes the series' form.
 */
const isWrittenFloating = (block: string) => {
  const [start, named] = ['DTSTART', 'RECURRENCE-ID'].map(name => describeDateProperty(parseAllICalProperties(block, name)[0] ?? `${name}:`).frame);
  return start === 'floating' || (start === 'date' && named === 'floating');
};

/** Refuses a zone, or a time that names a moment, for an occurrence of a floating series, whose times have none. */
function refuseZoneOnFloating(block: string, fields: UpdateEventFields): void {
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
function patchOccurrence(block: string, fields: UpdateEventFields, configuredZone: string): ReturnType<typeof patchEventFields> {
  const patched = patchEventFields(withItsDates(block), fields, configuredZone, 'occurrence');
  if (!isDayStoredAsClock(block)) return patched;
  if (!patched.startSide && !patched.endSide) {
    return patchEventFields(block, { ...fields, start: undefined, end: undefined, timeZone: undefined }, configuredZone, 'occurrence');
  }
  return startsOnADate(patched.data) ? { ...patched, data: remindersHeld(patched.data, secondsIntoDay(block)) } : patched;
}

/** Apply an update's `reminders` to the first VEVENT of `data`, whose times before the update are `stored`'s. */
function patchReminders(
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
function patchBlockReminders(...args: Parameters<typeof patchReminders>): ReturnType<typeof patchReminders> {
  const patched = patchReminders(...args);
  if (!patched.outcome) return patched;
  return { ...patched, data: replaceICalProperty(patched.data, 'X-JMAP-USEDEFAULTALERTS', OWN_REMINDERS_FLAG) };
}

/** `patchBlockReminders` for a block, the series' own or an edited occurrence's, of a series this account owns: the flag's line is taken out, as the web app does (measured). */
function patchSeriesReminders(...args: Parameters<typeof patchReminders>): ReturnType<typeof patchReminders> {
  const patched = patchReminders(...args);
  return patched.outcome ? { ...patched, data: removeAllICalProperties(patched.data, 'X-JMAP-USEDEFAULTALERTS') } : patched;
}

const STILL_LISTED = 'still lists that occurrence';

/**
 * How the expansion after a write to one occurrence differs from the one before it with only the
 * wanted change made, as what the server did; undefined when it does not. `wanted` is undefined for
 * a delete. One at `mayUncover` that was not known before is no difference.
 */
function occurrenceMismatch(
  before: Map<string, string>, after: Map<string, string>, target: string, mayUncover: string | undefined,
  wanted: OccurrenceContent | undefined, contentOf: (block: string) => OccurrenceContent,
): string | undefined {
  const shown = after.get(target);
  if (wanted === undefined) {
    if (shown !== undefined) return STILL_LISTED;
  } else if (shown === undefined) {
    return 'no longer lists that occurrence';
  } else if (!sameContent(contentOf(shown), wanted)) return 'does not show the change on it';
  const others = new Set([...before.keys(), ...after.keys()].filter(key => key !== target));
  const changed = [...others].some((key) => {
    const [was, is] = [before.get(key), after.get(key)];
    if (was === undefined && key === mayUncover) return false;
    return was === undefined || is === undefined || !sameContent(contentOf(was), contentOf(is));
  });
  return changed ? 'shows another occurrence of the series changed too' : undefined;
}

const isSameListing = (before: Map<string, string>, after: Map<string, string>) =>
  before.size === after.size && [...before].every(([key, shown]) => after.get(key) === shown);

/** What a reading after a write to one occurrence found: how it differs from what was asked for, and whether it is the reading from before. */
type OccurrenceCheck = { mismatch?: string; isUnchanged?: boolean } | { unusable: string };

/**
 * `seen` of an occurrence just written as `block`, but where nothing differs and `record` has no
 * block for it: its end was then taken from the series, which stands only where `block` says what
 * the series does, since such a block may be gone (see `holdsInvitation`).
 */
function heldAsEdited(record: string, target: OccurrenceKey, block: string, login: string, seen: { mismatch?: string; isUnchanged: boolean }): OccurrenceCheck {
  const content = (of: string) => comparisonState([['SUMMARY', 'DESCRIPTION', 'LOCATION'].map(name => fieldValue(of, name)), peopleState(of), quietState(of, login)]);
  const held = extractVEventBlocks(readOnSeriesClock(record));
  const series = held.find(of => !hasRecurrenceId(of));
  const isHeld = held.some(of => hasRecurrenceId(of) && isNamed(of, expandedMs(target))) || (series !== undefined && saysAsSeries(block, series, content));
  return seen.mismatch !== undefined || isHeld ? seen : { unusable: 'the record read back does not hold that occurrence as an edited one' };
}

/** What became of a write to one occurrence. `unchanged` is only for one that gave an error; `now` says how an undone one left the series. */
type SettledOccurrence =
  | { state: 'done' }
  | { state: 'unchanged'; message: string }
  | { state: 'undone'; mismatch: string; now: string }
  /** `isMailed`: left as written on purpose, since the write may have mailed the guests. */
  | { state: 'not-undone'; mismatch: string; isMailed?: true }
  | { state: 'unknown'; putError?: string; why: string };

export class CalDAVCalendarClient {
  private config: CalDAVConfig;
  private client: DAVClient | null = null;
  private calendars: DAVCalendar[] | null = null;

  constructor(config: CalDAVConfig) {
    this.config = config;
  }

  private serverUrl(): string {
    return this.config.serverUrl || 'https://caldav.fastmail.com';
  }

  private async getClient(): Promise<DAVClient> {
    if (this.client) return this.client;

    const client = new DAVClient({
      serverUrl: this.serverUrl(),
      credentials: {
        username: this.config.username,
        password: this.config.password,
      },
      authMethod: 'Basic',
      defaultAccountType: 'caldav',
      // Following a redirect would replay the Basic credential at whatever host it names.
      // tsdav merges this into every underlying fetch. See docs/security-model.md.
      fetchOptions: { redirect: 'error' },
    });

    // Assigned to `this.client` only after login() resolves, so a failed login is retried
    // next call instead of a dead client being cached (#143).
    try {
      await client.login();
    } catch (e) {
      const detail = e instanceof Error ? e.message : String(e);
      // A plain Error: configuration, not caller input. `detail` is remote-authored, so it takes
      // `describeUntrustedAt`, which also redacts an echoed credential (#182).
      throw new Error(
        `CalDAV login failed: "${describeUntrustedAt(detail, LOGIN_FAILURE_ECHO_LIMIT)}". Check the configured CalDAV app password ` +
        `(a separate credential from the Fastmail JMAP API token).`,
      );
    }

    this.client = client;
    return this.client;
  }

  /**
   * Discover the account's calendars, failing loudly instead of returning an empty list.
   *
   * tsdav's `fetchCalendars` never checks `response.ok`, so a failed PROPFIND returns `[]`,
   * which read as "no events" (#100). Only a non-empty result is cached.
   *
   * An empty-BUT-SUCCESSFUL discovery is a failure too; do not "tidy" it into `[]`. A Fastmail
   * account always has a calendar, and an empty answer to an availability question reads as
   * free time. Revisit if that account-shape assumption stops holding.
   */
  private async discoverCalendars(): Promise<DiscoveredCalendars> {
    const client = await this.getClient();
    if (this.calendars && this.calendars.length > 0) {
      return { calendars: this.calendars, brokenCollections: [] };
    }

    const { calendars, brokenCollections } = await this.listCalendarHome(client);
    // A home that holds only what these tools do not offer is as empty to them as one that lists nothing.
    if (selectableCalendars(calendars).length > 0) {
      // NEVER CACHED WHILE A COLLECTION IS BROKEN, or a transient failure would become permanent
      // and its note would vanish on the next call.
      if (brokenCollections.length === 0) this.calendars = calendars;
      return { calendars, brokenCollections };
    }

    // Empty: re-ask with a status-checked PROPFIND, since the status is what fetchCalendars
    // discarded. Only on the already-broken path.
    await this.assertCalendarHomeReachable();
    throw new Error(
      'Calendar discovery returned no calendars. The CalDAV server answered successfully but listed ' +
      'no calendar these tools can use, so no calendar could be read — this is reported as an error rather ' +
      `than an empty result, because an empty result would read as "there are no events".${describeBrokenCollections(brokenCollections)}`,
    );
  }

  /** Every collection in the calendar home, asked for afresh, with what failed beside it and the answer it was read from. */
  private async listCalendarHome(client: DAVClient): Promise<DiscoveredCalendars & { answer: CapturedDavAnswer | undefined }> {
    // THE SAME ANSWER TSDAV PARSED, NEVER A SECOND REQUEST (#136), which could disagree. The
    // wrapper delegates to the client's own fetch, so `redirect: 'error'` still applies. The
    // FIRST request is the home PROPFIND; if a future tsdav reorders, nothing sits under the home
    // and nothing is flagged, the safe direction.
    const baseFetch = client.fetchOverride ?? globalThis.fetch;
    let capturedHomeListing: CapturedDavAnswer | undefined;
    const capturingFetch: typeof globalThis.fetch = async (input, init) => {
      const response = await baseFetch(input, init);
      if (capturedHomeListing === undefined) {
        // CLONED, because tsdav reads the body itself and a body can only be read once.
        capturedHomeListing = {
          body: await response.clone().text(),
          status: response.status,
          contentType: response.headers.get('content-type'),
        };
      }
      return response;
    };

    const calendars = await davCall(() => client.fetchCalendars({ fetch: capturingFetch }));
    // An empty home URL needs no case: `findBrokenCalendarHomeCollections` reports nothing for it.
    const homeUrl = (client as any).account?.homeUrl;
    const brokenCollections = typeof homeUrl === 'string' && capturedHomeListing !== undefined
      ? await brokenCollectionsInAnswer(capturedHomeListing, homeUrl)
      : [];
    return { calendars, brokenCollections, answer: capturedHomeListing };
  }

  /** Status-check the calendar-home PROPFIND that discovery runs, and throw on any non-2xx. */
  private async assertCalendarHomeReachable(): Promise<void> {
    const client = await this.getClient();
    const homeUrl = (client as any).account?.homeUrl;
    if (!homeUrl) {
      throw new Error('Calendar discovery failed: the CalDAV account has no calendar home URL.');
    }
    const responses = await davCall(() => client.propfind({
      url: homeUrl,
      props: { 'd:resourcetype': {} },
      depth: '1',
    }));
    assertDavOk(responses, 'discover calendars');
  }

  // ---- Task lists and tasks (#197) ----

  /**
   * The task lists, and every collection beside them. Asked for on every call and never kept, nor
   * read from the event tools' list: that lasts until restart, and another client can add a task
   * list at any time. An empty home is a normal answer, so one that failed, or was cut short, must
   * not read as it: tsdav gives `[]` for the first and the part it parsed for the second.
   */
  private async discoverTaskLists(client: DAVClient): Promise<{ all: DAVCalendar[]; lists: DAVCalendar[]; brokenCollections: BrokenCollections }> {
    const { calendars, brokenCollections, answer } = await this.listCalendarHome(client);
    // Undefined only for a stubbed client that never calls the fetch.
    if (answer !== undefined) {
      const { body, status, contentType } = answer;
      if (status < 200 || status >= 300) throw new Error(`The task lists could not be listed: the server returned ${status}.`);
      const entries = await readMultistatus(body, status, contentType, this.serverUrl());
      if (entries === undefined || !multistatusClosesWhole(body)) {
        throw new Error('The task lists could not be listed: the server answered with a success status but not with a whole answer. Try the call again.');
      }
      // The home's own entry can fail inside a success, or one that names no collection.
      const failed = entries.filter(isBrokenCalendarHomeEntry);
      if (calendars.length === 0 && failed.length > brokenCollections.length) {
        throw new Error('The task lists could not be listed: the server answered that it could not list them. Try the call again.');
      }
    }
    return { all: calendars, lists: taskLists(calendars), brokenCollections };
  }

  async listTaskLists(): Promise<{ lists: TaskList[]; brokenCollections?: BrokenCollections }> {
    const { lists, brokenCollections } = await this.discoverTaskLists(await this.getClient());
    return { lists: lists.map(asTaskList), brokenCollections: asBrokenCollectionsField(brokenCollections) };
  }

  /** The one task list `listId` is the url or the name of. Throws an `InvalidInputError` for none or several. */
  async resolveTaskList(listId: unknown): Promise<{ list: TaskList; brokenCollections?: BrokenCollections }> {
    const { lists, brokenCollections } = await this.discoverTaskLists(await this.getClient());
    return { list: asTaskList(resolveTaskListTarget(listId, lists, brokenCollections)), brokenCollections: asBrokenCollectionsField(brokenCollections) };
  }

  /** Make a task list, and give it as the server then shows it. A name any calendar or task list has is refused, since a name is an id here. */
  async createTaskList(name: unknown): Promise<{ list: TaskList; brokenCollections?: BrokenCollections }> {
    assertTextType('name', name);
    const wanted = requireNonEmptyText(name, 'name', 'pass a name for the task list');
    const size = Buffer.byteLength(wanted, 'utf8');
    if (size > MAX_ICAL_FIELD_BYTES) throw new InvalidInputError(`name is too large: ${size} bytes; the limit is ${MAX_ICAL_FIELD_BYTES} bytes.`);
    // Tab and the line breaks are what `UNSAFE_ICAL_CHARS` leaves to its writers.
    if (wanted.replace(UNSAFE_ICAL_CHARS, '') !== wanted || /[\t\r\n]/.test(wanted) || XML_UNSENDABLE_CHARS.test(wanted)) {
      throw new InvalidInputError('name holds a control or invisible formatting character, which a task list\'s name cannot. Pass it without.');
    }
    const shown = `"${echoCallerText(wanted)}"`;
    const readBack = await nameAsShown(wanted);
    if (readBack !== wanted) {
      throw new InvalidInputError(`A task list named ${shown} would be shown as "${echoCallerText(readBack)}", and a list is found by the name shown, so none was made. Pass another name.`);
    }
    const client = await this.getClient();
    const { all, brokenCollections } = await this.discoverTaskLists(client);
    if (all.some(c => unwrapDisplayName(c.displayName) === wanted)) {
      throw new InvalidInputError(`A calendar or task list named ${shown} is already there, and a list is found by its name, so none was made. Pass another name.`);
    }
    const homeUrl = client.account?.homeUrl;
    if (!homeUrl) throw new Error('The task list was not made: the account names no place to make one.');

    const url = new URL(`${randomUUID()}/`, homeUrl).href;
    const unsure = 'The task list may have been made all the same: call list_task_lists before trying again.';
    const failure = await taskWriteFailure(`make the task list ${shown}`, () => client.makeCalendar({
      url,
      props: { displayname: wanted, 'c:supported-calendar-component-set': { 'c:comp': { _attributes: { name: 'VTODO' } } } },
    }), { none: 'No task list was made.', unsure });
    if (failure !== undefined) throw new Error(failure);

    let entry: DAVResponse | undefined;
    try {
      const answer = await davCall(() => client.propfind({ url, props: { 'd:displayname': {} }, depth: '0' }));
      assertDavOk(answer, 'read the new task list back');
      [entry] = answer;
    } catch (err) {
      throw new Error(`${(err as Error).message}. ${unsure}`);
    }
    if (!entry?.props) throw new Error(`The new task list could not be read back. ${unsure}`);
    const made = { displayName: entry.props.displayname?._cdata ?? entry.props.displayname, url: resolveResponseHref(entry.href ?? '', url) };
    return { list: asTaskList(made), brokenCollections: asBrokenCollectionsField(brokenCollections) };
  }

  /** A task that came without its data or version is among them. */
  async readTasks(listId?: unknown): Promise<{ lists: TaskList[]; tasks: TaskRecord[]; brokenCollections?: BrokenCollections }> {
    const client = await this.getClient();
    const { lists, brokenCollections } = await this.discoverTaskLists(client);
    // Presence, not truthiness: an empty listId is refused, never read as every list.
    const read = listId === undefined || listId === null ? lists : [resolveTaskListTarget(listId, lists, brokenCollections)];
    const tasks = await this.queryTasks(client, read, componentFilter('VTODO'));
    return { lists: read.map(asTaskList), tasks, brokenCollections: asBrokenCollectionsField(brokenCollections) };
  }

  private async queryTasks(client: DAVClient, lists: DAVCalendar[], filters: CalendarQueryFilters): Promise<TaskRecord[]> {
    return (await Promise.all(lists.map(list => readTaskRecords(client, list, { filters })))).flat().filter(isTaskRecord);
  }

  /**
   * The one task `taskId` is the url or the id of, looked for in every task list. A url is tried
   * first and beats an id spelled like it. Throws an `InvalidInputError` for none and for an id
   * that several tasks have; `taskAtUrl` has a refusal of its own. One that came without its data
   * or version is still given, and the writes refuse it.
   */
  async findTask(taskId: unknown): Promise<{ task: TaskRecord; brokenCollections?: BrokenCollections }> {
    const hint = 'pass a task\'s id or url from list_tasks';
    assertTextType('taskId', taskId);
    const wanted = requireNonEmpty(taskId, 'taskId', hint);
    if (XML_UNSENDABLE_CHARS.test(wanted)) throw new InvalidInputError(`taskId holds a character that no task's id or url has; ${hint}.`);
    const client = await this.getClient();
    const { lists, brokenCollections } = await this.discoverTaskLists(client);
    const broken = { brokenCollections: asBrokenCollectionsField(brokenCollections) };

    const addressed = await this.taskAtUrl(client, wanted, lists);
    if (addressed) return { task: addressed, ...broken };

    // The server compares ids without regard to case, and those of every part of a record. A task it could not send is
    // kept, as what may be the one asked for.
    const isWanted = ({ data }: TaskRecord) => data === undefined || taskIdOf(data) === wanted;
    const found = (await this.queryTasks(client, lists, uidEqualsFilter(wanted, 'VTODO'))).filter(isWanted);
    const asked = `"${echoCallerText(wanted, CALENDAR_URL_ECHO_LIMIT)}"`;
    const clause = describeBrokenCollections(brokenCollections, 'task list');
    if (found.length === 0) throw new InvalidInputError(`Task not found: ${asked}. taskId takes a task's id or url from list_tasks, and only task lists are searched.${clause}`);
    if (found.length > 1) {
      const copies = capped(found, AMBIGUOUS_COPY_LIST_CAP, ({ list, url }) =>
        `"${echoCallerText(list.name, AMBIGUOUS_COPY_URL_ECHO_LIMIT)}" ("${echoCallerText(url, AMBIGUOUS_COPY_URL_ECHO_LIMIT)}")`);
      const unshown = cutOrAltered(found.slice(0, AMBIGUOUS_COPY_LIST_CAP).map(({ url }) => ({ text: url, limit: AMBIGUOUS_COPY_URL_ECHO_LIMIT })), 'url',
        'call list_tasks with status "all" and pass the `url` of that task\'s row as taskId');
      throw new InvalidInputError(`The taskId ${asked} names ${found.length} tasks, and this server will not guess which one you mean: ${copies}. Pass the url of the one you mean as taskId.${unshown}${clause}`);
    }
    return { task: found[0], ...broken };
  }

  /**
   * The task a url inside a task list addresses; undefined for any other text and where no task is
   * there. The address is chosen over the answers of every list the url is inside, events included:
   * the only one answered, else the url as passed. Throws where several are answered and none is that.
   */
  private async taskAtUrl(client: DAVClient, text: string, lists: DAVCalendar[]): Promise<TaskRecord | undefined> {
    const targets = resolveEventUrlTargets(text, lists);
    if (targets.length === 0) return undefined;
    const answers = (await Promise.all(targets.map(({ calendar, objectUrl }) => readTaskRecords(client, calendar, { objectUrls: [objectUrl] })))).flat();
    const addresses = new Set(answers.map(({ url }) => writtenAddress(url)));
    // Every target has the same url.
    const passed = writtenAddress(targets[0].objectUrl);
    if (addresses.size > 1 && !addresses.has(passed)) {
      throw new Error(
        `The server answered the read of the url passed as taskId with tasks or other records at ${addresses.size} addresses, none of them the address as it was passed, `
        + 'so nothing was changed. Try the call again with the task\'s url spelled as list_tasks gives it; a failure that persists is the server, not this request.',
      );
    }
    return answers.find(answer => (addresses.size === 1 || writtenAddress(answer.url) === passed) && isTaskRecord(answer));
  }

  /** `uid` is the id in `data`. */
  async createTask(list: TaskList, uid: string, data: string): Promise<{ url: string }> {
    const client = await this.getClient();
    const filename = `${uid}.ics`;
    const { home, url } = newRecordAddress(list.url, filename);
    const unsure = `The task may be stored all the same: look for the id "${echoCallerText(uid, CALENDAR_UID_ECHO_LIMIT)}" with list_tasks before trying again, or there may be two.`;
    const failure = await taskWriteFailure('store the task', () => client.createCalendarObject({
      calendar: { url: home }, filename, iCalString: data,
    }), {
      none: 'Nothing was stored.', unsure,
      // Its id is new, so what is already there can only be this task, from a request that was sent twice on its way.
      refusals: { 412: `The server says something is already stored where the task was to go. ${unsure}` },
    });
    if (failure !== undefined) throw new Error(failure);
    return { url };
  }

  async replaceTask(task: TaskRecord, data: string): Promise<void> {
    const etag = taskVersion(task);
    const client = await this.getClient();
    const failure = await taskWriteFailure('change the task', () => client.updateCalendarObject({ calendarObject: { url: task.url, etag, data: wholeRecord(data) } }), {
      none: 'Nothing was changed.', unsure: `The task may have been changed all the same. ${LOOK_FIRST}`, refusals: changedSince(task, 'nothing was changed'),
    });
    if (failure !== undefined) throw new Error(failure);
  }

  /** Any failure once the request was sent is a `SeriesWriteError`, which carries the record too. */
  async deleteTask(task: TaskRecord): Promise<{ previousICalendar: string }> {
    const etag = taskVersion(task);
    if (task.data === undefined) {
      throw new Error(`${quotedTask(task)} was read without its contents, which a delete gives back so that it can be undone, so it was not deleted. Try the call again.`);
    }
    const previousICalendar = wholeRecord(task.data);
    const client = await this.getClient();
    const failure = await taskWriteFailure('delete the task', () => client.deleteCalendarObject({ calendarObject: { url: task.url, etag } }), {
      none: 'It was not deleted.', unsure: `The task may have been deleted all the same. ${LOOK_FIRST}`, refusals: changedSince(task, 'it was not deleted'),
    });
    if (failure !== undefined) throw new SeriesWriteError(failure, previousICalendar);
    return { previousICalendar };
  }

  async getCalendars(): Promise<CalendarListResult> {
    const { calendars, brokenCollections } = await this.discoverCalendars();

    const listed = selectableCalendars(calendars)
      .map(c => ({
        id: c.url || '',
        displayName: unwrapDisplayName(c.displayName) ?? 'Unnamed',
        url: c.url || '',
        description: c.description || undefined,
        // tsdav passes `calendarColor` through raw, so `<calendar-color/>` arrives as `{}`. Not
        // `unwrapDisplayName`: its number/boolean coercions would make a bad colour plausible.
        color: typeof (c as any).calendarColor === 'string' && (c as any).calendarColor.trim().length > 0
          ? (c as any).calendarColor.trim()
          : undefined,
      }));
    return { calendars: listed, brokenCollections: asBrokenCollectionsField(brokenCollections) };
  }

  async getCalendarEvents(calendarId?: string, limit: number = 50, startDate?: string, endDate?: string, position: number = 0): Promise<CalendarEventQueryResult> {
    const client = await this.getClient();
    const { calendars, brokenCollections } = await this.discoverCalendars();

    let targetCalendars = selectableCalendars(calendars);
    // PRESENCE, not truthiness: a narrowing argument fails CLOSED, so `''` must be refused, never
    // read as "every calendar" (docs/conventions.md).
    if (calendarId !== undefined && calendarId !== null) {
      targetCalendars = [resolveCalendarTarget(calendarId, targetCalendars, brokenCollections)];
    }

    // Normalised ONCE for both the server's time range and the local re-filter. A DATE IS A
    // LOCAL DAY in the configured zone, the same one email dates render in (docs/conventions.md).
    const zone = getDefaultTimezone();
    // `zone` stays raw for the window coercions, which hand it to `zoneOffsetMsAt` unresolved;
    // safe only because an unusable configured zone stops the server at startup (#157).
    // `configuredZone` is the one value the filter and the sort both read.
    const configuredZone = resolveUsableTimezone(zone);
    // Read once, so a relative bound and the default window cannot straddle a midnight.
    const nowMs = (this.config.now ?? Date.now)();
    const rawStart = coerceCalendarWindowStart(startDate, 'startDate', zone, nowMs);
    const rawEnd = coerceCalendarWindowEnd(endDate, 'endDate', zone, nowMs);

    // Caller-named bounds are saturated too; see `saturateInstant`.
    const start = rawStart === undefined ? undefined : saturateInstant(rawStart);
    const end = rawEnd === undefined ? undefined : saturateInstant(rawEnd);
    // From the saturated bounds: the note names the instant actually searched.
    const relativeDates = relativeDateResolutions(
      [['startDate', startDate, start], ['endDate', endDate, end, end === rawEnd ? 'whole-day' : 'saturated']], nowMs, zone);
    const saturated: NonNullable<CalendarWindowClamp['saturated']> = [];
    if (rawStart !== undefined && start !== rawStart) {
      saturated.push({ bound: 'startDate', edge: saturationEdge(start!) });
    }
    if (rawEnd !== undefined && end !== rawEnd) {
      saturated.push({ bound: 'endDate', edge: saturationEdge(end!) });
    }

    const fetchOptions: any = {};
    let windowClamp: CalendarWindowClamp | undefined;
    // THE WINDOW THE CALLER ASKED FOR (#162). Everything caller-facing derives from these, never
    // from the widened `fetchOptions.timeRange`.
    let trueWindowStart: string | undefined;
    let trueWindowEnd: string | undefined;
    // UNCONDITIONAL: every listing is windowed, since tsdav drops `expand` without a time range
    // and the window bounds what the server materialises (#142).
    {
      let windowStart = start;
      let windowEnd = end;
      let invented: 'startDate' | 'endDate' | 'both' | undefined;
      if (!windowStart && !windowEnd) {
        // The local-day rule a date-only `startDate` gets.
        windowStart = startOfLocalDayUtcIso(nowMs, zone);
        windowEnd = shiftIsoDays(windowStart, CALENDAR_OPEN_WINDOW_DAYS);
        invented = 'both';
      } else if (!windowStart) {
        windowStart = shiftIsoDays(windowEnd!, -CALENDAR_OPEN_WINDOW_DAYS);
        invented = 'startDate';
      } else if (!windowEnd) {
        windowEnd = shiftIsoDays(windowStart, CALENDAR_OPEN_WINDOW_DAYS);
        invented = 'endDate';
      }

      // AFTER the invented half is filled in: saturation can make a ONE-SIDED window
      // zero-length (`startDate: "9999-12-31T23:59:59Z"`).
      if (Date.parse(windowStart!) >= Date.parse(windowEnd!)) {
        // Checked here because tsdav's plain Error would read as InternalError
        // (docs/conventions.md). The message quotes what the caller TYPED beside what it
        // resolved to, and names the zone, so a local-day reading is recognisable as one.
        const resolved = windowStart === windowEnd
          ? `both resolve to the same instant, ${windowBoundText(windowStart!, configuredZone)}, which is a zero-length window`
          : `which resolve to the range ${windowBoundText(windowStart!, configuredZone)} .. ${windowBoundText(windowEnd!, configuredZone)}`;
        const quote = (v: unknown) => (v === undefined || v === null ? '(omitted)' : `"${echoCallerText(v)}"`);
        // An invented bound needs its own advice: "put startDate before endDate" is unfollowable
        // for a caller who passed one or neither.
        const advice = invented === 'both'
          ? 'Neither startDate nor endDate was given, so the window was taken as a month from today — but today ' +
            'sits at the edge of the range this server can express, so that month had nowhere to go. Pass ' +
            'startDate and endDate.'
          : invented
          ? `${invented} was not given, so it was filled in ${CALENDAR_OPEN_WINDOW_DAYS} days away — but the bound ` +
            'you did give sits at the edge of the range this server can express, so the invented one had nowhere ' +
            'to go. Pass both startDate and endDate.'
          : `Dates are read as whole days in ${describeTimezone(zone)}, and a date-only endDate covers the whole of ` +
            'that day — so a single-day window is startDate and endDate on the same date, written as dates rather ' +
            'than as the same instant twice.';
        throw new InvalidInputError(
          `startDate must be before endDate (got startDate ${quote(startDate)}, endDate ${quote(endDate)}, ` +
          `${resolved}). ${advice}`,
        );
      }

      // Against the pre-widening bounds: the margin below does not change the caller's window.
      if (invented || saturated.length > 0) {
        windowClamp = {
          invented,
          saturated: saturated.length > 0 ? saturated : undefined,
          start: windowBoundText(windowStart!, configuredZone),
          end: windowBoundText(windowEnd!, configuredZone),
        };
      }
      trueWindowStart = windowStart;
      trueWindowEnd = windowEnd;

      // WIDENED on both edges; see MAX_UTC_OFFSET_MS. A saturated widening is deliberately NOT
      // disclosed in `saturated[]`: that reports caller-named bounds, and the exact filter drops
      // whatever the lost hours would have reached anyway.
      fetchOptions.timeRange = {
        start: shiftIsoMs(windowStart!, -MAX_UTC_OFFSET_MS),
        end: shiftIsoMs(windowEnd!, MAX_UTC_OFFSET_MS),
      };
      // Reports the in-window occurrence rather than the original DTSTART (#64). tsdav forwards
      // <C:expand> only alongside a timeRange.
      fetchOptions.expand = true;
    }

    // From the TRUE window, never `fetchOptions.timeRange`.
    const windowStartMs = trueWindowStart === undefined ? NaN : Date.parse(trueWindowStart);
    const windowEndMs = trueWindowEnd === undefined ? NaN : Date.parse(trueWindowEnd);

    const allEvents: ParsedCalendarEvent[] = [];
    for (const cal of targetCalendars) {
      const objects = await davCall(() => readCalendarObjects(client, cal, fetchOptions));
      // Read in one request per calendar, BEFORE the filter; see `readStoredRecords`.
      const toRead = new Map<string, StoredReadEntry>();
      const refuseTooMany = (blocks: string[], url: string | undefined) => {
        // THE CALL FAILS on the first such resource, rather than burying the omission under a
        // complete-looking listing. Title and id come from the first block, without a parse.
        const title = parseICalValue(blocks[0], 'SUMMARY') || 'Untitled';
        // Not trimmed: no exact match here, and the echo trims it.
        const id = parseICalValue(blocks[0], 'UID') || url || '';
        const calendar = unwrapDisplayName(cal.displayName) ?? cal.url ?? '';
        // Invitation-authored values, echoed (#141). The guarantee is no extra LINES, not no
        // attacker prose inside the quotes.
        throw new InvalidInputError(
          `Refused: repeating event "${echoCallerText(title)}" (id "${echoCallerText(id)}", ` +
          `calendar "${echoCallerText(calendar)}") expands to ${blocks.length} occurrences in the ` +
          `range searched for this window, more than the ${CALENDAR_MAX_OCCURRENCES_PER_SERIES} ` +
          'this server will materialise for one series. This is a deliberate limit; narrow the ' +
          'window to list around it. If you have a genuine use for a series this dense, open an ' +
          'issue at https://github.com/JonathanGodley/fastmail-mcp/issues.',
        );
      };
      const parsed: ParsedCalendarEvent[][] = [];
      for (const obj of objects) {
        // ONE structural extraction per resource, counted here and handed to the parser.
        // Not a string for an empty calendar-data element; see isReadableHit.
        const blocks = extractVEventBlocks(typeof obj.data === 'string' ? obj.data : '');
        if (blocks.length > CALENDAR_MAX_OCCURRENCES_PER_SERIES) {
          const kept = await withoutLeftovers(client, cal, obj, blocks, configuredZone, fetchOptions.timeRange);
          if (kept.length > CALENDAR_MAX_OCCURRENCES_PER_SERIES) refuseTooMany(kept, obj.url);
        }
        // `expanded` is passed rather than sniffed; see parseCalendarObjects.
        const rows = parseCalendarObjects(obj, { expanded: !!fetchOptions.expand, configuredZone, blocks });
        parsed.push(rows);
        // Every one is asked about: a lone block is what `blockCountProvesSeries` cannot decide, a
        // timed one has lost its zone, and any series can hold a start two occurrences share. A
        // resource with no url cannot be asked about and keeps what the expansion said.
        if (obj.url && blocks.length > 0) {
          toRead.set(resolveResponseHref(obj.url, cal.url), {
            requestHref: toRequestHref(obj.url, cal.url),
            blocks,
            rows,
            object: obj,
          });
        }
      }
      const stored = await readStoredRecords(client, cal, toRead);
      for (const [url, entry] of toRead) {
        const read = onSeriesClock(stored.get(url)!, configuredZone);
        const { data: record } = read;
        withClockNames(entry.blocks, read.names).forEach((block, at) => {
          if (block === entry.blocks[at]) return;
          entry.blocks[at] = block;
          [entry.rows[at]] = parseCalendarObjects(entry.object, { expanded: true, configuredZone, blocks: [block] });
        });
        const leftovers = dropLeftovers(entry, read, configuredZone, fetchOptions.timeRange);
        applyStoredRecord(entry, record, !!fetchOptions.expand, configuredZone, leftovers);
        const listed = new Set(entry.blocks.map((block) => { const key = expandedOccurrenceKey(block); return key && occurrenceMapKey(key); }));
        const blocks = hiddenOccurrences(record, configuredZone).filter(o => !listed.has(o.key) && isWithin(o, fetchOptions.timeRange)).map(o => o.block);
        if (blocks.length === 0) continue;
        if (entry.blocks.length + blocks.length > CALENDAR_MAX_OCCURRENCES_PER_SERIES) refuseTooMany([...entry.blocks, ...blocks], entry.object.url);
        const rows = parseCalendarObjects(entry.object, { expanded: true, configuredZone, blocks });
        applyStoredRecord({ blocks, rows }, record, true, configuredZone);
        parsed.push(rows);
      }
      for (const event of parsed.flat()) {
        // A block still carrying RRULE or RDATE (#162) is never dropped on its dates: a master
        // the server declined to expand shows its ORIGINAL DTSTART, and judging that would turn
        // a wrongly-dated row into a missing one.
        const provablyOutside = !event.recurrenceRule
          && !event.recurrenceDates
          && !eventIntersectsWindow(event, windowStartMs, windowEndMs, configuredZone);
        if (!provablyOutside) allEvents.push(event);
      }
      // No early exit on `limit`: the slice is only a genuine top-N across calendars once every
      // calendar is read (#100).
    }

    sortEventsByStart(allEvents, configuredZone);
    const page = allEvents.slice(position, position + limit).map(e => presentCalendarEvent(e, configuredZone));

    return {
      events: page,
      total: allEvents.length,
      position,
      windowClamp,
      // Collections that failed at discovery (#136). A calendar that listed and then failed on
      // its event read still fails the whole call.
      brokenCollections: asBrokenCollectionsField(brokenCollections),
      ...(relativeDates ? { relativeDates } : {}),
    };
  }

  /**
   * Find every stored copy of the event this id names, by UID or by URL (#137).
   *
   * ONE TARGETED QUERY PER CALENDAR (`uidEqualsFilter`), then an exact-equality check. There is
   * deliberately NO FALLBACK to a full scan when the server refuses the filter: the caller sees
   * a failed call, not one that searched something other than it says.
   *
   * BOTH FORMS OF THE ID ARE TRIED AND UNIONED, never branched on the string's shape: a UID can
   * be url-shaped, and dispatching would make that event unfindable by its own id.
   */
  async findCalendarObjectByUID(eventId: string): Promise<CalendarObjectLookup> {
    // Here, not in the handler, whose guard tests presence only; all four tools inherit it.
    if (eventId != null && typeof eventId !== 'string') {
      throw new InvalidInputError(
        `eventId must be a string; received ${Array.isArray(eventId) ? 'array' : typeof eventId}. `
        + 'Pass an event id or url from list_calendar_events.',
      );
    }
    const wanted = requireNonEmpty(eventId, 'eventId', 'pass an event id or url from list_calendar_events');
    if (XML_UNSENDABLE_CHARS.test(wanted)) {
      throw new InvalidInputError(
        'eventId contains a character that no XML request can carry. '
        + 'Pass an event id or url from list_calendar_events.',
      );
    }
    const client = await this.getClient();
    // Via discovery, so a discovery failure throws rather than reading as a wrong id (#100).
    const { calendars, brokenCollections } = await this.discoverCalendars();

    // SELECTABLE only: this server must not destroy a record no read tool would show.
    const selectable = selectableCalendars(calendars);

    const matches: CalendarObjectMatch[] = [];
    const seen = new Set<string>();
    const collect = ({ calendar, obj }: LookupHit) => {
      // An id can resolve the same resource by UID and by url.
      const written = writtenAddress(obj.url);
      if (seen.has(written)) return;
      seen.add(written);
      matches.push({ object: obj, calendarLabel: calendarLabel(calendar), calendar });
    };

    const urlTargets = resolveEventUrlTargets(wanted, selectable);

    // No early exit: a UID is unique per collection, not per account (#101).
    const uidHolders = async (uid: string) => {
      // Asked at once, since each answer is a round trip or more (#316); read in calendar order.
      // Where several fail, the first to fail is reported, so a failing call need not wait for all.
      const answers = await Promise.all(selectable.map(async calendar => ({
        calendar,
        read: await davCall(() => readAskedObjects(client, calendar, { filters: uidEqualsFilter(uid) })),
      })));
      return sortUidAnswers(answers, uid);
    };

    const unreadable: Array<LookupHit & { fromUrlFetch: boolean }> = [];
    const misdirectedAtUrl: LookupHit[] = [];
    let isUrlAnswered = false;
    const byUid = await uidHolders(wanted);
    byUid.holders.forEach(collect);
    for (const hit of byUid.unreadableHolders) unreadable.push({ ...hit, fromUrlFetch: false });

    // The URL form; see resolveEventUrlTargets.
    for (const { calendar, objectUrl } of urlTargets) {
      let read: AskedRead;
      try {
        read = await readAskedObjects(client, calendar, { objectUrls: [objectUrl] });
      } catch (err) {
        // NOT-FOUND ONLY IS SWALLOWED. Any other failure is about the collection, and swallowing
        // it would drop a copy from the ambiguity count so a write that should be refused goes
        // through. A collection-level 404 is safe to swallow: this collection answered the UID
        // query just above, so what is left is a race meaning the same thing.
        // Classified raw, THEN rendered: through `davCall`, a non-Error throw would become an
        // Error carrying its text and be swallowed here as not-found.
        if (!isAddressedResourceMissing(err)) throw renderDavRejection(err);
        continue;
      }
      if (read.objects.length > 0) isUrlAnswered = true;
      for (const obj of read.objects) {
        const isResolved = isResolvedCalendarObject(obj);
        // Whatever it lacks, a record at an address not asked for is not the one at the caller's url.
        const isRecord = isResolved
          || (typeof obj.url === 'string' && obj.url.trim() !== '' && !isCalendarsOwnAddress(obj.url, calendar));
        if (isRecord && isMisdirected(calendar, read, obj)) {
          misdirectedAtUrl.push({ calendar, obj });
          continue;
        }
        // Resolved is enough for the read. Every object goes to the writes' list too, where one
        // that is readable is dropped as already read.
        if (isResolved) collect({ calendar, obj });
        unreadable.push({ calendar, obj, fromUrlFetch: true });
      }
    }

    // One entry per resource, and one that a path read whole is not a second copy. A blank url
    // names no resource, so each such entry counts on its own.
    const byKey = new Map<string, UnreadableHit | null>(
      matches.filter(m => isReadableHit(m.object)).map(m => [writtenAddress(m.object.url), null]),
    );
    const unreadableHits: UnreadableHit[] = [];
    for (const [index, { calendar, obj, fromUrlFetch }] of unreadable.entries()) {
      const url = typeof obj.url === 'string' ? obj.url : '';
      // NUL cannot occur in a url, so a blank one's key matches nothing else.
      const key = url.trim() === '' ? `\u0000${index}` : writtenAddress(url);
      if (byKey.has(key)) {
        const met = byKey.get(key);
        if (met && fromUrlFetch) met.addressed = true;
        continue;
      }
      const hit: UnreadableHit = {
        calendar: calendarLabel(calendar),
        url,
        addressed: fromUrlFetch,
        wholeAnswer: isCalendarsOwnAddress(url, calendar),
        ownUid: typeof obj.data === 'string' ? ownUid(obj) : undefined,
        misdirected: false,
        // A blank url names no address, inside or out, and is shown as the blank it is.
        insideCalendar: url.trim() === '' || isInsideCalendar(url, calendar.url),
      };
      byKey.set(key, hit);
      unreadableHits.push(hit);
    }
    unreadableHits.push(...misdirectedHits([...byUid.misdirectedHolders, ...misdirectedAtUrl]));

    // The addressed copy LEADS (see CalendarObjectLookup); every other order is untouched.
    // An answer at the url as the caller wrote it is the one asked for, whole or not, and no other is;
    // where there is none, the answer at another spelling is, if there is only one. Every target has
    // the same url.
    const passedUrl = urlTargets[0]?.objectUrl;
    const answersUrl = new Set([...matches.map(m => m.object), ...unreadable.map(h => h.obj)]
      .filter(obj => passedUrl !== undefined && isAnswerFor(passedUrl, obj.url))
      .map(obj => writtenAddress(obj.url)));
    const isTheOne = (address: string) => answersUrl.has(address) && (answersUrl.size === 1 || address === writtenAddress(passedUrl));
    const addressedIndex = matches.findIndex(m => isTheOne(writtenAddress(m.object.url)));
    if (addressedIndex > 0) matches.unshift(...matches.splice(addressedIndex, 1));
    const addressed = addressedIndex !== -1;

    // The addressed record's UID, only where it reaches that record alone: not absent, not one a
    // lookup refuses to send, not another resource's url, read whole by its own query, held by no
    // other record, read or unreadable, and answered with no misdirected one. A UID that is this same
    // string meets again whatever caused the refusal, and one that spells this url another way can
    // meet a record at that spelling.
    const uidReachingAddressed = async (): Promise<string | undefined> => {
      const uid = ownUid(matches[0].object);
      if (uid === undefined || uid === '' || XML_UNSENDABLE_CHARS.test(uid)) return undefined;
      const address = writtenAddress(matches[0].object.url);
      const targets = resolveEventUrlTargets(uid, selectable);
      if (!targets.every(t => writtenAddress(t.objectUrl) === address)) return undefined;
      if (targets.length > 0 && misdirectedAtUrl.length > 0) return undefined;
      // A missing url compares as the text "undefined", which is elsewhere.
      const elsewhere = (obj: DAVCalendarObject) => writtenAddress(`${obj.url}`) !== address;
      const others = await uidHolders(uid);
      const alone = others.holders.some(h => !elsewhere(h.obj))
        && !others.holders.some(h => elsewhere(h.obj))
        && !others.unreadableHolders.some(h => elsewhere(h.obj))
        && others.misdirectedHolders.length === 0;
      return alone ? uid : undefined;
    };

    const collides = addressed && matches.slice(1).some(m => ownUid(m.object) === wanted);
    // Wanted beside an unreadable hit only where the addressed record itself was read whole.
    const offersUid = addressed && unreadableHits.length > 0 && !unreadableHits.some(h => h.addressed);
    const reachingUid = collides || offersUid ? await uidReachingAddressed() : undefined;
    const collision = collides ? { addressedUid: reachingUid } : undefined;
    const addressedUid = offersUid ? reachingUid : undefined;

    return {
      matches,
      addressed,
      collision,
      unreadable: unreadableHits,
      isUrlAnswered,
      addressedUid,
      brokenCollections,
    };
  }

  /**
   * `occurrence` (#146) reads one occurrence of a repeating event in place of the series block:
   * its own block when it has been edited, else the one the series gives it.
   */
  async getCalendarEventById(eventId: string, occurrence?: unknown, found?: CalendarObjectLookup): Promise<CalendarEventResult> {
    const { matches, addressed, collision, unreadable, brokenCollections } = found ?? await this.findCalendarObjectByUID(eventId);
    // A hit at a match's own url is that match failing the writes' stricter rule, not a copy.
    const answered = new Set(matches.map(m => writtenAddress(m.object.url)));
    // A UID-query hit whose data holds another UID is not a copy (the server matches case-
    // insensitively); the writes still refuse on it, as they cannot tell what they did not write.
    const otherUid = (h: UnreadableHit) => !h.addressed && !!h.ownUid && h.ownUid !== eventId.trim();
    const unusable: UnusableCopy[] = unreadable
      .filter(h => h.misdirected || (!h.wholeAnswer && !answered.has(writtenAddress(h.url)) && !otherUid(h)))
      .map(toUnusableCopy);
    const obj = matches[0]?.object;
    if (!obj) {
      if (unusable.length > 0) throw unusableMatchError(eventId, unusable, brokenCollections);
      throw eventNotFoundError(eventId, brokenCollections);
    }
    const configuredZone = resolveUsableTimezone(getDefaultTimezone());
    // Always states free/busy (#194): on a single event, absence cannot mean "busy".
    let data = obj.data ?? '';
    const one = occurrence !== undefined && occurrence !== null;
    if (one) {
      const { block } = await this.proveOccurrence(await this.getClient(), matchOnSeriesClock(matches[0]), occurrence, 'read', eventId, configuredZone);
      data = ['BEGIN:VCALENDAR', block, 'END:VCALENDAR'].join('\n');
    }
    const parsed = parseCalendarObject({ ...obj, data }, { includeParticipants: true, includeDefaultTransparency: true, configuredZone, reminderLogin: this.config.username });
    const event = presentCalendarEvent(parsed, configuredZone);
    // The caller passed it.
    if (one) delete event.recurrenceId;
    const isOwn = await this.ownAddressTest(await this.getClient(), matches[0].calendar.url, data);
    const { isSelf: _isSelf, ...scheduling } = eventSchedulingFacts(data, isOwn, configuredZone, (this.config.now ?? Date.now)());
    return {
      event,
      scheduling,
      // ANSWERS AND DISCLOSES where the writes refuse (#101): a read harms no copy, and this is
      // the tool that hands over each copy's url. Disclosed even when a copy was addressed.
      otherCopies: matches.length > 1 ? matchesToCopies(matches.slice(1)) : undefined,
      addressedByUrl: addressed,
      addressCollision: collision,
      unreadableCopies: unusable.length > 0 ? unusable : undefined,
      brokenCollections: asBrokenCollectionsField(brokenCollections),
    };
  }

  async createCalendarEvent(event: {
    calendarId: string;
    title: string;
    description?: string;
    start: string;
    end: string;
    location?: string;
    participants?: Array<{ email: string; name?: string }>;
    /**
     * IANA zone name a designator-less `start`/`end` is read in and the event written in (#157).
     * Omitted, the configured zone, never floating (docs/conventions.md). `null` and blank are
     * rejected, not read as "floating".
     */
    timeZone?: string | null;
    /** Free/busy (#194); overrides the all-day default. See the TRANSP block below. */
    transparency?: string;
    /** Whether the guests are invited (#114, #282); coerced leniently, default true. */
    notify?: unknown;
    /** The event's reminders (#200); omitted, it follows its calendar's defaults. */
    reminders?: unknown;
    /** A `CalendarRecurrenceRule` (#146); omitted, the event does not repeat. Coerced leniently. */
    recurrenceRule?: unknown;
  }): Promise<CreateCalendarEventResult> {
    const notifyArg = coerceBool(event.notify, 'notify');
    const notify = notifyArg ?? true;
    const reminders = coerceReminders(event.reminders);
    const rule = coerceRecurrenceRule(event.recurrenceRule);
    if (reminders?.some(spec => spec.action === 'email')) validateOrganizerUsername(this.config.username, 'the address an email reminder goes to');
    // Before discovery, and by update's rules.
    assertTextType('title', event.title);
    const title = requireNonEmptyText(event.title, 'title', 'pass the event title');
    assertTextType('description', event.description);
    assertTextType('location', event.location);
    const description = event.description != null ? requireNonEmptyText(event.description, 'description', 'omit the field for no description') : undefined;
    const location = event.location != null ? requireNonEmptyText(event.location, 'location', 'omit the field for no location') : undefined;

    const client = await this.getClient();
    const { calendars, brokenCollections } = await this.discoverCalendars();

    // The same resolver as the read path (#173). A broken collection is never in `selectable`,
    // so the write cannot land in one (#136).
    const selectable = selectableCalendars(calendars);
    const targetCal = resolveCalendarTarget(event.calendarId, selectable, brokenCollections);

    const uid = newEventUid();
    const now = new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');

    const callerTransparency = event.transparency !== undefined
      ? normalizeTransparency(event.transparency)
      : undefined;

    const { startLine, endLine, end, lengthNote, startFrame, configuredZone, ruleLine, definitionLines } = planNewTimes(event, rule);
    const newReminders = reminders && newEventReminders(reminders, startFrame.frame === 'date');

    const icalLines = [
      'BEGIN:VCALENDAR',
      'VERSION:2.0',
      'PRODID:-//fastmail-mcp//CalDAV//EN',
      ...definitionLines,
      'BEGIN:VEVENT',
      `UID:${uid}`,
      `DTSTAMP:${now}`,
      `LAST-MODIFIED:${now}`,
      startLine,
      endLine,
      ...(ruleLine ? [ruleLine] : []),
      foldICalLine(`SUMMARY:${escapeICalText(title)}`),
    ];

    // ALL-DAY IS WRITTEN FREE, TIMED IS LEFT BUSY: the Fastmail client's defaults (#195,
    // docs/fastmail-action-availability.md). An absent TRANSP means OPAQUE (RFC 5545 §3.8.2.7),
    // so the timed path deliberately writes nothing. Choosing a default is create's alone;
    // update never writes TRANSP unasked. An explicit `transparency` wins (#194).
    if (callerTransparency !== undefined) {
      icalLines.push(transpLine(callerTransparency));
    } else if (startFrame.frame === 'date') {
      icalLines.push(transpLine('free'));
    }

    if (description !== undefined) {
      icalLines.push(foldICalLine(`DESCRIPTION:${escapeICalText(description)}`));
    }
    if (location !== undefined) {
      icalLines.push(foldICalLine(`LOCATION:${escapeICalText(location)}`));
    }

    let guests: Array<{ email: string; name?: string }> = [];
    let own = new Map<string, string>();
    if (event.participants && event.participants.length > 0) {
      for (const p of event.participants) {
        validateAttendeeEmail(p.email);
      }
      own = await this.schedulingAddresses(client, targetCal.url, 'create');
      guests = invitedGuests(event.participants, key => own.has(key));
    }
    if (guests.length > 0) {
      // ORGANIZER is required when ATTENDEEs are present.
      const caldavUsername = this.config.username;
      validateOrganizerUsername(caldavUsername);
      assertLoginIn(own, caldavUsername);
      const displayName = resolveDisplayName(this.config.displayName, caldavUsername);
      const cnPart = `;CN=${quoteParamValue(displayName)}`;
      icalLines.push(foldICalLine(`ORGANIZER${cnPart}:mailto:${caldavUsername}`));

      // The Fastmail web app lists the organizer as an accepted attendee beside the guests it
      // invites (#282).
      if (notify) icalLines.push(foldICalLine(`ATTENDEE${cnPart};PARTSTAT=ACCEPTED:mailto:${caldavUsername}`));

      for (const p of guests) icalLines.push(foldICalLine(newGuestLine(p, !notify)));
    }
    const hasGuests = guests.length > 0;

    // NO LIST FOLLOWS THE CALENDAR'S DEFAULTS, as an event made in the Fastmail client does
    // (#200). The flag and an explicit alarm never go together: on a new event the server keeps
    // the flag and drops the alarm (docs/fastmail-action-availability.md).
    if (newReminders === undefined) {
      icalLines.push(DEFAULT_REMINDERS_FLAG);
    } else {
      for (const spec of newReminders) {
        icalLines.push(...reminderLines(spec, this.config.username, randomUUID()).map(line => foldICalLine(line)));
      }
    }

    icalLines.push('END:VEVENT');
    icalLines.push('END:VCALENDAR');

    // Trailing CRLF per RFC 5545 §3.1.
    const ical = icalLines.join('\r\n') + '\r\n';

    const filename = `${uid}.ics`;
    const { home, url } = newRecordAddress(targetCal.url, filename, this.serverUrl());
    const send = () => client.createCalendarObject({
      calendar: { ...targetCal, url: home },
      filename,
      iCalString: ical,
      ...(hasGuests && !notify ? { headers: { ...SUPPRESS_SCHEDULING } } : {}),
    });
    const created = { calendar: targetCal, object: { url, data: ical } };
    const lookFirst = `look for event ID "${uid}" with get_calendar_event first.`;
    await this.sendEventWrite(client, created, undefined, ical, send, hasGuests && notify
      ? `Its guests may already have been mailed about it, and another try would make a second event and mail them again: ${lookFirst}`
      : `Another try would make a second event: ${lookFirst}`);

    const scheduling: SchedulingOutcome | undefined = !hasGuests ? undefined : {
      notify,
      ...(notifyArg === undefined ? { source: 'default' as const, reason: 'create' as const } : { source: 'caller' as const }),
      role: 'organised',
      ...(notify ? {} : { silentGuests: guests.length }),
    };
    return {
      eventId: uid,
      start: classifyWrittenLine(startLine, configuredZone),
      end,
      ...(lengthNote ? { lengthNote } : {}),
      ...(scheduling ? { scheduling } : {}),
      brokenCollections: asBrokenCollectionsField(brokenCollections),
    };
  }

  async updateCalendarEvent(eventId: string, given: UpdateEventFields, options: DryRunOptions = {}): Promise<UpdateCalendarEventResult> {
    let fields = given;
    const notifyArg = coerceBool(fields.notify, 'notify');
    const reminders = coerceReminders(fields.reminders);
    const replaceReminders = coerceBool(fields.replaceReminders, 'replaceReminders');
    if (replaceReminders !== undefined && reminders === undefined) {
      throw new InvalidInputError('replaceReminders changes nothing by itself: it says the reminders list passed beside it may remove a stored reminder. Pass reminders too.');
    }
    const scope = writeScope('update', fields);
    const rule = coerceRecurrenceRule(fields.recurrenceRule);
    const changesMore = Object.entries(fields).some(([name, value]) => value !== undefined && !['recurrenceRule', 'series', 'notify'].includes(name));
    // Alone on a series it gets that path's own refusal, of a call with nothing in it.
    if (typeof fields.recurrenceRule === 'string' && rule === undefined && (scope !== 'series' || changesMore)) {
      throw new InvalidInputError('recurrenceRule is empty. Leave it out to keep the event\'s repeat rule as it is; to stop a series repeating, pass clearFields: ["recurrenceRule"] with series: true. Nothing was changed.');
    }
    const endsRepeat = fields.clearFields?.includes('recurrenceRule') ?? false;
    if (endsRepeat && rule) throw new InvalidInputError('cannot both set and clear recurrenceRule; pass it as a value or in clearFields, not both');
    const moveSeriesTo = coerceBool(fields.moveSeriesTo, 'moveSeriesTo') ?? false;
    if (moveSeriesTo && (scope !== 'series' || fields.start === undefined)) {
      throw new InvalidInputError('moveSeriesTo changes nothing by itself: it says that the start passed beside series: true may move the whole series to another date. Pass both, or leave it out; with fromOccurrence, a start on another date needs no flag.');
    }
    const client = await this.getClient();
    // PROCEEDS ON THE COPY IT FOUND, naming the collection it could not check (#136). Refusing
    // every write while one collection is unhealthy is NOT the safe default here: it guards only
    // a duplicate UID whose other copy sits in the broken collection, and this path writes once,
    // to the one resource it resolved.
    const lookup = options.found ?? await this.findCalendarObjectByUID(eventId);
    refuseUnreadableMatches(eventId, 'update', lookup);
    const { matches, addressed, collision, brokenCollections } = lookup;
    const obj = matches[0]?.object;
    if (!obj) {
      throw eventNotFoundError(eventId, brokenCollections);
    }

    // Before the repeating-series refusal and all argument validation; see ambiguousEventIdError
    // (#101). `addressed` keeps the url escape hatch open.
    const copies = matchesToCopies(matches);
    if (!addressed && copies.length > 1) {
      throw ambiguousEventIdError(eventId, 'update', copies, brokenCollections);
    }
    if (collision) {
      throw addressCollisionError(eventId, 'update', copies, collision.addressedUid, brokenCollections);
    }

    // UNREACHABLE DEFENCE (#137): `isResolvedCalendarObject` already requires a VEVENT. A plain
    // Error, since no argument could fix it.
    if (!obj.data || extractVEventBlocks(obj.data).length === 0) {
      throw new Error('Cannot update event: no iCal data found');
    }

    // A line whose name cannot be read could be an ORGANIZER to the server (#278).
    const unnamed = icalProperties(icalContentLines(extractVEvent(normalizeMasterVEventFirst(obj.data)) ?? '').map(l => l.text))
      .some(p => p.own && p.name === '');
    if (!walkICalComponents(obj.data) || unnamed) {
      throw hiddenLayoutRefusal('update', calendarObjectTitle(obj.data, eventId));
    }

    // Before the fields are validated: only a scope can make this legal. Keyed on the
    // resolved RESOURCE, so the url form of the id reaches it too (#146).
    if (isRecurringSeriesResource(obj.data)) {
      const match = matchOnSeriesClock(matches[0]);
      const { url } = match.calendar;
      const data = match.object.data!;
      if (scope === 'occurrence') {
        return this.updateOneOccurrence(client, match, eventId, fields, { reminders, replaceReminders, rule, endsRepeat, notify: notifyArg }, options.dryRun ?? false, brokenCollections);
      }
      const request = { rule, endsRepeat, moveSeriesTo, reminders, replaceReminders: replaceReminders ?? false, notify: notifyArg };
      if (scope === 'fromOccurrence') return this.updateFromOccurrence(client, match, eventId, fields, request, options.dryRun ?? false, brokenCollections);
      if (scope === 'series') {
        return this.updateWholeSeries(client, match, eventId, fields, request, options.dryRun ?? false, brokenCollections);
      }
      const assessed = assessOccurrenceSeries(await this.datesReading(client, url, data));
      // Refused whatever the answers, so a failed address lookup only leaves a reason out.
      const gate = await this.seriesPeopleGate(client, url, data, 'series').catch(() => undefined);
      const isReceived = gate !== undefined && 'isReceived' in gate;
      throw recurringSeriesRefusal('update', calendarObjectTitle(data, eventId), {
        occurrence: !isReceived && (rule || endsRepeat) ? 'a repeat rule is the whole series\', not one occurrence\'s'
          : 'reason' in assessed ? assessed.reason : await this.seriesPeopleRefusal(client, url, data, 'occurrence').catch(() => undefined),
        series: await this.wholeSeriesFault(client, url, data, endsRepeat && !isReceived ? 'end-repeat' : 'series').catch(() => undefined),
        fromOccurrence: endsRepeat ? 'it does not take the repeat rule off' : await this.cutFault(client, url, data, 'update-from').catch(() => undefined),
      }, isReceived ? `Someone else organises it, so ${ONLY_OWN_COPY} but which part of it is meant. ` : '');
    }
    if (scope === 'series') throw notASeries('update', calendarObjectTitle(obj.data, eventId));
    if (scope !== undefined) {
      throw new InvalidInputError(
        `${scope} was passed, but "${echoCallerText(calendarObjectTitle(obj.data, eventId))}" is not a repeating event, so it has no occurrences to change. `
        + `Nothing was changed. To change this event, call again without ${scope}.`,
      );
    }
    if (endsRepeat) {
      throw new InvalidInputError(`"${echoCallerText(calendarObjectTitle(obj.data, eventId))}" is not a repeating event, so it has no recurrenceRule to clear. Nothing was changed.`);
    }

    const nowMs = (this.config.now ?? Date.now)();
    const configuredZoneForFacts = resolveUsableTimezone(getDefaultTimezone());
    const isOwn = await this.ownAddressTest(client, matches[0].calendar.url, obj.data, 'update');
    const storedFacts = eventSchedulingFacts(obj.data, isOwn, configuredZoneForFacts, nowMs);
    // Reminders and free/busy are this account's own on an invitation someone else organised:
    // the Fastmail web app edits those there and nothing else this tool can set (#287).
    // `notify` is not among them, since such a write is sent with scheduling off.
    const ownCopyEdit = refuseUpdateNotOrganised(obj.data, eventId, storedFacts.role, changesOwnCopyOnly(fields));
    if (rule) {
      const refused = beyondRuleReason(name => resourcePropertyNames(obj.data!)!.filter(n => n === name).length, 'make')
        ?? await this.seriesPeopleRefusal(client, matches[0].calendar.url, obj.data, 'repeat');
      if (refused !== undefined) {
        throw new InvalidInputError(`"${echoCallerText(calendarObjectTitle(obj.data, eventId))}" cannot be made to repeat here: ${refused}. Nothing was changed.`);
      }
    }
    const givesNoField = fields.title === undefined && fields.description === undefined && fields.start === undefined
      && fields.end === undefined && fields.location === undefined && fields.participants === undefined
      && !(fields.clearFields && fields.clearFields.length > 0)
      && fields.transparency === undefined && reminders === undefined && rule === undefined;
    // Explicit notify: true is itself a change on an organised event with a silent guest: it invites them.
    const invitesSilentGuest = notifyArg && storedFacts.role === 'organised' && storedFacts.silent.length > 0;
    if (fields.notify !== undefined && givesNoField && fields.timeZone === undefined && !invitesSilentGuest) {
      throw new InvalidInputError(
        'notify on its own changes nothing on this event: it says whether the call\'s other changes are mailed, and there are none. '
        + 'Only notify: true on an event you organise that has a silent guest is a change by itself: it invites them.',
      );
    }

    const configuredZone = configuredZoneForFacts;
    const originalVevent = extractVEvent(normalizeMasterVEventFirst(obj.data))!;
    // Trimmed: returned as `eventId`, which a caller may feed to an exact-match lookup.
    const existingUid = parseICalValue(originalVevent, 'UID')?.trim() || eventId;
    if (givesNoField && !invitesSilentGuest && asksFloating(fields.timeZone) && hasNoZone(originalVevent)) {
      const unchanged: NoChange = { of: 'event' };
      return { eventId: existingUid, ...(options.dryRun ? { plan: { ...NO_ONE_MAILED, unchanged } } : { unchanged, brokenCollections: asBrokenCollectionsField(brokenCollections) }) };
    }
    fields = withClocksKept(fields, originalVevent, configuredZone);
    const patched = patchEventFields(normalizeMasterVEventFirst(obj.data), fields, configuredZone, rule && 'new-series');
    const { startSide, endSide, lineEnding } = patched;
    let { data } = patched;
    const fold = (line: string) => foldICalLine(line, lineEnding);
    let repeats: WritePlan['repeats'];
    let seriesStartLine: string | undefined;
    let lengthNote: string | undefined;
    if (rule) {
      const vevent = extractVEvent(data)!;
      refuseStoredSeriesTimes(vevent, startSide || fields.end !== undefined ? undefined : parseAllICalProperties(originalVevent, 'DTEND')[0]);
      lengthNote = describeFixedLength(vevent);
      [seriesStartLine] = parseAllICalProperties(vevent, 'DTSTART');
      const start = seriesStart(describeDateProperty(seriesStartLine ?? 'DTSTART:'));
      // Before the rule there was nothing to exclude, so a stray exclusion is not one of its occurrences.
      data = removeAllICalProperties(data, 'EXDATE');
      data = replaceICalProperty(data, 'RRULE', fold(recurrenceRuleLine(rule, { ...start, untilZone: configuredZone })));
      repeats = ruleOnClockOf(rule, start.zone, configuredZone);
    }

    // "Ended" is judged on the end this write leaves. Guests added to an event with no guest of its
    // own are invited by default, as on create (#282); on an event with no organizer they make this
    // account its organizer.
    const endAfter: ScopeEnd = rule ? seriesOver(obj.data, [data], configuredZone, nowMs) : veventEnd(extractVEvent(data) ?? '', configuredZone, nowMs);
    let guestsIn: Array<{ email: string; name?: string }> | undefined;
    let gainedOwn: Map<string, string> | undefined;
    const isSelf = (key: string) => storedFacts.isSelf(key) || !!gainedOwn?.has(key);
    if (fields.participants !== undefined) {
      for (const p of fields.participants) {
        validateAttendeeEmail(p.email);
      }
      // A guest line this server cannot read is one it cannot show the plan or keep (#283).
      if (parseAllICalProperties(originalVevent, 'ATTENDEE').some(line => !splitPropertyLine(line))) {
        throw hiddenLayoutRefusal('update', calendarObjectTitle(obj.data, eventId));
      }
      if (storedFacts.role === 'none' && fields.participants.length > 0) {
        gainedOwn = await this.schedulingAddresses(client, matches[0].calendar.url, 'update');
      }
      guestsIn = invitedGuests(fields.participants, isSelf);
    }
    const addsGuests = (guestsIn?.length ?? 0) > 0;
    const gainsOrganizer = storedFacts.role === 'none' && addsGuests;
    const firstGuests = gainsOrganizer
      || (addsGuests && storedFacts.role === 'organised' && storedFacts.mailed.length === 0 && storedFacts.silent.length === 0);
    const facts: SchedulingFacts = {
      ...storedFacts,
      role: gainsOrganizer ? 'organised' : storedFacts.role,
      ended: endAfter.ended && !endAfter.wasRunning,
    };
    // An edit to this account's copy of someone else's event always goes with scheduling off.
    const { notify, outcome: decided } = ownCopyEdit ? { notify: false, outcome: OWN_COPY_OUTCOME } : firstGuests
      ? {
        notify: notifyArg ?? true,
        outcome: notifyArg === undefined
          ? { notify: true, source: 'default' as const, reason: 'create' as const, role: 'organised' as const }
          : { notify: notifyArg, source: 'caller' as const, role: 'organised' as const },
      }
      // An event made to repeat with no guest on it has no one to mail, whatever is asked.
      : decideNotify(facts, rule && guestsOn([originalVevent], storedFacts.isSelf).length + unreadableGuestsOn([originalVevent]) === 0 ? undefined : notifyArg);
    const outcome = endAfter.wasRunning ? becauseItWasRunning(decided) : decided;
    const inviteSilent = notifyArg === true && facts.role === 'organised';
    let silentGuests = 0;
    let unsilenced = 0;

    if (guestsIn !== undefined) {
      // A guest who stays keeps their stored line, its agent included: marking an invited guest NONE sends them a
      // cancel, and dropping a NONE invites them.
      const storedGuests = attendeesByAddress(originalVevent);
      // A replacement keeps every attendee line at one of this account's addresses, the organizer's
      // and an alias's, as the Fastmail web app keeps the organizer's (#283).
      const organizerKey = writtenOrganizerKey(data);
      const ownLines = parseAllICalProperties(extractVEvent(data) ?? '', 'ATTENDEE').filter(line => {
        const split = splitPropertyLine(line);
        return !!split && storedFacts.isSelf(calendarAddressKey(split.value));
      });
      const organizerLines = ownLines.filter(line => calendarAddressKey(splitPropertyLine(line)!.value) === organizerKey);
      data = removeAllICalProperties(data, 'ATTENDEE');
      if (ownLines.length > 0) data = insertBeforeEndVEvent(data, ownLines.map(fold).join(lineEnding));
      // The ORGANIZER this write gives an event with none, and the organizer's accepted line when
      // first guests are invited, as create writes them.
      let organizerLine: string | undefined;
      let acceptedLine: string | undefined;
      if (gainsOrganizer) {
        const caldavUsername = this.config.username;
        validateOrganizerUsername(caldavUsername);
        assertLoginIn(gainedOwn!, caldavUsername);
        const cnPart = `;CN=${quoteParamValue(resolveDisplayName(this.config.displayName, caldavUsername))}`;
        organizerLine = fold(`ORGANIZER${cnPart}:mailto:${caldavUsername}`);
        if (notify) acceptedLine = fold(`ATTENDEE${cnPart};PARTSTAT=ACCEPTED:mailto:${caldavUsername}`);
      } else if (firstGuests && notify && organizerLines.length === 0) {
        const split = splitPropertyLine(parseAllICalProperties(extractVEvent(data) ?? '', 'ORGANIZER')[0] ?? '');
        const cn = split?.head.slice(1).find(param => paramName(param) === 'CN');
        if (split) acceptedLine = fold(`ATTENDEE${cn ? `;${cn}` : ''};PARTSTAT=ACCEPTED:${split.value}`);
      }
      if (guestsIn.length > 0) {
        const attendeeLines = [...(acceptedLine ? [acceptedLine] : []), ...guestsIn.map(p => {
          const key = calendarAddressKey(p.email);
          const stored = storedGuests.get(key);
          if (!stored) {
            if (!notify) silentGuests++;
            return fold(newGuestLine(p, !notify));
          }
          const kept = keptGuestLine(stored, p.name);
          const invited = inviteSilent ? unsilencedLine(kept, storedFacts.isSelf) : undefined;
          if (invited) unsilenced++;
          return fold(invited?.line ?? kept);
        })].join(lineEnding);
        data = insertBeforeEndVEvent(data, attendeeLines);
      }
      // RFC 5545 §3.8.4.1.
      if (organizerLine) data = replaceICalProperty(data, 'ORGANIZER', organizerLine);
    } else if (inviteSilent && storedFacts.silent.length > 0) {
      const lines = parseAllICalProperties(extractVEvent(data) ?? '', 'ATTENDEE').map(line => {
        const invited = unsilencedLine(line, storedFacts.isSelf);
        if (invited) unsilenced++;
        return fold(invited?.line ?? line);
      });
      data = removeAllICalProperties(data, 'ATTENDEE');
      data = insertBeforeEndVEvent(data, lines.join(lineEnding));
    }
    let answersReset = 0;
    if (changesStart(originalVevent, extractVEvent(data)!)) {
      const reset = withAnswersReset(originalVevent, data, isSelf);
      data = reset.data;
      answersReset = reset.answered.size;
    }
    const told = outcome && { ...outcome, ...(answersReset ? { answersReset } : {}) };
    const floating = putOnFloating(fields.timeZone, originalVevent, extractVEvent(data)!, configuredZone);

    let reminderOutcome: ReminderOutcome | undefined;
    let reminderChanges: ReminderChanges | undefined;
    if (reminders !== undefined) {
      ({ data, outcome: reminderOutcome, changes: reminderChanges } = patchReminders(originalVevent, data, reminders, replaceReminders ?? false, this.config.username, lineEnding));
    }

    // The event's own attendees: an email reminder's ATTENDEE is its recipient, not a guest (#284).
    const hasAttendees = parseAllICalProperties(originalVevent, 'ATTENDEE').length > 0;
    const schedulingSignificant = fields.start !== undefined || fields.end !== undefined ||
      fields.participants !== undefined || (fields.location !== undefined && fieldValue(extractVEvent(data)!, 'LOCATION') !== fieldValue(originalVevent, 'LOCATION'));

    // Making an event repeat, or taking its zone off, raises it with or without guests, as in the web app (#146, #328).
    const losesZone = asksFloating(fields.timeZone) && !hasNoZone(originalVevent);
    if (rule || losesZone || (hasAttendees && schedulingSignificant)) {
      const sequence = raisedSequence([originalVevent]);
      // Never for a rule: seriesPeopleRefusal has refused such a number by here.
      if (sequence === undefined) {
        throw new InvalidInputError(`"${echoCallerText(calendarObjectTitle(obj.data, eventId))}" cannot be given a new start, end, location or participants here: the revision number stored on it is not one this server can raise. Nothing was changed. `
          + 'Its title, description, free/busy and reminders can still be changed, in a call without those.');
      }
      // By block: withSequence finds no stored line, and so no parameters, in a whole record.
      data = editVEvents(data, block => withSequence(block, sequence, lineEnding));
    }

    // The web app's save of an own-copy edit leaves DTSTAMP alone, and LAST-MODIFIED too once the
    // copy has one; a copy without one comes back carrying DTSTAMP's value (measured, #287).
    if (ownCopyEdit) {
      const vevent = extractVEvent(data) ?? '';
      const stamp = parseICalValue(vevent, 'DTSTAMP');
      if (stamp && !parseICalValue(vevent, 'LAST-MODIFIED')) data = replaceICalProperty(data, 'LAST-MODIFIED', `LAST-MODIFIED:${stamp}`);
    } else {
      const now = new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');
      data = replaceICalProperty(data, 'DTSTAMP', `DTSTAMP:${now}`);
      data = replaceICalProperty(data, 'LAST-MODIFIED', `LAST-MODIFIED:${now}`);
    }

    // LAST, after every patch; regeneration before the orphan sweep.
    if (startSide || endSide || rule) {
      data = regenerateVTimezones(data, lineEnding);
      data = removeOrphanedVTimezones(data);
    }

    if (options.dryRun) {
      return {
        eventId: existingUid,
        plan: {
          notify,
          ...(told ? { outcome: told } : {}),
          role: facts.role,
          ended: endAfter.ended,
          // A series with no end is not one whose end cannot be read.
          endKnown: rule !== undefined || endAfter.endMs !== undefined,
          ...planGuests(originalVevent, extractVEvent(data) ?? '', storedFacts.role, facts.role, notify, {
            ...storedFacts,
            // The ORGANIZER this write gives an event that had none is its own line, not a guest.
            isSelf: key => storedFacts.isSelf(key) || key === writtenOrganizerKey(data),
          }),
          ...(reminderChanges ? { reminders: reminderChanges } : {}),
          ...(floating ? { putOnFloating: floating } : {}),
          ...(repeats ? { repeats, ...toldSkippedStart(seriesStartLine, configuredZone) } : {}),
        },
      };
    }

    const previousICalendar = obj.data;
    obj.data = data;
    const send = () => client.updateCalendarObject({
      calendarObject: obj,
      ...(notify ? {} : { headers: { ...SUPPRESS_SCHEDULING } }),
    });
    const isMailed = notify && facts.role === 'organised' && (addsGuests || parseAllICalProperties(originalVevent, 'ATTENDEE').some((line) => {
      const split = splitPropertyLine(line);
      return !split || !storedFacts.isSelf(calendarAddressKey(split.value));
    }));
    if (isMailed) await this.sendEventWrite(client, matches[0], previousICalendar, data, send, 'Its guests may already have been mailed about it, and another try can mail them again: look for it with list_calendar_events first.');
    else assertDavOk(await davCall(send), 'update calendar event');

    return {
      eventId: existingUid,
      // A stored start the rule repeats at another time than a read shows is told too.
      start: startSide ? classifyWrittenLine(startSide.formatted.line, configuredZone)
        : seriesStartLine !== undefined && skippedClock(seriesStartLine) ? classifyWrittenLine(seriesStartLine, configuredZone) : undefined,
      end: endSide ? classifyWrittenSide(endSide, configuredZone) : undefined,
      ...(floating ? { putOnFloating: floating } : {}),
      ...(lengthNote ? { lengthNote } : {}),
      ...(told ? { scheduling: { ...told, ...(silentGuests ? { silentGuests } : {}), ...(unsilenced ? { unsilenced } : {}) } } : {}),
      ...(reminderOutcome ? { reminders: reminderOutcome } : {}),
      brokenCollections: asBrokenCollectionsField(brokenCollections),
    };
  }

  /**
   * Change every occurrence of a repeating event (#146). The whole end state is this server's own
   * (`planWholeSeries`); the write is conditional on the record it was worked out from.
   */
  private async updateWholeSeries(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, given: UpdateEventFields, asked: AskedOfSeries,
    dryRun: boolean, brokenCollections: BrokenCollections,
  ): Promise<UpdateCalendarEventResult> {
    const obj = match.object;
    const previousICalendar = obj.data!;
    const refuse = (reason: string) => wholeSeriesRefusal('update', calendarObjectTitle(previousICalendar, eventId), reason);
    const { endsRepeat } = asked;
    const gate = await this.wholeSeriesGate(client, match.calendar.url, previousICalendar, endsRepeat ? 'end-repeat' : 'series');
    if ('reason' in gate) throw refuse(gate.reason);
    if (gate.isReceived) return this.updateReceivedSeries(client, match, eventId, given, asked, gate.own!, dryRun, brokenCollections);
    const people = await this.seriesPeopleRequest(client, match, eventId, gate.own, asked.notify, given.participants);
    const changes = [given.title, given.description, given.location, given.start, given.end, given.timeZone, given.transparency, given.participants, asked.reminders, asked.rule];
    if (changes.every(value => value === undefined) && !given.clearFields?.length && !invitesSilent(people, extractVEventBlocks(previousICalendar))) {
      throw new InvalidInputError('Nothing to change on that series: pass title, description, location, start, end, participants, transparency, reminders, recurrenceRule or clearFields '
        + `(with recurrenceRule in it to stop the event repeating). ${NOTIFY_ALONE}`);
    }
    const request: WholeSeriesRequest = { ...asked, login: this.config.username, nowMs: this.nowMs(), people };

    const configuredZone = resolveUsableTimezone(getDefaultTimezone());
    const series = wholeSeries(previousICalendar) as RuledSeries;
    const fields = withClocksKept(given, series.master);
    const change = planWholeSeries(previousICalendar, series, fields, request, configuredZone, refuse);
    const { data, firstStart, dropped, reminderChanges, shift, mail } = change;
    const eventUid = ownUid(obj) || eventId;
    const told = toldChange(change, series.master, configuredZone);
    if (dryRun) {
      return {
        eventId: eventUid,
        plan: {
          ...mail.plan,
          ...(change.unchanged ? { unchanged: { of: 'series' as const } } : {}),
          ...(endsRepeat ? {} : toldSkippedStart(told.startLine, configuredZone)),
          series: { firstStart, ...(endsRepeat ? { stopsRepeating: true as const } : {}), ...(dropped ? { dropped } : {}), ...shift },
          ...(told.repeats ? { repeats: told.repeats } : {}),
          ...(reminderChanges ? { reminders: reminderChanges } : {}),
        },
      };
    }

    if (change.unchanged) return { eventId: eventUid, unchanged: { of: 'series' }, brokenCollections: asBrokenCollectionsField(brokenCollections) };

    const failure = await this.settleSeriesWrite(client, match, calendarObjectTitle(previousICalendar, eventId), data,
      () => client.updateCalendarObject({ calendarObject: { ...obj, data }, headers: { ...seriesHeaders(mail), ...KEEP_DEFAULT_REMINDERS } }), mail);
    if (failure !== undefined) {
      return { eventId: eventUid, ...(mail.outcome && { scheduling: withoutReset(mail.outcome) }), unconfirmed: { failure, previousICalendar: wholeRecord(recordAsHeld(match)) }, brokenCollections: asBrokenCollectionsField(brokenCollections) };
    }
    return {
      eventId: eventUid,
      ...told.result,
      ...(mail.outcome && { scheduling: mail.outcome }),
      ...(dropped ? { stoppedRepeating: { start: firstStart.after, dropped, previousICalendar: wholeRecord(recordAsHeld(match)) } } : {}),
      brokenCollections: asBrokenCollectionsField(brokenCollections),
    };
  }

  private async deleteWholeSeries(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, notify: boolean | undefined, dryRun: boolean, brokenCollections: BrokenCollections,
  ): Promise<DeleteCalendarEventResult> {
    const obj = match.object;
    const previousICalendar = obj.data!;
    const gate = await this.wholeSeriesGate(client, match.calendar.url, previousICalendar, 'delete');
    if ('reason' in gate) throw wholeSeriesRefusal('delete', calendarObjectTitle(previousICalendar, eventId), gate.reason);
    const series = ruledSeries(previousICalendar) as RuledSeries;
    const configuredZone = resolveUsableTimezone(getDefaultTimezone());
    const stored = extractVEventBlocks(previousICalendar);
    const end = () => seriesOver(previousICalendar, [previousICalendar], configuredZone, this.nowMs());
    const hasEnded = (block: string) => veventEnd(withItsDates(block), configuredZone, this.nowMs()).ended;
    const mail = gate.isReceived ? receivedDeleteMail('series', stored, series.master, key => gate.own!.has(key), notify, invitationOver(previousICalendar, await this.datesReading(client, match.calendar.url, previousICalendar), configuredZone, this.nowMs()), hasEnded)
      : seriesDeleteMail(await this.seriesPeopleRequest(client, match, eventId, gate.own, notify), { of: 'series', stored, end });
    const ids = { eventId: ownUid(obj) || eventId, url: obj.url };
    const remakeable = isRemakeable(series.master, configuredZone);
    if (dryRun) {
      const start = shownStart(series.master, configuredZone);
      const planned = { firstStart: { before: start, after: start }, dropped: droppedParts(series), ...(remakeable ? {} : { notRemakeable: true as const }) };
      return { ...ids, plan: { ...mail.plan, series: planned } };
    }
    const failure = await this.settleSeriesWrite(client, match, calendarObjectTitle(previousICalendar, eventId), undefined,
      () => client.deleteCalendarObject({ calendarObject: obj, headers: { ...seriesDeleteHeaders(mail) } }), mail);
    return { ...ids, ...(mail.outcome && { scheduling: mail.outcome }), series: { previousICalendar: wholeRecord(recordAsHeld(match)), remakeable, ...(failure === undefined ? {} : { failure }) }, brokenCollections: asBrokenCollectionsField(brokenCollections) };
  }

  /** Why this server will not cut this stored series in two, whichever occurrence is named, or undefined. */
  private async cutFault(...args: Parameters<CalDAVCalendarClient['cutGate']>): Promise<string | undefined> {
    const gate = await this.cutGate(...args);
    return 'reason' in gate ? gate.reason : undefined;
  }

  /** `cutFault`, with this account's addresses for a series that can be cut. */
  private async cutGate(client: DAVClient, collectionUrl: string, data: string, action: 'update-from' | 'delete-from'): Promise<PeopleGate> {
    const gate = await this.wholeSeriesGate(client, collectionUrl, data, action);
    if ('reason' in gate) return gate;
    const assessed = assessOccurrenceSeries(data);
    if ('reason' in assessed) return assessed;
    const blocks = extractVEventBlocks(data);
    const { steppable, isEnded } = seriesSteps(blocks, resolveUsableTimezone(getDefaultTimezone()));
    if (isEnded) return { reason: 'its repeat rule ends before its first occurrence' };
    if (!steppable) return { reason: NOT_STEPPED };
    return parseICalValue(blocks.find(b => !hasRecurrenceId(b)) ?? '', 'UID')?.trim() ? gate : { reason: 'it is stored without an id' };
  }

  /** The series cut before the occurrence a call names as `fromOccurrence`, which the server's expansion must list. */
  private async cutAtOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, named: unknown, action: 'update-from' | 'delete-from', configuredZone: string,
  ) {
    const stored = match.object.data!;
    const refuse = (reason: string) => occurrenceSeriesRefusal(action, calendarObjectTitle(stored, eventId), reason);
    const gate = await this.cutGate(client, match.calendar.url, stored, action);
    if ('reason' in gate) throw refuse(gate.reason);
    const proven = await this.proveOccurrence(client, match, named, action, eventId, configuredZone);
    const { resolved, currentStart, block } = proven;
    const series = wholeSeries(stored) as RuledSeries;
    const cut = cutSeries(stored, series, proven, configuredZone, refuse, action === 'update-from' ? 'change' : 'delete');
    const { ends, parts, remaining } = cut;
    return {
      cut, series, refuse, own: gate.own,
      told: { at: resolved.display, ends, parts, ...(remaining === undefined ? {} : { remaining }) } satisfies FromOccurrence,
      now: movedTo(proven, configuredZone),
    };
  }

  /**
   * Change one occurrence and every later one (#146): they become a series of their own, with the
   * change, and the original ends before them, as in the web app.
   *
   * THE NEW SERIES IS WRITTEN FIRST, and the original is cut only once a read has shown it stored, so
   * that no failure leaves the later occurrences nowhere. When the new one is taken back, and why not
   * after a lost answer, is in docs/conventions.md ("A change from one occurrence on").
   */
  private async updateFromOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, given: UpdateEventFields, asked: AskedOfSeries,
    dryRun: boolean, brokenCollections: BrokenCollections,
  ): Promise<UpdateCalendarEventResult> {
    if (asked.endsRepeat) {
      throw new InvalidInputError('recurrenceRule cannot be cleared with fromOccurrence. To end the series before that occurrence, call delete_calendar_event with the same fromOccurrence. Nothing was changed.');
    }
    const changes = [given.title, given.description, given.location, given.start, given.end, given.timeZone, given.transparency, given.participants, asked.reminders, asked.rule];
    if (changes.every(value => value === undefined) && !given.clearFields?.length) {
      throw new InvalidInputError('Nothing to change from that occurrence on: pass title, description, location, start, end, participants, transparency, reminders, recurrenceRule or clearFields. '
        + 'notify by itself changes nothing here.');
    }

    const obj = match.object;
    const previousICalendar = obj.data!;
    const configuredZone = resolveUsableTimezone(getDefaultTimezone());
    const { cut, series, refuse, own, told: whole, now } = await this.cutAtOccurrence(client, match, eventId, given.fromOccurrence, 'update-from', configuredZone);
    const ids = { eventId: ownUid(obj) || eventId };
    const broken = { brokenCollections: asBrokenCollectionsField(brokenCollections) };

    const passesStoredRule = asked.rule !== undefined && isStoredRule(series.master, asked.rule, configuredZone);
    // The rule a read shows, passed back, is no change: its count is the whole series', and the rest of it goes on.
    const rule = passesStoredRule && cut.remaining !== undefined ? { ...asked.rule!, count: cut.remaining } : asked.rule;
    // A new rule says itself how many there are.
    const { remaining, ...cutAt } = whole;
    const newEventId = newEventUid();
    let earlier = cut.earlierWith(newEventId);
    const request: WholeSeriesRequest = {
      ...asked, rule, moveSeriesTo: true, login: this.config.username, nowMs: this.nowMs(), fromOccurrence: { stored: previousICalendar, earlier },
      people: await this.seriesPeopleRequest(client, match, eventId, own, asked.notify, given.participants),
    };
    const tail = cut.later(asksFloating(given.timeZone));
    const later = wholeSeries(tail);
    if ('reason' in later) throw refuse(later.reason);
    const fields = withClocksKept(given, later.master);
    if (fields.end === undefined && !switchesKind(series.master, fields.start) && unreadableSide(series.master) === 'end') refuseUnreadableLength(series.master, fields.start === undefined ? 'start and end' : 'end');
    const change = planWholeSeries(tail, later, fields, request, configuredZone, refuse);
    const { reminderChanges, firstStart, mail } = change;
    earlier = organisedBlocks(earlier, mail);
    const { keeps, shift } = toldOfFirst(tail, change.data, fields, request, change.shift, configuredZone);
    const told = toldChange({ ...change, shift }, later.master, configuredZone);
    const bothOn = datesOnBoth(earlier, change.data, configuredZone);
    const from: FromOccurrence = {
      ...cutAt,
      ...(remaining === undefined || (rule !== undefined && !passesStoredRule) ? {} : { remaining }),
      ...(keeps ? { keeps: { ...keeps, under: firstStart.after } } : {}),
      ...(bothOn ? { bothOn } : {}),
    };
    if (dryRun) {
      return {
        ...ids,
        plan: {
          ...mail.plan,
          ...(change.unchanged ? { unchanged: { of: 'series' as const } } : {}),
          ...toldSkippedStart(told.startLine, configuredZone),
          series: { firstStart, from: { ...from, ...now }, ...shift },
          ...(told.repeats ? { repeats: told.repeats } : {}),
          ...(reminderChanges ? { reminders: reminderChanges } : {}),
        },
      };
    }
    if (change.unchanged) return { ...ids, unchanged: { of: 'series' }, ...broken };

    const data = asNewSeries(change.data, previousICalendar, newEventId, configuredZone);
    const filename = `${newEventId}.ics`;
    const { home, url } = newRecordAddress(match.calendar.url, filename);
    const created = { calendar: match.calendar, object: { url, data } };
    const title = echoCallerText(calendarObjectTitle(previousICalendar, eventId));
    const newSeries = `the new series for the occurrence of ${from.at} and every later one of "${title}"`;
    const scheduling = mail.outcome && { scheduling: mail.outcome };
    const unfinished = (failure: string): UpdateCalendarEventResult => ({ ...ids, ...scheduling, unconfirmed: { failure: `${failure}${mayHaveMailed(mail)}`, previousICalendar: wholeRecord(recordAsHeld(match)) }, ...broken });
    const nothingChanged = (what: string) => new SeriesWriteError(`Nothing was changed: ${what}`, wholeRecord(recordAsHeld(match)));

    if (mail.isOn) {
      // The new series could not be taken back if the original then turned out to have been changed meanwhile.
      const held = (await this.readRecord(client, match).catch(() => undefined))?.held;
      if (held === undefined) throw nothingChanged(`"${title}" could not be read again just before the change, so nothing was sent.`);
      if (recordText(held.data) !== recordText(recordAsHeld(match))) throw nothingChanged(`"${title}" was changed by someone else while this call was made, so nothing was sent. Make the call again.`);
    }
    const made = await this.judgeWrite(client, created, undefined, data, () => client.createCalendarObject({
      calendar: { ...match.calendar, url: home }, filename, iCalString: data, headers: { ...seriesHeaders(mail), ...KEEP_DEFAULT_REMINDERS },
    }), { readsRefusal: true });
    if (made.state === 'refused') throw nothingChanged(`${newSeries} could not be stored. ${made.message}.`);
    if (made.state !== 'done') {
      const why = made.state === 'unchanged' ? 'it read as not stored just afterwards, though it may still be stored' : made.why;
      if (made.state === 'unknown' && !mail.isOn && await this.removeNewSeries(client, created, made.held)) {
        throw nothingChanged(`${newSeries} was sent, but ${why}, so it was removed again and the original series was left as it is.`);
      }
      return unfinished(`Not confirmed: ${newSeries} ${made.sendError ? `gave an error (${made.sendError.message})` : 'was sent'}, and ${why}. The original series was not changed. `
        + `Look for event ID "${newEventId}" with get_calendar_event before trying again: if it is there, those occurrences are listed twice until it is deleted with delete_calendar_event and series: true.`);
    }

    const ended = await this.judgeWrite(client, match, recordAsHeld(match), earlier,
      () => client.updateCalendarObject({ calendarObject: { ...obj, data: earlier }, headers: { ...seriesHeaders(mail), ...KEEP_DEFAULT_REMINDERS } }), { readsRefusal: true });
    if (ended.state === 'done') return { ...ids, split: { ...from, newEventId }, ...told.result, ...scheduling, ...broken };
    const twice = `listed twice: to finish the change, call delete_calendar_event on the original with fromOccurrence "${from.at}"; `
      + 'to go back, delete the new series with series: true.';
    if (ended.state === 'refused') {
      if (mail.isOn) {
        return unfinished(`Not as asked: ${newSeries} is stored, event ID "${newEventId}", but the original series was not ended before the occurrence of ${from.at} (${ended.message}) and is stored as it was. `
          + `The new series was not removed again, because that would mail its guests too. The occurrences from ${from.at} on are ${twice}`);
      }
      if (await this.removeNewSeries(client, created, made.held)) {
        throw nothingChanged(`the original series could not be ended before the occurrence of ${from.at}, so ${newSeries} was removed again. ${ended.message}.`);
      }
      return unfinished(`Not as asked: the original series was not ended before the occurrence of ${from.at} (${ended.message}), so ${newSeries}, event ID "${newEventId}", was to be removed again, `
        + `and whether it is still there is unknown. Look for that ID with get_calendar_event: if it is not there, nothing was changed. If it is, the occurrences from ${from.at} on are ${twice}`);
    }
    const error = ended.sendError ? `the write gave an error (${ended.sendError.message}), and ` : '';
    const state = ended.state === 'unchanged' ? `${error}the original read as unchanged just afterwards, though the write may still land` : `${error}${ended.why}`;
    return unfinished(`Not confirmed: ${newSeries} is stored, event ID "${newEventId}", but whether the original series now ends before it is unknown: ${state}. Check both with list_calendar_events. `
      + `If the original does end before it, the change is done, and the new series must stay. If both are stored in full, the occurrences from ${from.at} on are ${twice}`);
  }

  /** Take back a series this call has just made, only as the read that showed it had it; whether a read then shows it gone. */
  private async removeNewSeries(client: DAVClient, created: Pick<CalendarObjectMatch, 'calendar' | 'object'>, held?: DAVCalendarObject): Promise<boolean> {
    try {
      const etag = (held ?? (await this.readRecord(client, created)).held)?.etag;
      if (!etag) return false;
      // Neither its answer nor its failure says what is stored; the read does.
      await davCall(() => client.deleteCalendarObject({ calendarObject: { ...created.object, etag }, headers: { ...SUPPRESS_SCHEDULING_DELETE } })).catch(() => undefined);
      return (await this.readRecord(client, created)).gone === true;
    } catch {
      return false;
    }
  }

  /** Delete one occurrence and every later one (#146): the series ends before them, and the record from before is handed back. */
  private async deleteFromOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, named: unknown, notify: boolean | undefined, dryRun: boolean, brokenCollections: BrokenCollections,
  ): Promise<DeleteCalendarEventResult> {
    const obj = match.object;
    const previousICalendar = obj.data!;
    const configuredZone = resolveUsableTimezone(getDefaultTimezone());
    const { cut, own, told: from, now } = await this.cutAtOccurrence(client, match, eventId, named, 'delete-from', configuredZone);
    const ids = { eventId: ownUid(obj) || eventId, url: obj.url };
    // The web app links the series to a next one here too, under an id no record has (measured).
    let data = cut.earlierWith(newEventUid());
    const mail = seriesDeleteMail(await this.seriesPeopleRequest(client, match, eventId, own, notify), {
      of: 'series', stored: extractVEventBlocks(previousICalendar), end: () => seriesOver(previousICalendar, [previousICalendar], configuredZone, this.nowMs()),
    }, extractVEventBlocks(data));
    data = organisedBlocks(data, mail);
    if (dryRun) {
      return { ...ids, plan: { ...mail.plan, series: { firstStart: { before: from.at, after: from.at }, dropped: from.parts, from: { ...from, ...now } } } };
    }
    const failure = await this.settleSeriesWrite(client, match, calendarObjectTitle(previousICalendar, eventId), data,
      () => client.updateCalendarObject({ calendarObject: { ...obj, data }, headers: { ...seriesHeaders(mail), ...KEEP_DEFAULT_REMINDERS } }), mail,
      { verb: 'delete', reach: `the occurrence of ${from.at} and every later one` });
    return { ...ids, ...(mail.outcome && { scheduling: mail.outcome }), from: { ...from, previousICalendar: wholeRecord(recordAsHeld(match)), ...(failure === undefined ? {} : { failure }) }, brokenCollections: asBrokenCollectionsField(brokenCollections) };
  }

  /**
   * Find `occurrence` in the series and prove it against the server's own expansion, never by
   * expanding the rule here (see `deleteCalendarEvent`). Finding the occurrence at the instant this
   * server works out is itself the evidence that both read the series' zone alike.
   */
  private async proveOccurrence(
    client: DAVClient, match: CalendarObjectMatch, occurrence: unknown, action: OccurrenceAction, eventId: string, configuredZone: string, givesEnd = false,
  ): Promise<ProvenOccurrence> {
    const data = match.object.data ?? '';
    const title = calendarObjectTitle(data, eventId);
    if (!isRecurringSeriesResource(data)) {
      throw new InvalidInputError(
        `occurrence was passed, but "${echoCallerText(title)}" is not a repeating event, so it has no occurrences to read. Call again without occurrence.`,
      );
    }
    const assessed = assessOccurrenceSeries(await this.datesReading(client, match.calendar.url, data));
    if ('reason' in assessed) throw occurrenceSeriesRefusal(action, title, assessed.reason);
    const { series } = assessed;
    const named = requireOccurrenceText(occurrence, action);
    const resolved = resolveOccurrence(named, series, title, configuredZone, action);
    const { target } = resolved;

    const blocks = extractVEventBlocks(data);
    // `series.overrides` holds one key per edited block, in record order.
    const editedBlocks = blocks.flatMap((block, at) => (hasRecurrenceId(block) ? [at] : []))
      .filter((_, i) => sameOccurrence(series.overrides[i], target));
    if (editedBlocks.length > 1) throw occurrenceSeriesRefusal(action, title, 'it stores more than one edited copy of that occurrence');
    const editedAt = editedBlocks[0];
    let currentStart: OccurrenceKey | undefined = target;
    if (editedAt === undefined) {
      if (series.exclusions.some(excluded => sameOccurrence(excluded, target))) {
        if (action !== 'delete') throw notAnOccurrence(action, title, named);
        throw new InvalidInputError(
          `occurrence "${echoCallerText(named)}" of "${echoCallerText(title)}" is already deleted: the series excludes it. Nothing was deleted. Check the series with list_calendar_events.`,
        );
      }
    } else {
      currentStart = blockStart(blocks[editedAt], true);
      if (currentStart === undefined) throw occurrenceSeriesRefusal(action, title, 'that occurrence has been edited, and its own start cannot be read');
    }

    const around = await this.expandAround(client, match, [target, currentStart], series.start, configuredZone, recordAsHeld(match), action === 'delete' ? occurrenceMapKey(target) : undefined);
    if ('unusable' in around) throw unusableExpansion(action, title, named, around.unusable);
    const expandedBlock = around.shown.get(occurrenceMapKey(target));
    // The series' own block for it shows that it is there, and a read gives it as stored.
    const isShownByOwn = action === 'read' && series.frame === 'floating' && around.leftovers.has(occurrenceMapKey(target));
    if (expandedBlock === undefined && !isShownByOwn) {
      const hidden = hiddenReason(blocks, editedAt, resolved, configuredZone);
      if (hidden !== undefined) throw occurrenceSeriesRefusal(action, title, hidden);
      if (editedAt !== undefined) throw occurrenceSeriesRefusal(action, title, 'that occurrence has been edited, and the calendar server does not list it');
      throw notAnOccurrence(action, title, named);
    }
    const master = blocks.find(b => !hasRecurrenceId(b))!;
    // A delete makes no block, nor does a cut, so an end that cannot be read does not stop either.
    const block = editedAt !== undefined ? blocks[editedAt] : ['delete', 'update-from', 'delete-from'].includes(action) ? master
      : occurrenceBlock(givesEnd && unreadableSide(master) ? removeAllICalProperties(master, 'DTEND') : master, resolved, expandedBlock!, configuredZone);
    return { named, resolved, series, editedAt, master, block, currentStart, ...around };
  }

  /**
   * The server's expansion of one series around each of `keys`, by `occurrenceMapKey`. An entry
   * that does not name its occurrence is taken for the one at its start only at `seriesStart`,
   * the one place the server leaves the name off: elsewhere it could be one moved there. What the
   * server leaves out at a shared start is added from `record`, the series as it is stored.
   */
  private async expandAround(
    client: DAVClient, match: CalendarObjectMatch, keys: OccurrenceKey[], seriesStart: OccurrenceKey, configuredZone: string,
    record = recordAsHeld(match), target?: string,
  ): Promise<ShownOccurrences | { unusable: string }> {
    return this.expandWindows(client, match, occurrenceWindows(keys), seriesStart, configuredZone, { record }, target);
  }

  /**
   * `expandAround` for a new start, and what starts at its clock (`display`) read as UTC, where the server puts a
   * floating start: with the configured zone at UTC+14 the window around the new start ends there.
   */
  private async expandAtNewStart(
    client: DAVClient, match: CalendarObjectMatch, newStart: OccurrenceKey, display: string, seriesStart: OccurrenceKey, configuredZone: string,
  ): Promise<ShownOccurrences & { atClock: Map<string, string> } | { unusable: string }> {
    const around = await this.expandAround(client, match, [newStart], seriesStart, configuredZone);
    const start = `${clockOf(display)}Z`;
    if ('unusable' in around) return around;
    if (isStartIn(Date.parse(start), occurrenceWindow(newStart))) return { ...around, atClock: new Map() };
    const past = await this.expandWindows(client, match, [{ start, end: shiftIsoMs(start, 1000) }], seriesStart, configuredZone, { record: recordAsHeld(match) });
    return 'unusable' in past ? past : { ...around, atClock: past.shown };
  }

  /**
   * `expandWindows` after a write, by the record the server now holds where the answer depends on
   * it; `record` is then the one read. `written` is what was sent, undefined where some occurrence
   * can be hidden and so only the record shows it.
   */
  private async expandAfter(
    client: DAVClient, match: CalendarObjectMatch, windows: Array<{ start: string; end: string }>, seriesStart: OccurrenceKey, configuredZone: string, written: string | undefined, target?: string,
  ): Promise<{ shown: Map<string, string>; record: string } | { unusable: string }> {
    const reread = async (what: string): Promise<HeldRecord> => {
      const held = (await this.readRecord(client, match)).held?.data;
      return typeof held === 'string' ? { record: held } : { unusable: `the read that would show ${what} did not return the event` };
    };
    const of: HeldRecord = written === undefined ? await reread('every occurrence at a shared start') : { record: written };
    if ('unusable' in of) return of;
    return this.expandWindows(client, match, windows, seriesStart, configuredZone, { ...of, ...(written === undefined ? {} : { reread }) }, target);
  }

  /**
   * `expandAround` for windows already worked out. Two occurrences of one name make the answer
   * unusable, or, for a delete, which passes its `target`, only where they have that name: any
   * other two are both kept, the second under a key of its own. The series' own block in place of an
   * edited occurrence (`leftoversIn`) is left out, so it proves nothing of that one, which `leftovers` names.
   */
  private async expandWindows(
    client: DAVClient, match: CalendarObjectMatch, windows: Array<{ start: string; end: string }>, seriesStart: OccurrenceKey, configuredZone: string, { record, reread }: RecordBeside, target?: string,
  ): Promise<ShownOccurrences & { record: string } | { unusable: string }> {
    const shown = new Map<string, string>();
    const leftovers = new Map<string, boolean>();
    let held: HeldRecord = { record };
    let read = onSeriesClock(record, configuredZone);
    let mayReread = reread;
    // A write that was not stored leaves the record there was before it.
    const either = [read, onSeriesClock(recordAsHeld(match), configuredZone)];
    const daysAsClocks = new Set(extractVEventBlocks(match.object.data ?? '').filter(isDayStoredAsClock).map((block) => {
      const key = expandedOccurrenceKey(block);
      return key && occurrenceMapKey(key);
    }));
    // The expansion writes a clock with no zone as that clock in UTC (measured), which reads as a time.
    const withItsClock = (key: string, given: string) => {
      const asStored = daysAsClocks.has(key) ? mapICalProperties(given, 'DTSTART', line => line.replace(/Z$/, '')) : given;
      return isDayStoredAsClock(asStored) ? asStored : given;
    };
    for (const window of windows) {
      const expanded = await this.expandSeries(client, match.calendar, match.object.url, window);
      if ('unusable' in expanded) return expanded;
      if ('absent' in expanded) continue;
      const answered = new Set<string>();
      const dependsOn = (of: ClockReading) => {
        const answer = withClockNames(expanded.blocks, of.names);
        return answer.some((block, at) => block !== expanded.blocks[at]) || leftoversIn(answer, of, window).length > 0;
      };
      if (mayReread && either.some(dependsOn)) {
        held = await mayReread('which occurrences have been edited');
        if ('unusable' in held) return held;
        read = onSeriesClock(held.record, configuredZone);
        mayReread = undefined;
      }
      const answer = withClockNames(expanded.blocks, read.names);
      const leftBeside = new Set(leftoversIn(answer, read, window).map(({ at }) => at));
      for (const [at, given] of answer.entries()) {
        const occurrence = expandedOccurrenceKey(given)!;
        if (!hasRecurrenceId(given) && !sameOccurrence(occurrence, seriesStart)) {
          return { unusable: 'the answer does not say which occurrence one of its entries is' };
        }
        const name = occurrenceMapKey(occurrence);
        if (leftBeside.has(at)) {
          leftovers.set(name, false);
          continue;
        }
        const block = withItsClock(name, given);
        let key = name;
        while (target !== undefined && name !== target && answered.has(key)) key += '+';
        // One long enough to reach two windows is in both answers, the same in each.
        if (answered.has(key) || (shown.has(key) && shown.get(key) !== block)) {
          return { unusable: OCCURRENCE_TWICE };
        }
        answered.add(key);
        shown.set(key, block);
      }
    }
    for (const name of leftovers.keys()) leftovers.set(name, shown.has(name));
    const isUnsure = either.some(of => [...shown.values()].some(endsAsStored(of.data, configuredZone).isUnsure));
    if (mayReread && isUnsure) {
      held = await mayReread('the end as it is stored');
      if ('unusable' in held) return held;
      read = onSeriesClock(held.record, configuredZone);
    }
    const { withItsEnd } = endsAsStored(read.data, configuredZone);
    for (const [key, block] of shown) shown.set(key, withItsEnd(block));
    for (const hidden of hiddenOccurrences(read.data, configuredZone)) {
      if (!shown.has(hidden.key) && windows.some(window => isWithin(hidden, window))) shown.set(hidden.key, withItsClock(hidden.key, hidden.block));
    }
    return { shown, leftovers, ...held };
  }

  /**
   * Why `write` may not be made to this record because of the people on it, or undefined (#146):
   * only to a series this account organises, one with no organizer, or, for `RECEIVED_WRITES`, an
   * invitation. This is each write's only gate on people, and its case is one entry of `SERIES_PEOPLE_REFUSALS`.
   */
  private async seriesPeopleRefusal(...args: Parameters<CalDAVCalendarClient['seriesPeopleGate']>): Promise<string | undefined> {
    const gate = await this.seriesPeopleGate(...args);
    return 'reason' in gate ? gate.reason : undefined;
  }

  /** `seriesPeopleRefusal`, with this account's addresses for a series that names an organizer. */
  private async seriesPeopleGate(client: DAVClient, collectionUrl: string, data: string, write: SeriesWrite, action?: string): Promise<PeopleGate> {
    const people = seriesPeople(data, false);
    if ('reason' in people) return people;
    const { organizers } = people;
    const own = organizers.length === 0 ? undefined : await this.schedulingAddresses(client, collectionUrl, action ?? (write === 'delete' ? 'delete' : 'update'));
    if (organizers.some(address => !own!.has(address))) {
      if (!isWhollyOrganisedBy(data, organizers)) return { reason: isOneOrganizers(data, organizers) ? NAMED_OUTSIDE : NOT_ONE_ORGANIZER };
      return RECEIVED_WRITES.has(write) ? { own, isReceived: true } : { reason: SERIES_PEOPLE_REFUSALS[write as keyof typeof SERIES_PEOPLE_REFUSALS] };
    }
    // An invitation's number is its organizer's, and no write here raises it.
    const numbered = seriesPeople(data, write !== 'delete');
    return 'reason' in numbered ? numbered : own ? { own } : {};
  }

  /**
   * The record as what judges its dates reads it: an invitation without the extra dates that only
   * repeat the rule's, or that nothing here can tell from those (`withoutRepeatedDates`). Every
   * write keeps them as stored.
   */
  private async datesReading(client: DAVClient, collectionUrl: string, data: string): Promise<string> {
    const without = withoutRepeatedDates(data, resolveUsableTimezone(getDefaultTimezone()));
    if (!without) return data;
    const gate = await this.seriesPeopleGate(client, collectionUrl, data, 'delete').catch(() => undefined);
    return gate && 'isReceived' in gate ? without.data : data;
  }

  /** Why this server will not make `write` to the whole of this stored series, or undefined. */
  private async wholeSeriesFault(...args: Parameters<CalDAVCalendarClient['wholeSeriesGate']>): Promise<string | undefined> {
    const gate = await this.wholeSeriesGate(...args);
    return 'reason' in gate ? gate.reason : undefined;
  }

  /** `wholeSeriesFault`, with this account's addresses for a series that names an organizer. */
  private async wholeSeriesGate(client: DAVClient, collectionUrl: string, data: string, write: SeriesWrite, action?: string): Promise<PeopleGate> {
    const series = wholeSeries(await this.datesReading(client, collectionUrl, data));
    return 'reason' in series ? series : this.seriesPeopleGate(client, collectionUrl, data, write, action);
  }

  private nowMs(): number {
    return (this.config.now ?? Date.now)();
  }

  /** What a call asks of a series' guests, once `own` has come out of its gate; checks the new ones as on a single event. */
  private async seriesPeopleRequest(
    client: DAVClient, { calendar, object }: CalendarObjectMatch, eventId: string, own: Map<string, string> | undefined, notifyArg: boolean | undefined, participants?: UpdateEventFields['participants'],
  ): Promise<SeriesPeopleRequest> {
    const { username } = this.config;
    for (const p of participants ?? []) validateAttendeeEmail(p.email);
    let addresses = own;
    if (own === undefined && participants?.length) {
      addresses = await this.schedulingAddresses(client, calendar.url, 'update');
      validateOrganizerUsername(username);
      assertLoginIn(addresses, username);
    }
    return {
      own: addresses, isOrganised: own !== undefined, participants, notifyArg,
      organizer: { cn: `;CN=${quoteParamValue(resolveDisplayName(this.config.displayName, username))}`, login: username },
      unreadable: () => hiddenLayoutRefusal('update', calendarObjectTitle(object.data, eventId)),
    };
  }

  /**
   * Change one occurrence of a repeating event (#146): its own block is patched, or one is added,
   * and every block carries the same SEQUENCE afterwards, raised where the web app raises it. The
   * server's expansion around the occurrence, where it was and where it goes, is read before and
   * after, and `settleOccurrenceWrite` judges the write by the two.
   */
  private async updateOneOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, given: UpdateEventFields,
    parsed: Pick<AskedOfSeries, 'reminders' | 'rule' | 'endsRepeat' | 'notify'> & { replaceReminders: boolean | undefined },
    dryRun: boolean, brokenCollections: BrokenCollections,
  ): Promise<UpdateCalendarEventResult> {
    const obj = match.object;
    const previousICalendar = obj.data!;
    const title = calendarObjectTitle(previousICalendar, eventId);
    const configuredZone = resolveUsableTimezone(getDefaultTimezone());
    const gate = await this.seriesPeopleGate(client, match.calendar.url, previousICalendar, 'occurrence');
    if ('reason' in gate) throw occurrenceSeriesRefusal('update', title, gate.reason);
    if (gate.isReceived) return this.updateReceivedOccurrence(client, match, eventId, given, parsed, gate.own!, dryRun, brokenCollections);
    if (parsed.rule || parsed.endsRepeat) {
      throw new InvalidInputError('recurrenceRule cannot be passed with occurrence: a repeat rule belongs to the whole series, not to one occurrence. Nothing was changed.');
    }
    const { reminders } = parsed;
    const people = await this.seriesPeopleRequest(client, match, eventId, gate.own, parsed.notify, given.participants);
    const changes = [given.title, given.description, given.location, given.start, given.end, given.timeZone, given.transparency, given.participants, reminders];
    if (changes.every(value => value === undefined) && !given.clearFields?.length && !invitesSilent(people, extractVEventBlocks(previousICalendar))) {
      throw new InvalidInputError(`Nothing to change on that occurrence: pass title, description, location, start, end, participants, transparency, reminders or clearFields. ${NOTIFY_ALONE}`);
    }

    const proven = await this.proveOccurrence(client, match, given.occurrence, 'update', eventId, configuredZone, given.end !== undefined);
    const { resolved, editedAt, currentStart } = proven;
    // One not edited yet can have a length for its end, which no longer shows the zone the series' end has.
    const zoned = withItsDates(editedAt === undefined ? endingByClocks(proven.block, proven.master) : proven.block);
    const fields = withClocksKept(given, zoned);
    if (fields.start !== undefined || fields.end !== undefined) refuseUncovering('update', title, extractVEventBlocks(previousICalendar), proven, configuredZone);
    const isFloating = proven.series.frame === 'floating';
    if (!isFloating && asksFloating(fields.timeZone) && !hasNoZone(withItsDates(proven.block))) refuseFloatingBesideUnread(title, extractVEventBlocks(previousICalendar), configuredZone);
    if (isFloating) refuseZoneOnFloating(proven.block, fields);
    // The block of one not edited yet has the end the listing gave it.
    if (fields.start !== undefined && fields.end === undefined) refuseUnreadableLength(editedAt === undefined ? proven.master : proven.block, 'end');
    if (editedAt === undefined && !(fields.end !== undefined && unreadableSide(proven.master))) refuseMixedForms(proven.master, 'This event', 'Change the series first, passing both start and end with series: true');
    const patched = patchOccurrence(proven.block, fields, configuredZone);
    const { startSide, endSide, lineEnding } = patched;
    let { data: block } = patched;
    let reminderOutcome: ReminderOutcome | undefined;
    let reminderChanges: ReminderChanges | undefined;
    if (reminders !== undefined) {
      ({ data: block, outcome: reminderOutcome, changes: reminderChanges } =
        patchSeriesReminders(proven.block, block, reminders, parsed.replaceReminders ?? false, this.config.username, lineEnding));
      if (reminderOutcome) reminderOutcome.of = 'occurrence';
    }
    const stored = extractVEventBlocks(previousICalendar);
    const peopled = changeSeriesPeople(people, {
      of: 'occurrence', stored: [proven.block], others: stored.filter((_, at) => at !== editedAt),
      end: ([after]) => veventEnd(withItsDates(after), configuredZone, this.nowMs()),
    }, [proven.block], [block], 0, changesStart(proven.block, block));
    [block] = peopled.next;
    const eventUid = ownUid(obj) || eventId;
    const { username } = this.config;
    const isMainChange = raisesNumber(proven.block, block);
    const isNoChange = !isMainChange && quietState(proven.block, username) === quietState(block, username);
    const mail = isNoChange ? NO_MAIL : peopled.mail;
    const planned = {
      ...mail.plan,
      occurrence: {
        on: resolved.display,
        title: unescapeICalText(parseICalValue(proven.block, 'SUMMARY') ?? ''),
        ...movedTo(proven, configuredZone),
      },
    };
    if (isNoChange) {
      const stored = describeDateProperty(parseAllICalProperties(proven.block, 'DTSTART')[0]);
      const storedZone = stored.frame === 'utc' ? 'UTC' : stored.tzid;
      const readsOneSide = fields.timeZone !== undefined && (fields.start === undefined) !== (fields.end === undefined);
      const isKept = readsOneSide && storedZone !== undefined && !zoneNamesEqual(storedZone, validateCallerTimezone(fields.timeZone)!);
      const unchanged: NoChange = { of: 'occurrence', ...(isKept ? { keptZone: storedZone } : {}) };
      return dryRun ? { eventId: eventUid, plan: { ...planned, unchanged } }
        : { eventId: eventUid, unchanged, brokenCollections: asBrokenCollectionsField(brokenCollections) };
    }

    const raises = isFirstOccurrenceChange(stored) || (editedAt !== undefined && isMainChange);
    const now = raises ? icalNow() : undefined;
    const sequence = raisedSequence(stored)! - (raises ? 0 : 1);
    const numbered = (b: string) => numberedBlock(b, sequence, now, lineEnding);
    const occurrenceText = `occurrence "${echoCallerText(proven.named)}" of "${echoCallerText(title)}"`;
    const floating = putOnFloating(fields.timeZone, zoned, withItsDates(block), configuredZone);
    const sentenceText = () => `${occurrenceText[0].toUpperCase()}${occurrenceText.slice(1)}`;
    let data = editVEvents(previousICalendar, (b, at) => {
      if (at === editedAt) return numbered(block);
      return editedAt === undefined && at === stored.length - 1 ? `${numbered(b)}${lineEnding}${numbered(block)}` : numbered(b);
    });
    data = organisedBlocks(data, mail);
    if (mail.isOn) refuseContradictedZone(data, proven, 'update', title);
    if (startSide || endSide) data = inListedOrder(removeOrphanedVTimezones(regenerateVTimezones(data, lineEnding, 'as-forever')), configuredZone);

    const newStart = blockStart(block, true)!;
    const shownNewStart = displayStart(newStart, block, configuredZone);
    if (startSide) {
      const nameAt = (all: string[]) => (at: number) => parseAllICalProperties(all[at], 'RECURRENCE-ID')[0];
      const was = unlistedInAnyOrder(stored, configuredZone).map(nameAt(stored));
      const written = extractVEventBlocks(data);
      if (atLeftStarts(expansionOf(written, configuredZone)).map(nameAt(written)).some(name => !was.includes(name))) {
        throw new InvalidInputError(
          `${sentenceText()} cannot be moved to start at "${shownNewStart}": it and another edited occurrence would then have taken each other's starts, `
          + 'and the calendar server would not list both. Nothing was changed. Move the other one to another start first.',
        );
      }
    }

    const checked = [resolved.target, currentStart, newStart];
    const targetKey = occurrenceMapKey(resolved.target);
    const before = new Map(proven.shown);
    let sharesStart = false;
    if (startSide) {
      const there = await this.expandAtNewStart(client, match, newStart, shownNewStart, proven.series.start, configuredZone);
      if ('unusable' in there) throw unusableExpansion('update', title, proven.named, there.unusable);
      refuseUncovering('update', title, stored, { ...proven, leftovers: there.leftovers }, configuredZone, extractVEventBlocks(data), checked);
      // The server's expansion holds one occurrence at any instant; the rest must come from the record.
      const [others, atClock] = [there.shown, there.atClock].map(of => [...of].filter(([key]) => key !== targetKey));
      const sharing = others.filter(([, shown]) => startsTogether(expandedStart(shown, isFloating), newStart)).map(([key]) => key);
      const recovered = new Set(hiddenOccurrences(data, configuredZone).map(({ key }) => key));
      const onOneClock = sharesClock(block, shownNewStart, proven.series, stored, configuredZone);
      const told = [...others, ...atClock].filter(([key, shown]) => onOneClock(key, shown) ?? sharing.includes(key)).map(([key]) => key);
      sharesStart = told.length > 0;
      const seriesOwn = seriesOwnAt(newStart, there.leftovers, stored);
      // Where only the series' own is listed, it is the row a listing has for that one.
      const shownThen = new Set([...told, ...seriesOwn.filter(key => !there.leftovers.get(key))]);
      if ([...sharing, ...seriesOwn, targetKey].filter(key => !recovered.has(key)).length > 1) {
        const unread = unreadStart(extractVEventBlocks(data));
        const cause = unread === undefined ? 'the repeat rule is not one this server can work the other out from'
          : `the other cannot be worked out beside the edited occurrence of ${shownName(unread, configuredZone)}, whose start cannot be read`;
        throw new InvalidInputError(
          `${sentenceText()} cannot be moved to start at "${shownNewStart}": `
          + `${[...sharing, ...seriesOwn].some(key => shownThen.has(key)) ? 'another occurrence of the series starts then, the calendar server'
            : 'the calendar server would put it and another occurrence of the series at one moment, though they start at different times, and'} would show only one of them, and ${cause}. Nothing was changed.`,
        );
      }
      for (const [key, shown] of there.shown) before.set(key, shown);
    }
    if (dryRun) return { eventId: eventUid, plan: { ...planned, occurrence: { ...planned.occurrence, ...(sharesStart ? { sharesStart: true as const } : {}) }, ...toldSkippedStart(startSide?.formatted.line, configuredZone), ...(floating ? { putOnFloating: floating } : {}), ...(reminderChanges ? { reminders: reminderChanges } : {}) } };

    // Times this call did not write are expected where the server itself showed them.
    const contentOf = (shown: string) => occurrenceContent(shown, configuredZone, username, isFloating);
    const was = contentOf(before.get(targetKey)!);
    // A clock with no zone can be read in a stored block, whatever the series. Its zone is not needed for
    // an end: a write that gives times stores a length.
    const wanted = occurrenceContent(block, configuredZone, username, true);
    if (!startSide && !endSide) Object.assign(wanted, { start: was.start, endMs: was.endMs });
    // The reminders of one given dates in place of a clock are written over (`remindersHeld`).
    const leavesClock = isDayStoredAsClock(proven.block) && !isDayStoredAsClock(block);
    // So are reminders it did not change: an expansion need not say that a block follows the defaults.
    if (!reminderOutcome && !leavesClock && startsOnADate(block) === startsOnADate(proven.block)) wanted.reminders = was.reminders;
    // Where the rule cannot be stepped, one behind this one's old start is not known before it shows.
    const mayUncover = editedAt !== undefined && !steppableSeries(stored, configuredZone) ? occurrenceMapKey(currentStart) : undefined;
    const hides = [previousICalendar, data].some(record => hiddenOccurrences(record, configuredZone).length > 0);
    const isShown = !sameContent(was, wanted) && !changesUnseen(proven.block, block);
    const check = async (): Promise<OccurrenceCheck> => {
      const after = await this.expandAfter(client, match, occurrenceWindows(checked), proven.series.start, configuredZone, hides ? undefined : data);
      if ('unusable' in after) return after;
      // Only what the answer is judged by: `isUnchanged` compares it as it was given.
      const judged = new Map(after.shown);
      const shown = judged.get(targetKey);
      if (leavesClock && shown !== undefined && !hasICalProperty(shown, 'X-JMAP-USEDEFAULTALERTS')) {
        judged.set(targetKey, withLinesOf(shown, block, 'X-JMAP-USEDEFAULTALERTS'));
      }
      const mismatch = occurrenceMismatch(before, judged, targetKey, mayUncover, wanted, contentOf);
      if (!isShown && mismatch === undefined) {
        const held = (await this.readRecord(client, match)).held?.data;
        if (typeof held === 'string' && storesSeriesAs(held, data, username)) return { isUnchanged: false };
        if (textAsStored(held) === textAsStored(recordAsHeld(match))) return { mismatch: 'does not show the change on it', isUnchanged: true };
        return { unusable: 'what the calendar server now holds is neither the series as it was nor what was asked for' };
      }
      return heldAsEdited(after.record, resolved.target, block, username, { mismatch, isUnchanged: isSameListing(before, after.shown) });
    };
    const settled = await this.settleOccurrenceWrite(client, match, data, 'change', mail, check);
    const failed = (message: string) => new SeriesWriteError(message, wholeRecord(recordAsHeld(match)));
    if (settled.state === 'unchanged') throw failed(settled.message);
    if (settled.state === 'undone') throw failed(`Nothing was changed: ${occurrenceText} could not be changed as asked, because after the write the calendar server ${settled.mismatch}. The series ${settled.now}.`);
    const failure = settled.state === 'done' ? undefined
      : settled.state === 'not-undone' && settled.isMailed
        ? `Not as asked: ${occurrenceText} was written, but after the write the calendar server ${settled.mismatch}. ${LEFT_AS_WRITTEN}${mayHaveMailed(mail)}`
      : settled.state === 'not-undone'
        ? `Not as asked: ${occurrenceText} was written, but after the write the calendar server ${settled.mismatch}, and the series was not shown to be put back as it was; check it with list_calendar_events.`
        : settled.putError !== undefined
          ? `Not confirmed: the write that changes ${occurrenceText} gave an error (${settled.putError}), and ${settled.why}, so whether the change is stored is unknown; check it with list_calendar_events.${mayHaveMailed(mail)}`
          : `Not confirmed: the change to ${occurrenceText} was written, but ${settled.why}, so whether the series now reads as asked is unknown; check it with list_calendar_events.${mayHaveMailed(mail)}`;
    const unconfirmed = failure === undefined ? {} : { unconfirmed: { failure, previousICalendar: wholeRecord(recordAsHeld(match)) } };
    const scheduling = mail.outcome && { scheduling: failure === undefined ? mail.outcome : withoutReset(mail.outcome) };
    if (settled.state === 'not-undone') return { eventId: eventUid, ...scheduling, ...unconfirmed, brokenCollections: asBrokenCollectionsField(brokenCollections) };

    return {
      eventId: eventUid,
      start: startSide ? classifyWrittenLine(startSide.formatted.line, configuredZone) : undefined,
      ...(sharesStart ? { sharesStart: true as const } : {}),
      ...(floating ? { putOnFloating: floating } : {}),
      end: endSide ? classifyWrittenSide(endSide, configuredZone) : undefined,
      ...(reminderOutcome ? { reminders: reminderOutcome } : {}),
      ...scheduling,
      ...unconfirmed,
      brokenCollections: asBrokenCollectionsField(brokenCollections),
    };
  }

  /**
   * Write a record in which one occurrence is changed or deleted, and judge it by `check`, a reading
   * of the series: a write after which that differs from what was asked for is undone. A write that
   * gave an error, a refusal included, may have been stored all the same (see `judgeWrite`), so it is
   * judged by the same reading, and never undone. Nor is one that may have mailed the guests, since
   * putting the record back would mail them again.
   */
  private async settleOccurrenceWrite(
    client: DAVClient, match: CalendarObjectMatch, data: string, verb: 'change' | 'delete' | 'answer', mail: SeriesMail, check: () => Promise<OccurrenceCheck>,
    look = 'check it with list_calendar_events',
  ): Promise<SettledOccurrence> {
    const put = (calendarObject: DAVCalendarObject) =>
      davCall(() => client.updateCalendarObject({ calendarObject, headers: { ...seriesHeaders(mail), ...KEEP_DEFAULT_REMINDERS } }));
    let written: unknown;
    let putError: string | undefined;
    let isRefusal = false;
    try {
      written = await put({ ...match.object, data });
      assertDavOk(written, `${verb} one occurrence`);
    } catch (err) {
      const status = (written as { status?: number } | undefined)?.status;
      isRefusal = status !== undefined && status < 500;
      putError = (err as Error).message;
    }

    const seen = await check().catch(() => ({ unusable: 'the read that would confirm it failed' }));
    if ('unusable' in seen) return { state: 'unknown', putError, why: seen.unusable };
    const { mismatch } = seen;
    if (putError !== undefined && seen.isUnchanged) {
      if (isRefusal) return { state: 'unchanged', message: `${putError}. Nothing was ${verb === 'answer' ? 'answered' : `${verb}d`}: the series read as unchanged just afterwards.` };
      // A gateway can give up on a write the server goes on to store.
      return { state: 'unchanged', message: `${putError}. The series read as unchanged just afterwards, but the write may still land: ${look} before trying again.${mayHaveMailed(mail)}` };
    }
    if (mismatch === undefined) return { state: 'done' };
    if (putError !== undefined) return { state: 'unknown', putError, why: `after it the calendar server ${mismatch}` };
    if (mail.isOn) return { state: 'not-undone', mismatch, isMailed: true };
    const now = await this.restoreRecord(client, match, put, { before: recordAsHeld(match), written: data }, written);
    return now === undefined ? { state: 'not-undone', mismatch } : { state: 'undone', mismatch, now };
  }

  /** Change this account's own copy of one occurrence of an invitation (#146), which mails no one and moves no stamp: a new block has the series'. */
  private async updateReceivedOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, fields: UpdateEventFields, asked: Pick<AskedOfSeries, 'reminders'> & { replaceReminders: boolean | undefined },
    own: Map<string, string>, dryRun: boolean, brokenCollections: BrokenCollections,
  ): Promise<UpdateCalendarEventResult> {
    const stored = match.object.data!;
    const title = calendarObjectTitle(stored, eventId);
    if (!changesOwnCopyOfPart(fields)) throw notYoursToChange(`"${echoCallerText(title)}"`);
    const configuredZone = resolveUsableTimezone(getDefaultTimezone());
    const { username } = this.config;
    const isOwn = (key: string) => own.has(key);
    const proven = await this.proveOccurrence(client, match, fields.occurrence, 'update', eventId, configuredZone);
    const { data: patched, lineEnding } = patchOccurrence(proven.block, fields, configuredZone);
    const withReminders = asked.reminders && patchBlockReminders(proven.block, patched, asked.reminders, asked.replaceReminders ?? false, username, lineEnding);
    const outcome = withReminders?.outcome;
    if (outcome) outcome.of = 'occurrence';
    const block = withReminders?.data ?? patched;
    const ids = { eventId: ownUid(match.object) || eventId };
    const isNoChange = quietState(proven.block, username) === quietState(block, username);
    const end = veventEnd(withItsDates(block), configuredZone, this.nowMs());
    const mail: SeriesMail = { isOn: false, outcome: OWN_COPY_OUTCOME, isReceived: true, plan: receivedPlan([block], isOwn, OWN_COPY_OUTCOME, end) };
    if (dryRun) {
      return { ...ids, plan: {
        ...mail.plan, ...(isNoChange ? { unchanged: { of: 'occurrence' as const } } : {}), ...(withReminders?.changes ? { reminders: withReminders.changes } : {}),
        occurrence: { on: proven.resolved.display, title: calendarTitleOf(block), ...movedTo(proven, configuredZone) },
      } };
    }
    if (isNoChange) return { ...ids, unchanged: { of: 'occurrence' }, brokenCollections: asBrokenCollectionsField(brokenCollections) };

    const failure = await this.settleReceivedOccurrence(client, match, title, proven, block, withBlock(stored, proven, block), mail, isOwn, 'update', configuredZone);
    return {
      ...ids,
      ...(outcome && failure === undefined ? { reminders: outcome } : {}),
      scheduling: OWN_COPY_OUTCOME,
      ...(failure === undefined ? {} : { unconfirmed: { failure, previousICalendar: wholeRecord(recordAsHeld(match)) } }),
      brokenCollections: asBrokenCollectionsField(brokenCollections),
    };
  }

  /** Change this account's own copy of every occurrence of an invitation (#146), which mails no one. */
  private async updateReceivedSeries(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, fields: UpdateEventFields, asked: Pick<WholeSeriesRequest, 'reminders' | 'replaceReminders'>,
    own: Map<string, string>, dryRun: boolean, brokenCollections: BrokenCollections,
  ): Promise<UpdateCalendarEventResult> {
    const obj = match.object;
    const before = obj.data!;
    const title = calendarObjectTitle(before, eventId);
    if (!changesOwnCopyOfPart(fields)) throw notYoursToChange(`"${echoCallerText(title)}"`);
    const configuredZone = resolveUsableTimezone(getDefaultTimezone());
    const { username } = this.config;
    const isOwn = (key: string) => own.has(key);
    const stored = extractVEventBlocks(before);
    const { next, outcome, changes } = changeOwnCopy(stored, fields, asked, username, configuredZone);
    const isNoChange = stored.every((block, i) => quietState(block, username) === quietState(next[i], username));
    const ids = { eventId: ownUid(obj) || eventId };
    const mail: SeriesMail = { isOn: false, outcome: OWN_COPY_OUTCOME, isReceived: true, plan: receivedPlan(stored, isOwn, OWN_COPY_OUTCOME, invitationOver(before, await this.datesReading(client, match.calendar.url, before), configuredZone, this.nowMs())) };
    if (dryRun) {
      const start = shownStart(stored.find(block => !hasRecurrenceId(block))!, configuredZone);
      return { ...ids, plan: { ...mail.plan, ...(isNoChange ? { unchanged: { of: 'series' as const } } : {}), series: { firstStart: { before: start, after: start } }, ...(changes ? { reminders: changes } : {}) } };
    }
    if (isNoChange) return { ...ids, unchanged: { of: 'series' }, brokenCollections: asBrokenCollectionsField(brokenCollections) };
    const data = editVEvents(before, (block, i) => (next[i] === stored[i] ? block : next[i]));
    const failure = await this.settleReceivedSeries(client, match, title, data, mail, isOwn, 'update');
    return {
      ...ids,
      ...(outcome && failure === undefined ? { reminders: outcome } : {}),
      scheduling: OWN_COPY_OUTCOME,
      ...(failure === undefined ? {} : { unconfirmed: { failure, previousICalendar: wholeRecord(recordAsHeld(match)) } }),
      brokenCollections: asBrokenCollectionsField(brokenCollections),
    };
  }

  /**
   * Delete one occurrence of an invitation as the web app does (#146): it is stored as declined, in
   * a block of its own with no reminder, and nothing is excluded (measured,
   * docs/fastmail-action-availability.md, "A repeating invitation").
   */
  private async declineOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, occurrence: unknown, notify: boolean | undefined, own: Map<string, string>, dryRun: boolean, brokenCollections: BrokenCollections,
  ): Promise<DeleteCalendarEventResult> {
    const obj = match.object;
    const stored = obj.data!;
    const title = calendarObjectTitle(stored, eventId);
    const configuredZone = resolveUsableTimezone(getDefaultTimezone());
    const isOwn = (key: string) => own.has(key);
    const proven = await this.proveOccurrence(client, match, occurrence, 'delete', eventId, configuredZone);
    const { resolved, editedAt, master } = proven;
    const was = editedAt === undefined ? occurrenceBlock(master, resolved, proven.shown.get(occurrenceMapKey(resolved.target))!, configuredZone) : proven.block;
    if (answersOn(was, isOwn).size === 0) throw occurrenceSeriesRefusal('delete', title, 'this account is not among the attendees of that occurrence, so there is no answer to decline it with');
    const block = withoutReminders(answeredBlock(was, isOwn, 'DECLINED', icalNow()).data);
    if (editedAt !== undefined && block === was) {
      throw new InvalidInputError(
        `occurrence "${echoCallerText(proven.named)}" of "${echoCallerText(title)}" is already declined, which is how one occurrence of an invitation is deleted. Nothing was deleted. It stays listed by list_calendar_events.`,
      );
    }
    const end = veventEnd(withItsDates(was), configuredZone, this.nowMs());
    const mail = receivedDeleteMail('occurrence', [was], master, isOwn, notify, end, () => end.ended);
    const data = withBlock(stored, proven, block);
    if (mail.isOn) refuseContradictedZone(data, proven, 'delete', title, 'its organizer');
    const ids = { eventId: ownUid(obj) || eventId, url: obj.url };
    if (dryRun) {
      return { ...ids, plan: { ...mail.plan, occurrence: { on: resolved.display, title: calendarTitleOf(was), ...movedTo(proven, configuredZone), isDeclined: true } } };
    }
    const failure = await this.settleReceivedOccurrence(client, match, title, { ...proven, block: was }, block, data, mail, isOwn, 'delete', configuredZone);
    return {
      ...ids,
      scheduling: mail.outcome,
      occurrence: { excluded: resolved.display, written: resolved.written, isDeclined: true, previousICalendar: wholeRecord(recordAsHeld(match)), ...(failure === undefined ? {} : { failure }) },
      brokenCollections: asBrokenCollectionsField(brokenCollections),
    };
  }

  /** Refuse an answer that does not say which part of a repeating invitation it is for. */
  private async refuseUnscopedAnswer(client: DAVClient, match: CalendarObjectMatch, title: string): Promise<never> {
    const data = match.object.data!;
    const assessed = assessOccurrenceSeries(await this.datesReading(client, match.calendar.url, data));
    const fault = async (gate: Promise<PeopleGate>) => { const found = await gate.catch(() => ({})); return 'reason' in found ? found.reason as string : undefined; };
    throw recurringSeriesRefusal('respond', title, {
      occurrence: 'reason' in assessed ? assessed.reason : await fault(this.seriesPeopleGate(client, match.calendar.url, data, 'occurrence', 'answer')),
      series: await fault(this.wholeSeriesGate(client, match.calendar.url, data, 'series', 'answer')),
    });
  }

  /**
   * Answer one occurrence of an invitation, or all of it, as the web app does (#146; measured,
   * docs/fastmail-action-availability.md, "A repeating invitation"): an answer to all leaves an
   * occurrence answered by itself as it was, and either stamps every block and raises no number.
   */
  private async answerSeries(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, title: string, partstat: string, of: 'series' | { occurrence: unknown }, own: Map<string, string>, dryRun: boolean,
  ): Promise<Omit<RespondToCalendarEventResult, 'brokenCollections'>> {
    const stored = match.object.data!;
    const { url } = match.calendar;
    const configuredZone = resolveUsableTimezone(getDefaultTimezone());
    const isOwn = (key: string) => own.has(key);
    const reading = await this.datesReading(client, url, stored);
    const assessed = of === 'series' ? wholeSeries(reading) : assessOccurrenceSeries(reading);
    const gate = 'reason' in assessed ? assessed : await this.seriesPeopleGate(client, url, stored, of === 'series' ? 'series' : 'occurrence', 'answer');
    if ('reason' in gate) throw (of === 'series' ? wholeSeriesRefusal : occurrenceSeriesRefusal)('respond', title, gate.reason);
    const refuse = (why: string, what = '') => new InvalidInputError(`${what}"${echoCallerText(title)}" ${why} Nothing was changed.`);
    const blocks = extractVEventBlocks(stored);
    const master = blocks.find(block => !hasRecurrenceId(block))!;
    if (isCancelled(master)) throw refuse(CANCELLED_UNANSWERED);
    const now = icalNow();
    const answer = (block: string) => answeredBlock(block, isOwn, partstat, now);
    const outcome: SchedulingOutcome = { notify: true, source: 'caller', role: 'received' };
    const mailOf = (reached: string[], end: ScopeEnd): SeriesMail => ({ isOn: true, outcome, isReceived: true, plan: receivedPlan(reached, isOwn, outcome, end) });
    const result = (failure: string | undefined, answered: string[], keptAnswers = 0) => ({
      ...(failure === undefined ? { answered } : { unconfirmed: { failure, previousICalendar: wholeRecord(recordAsHeld(match)) } }), ...(keptAnswers > 0 ? { keptAnswers } : {}),
    });

    if (of !== 'series') {
      const proven = await this.proveOccurrence(client, match, of.occurrence, 'respond', eventId, configuredZone);
      const what = `occurrence "${echoCallerText(proven.named)}" of `;
      if (answersOn(proven.block, isOwn).size === 0) throw refuse('does not list this account among its attendees, so there is nothing to answer.', what);
      if (isCancelled(proven.block)) throw refuse(CANCELLED_UNANSWERED, what);
      const end = veventEnd(withItsDates(proven.block), configuredZone, this.nowMs());
      if (end.ended) throw refuse(ENDED_UNANSWERED, what);
      const { data: block, answered } = answer(proven.block);
      const mail = mailOf([proven.block], end);
      const data = withBlock(stored, proven, stamped(block, now), other => stamped(other, now));
      if (answered.length > 0) refuseContradictedZone(data, proven, 'respond', title, 'its organizer');
      if (dryRun) {
        return { plan: { ...mail.plan, ...(answered.length === 0 ? { unchanged: { of: 'occurrence' as const } } : {}), occurrence: { on: proven.resolved.display, title: calendarTitleOf(proven.block), ...movedTo(proven, configuredZone) } } };
      }
      if (answered.length === 0) return { unchanged: true };
      return result(await this.settleReceivedOccurrence(client, match, title, proven, block, data, mail, isOwn, 'respond', configuredZone), answered);
    }

    const series = answersOn(master, isOwn);
    if (series.size === 0) {
      throw refuse('lists this account among the attendees of some of its occurrences only, so it has no answer for all of them. Answer those with occurrence.');
    }
    const end = invitationOver(stored, reading, configuredZone, this.nowMs());
    if (end.ended) throw refuse(ENDED_UNANSWERED);
    const isAnsweredAlone = (block: string) => [...answersOn(block, isOwn)].some(([address, is]) => is !== 'needs-action' && is !== series.get(address));
    const answered = new Set<string>();
    let keptAnswers = 0;
    const next = blocks.map((block) => {
      if (block !== master && isCancelled(block)) return block;
      if (block !== master && isAnsweredAlone(block)) {
        if ([...answersOn(block, isOwn).values()].some(is => is !== asciiLower(partstat))) keptAnswers++;
        return block;
      }
      const given = answer(block);
      given.answered.forEach(address => answered.add(address));
      return given.data;
    });
    const mail = mailOf(blocks, end);
    if (dryRun) {
      const start = shownStart(master, configuredZone);
      return { plan: { ...mail.plan, ...(answered.size === 0 ? { unchanged: { of: 'series' as const } } : {}), ...(keptAnswers > 0 ? { keptAnswers } : {}), series: { firstStart: { before: start, after: start } } } };
    }
    if (answered.size === 0) return { unchanged: true, ...(keptAnswers > 0 ? { keptAnswers } : {}) };
    const data = editVEvents(stored, (_, i) => stamped(next[i], now));
    return result(await this.settleReceivedSeries(client, match, title, data, mail, isOwn, 'answer'), [...answered], keptAnswers);
  }

  /** `settleSeriesWrite` for a write that changes every occurrence of an invitation. */
  private settleReceivedSeries(client: DAVClient, match: CalendarObjectMatch, title: string, data: string, mail: SeriesMail, isOwn: IsOwn, verb: 'update' | 'answer'): Promise<string | undefined> {
    const { object } = match;
    return this.settleSeriesWrite(client, match, title, data,
      () => client.updateCalendarObject({ calendarObject: { ...object, data }, headers: { ...seriesHeaders(mail), ...KEEP_DEFAULT_REMINDERS } }), mail,
      { verb, reach: 'every occurrence', holds: holdsInvitation(isOwn), look: 'check it with get_calendar_event' });
  }

  /**
   * Write one occurrence of an invitation, whose block goes from `proven.block` to `block`, and
   * judge it by both the stored record and the expansion. The record can hold an answer that the
   * server puts on another occurrence, where the stored zone definition is not the one read here,
   * so the expansion must show the answer on this one and newly on no other. Undefined when it is as asked, else the sentence that
   * leads the result; throws where nothing was changed.
   */
  private async settleReceivedOccurrence(
    client: DAVClient, match: CalendarObjectMatch, title: string, proven: ProvenOccurrence, block: string, data: string, mail: SeriesMail, isOwn: IsOwn, action: EventWriteAction, configuredZone: string,
  ): Promise<string | undefined> {
    const { username } = this.config;
    const isFloating = proven.series.frame === 'floating';
    const contentOf = (shown: string) => occurrenceContent(shown, configuredZone, username, isFloating);
    const targetKey = occurrenceMapKey(proven.resolved.target);
    const [was, given, asked] = [proven.shown.get(targetKey)!, proven.block, block].map(contentOf);
    // Only what this call changed: an expansion need not say the rest as the record does.
    const wanted = { ...was, transparency: asked.transparency, ...(asked.reminders === given.reminders ? {} : { reminders: asked.reminders }) };
    const words = {
      delete: { done: 'declined', does: 'declines', lead: 'Not declined', missing: 'does not hold it as declined', unlisted: 'does not list it as declined', elsewhere: 'lists another occurrence as declined too' },
      update: { done: 'changed', does: 'changes', lead: 'Not as asked', missing: 'does not hold the change', unlisted: '', elsewhere: '' },
      respond: { done: 'answered', does: 'answers', lead: 'Not as asked', missing: 'does not hold the answer', unlisted: 'does not list that answer on it', elsewhere: 'lists that answer on another occurrence too' },
    }[action];
    const check = async (): Promise<OccurrenceCheck> => {
      const held = (await this.readRecord(client, match)).held?.data;
      if (typeof held !== 'string') return { unusable: 'the read that would show it did not return the event' };
      const isUnchanged = textAsStored(held) === textAsStored(recordAsHeld(match));
      const isHeld = holdsInvitation(isOwn)(held, data, username);
      if (!isHeld && isUnchanged) return { mismatch: words.missing, isUnchanged };
      const listing = this.expandAround(client, match, [proven.resolved.target, proven.currentStart], proven.series.start, configuredZone, held, targetKey);
      if (!isHeld) {
        // The record has shown the mismatch, so a listing that cannot be read does not hide it.
        const isAsBefore = await listing.then(after => 'shown' in after && isSameListing(proven.shown, after.shown), () => false);
        return { mismatch: words.missing, isUnchanged: isAsBefore };
      }
      const after = await listing;
      if ('unusable' in after) return after;
      return { mismatch: (action === 'update' ? undefined : answerMismatch(after.shown)) ?? occurrenceMismatch(proven.shown, after.shown, targetKey, undefined, wanted, contentOf), isUnchanged };
    };
    const answerOf = (shown: string | undefined) => shown && comparisonState([...answersOn(shown, isOwn)].map(comparisonState).sort());
    const answerMismatch = (shown: Map<string, string>) => {
      const given = answerOf(block);
      if (answerOf(shown.get(targetKey)) !== given) return words.unlisted;
      return [...shown].some(([key, other]) => key !== targetKey && answerOf(other) === given && answerOf(proven.shown.get(key)) !== given) ? words.elsewhere : undefined;
    };
    const settled = await this.settleOccurrenceWrite(client, match, data, ({ delete: 'delete', update: 'change', respond: 'answer' } as const)[action], mail, check, CHECK_OCCURRENCE);
    const text = `occurrence "${echoCallerText(proven.named)}" of "${echoCallerText(title)}"`;
    const failed = (message: string) => new SeriesWriteError(message, wholeRecord(recordAsHeld(match)));
    switch (settled.state) {
      case 'done': return undefined;
      case 'unchanged': throw failed(settled.message);
      case 'undone': throw failed(`Nothing was changed: ${text} could not be ${words.done}, because after the write the calendar server ${settled.mismatch}. The series ${settled.now}.`);
      case 'not-undone': return `${settled.mismatch === words.missing ? words.lead : 'Not as asked'}: after the write that ${words.does} ${text} the calendar server ${settled.mismatch}`
        + (settled.isMailed ? `. ${LEFT_AS_ANSWERED}${mayHaveMailed(mail)}` : `, and the series was not shown to be put back as it was; ${CHECK_OCCURRENCE}.`);
      case 'unknown': return `Not confirmed: the write that ${words.does} ${text} ${settled.putError === undefined ? 'was sent' : `gave an error (${settled.putError})`}, `
        + `and ${settled.why}, so whether it was done is unknown; ${CHECK_OCCURRENCE}.${mayHaveMailed(mail)}`;
    }
  }

  /**
   * The record's own url read again. `gone` only when a read that succeeded says so of this
   * record, or holds no record at all; tsdav raises one error for that and for a read that itself
   * got a 404, so the answer is looked at again. Neither is set when the answer does not say.
   */
  private async readRecord(client: DAVClient, { calendar, object }: Pick<CalendarObjectMatch, 'calendar' | 'object'>): Promise<{ held?: DAVCalendarObject; gone?: true }> {
    const isWanted = (url: unknown) => isSameRecord(object.url, url, calendar.url);
    let answer: DAVResponse[] | undefined;
    try {
      const objects = await readCalendarObjects(client, calendar, { objectUrls: [object.url] }, (entries) => { answer = entries; });
      const held = objects.find(o => isWanted(o.url));
      return held ? { held } : answer && objects.length === 0 ? { gone: true } : {};
    } catch (err) {
      if (!answer || !isAddressedResourceMissing(err)) throw err;
      if (answer.some(entry => isWanted(entry.href) && (entry.status === 404 || entry.status === 410))) return { gone: true };
      throw err;
    }
  }

  /**
   * Send a write of a whole record and judge it by what the server then stores: an error or a lost
   * answer can hide a write that landed, and a success one that did not. `before` is the record as
   * it was, undefined for a create, and `written` the one sent, undefined for a delete.
   * `readsRefusal` is for a write whose refusal would have another record taken away: a request sent
   * twice on its way can be stored the first time and refused the second. `trustsSuccess` reads
   * nothing back after a success. `noun` is what the record is called, `op` the verb of an error, and `holds` says whether a
   * record read back is the one written.
   */
  private async judgeWrite(
    client: DAVClient, match: Pick<CalendarObjectMatch, 'calendar' | 'object'>, before: string | undefined, written: string | undefined, send: () => Promise<unknown>,
    { readsRefusal = false, trustsSuccess = false, noun = 'series', holds = storesSeriesAs, op }: { readsRefusal?: boolean; trustsSuccess?: boolean; noun?: 'series' | 'event'; holds?: typeof storesSeriesAs; op?: string } = {},
  ): Promise<JudgedWrite> {
    let answer: unknown;
    let sendError: Error | undefined;
    let refusal: string | undefined;
    try {
      answer = await davCall(send);
      assertDavOk(answer, `${op ?? (before === undefined ? 'create' : written === undefined ? 'delete' : 'update')} calendar event`);
    } catch (err) {
      const status = (answer as { status?: number } | undefined)?.status;
      if (status && status < 500) refusal = (err as Error).message;
      if (refusal !== undefined && !readsRefusal) return { state: 'refused', message: refusal };
      sendError = err as Error;
    }
    if (trustsSuccess && !sendError) return { state: 'done' };

    const asItWas: JudgedWrite = refusal === undefined ? { state: 'unchanged', sendError } : { state: 'refused', message: refusal };
    try {
      const read = await this.readRecord(client, match);
      const { held } = read;
      const told = held?.data;
      if (read.gone) {
        if (written === undefined) return { state: 'done' };
        return before === undefined ? asItWas : { state: 'unknown', sendError, why: 'the calendar server no longer holds the event' };
      }
      if (typeof told !== 'string') return { state: 'unknown', sendError, why: 'the read that would show it did not return the event' };
      if (written !== undefined && holds(told, written, this.config.username)) return { state: 'done', held };
      if (before !== undefined && recordText(told) === recordText(before)) return asItWas;
      if (written === undefined) return { ...asItWas, isChanged: true };
      return { state: 'unknown', sendError, held, why: `what the calendar server now holds is ${before === undefined ? 'not' : `neither the ${noun} as it was nor`} what was asked for` };
    } catch {
      return { state: 'unknown', sendError, why: 'the read that would show it failed' };
    }
  }

  /**
   * Send a write of one event that is a create or can send mail: a failure is read back, since it
   * may hide a write that was done, and one that a read shows done is no failure. `warning` ends
   * the error where the write may yet have been done.
   */
  private async sendEventWrite(
    client: DAVClient, match: Pick<CalendarObjectMatch, 'calendar' | 'object'>, before: string | undefined, written: string | undefined, send: () => Promise<unknown>, warning: string,
  ): Promise<void> {
    const judged = await this.judgeWrite(client, match, before, written, send, { readsRefusal: true, trustsSuccess: true, noun: 'event' });
    if (judged.state === 'done') return;
    if (judged.state === 'refused') throw new Error(judged.isChanged ? `${judged.message}. ${changedNotDeleted('event')}` : judged.message);
    const { message } = judged.sendError!;
    const failure = `${judged.state === 'unchanged'
      ? `${message}. The event ${before === undefined ? 'read as not stored just afterwards' : readAs(judged.isChanged)}, but the ${written === undefined ? 'delete' : 'write'} may still land`
      : `${message}, and ${judged.why}, so whether the event is ${written === undefined ? 'deleted' : 'stored as asked'} is unknown`}. ${warning}`;
    throw before === undefined ? new Error(failure) : new SeriesWriteError(failure, wholeRecord(before));
  }

  /**
   * `judgeWrite` for a write that is the whole of a call: undefined when it was done; the sentence
   * that leads the result when that cannot be told; a `SeriesWriteError` when it was not. `reach` is
   * what of the series the call was for. A refusal of a write that could mail is read too, for the
   * reason `judgeWrite` gives.
   */
  private async settleSeriesWrite(
    client: DAVClient, match: CalendarObjectMatch, title: string, written: string | undefined, send: () => Promise<unknown>, mail: SeriesMail,
    { verb, reach, holds, look = 'check it with list_calendar_events' }: { verb: 'update' | 'delete' | 'answer'; reach: string; holds?: typeof storesSeriesAs; look?: string } = { verb: written === undefined ? 'delete' : 'update', reach: 'every occurrence' },
  ): Promise<string | undefined> {
    const before = recordAsHeld(match);
    const judged = await this.judgeWrite(client, match, before, written, send, { readsRefusal: mail.isOn, holds, op: verb });
    const failed = (message: string) => new SeriesWriteError(message, wholeRecord(before));
    if (judged.state === 'done') return undefined;
    if (judged.state === 'refused') throw failed(judged.isChanged ? `${judged.message}. ${changedNotDeleted('series')}` : judged.message);
    const { sendError } = judged;
    if (judged.state === 'unchanged') {
      throw failed((sendError
        ? `${sendError.message}. The series ${readAs(judged.isChanged)}, but the write`
        : `The calendar server ${verb === 'answer' ? 'took' : 'answered'} the ${verb} as a success, but "${echoCallerText(title)}" ${readAs(judged.isChanged)}. The write`)
        + ` may still land: ${look} before trying again.${mayHaveMailed(mail)}`);
    }
    return `Not confirmed: the ${verb} ${verb === 'answer' ? 'to' : 'of'} ${reach} of "${echoCallerText(title)}" ${sendError ? `gave an error (${sendError.message})` : 'was sent'}, `
      + `and ${judged.why}, so whether it was done is unknown; ${look}.${mayHaveMailed(mail)}`;
  }

  /**
   * Put a record back as it was before this call's write, only while it is still what that write
   * stored, and say how it stands then; undefined unless a read then shows the earlier text. The
   * write's own etag proves that it is still what was stored. The server leaves it out for some
   * records (derived from the Cyrus source: one that follows the calendar's default reminders is
   * one), and any etag read later could be another client's, so without it the record and its etag
   * are read together and the text must be the one sent.
   */
  private async restoreRecord(
    client: DAVClient, match: CalendarObjectMatch, put: (obj: DAVCalendarObject) => Promise<unknown>,
    record: { before: string; written: string }, answer: unknown,
  ): Promise<string | undefined> {
    const { object } = match;
    const text = textAsStored;
    const readRecord = async () => (await davCall(() => this.readRecord(client, match))).held;
    try {
      let etag = (answer as { headers?: { get?: (name: string) => string | null } })?.headers?.get?.('etag');
      if (!etag) {
        const held = await readRecord();
        if (text(held?.data) === text(record.before)) return 'is stored as it was';
        if (text(held?.data) !== text(record.written)) return undefined;
        etag = held?.etag;
      }
      if (!etag) return undefined;
      await put({ ...object, data: record.before, etag }).catch(() => undefined);
      return text((await readRecord())?.data) === text(record.before) ? 'was put back as it was' : undefined;
    } catch {
      return undefined;
    }
  }

  /**
   * Answer an invitation (#198): set PARTSTAT on this account's own ATTENDEE lines and PUT the
   * resource back otherwise as stored, which makes Fastmail's calendar server mail the organiser
   * an iTIP REPLY (measured, docs/fastmail-action-availability.md). An attendee may change only
   * its own PARTSTAT, so nothing else is touched: no SEQUENCE, DTSTAMP or LAST-MODIFIED. A repeating
   * one is answered by the part `options` names (`answerSeries`).
   *
   * An answer always sends mail (JG's ruling), so every case in which the server would mail
   * nobody is refused (derived from upstream Cyrus): an address outside the scheduling address
   * set, no usable ORGANIZER, a SCHEDULE-AGENT other than SERVER on our line or the ORGANIZER,
   * and a cancelled event. An event that has ended, or cannot be placed in time, is refused too,
   * by JG's ruling; that is stricter than Cyrus, which by default replies until 7 days after the end.
   */
  async respondToCalendarEvent(
    eventId: string, response: unknown, options: { occurrence?: unknown; series?: unknown } & DryRunOptions = {},
  ): Promise<RespondToCalendarEventResult> {
    const partstat = respondPartstat(response);
    const scope = writeScope('respond', options);
    const client = await this.getClient();
    const lookup = options.found ?? await this.findCalendarObjectByUID(eventId);
    // First: it is what guarantees the PUT carries If-Match, since tsdav drops a falsy etag.
    refuseUnreadableMatches(eventId, 'respond', lookup);
    const { matches, addressed, collision, brokenCollections } = lookup;
    const match = matches[0];
    const obj = match?.object;
    if (!obj) {
      throw eventNotFoundError(eventId, brokenCollections);
    }
    const copies = matchesToCopies(matches);
    if (!addressed && copies.length > 1) {
      throw ambiguousEventIdError(eventId, 'respond', copies, brokenCollections);
    }
    if (collision) {
      throw addressCollisionError(eventId, 'respond', copies, collision.addressedUid, brokenCollections);
    }
    // UNREACHABLE DEFENCE, as on update.
    if (!obj.data || extractVEventBlocks(obj.data).length === 0) {
      throw new Error('Cannot answer event: no iCal data found');
    }
    const title = calendarObjectTitle(obj.data, eventId);
    if (!walkICalComponents(obj.data)) {
      throw hiddenLayoutRefusal('respond', title);
    }
    const isSeries = isRecurringSeriesResource(obj.data);
    if (scope === 'series' && !isSeries) throw notASeries('respond', title);
    if (scope !== undefined && !isSeries) {
      throw new InvalidInputError(
        `${scope} was passed, but "${echoCallerText(title)}" is not a repeating event, so it has no occurrences to answer. Nothing was answered. To answer this event, call again without ${scope}.`,
      );
    }

    const addresses = await this.schedulingAddresses(client, match.calendar.url);
    const isOwn = (address: string) => addresses.has(address);
    const name = `"${echoCallerText(title)}"`;
    const refuse = (why: string) => new InvalidInputError(`${name} ${why} Nothing was changed.`);
    const organizers = veventProperties(obj.data, 'ORGANIZER').map((property) => {
      const split = splitPropertyLine(property.text);
      const address = split && organizerAddress(split.value);
      return { params: split?.head.slice(1) ?? [], key: address === undefined ? undefined : asciiLower(address) };
    });
    // The first ORGANIZER is the one Cyrus reads; an own address on any of them is refused below.
    if (organizers[0]?.key === undefined) {
      throw refuse('has no organizer, so it is not an invitation and there is nobody to send an answer to.');
    }
    if (organizers.some(o => o.key !== undefined && isOwn(o.key))) {
      throw refuse('is your own event: its organizer is one of this account\'s addresses, so there is no invitation to answer.');
    }
    const own = ownAttendeeLines(obj.data, isOwn);
    if (own.length === 0) {
      throw new InvalidInputError(
        `This account is not invited on this copy of ${name}: none of its attendees is one of this account's calendar addresses, `
        + 'so there is nothing to answer. Nothing was changed.',
      );
    }
    for (const line of own) {
      const agent = nonServerAgent(line.head.slice(1));
      if (agent !== undefined) {
        throw refuse(`lists you with a scheduling agent of "${echoCallerText(agent)}", which tells the calendar server to leave your replies `
          + 'to another client, so an answer written here would email nobody.');
      }
    }
    for (const organizer of organizers) {
      const agent = nonServerAgent(organizer.params);
      if (agent !== undefined) {
        throw refuse(`has an organizer with a scheduling agent of "${echoCallerText(agent)}", which tells the calendar server to leave replies `
          + 'to the organizer to another client, so an answer written here would email nobody.');
      }
    }
    if (isSeries) {
      const { answered, ...answer } = scope === undefined ? await this.refuseUnscopedAnswer(client, match, title)
        : await this.answerSeries(client, match, eventId, title, partstat, scope === 'occurrence' ? { occurrence: options.occurrence } : 'series', addresses, options.dryRun ?? false);
      return { ...(answered && { answered: answered.map(address => addresses.get(address)!) }), ...answer, brokenCollections: asBrokenCollectionsField(brokenCollections) };
    }
    if (veventProperties(obj.data, 'STATUS').some(p => asciiLower((splitPropertyLine(p.text)?.value ?? '').trim()) === 'cancelled')) {
      throw refuse(CANCELLED_UNANSWERED);
    }
    const configuredZone = resolveUsableTimezone(getDefaultTimezone());
    const endMs = eventEndMs(parseCalendarObject(obj, { configuredZone }), configuredZone);
    if (endMs === undefined) {
      throw refuse('cannot be placed in time: its start or its end cannot be read, so this server cannot tell whether it has ended.');
    }
    if (endMs <= Date.now()) {
      throw refuse(ENDED_UNANSWERED);
    }

    const { data, answered } = setAttendeePartstat(obj.data, isOwn, partstat);
    if (answered.length === 0) {
      return { unchanged: true, brokenCollections: asBrokenCollectionsField(brokenCollections) };
    }
    const resp = await davCall(() => client.updateCalendarObject({ calendarObject: { ...obj, data } }));
    assertDavOk(resp, 'answer calendar event');
    return {
      answered: answered.map(address => addresses.get(address)!),
      brokenCollections: asBrokenCollectionsField(brokenCollections),
    };
  }

  /**
   * This account's scheduling addresses, keyed by `calendarAddressKey`: the event collection's
   * own calendar-user-address-set when it carries one, the principal's otherwise, which is the
   * order upstream Cyrus takes them in. Cyrus schedules only for this set when it is non-empty
   * (derived from upstream Cyrus, calsched_support.c), so the login name is never added: an
   * answer under an address outside the set would write a status and mail nobody. Fails closed.
   */
  private async schedulingAddresses(client: DAVClient, collectionUrl: string, action = 'answer'): Promise<Map<string, string>> {
    const loginTest = 'so it cannot tell whether the CalDAV login is one of them. Nothing was changed.';
    const unreadable = () => new Error(action === 'create'
      ? `Cannot create: this server could not read this account's calendar addresses, ${loginTest} Retry the call.`
      : `Cannot ${action}: this server could not read this account's calendar addresses (the CalDAV `
      + `calendar-user-address-set), so it cannot tell ${action === 'answer' ? 'which attendee is you' : action === 'update' ? 'how the server schedules this event' : 'whether you organise this event'}. Nothing was changed. Retry the call.`,
    );
    let hrefs: string[] | undefined;
    try {
      const collection = collectionAddressSet(
        await client.propfind({ url: collectionUrl, props: { 'c:calendar-user-address-set': {} }, depth: '0' }),
        collectionUrl,
      );
      if (collection === undefined) throw unreadable();
      hrefs = collection === 'absent' || collection.length === 0 ? undefined : collection;
      if (hrefs === undefined) {
        if (!client.account) throw unreadable();
        // tsdav throws by itself on a non-ok answer here.
        hrefs = await client.fetchCalendarUserAddresses({ account: client.account });
      }
    } catch {
      throw unreadable();
    }
    const addresses = new Map<string, string>();
    for (const href of hrefs.filter(hasMailto)) {
      const address = calendarAddress(href);
      if (address && !addresses.has(asciiLower(address))) addresses.set(asciiLower(address), addressText(address));
    }
    if (addresses.size === 0) {
      throw new Error(action === 'create'
        ? `Cannot create: this account's calendar address set holds no mail address, ${loginTest}`
        : `Cannot ${action}: this account's calendar address set holds no mail address, so ${action === 'update' ? 'it cannot tell how the server schedules this event' : `no ${action === 'answer' ? 'attendee' : 'organizer'} line can be yours`}. Nothing was changed.`,
      );
    }
    return addresses;
  }

  /**
   * The guests `createCalendarEvent` would write for `participants` in `calendarId`, with nothing
   * written: the approval preview's source. Reads the address set as create does.
   */
  async planCalendarCreate<T extends { email: string }>(calendarId: string, participants: T[]): Promise<T[]> {
    const { calendars, brokenCollections } = await this.discoverCalendars();
    const target = resolveCalendarTarget(calendarId, selectableCalendars(calendars), brokenCollections);
    const client = await this.getClient();
    let own: Map<string, string>;
    try {
      own = await this.schedulingAddresses(client, target.url, 'create');
    } catch (err) {
      throw new AddressSetUnreadableError((err as Error).message);
    }
    return invitedGuests(participants, key => own.has(key));
  }

  /** What `updateCalendarEvent` would send, with nothing written: the approval preview's source. */
  async planCalendarUpdate(eventId: string, fields: UpdateEventFields, found?: CalendarObjectLookup): Promise<WritePlan> {
    return (await this.updateCalendarEvent(eventId, fields, { dryRun: true, found })).plan!;
  }

  /** What a `deleteCalendarEvent` would do, with nothing deleted. */
  async planCalendarDelete(eventId: string, notify: unknown, series?: unknown, occurrence?: unknown, fromOccurrence?: unknown, found?: CalendarObjectLookup): Promise<WritePlan> {
    return (await this.deleteCalendarEvent(eventId, occurrence, notify, { series, fromOccurrence, dryRun: true, found })).plan!;
  }

  /** What an answer to a part of a repeating invitation would do, with nothing written; undefined for one to an event that does not repeat. */
  async planCalendarResponse(eventId: string, response: unknown, scope: { occurrence?: unknown; series?: unknown }, found?: CalendarObjectLookup): Promise<WritePlan | undefined> {
    return (await this.respondToCalendarEvent(eventId, response, { ...scope, dryRun: true, found })).plan;
  }

  /**
   * The test `eventSchedulingFacts` matches an ORGANIZER against (#271), or undefined for an event
   * with no ORGANIZER, which needs none. A write refuses when the set cannot be read; a read
   * (`action` omitted) gets undefined and reports the role as unknown.
   */
  private async ownAddressTest(
    client: DAVClient, collectionUrl: string, data: string, action?: string,
  ): Promise<((key: string) => boolean) | undefined> {
    if (!hasICalProperty(extractVEvent(normalizeMasterVEventFirst(data)) ?? '', 'ORGANIZER')) return undefined;
    try {
      const addresses = await this.schedulingAddresses(client, collectionUrl, action);
      return key => addresses.has(key);
    } catch (err) {
      if (action !== undefined) throw err;
      return undefined;
    }
  }

  /**
   * The resource's own response to an expand query over `timeRange`. A calendar-query answers only
   * the resources with an instance in the window (RFC 4791 section 7.8), so `absent` is what an
   * empty window looks like, but also what a server answering under another address looks like;
   * callers tell the two apart. Fastmail also answers an empty window with the resource and
   * calendar data holding no event, so that is `absent` too. `unusable` says why the response
   * cannot be read. In `blocks`, every block names an occurrence `readOccurrenceKey` can place.
   */
  private async expandSeries(
    client: DAVClient, calendar: DAVCalendar, url: string, timeRange: { start: string; end: string },
  ): Promise<ExpandedSeries> {
    const objects = await davCall(() => readCalendarObjects(client, calendar, { timeRange, expand: true }));
    const own = objects.find(o => isSameRecord(url, o.url, calendar.url));
    if (!own) return { absent: true };
    // tsdav gives text only for calendar-data that holds some; a missing, empty or failed
    // property arrives as no data or an object, and never shows the window empty.
    const blocks = typeof own.data === 'string' ? extractVEventBlocks(own.data) : [];
    if (blocks.length === 0) {
      // Any trace of a VEVENT, even one this server cannot read whole, may be the target.
      const noEvent = typeof own.data === 'string' && !unfoldedICalLines(own.data).some(line => /VEVENT/i.test(line));
      return noEvent ? { absent: true } : { unusable: 'the answer holds the series without any event data' };
    }
    if (blocks.length > CALENDAR_MAX_OCCURRENCES_PER_SERIES) {
      return {
        unusable: `it expanded to ${blocks.length} occurrences, more than the ${CALENDAR_MAX_OCCURRENCES_PER_SERIES} this server will read for one series`,
      };
    }
    if (blocks.some(b => hasICalProperty(b, 'RRULE'))) return { unusable: 'the calendar server did not expand the series' };
    // A block this server cannot place could be the target, or the first instance, under a
    // spelling it does not read, so it voids both the existence proof and the proof of absence.
    if (blocks.some(block => expandedOccurrenceKey(block) === undefined)) {
      return { unusable: 'the answer holds an occurrence whose date cannot be read' };
    }
    return { blocks };
  }

  /**
   * Delete an event, with `series` a whole repeating one, with `fromOccurrence` one occurrence and every later one, or with
   * `occurrence` one occurrence (`deleteOneOccurrence`).
   *
   * The occurrence is proved to exist by asking the server to expand the series, never by
   * expanding the rule here: an EXDATE matching no instance is a silent no-op, and a hostile rule
   * expanded locally is a denial of service.
   */
  async deleteCalendarEvent(
    eventId: string, occurrence?: unknown, notify?: unknown, options: { series?: unknown; fromOccurrence?: unknown } & DryRunOptions = {},
  ): Promise<DeleteCalendarEventResult> {
    const notifyArg = coerceBool(notify, 'notify');
    const scope = writeScope('delete', { occurrence, series: options.series, fromOccurrence: options.fromOccurrence });
    const client = await this.getClient();
    // Proceeds on the copy it found, as update does (#136).
    const lookup = options.found ?? await this.findCalendarObjectByUID(eventId);
    refuseUnreadableMatches(eventId, 'delete', lookup);
    const { matches, addressed, collision, brokenCollections } = lookup;
    const match = matches[0] && matchOnSeriesClock(matches[0]);
    const obj = match?.object;
    if (!obj) {
      throw eventNotFoundError(eventId, brokenCollections);
    }

    // Same rule and order as update's; see ambiguousEventIdError (#101).
    const copies = matchesToCopies(matches);
    if (!addressed && copies.length > 1) {
      throw ambiguousEventIdError(eventId, 'delete', copies, brokenCollections);
    }
    if (collision) {
      throw addressCollisionError(eventId, 'delete', copies, collision.addressedUid, brokenCollections);
    }

    // Keyed on the resolved RESOURCE, not the argument's shape, so passing a row's url cannot
    // bypass it (#146).
    const title = calendarObjectTitle(obj.data, eventId);
    // `null` reads as absent (docs/conventions.md, lenient input coercion). The occurrence path
    // refuses the same layouts through `assessOccurrenceSeries`, with its own reason.
    const wholeEvent = occurrence === undefined || occurrence === null;
    const notRepeating = (param: string) => new InvalidInputError(
      `${param} was passed, but "${echoCallerText(title)}" is not a repeating event, so it has no occurrences to delete. `
      + `Nothing was deleted. To delete this event, call again without ${param}.`,
    );
    if (wholeEvent && obj.data && !walkICalComponents(obj.data)) {
      throw hiddenLayoutRefusal('delete', title);
    }
    const isSeries = isRecurringSeriesResource(obj.data);
    if (wholeEvent) {
      if (isSeries && scope === 'series') return this.deleteWholeSeries(client, match, eventId, notifyArg, options.dryRun ?? false, brokenCollections);
      if (isSeries && scope === 'fromOccurrence') return this.deleteFromOccurrence(client, match, eventId, options.fromOccurrence, notifyArg, options.dryRun ?? false, brokenCollections);
      if (isSeries) {
        const assessed = assessOccurrenceSeries(await this.datesReading(client, match.calendar.url, obj.data!));
        throw recurringSeriesRefusal('delete', title, {
          occurrence: 'reason' in assessed ? assessed.reason : await this.seriesPeopleRefusal(client, match.calendar.url, obj.data!, 'delete-occurrence').catch(() => undefined),
          series: await this.wholeSeriesFault(client, match.calendar.url, obj.data!, 'delete').catch(() => undefined),
          fromOccurrence: await this.cutFault(client, match.calendar.url, obj.data!, 'delete-from').catch(() => undefined),
        });
      }
      if (scope === 'series') throw notASeries('delete', title);
      if (scope === 'fromOccurrence') throw notRepeating(scope);
      const isOwn = await this.ownAddressTest(client, match.calendar.url, obj.data ?? '', 'delete');
      const facts = eventSchedulingFacts(obj.data ?? '', isOwn,
        resolveUsableTimezone(getDefaultTimezone()), (this.config.now ?? Date.now)());
      const { notify: effective, outcome } = decideNotify(facts, notifyArg);
      const vevent = extractVEvent(normalizeMasterVEventFirst(obj.data ?? '')) ?? '';
      if (options.dryRun) {
        return {
          eventId: ownUid(obj) || eventId,
          url: obj.url,
          plan: {
            notify: effective,
            ...(outcome ? { outcome } : {}),
            role: facts.role,
            ended: facts.ended,
            endKnown: facts.endMs !== undefined,
            ...planGuests(vevent, undefined, facts.role, facts.role, effective, facts),
          },
        };
      }
      const send = () => client.deleteCalendarObject({
        calendarObject: obj,
        ...(effective ? {} : { headers: { ...SUPPRESS_SCHEDULING_DELETE } }),
      });
      let told: string | undefined;
      if (effective && facts.role === 'organised' && (facts.mailed.length > 0 || facts.hasOtherGuests)) told = 'Its guests may already have been mailed a cancellation';
      else if (effective && facts.role === 'received' && !facts.organizerSilent) told = 'Its organizer may already have been mailed a decline';
      if (told) await this.sendEventWrite(client, match, obj.data ?? '', undefined, send, `${told}: look for it with list_calendar_events before trying again.`);
      else assertDavOk(await davCall(send), 'delete calendar event');
      const uid = ownUid(obj) || eventId;
      return {
        eventId: uid,
        url: obj.url,
        ...(outcome ? { scheduling: outcome } : {}),
        brokenCollections: asBrokenCollectionsField(brokenCollections),
      };
    }

    // Never falls through to a whole-resource delete: a caller who believed they held an
    // occurrence must not destroy a whole event.
    if (!isSeries) {
      throw notRepeating('occurrence');
    }
    return this.deleteOneOccurrence(client, match, eventId, occurrence, notifyArg, options.dryRun ?? false, brokenCollections);
  }

  /**
   * Delete one occurrence (#146): an exclusion at the start the series gave it, and without its own
   * block where it was edited, as the web app does (measured, docs/fastmail-action-availability.md,
   * "Editing one occurrence of a series"). Another occurrence must be found first, so that no series
   * is left empty, and is read again after the write, so that an answer without the series is not
   * taken for one that shows the occurrence gone; one known only from the stored record cannot show
   * that, so the record must then hold the exclusion. A stored time zone definition the server reads
   * otherwise than this server can put the exclusion on another occurrence; the reading after the
   * write then differs, and the write is undone.
   */
  private async deleteOneOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, occurrence: unknown, notify: boolean | undefined, dryRun: boolean, brokenCollections: BrokenCollections,
  ): Promise<DeleteCalendarEventResult> {
    const obj = match.object;
    const previousICalendar = obj.data!;
    const title = calendarObjectTitle(previousICalendar, eventId);
    const configuredZone = resolveUsableTimezone(getDefaultTimezone());
    // Before the value is read: no value of occurrence could fix these.
    const assessed = assessOccurrenceSeries(await this.datesReading(client, match.calendar.url, previousICalendar));
    const gate = 'reason' in assessed ? assessed : await this.seriesPeopleGate(client, match.calendar.url, previousICalendar, 'delete-occurrence');
    if ('reason' in gate) throw occurrenceSeriesRefusal('delete', title, gate.reason);
    if (gate.isReceived) return this.declineOccurrence(client, match, eventId, occurrence, notify, gate.own!, dryRun, brokenCollections);
    const proven = await this.proveOccurrence(client, match, occurrence, 'delete', eventId, configuredZone);
    const { resolved, series, editedAt, currentStart, block, master } = proven;
    refuseUncovering('delete', title, extractVEventBlocks(previousICalendar), proven, configuredZone);
    const people = await this.seriesPeopleRequest(client, match, eventId, gate.own, notify);
    // The exclusion goes on the series, so each guest of it is reached, on this occurrence or not.
    const mail = seriesDeleteMail(people, {
      of: 'occurrence', stored: [...new Set([block, master])], others: extractVEventBlocks(previousICalendar).filter((_, at) => at !== editedAt),
      end: () => {
        if (editedAt !== undefined) return veventEnd(withItsDates(block), configuredZone, this.nowMs());
        const endMs = occurrenceEndMs(master, formatICalDate(resolved.value)!.replace(/Z$/, ''), configuredZone);
        return { endMs, ended: endMs !== undefined && endMs < this.nowMs() };
      },
    });
    if (mail.isOn) refuseContradictedZone(previousICalendar, proven, 'delete', title);
    const before = await this.findAnotherOccurrence(client, match, proven, title, configuredZone);

    const ids = { eventId: ownUid(obj) || eventId, url: obj.url };
    if (dryRun) {
      const now = movedTo(proven, configuredZone);
      return { ...ids, plan: { ...mail.plan, occurrence: { on: resolved.display, title: unescapeICalText(parseICalValue(block, 'SUMMARY') ?? ''), ...now } } };
    }

    const stored = extractVEventBlocks(previousICalendar);
    const isEdited = editedAt !== undefined;
    const lineEnding = detectLineEnding(previousICalendar);
    const raises = isFirstOccurrenceChange(stored) || isEdited;
    const now = raises ? icalNow() : undefined;
    const sequence = raisedSequence(stored)! - (raises ? 0 : 1);
    const isExcluded = series.exclusions.some(key => sameOccurrence(key, resolved.target));
    let data = editVEvents(previousICalendar, (b) => {
      const numbered = numberedBlock(b, sequence, now, lineEnding);
      return hasRecurrenceId(b) || isExcluded ? numbered : insertBeforeEndVEvent(numbered, foldICalLine(`EXDATE${resolved.params}:${resolved.value}`, lineEnding));
    });
    data = organisedBlocks(data, mail);
    if (isEdited) {
      const targetMs = expandedMs(resolved.target);
      data = inListedOrder(removeOrphanedVTimezones(withoutVEvents(data, b => hasRecurrenceId(b) && isNamed(b, targetMs)), previousICalendar), configuredZone);
    }

    const targetKey = occurrenceMapKey(resolved.target);
    // Where the rule cannot be stepped, one behind this one's start is not known before it shows.
    const mayUncover = isEdited && !steppableSeries(stored, configuredZone) ? occurrenceMapKey(currentStart) : undefined;
    const hides = [previousICalendar, data].some(record => hiddenOccurrences(record, configuredZone).length > 0);
    const contentOf = (shown: string) => occurrenceContent(shown, configuredZone, this.config.username, series.frame === 'floating');
    const check = async (): Promise<OccurrenceCheck> => {
      const after = await this.expandAfter(client, match, before.windows, series.start, configuredZone, hides ? undefined : data, targetKey);
      if ('unusable' in after) return after;
      const { record } = after;
      // An occurrence `expandWindows` adds from `record` is not in the server's answer, so the record must say this one is gone.
      const held = assessOccurrenceSeries(readOnSeriesClock(record));
      const holds = (keys: OccurrenceKey[]) => keys.some(key => sameOccurrence(key, resolved.target));
      const isHeldDeleted = 'series' in held && holds(held.series.exclusions) && !holds(held.series.overrides);
      return {
        mismatch: occurrenceMismatch(before.shown, after.shown, targetKey, mayUncover, undefined, contentOf) ?? (isHeldDeleted ? undefined : 'does not hold it as deleted'),
        isUnchanged: isSameListing(before.shown, after.shown) || textAsStored(record) === textAsStored(recordAsHeld(match)),
      };
    };
    const settled = await this.settleOccurrenceWrite(client, match, data, 'delete', mail, check);

    const named = `occurrence "${echoCallerText(proven.named)}"`;
    const text = `${named} of "${echoCallerText(title)}"`;
    const failed = (message: string) => new SeriesWriteError(message, wholeRecord(recordAsHeld(match)));
    if (settled.state === 'unchanged') throw failed(settled.message);
    if (settled.state === 'undone') throw failed(`Nothing was deleted: ${text} could not be deleted as asked, because after the write the calendar server ${settled.mismatch}. The series ${settled.now}.`);
    const exclusion = `an exclusion for ${describeExcludedOccurrence(resolved.display, resolved.written, resolved.writtenAs)}`;
    let failure: string | undefined;
    if (settled.state === 'not-undone') {
      const isStillListed = settled.mismatch === STILL_LISTED;
      const leftAsWritten = isStillListed
        ? `Not removed: the calendar server still lists ${text} after the write. ${LEFT_AS_WRITTEN} It may now carry ${exclusion}, which may have removed a different occurrence.`
        : `Not confirmed: after the write that deletes ${text} the calendar server ${settled.mismatch}. ${LEFT_AS_WRITTEN}`;
      const notPutBack = isStillListed
        ? `Not removed: the calendar server still lists ${text} after the write, and the series was not shown to be put back as it was. It may now carry ${exclusion}, which may have removed a different occurrence; check the series with list_calendar_events.`
        : `Not confirmed: after the write that deletes ${text} the calendar server ${settled.mismatch}, and the series was not shown to be put back as it was; check it with list_calendar_events.`;
      failure = settled.isMailed ? leftAsWritten + mayHaveMailed(mail) : notPutBack;
    } else if (settled.state === 'unknown') {
      failure = settled.putError !== undefined
        ? `Not confirmed: the write that deletes ${text} gave an error (${settled.putError}), and ${settled.why}, so what became of it is unknown; check the series with list_calendar_events.${mayHaveMailed(mail)}`
        : `Not confirmed: the series "${echoCallerText(title)}" now carries ${exclusion}, but ${settled.why}, so whether ${named} is gone is unknown; check the series with list_calendar_events.${mayHaveMailed(mail)}`;
    }

    return {
      ...ids,
      ...(mail.outcome && { scheduling: mail.outcome }),
      occurrence: {
        excluded: resolved.display,
        written: resolved.written,
        ...(resolved.writtenAs !== undefined && { writtenAs: resolved.writtenAs }),
        ...(isEdited && { wasEdited: true as const }),
        previousICalendar: wholeRecord(recordAsHeld(match)),
        ...(failure !== undefined && { failure }),
      },
      brokenCollections: asBrokenCollectionsField(brokenCollections),
    };
  }

  /**
   * The reading a delete of one occurrence is judged against: the occurrences around it and around
   * the nearest other one, with the windows read. Looks outwards in steps, so that a dense series
   * is never expanded whole, to `searchReachMs` on either side, and refuses where none is found.
   */
  private async findAnotherOccurrence(
    client: DAVClient, match: CalendarObjectMatch, { resolved, series, currentStart, shown, master, named }: ProvenOccurrence, title: string, configuredZone: string,
  ): Promise<{ shown: Map<string, string>; windows: Array<{ start: string; end: string }> }> {
    const targetKey = occurrenceMapKey(resolved.target);
    const around = [resolved.target, currentStart];
    if ([...shown.keys()].some(key => key !== targetKey)) return { shown, windows: occurrenceWindows(around) };

    const record = recordAsHeld(match);
    const at = expandedMs(resolved.target);
    const startOf = (block: string) => expandedStart(block, true);
    const { from, to } = seriesExtent(extractVEventBlocks(match.object.data!), configuredZone);
    const reach = searchReachMs(master);
    const [earliest, latest] = [EARLIEST_REPRESENTABLE_INSTANT, LATEST_REPRESENTABLE_INSTANT].map(iso => Date.parse(iso));
    const inRange = (ms: number) => Math.min(Math.max(ms, earliest), latest);
    let isWhole = false;
    for (const width of [...[9, 70, 800].map(days => days * DAY_MS).filter(ms => ms < reach), reach]) {
      const [first, last] = [Math.max(from ?? -Infinity, at - width), Math.min(to ?? Infinity, at + width)].map(inRange);
      const [window] = occurrenceWindows([{ kind: 'instant', ms: first }]);
      window.end = occurrenceWindow({ kind: 'instant', ms: last }).end;
      const found = await this.expandWindows(client, match, [window], series.start, configuredZone, { record }, targetKey);
      if ('unusable' in found) throw unusableExpansion('delete', title, named, found.unusable);
      const others = [...found.shown].flatMap(([key, block]) => { const start = key === targetKey ? undefined : startOf(block); return start && isInReach(expandedMs(start), at, reach) ? [start] : []; })
        .sort((a, b) => Math.abs(expandedMs(a) - at) - Math.abs(expandedMs(b) - at));
      if (others.length > 0) {
        const windows = occurrenceWindows([...around, others[0]]);
        const all = await this.expandWindows(client, match, windows, series.start, configuredZone, { record }, targetKey);
        if ('unusable' in all) throw unusableExpansion('delete', title, named, all.unusable);
        return { shown: all.shown, windows };
      }
      isWhole = from !== undefined && to !== undefined && at - width <= from && at + width >= to;
      if (isWhole) break;
    }
    const text = `occurrence "${echoCallerText(named)}"`;
    if (isWhole) {
      throw new InvalidInputError(
        `${text} is the only occurrence left of "${echoCallerText(title)}", and this server does not leave a series empty. Nothing was deleted. To delete the whole series, pass series: true in place of occurrence.`,
      );
    }
    const dayOf = (ms: number) => new Date(inRange(ms)).toISOString().slice(0, 10);
    const where = from !== undefined && at - reach <= from ? `before ${dayOf(at + reach)}` : `from ${dayOf(at - reach)} to ${dayOf(at + reach)}`;
    throw new InvalidInputError(
      `${text} of "${echoCallerText(title)}" cannot be deleted by itself here: no other occurrence was found ${where}, where this server stops looking, `
      + 'so the series could be left empty. Nothing was deleted. To delete the whole series, pass series: true in place of occurrence.',
    );
  }
}
