import type { CalendarReminder } from './calendar-reminders.js';
import type { RelativeDateResolution } from './coerce.js';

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

/** A copy `get_calendar_event` discloses; `url` is absent where it is not inside its calendar. */
export interface UnusableCopy {
  calendar: string;
  url?: string;
  /** Present on a misdirected record alone (see `UnreadableHit`). */
  misdirected?: true;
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
