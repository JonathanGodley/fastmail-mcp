import { randomUUID } from 'node:crypto';
import { AddressSetUnreadableError } from './caldav-addresses.js';
import { resolveCalendarTarget, selectableCalendars } from './caldav-calendar-target.js';
import type { CalendarClientMembers } from './caldav-client-members.js';
import { asBrokenCollectionsField } from './caldav-collections.js';
import { classifyWrittenLine } from './caldav-event-display.js';
import { DEFAULT_REMINDERS_FLAG } from './caldav-event-reminders.js';
import { newGuestLine } from './caldav-guest-lines.js';
import { planNewTimes } from './caldav-new-times.js';
import { SUPPRESS_SCHEDULING } from './caldav-notify.js';
import { assertLoginIn, invitedGuests } from './caldav-scheduling.js';
import { newEventUid } from './caldav-series-cut.js';
import { normalizeTransparency, transpLine } from './caldav-transparency.js';
import { resolveDisplayName } from './caldav-types.js';
import { newRecordAddress } from './caldav-urls.js';
import type { CreateCalendarEventResult, SchedulingOutcome } from './caldav-write-results.js';
import { coerceReminders, newEventReminders, reminderLines } from './calendar-reminders.js';
import { coerceBool } from './coerce.js';
import { quoteParamValue, validateAttendeeEmail, validateOrganizerUsername } from './ical-attendees.js';
import { foldICalLine } from './ical-fold.js';
import { coerceRecurrenceRule } from './ical-recurrence-rule.js';
import { assertTextType, escapeICalText, requireNonEmptyText } from './ical-text.js';

export type EventCreateClient = Pick<CalendarClientMembers,
  'config' | 'getClient' | 'discoverCalendars' | 'schedulingAddresses' | 'serverUrl' | 'sendEventWrite'
>;

export interface NewEventFields {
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
}

export async function createCalendarEvent(caldav: EventCreateClient, event: NewEventFields): Promise<CreateCalendarEventResult> {
  const notifyArg = coerceBool(event.notify, 'notify');
  const notify = notifyArg ?? true;
  const reminders = coerceReminders(event.reminders);
  const rule = coerceRecurrenceRule(event.recurrenceRule);
  if (reminders?.some(spec => spec.action === 'email')) validateOrganizerUsername(caldav.config.username, 'the address an email reminder goes to');
  // Before discovery, and by update's rules.
  assertTextType('title', event.title);
  const title = requireNonEmptyText(event.title, 'title', 'pass the event title');
  assertTextType('description', event.description);
  assertTextType('location', event.location);
  const description = event.description != null ? requireNonEmptyText(event.description, 'description', 'omit the field for no description') : undefined;
  const location = event.location != null ? requireNonEmptyText(event.location, 'location', 'omit the field for no location') : undefined;

  const client = await caldav.getClient();
  const { calendars, brokenCollections } = await caldav.discoverCalendars();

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
    own = await caldav.schedulingAddresses(client, targetCal.url, 'create');
    guests = invitedGuests(event.participants, key => own.has(key));
  }
  if (guests.length > 0) {
    // ORGANIZER is required when ATTENDEEs are present.
    const caldavUsername = caldav.config.username;
    validateOrganizerUsername(caldavUsername);
    assertLoginIn(own, caldavUsername);
    const displayName = resolveDisplayName(caldav.config.displayName, caldavUsername);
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
      icalLines.push(...reminderLines(spec, caldav.config.username, randomUUID()).map(line => foldICalLine(line)));
    }
  }

  icalLines.push('END:VEVENT');
  icalLines.push('END:VCALENDAR');

  // Trailing CRLF per RFC 5545 §3.1.
  const ical = icalLines.join('\r\n') + '\r\n';

  const filename = `${uid}.ics`;
  const { home, url } = newRecordAddress(targetCal.url, filename, caldav.serverUrl());
  const send = () => client.createCalendarObject({
    calendar: { ...targetCal, url: home },
    filename,
    iCalString: ical,
    ...(hasGuests && !notify ? { headers: { ...SUPPRESS_SCHEDULING } } : {}),
  });
  const created = { calendar: targetCal, object: { url, data: ical } };
  const lookFirst = `look for event ID "${uid}" with get_calendar_event first.`;
  await caldav.sendEventWrite(client, created, undefined, ical, send, hasGuests && notify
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

/**
 * The guests `createCalendarEvent` would write for `participants` in `calendarId`, with nothing
 * written: the approval preview's source. Reads the address set as create does.
 */
export async function planCalendarCreate<T extends { email: string }>(caldav: EventCreateClient, calendarId: string, participants: T[]): Promise<T[]> {
  const { calendars, brokenCollections } = await caldav.discoverCalendars();
  const target = resolveCalendarTarget(calendarId, selectableCalendars(calendars), brokenCollections);
  const client = await caldav.getClient();
  let own: Map<string, string>;
  try {
    own = await caldav.schedulingAddresses(client, target.url, 'create');
  } catch (err) {
    throw new AddressSetUnreadableError((err as Error).message);
  }
  return invitedGuests(participants, key => own.has(key));
}
