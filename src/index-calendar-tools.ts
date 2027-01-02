import { BROKEN_COLLECTION_PHRASE } from './caldav-collections.js';
import { TRANSPARENCY_VALUES } from './caldav-transparency.js';
import { CALENDAR_MAX_OCCURRENCES_PER_SERIES } from './caldav-window.js';
import { MAX_ICAL_PARTICIPANTS } from './ical-limits.js';
import { MAX_REMINDERS } from './calendar-reminders.js';
import { CONFIGURED_TIMEZONE } from './index-env.js';
import { MAX_ICAL_FIELD_KB, LENIENT_LIST_DESC, MAX_ICAL_TOTAL_KB, lenientBool } from './index-shared-descriptions.js';

// Shared `participants` schema for the two calendar write tools.
//
// The shared text has to say that a named attendee CAN be mailed: the server's scheduling
// layer emits invitations, updates and cancellations with no send_draft call, so a caller
// reasoning "only send_draft transmits" gets this one wrong. `notify` decides whether it does.
//
// The type is widened to ['array', 'string'] so a validating client does not reject the
// JSON-string form coerceParticipants accepts before dispatch.
function participantsSchemaProperty(leadIn: string, omitted: string) {
  return {
    type: ['array', 'string'],
    items: {
      type: ['object', 'string'],
      properties: {
        email: { type: 'string', description: `Participant email address (max ${MAX_ICAL_FIELD_KB}KB)` },
        name: { type: 'string', description: `Participant display name (optional, max ${MAX_ICAL_FIELD_KB}KB)` },
      },
      required: ['email'],
    },
    description:
      leadIn +
      ` Can send mail: the server can email attendees from this account (an invitation, an update, a cancellation), with no send_draft call, as \`notify\` decides.${omitted ? ` ${omitted}` : ''}` +
      ` Each entry is { email, name? } or a bare email-address string; any other shape is refused naming its position (participants[2]).` +
      ` The whole array may also be sent as a JSON string ('[{"email":"a@example.com"}]'); a comma-joined list is refused.`,
  };
}

// The repeat rule as create and update take it (#146); `coerceRecurrenceRule` in ical-recurrence-rule.ts.
function recurrenceRuleSchemaProperty(use: string, rules: string) {
  return {
    type: ['object', 'string'],
    description:
      `${use}, in the shape get_calendar_event shows: { frequency, interval?, byDay?, count? or until? }, as an object or as one JSON string. With neither count nor until it repeats forever. Any other part is refused. ` +
      'Each occurrence keeps the clock time of `start` in the zone the event is written in. What is kept is how long `start` to `end` lasts, so where the first occurrence runs across a daylight-saving change the others can end at another clock time; the response then says the length. A start of a repeating event in an hour daylight saving skips is kept as given: that occurrence falls later that day (02:30 at 03:30), the others at the time given, and the response gives when it really falls. It is refused where it is read in one zone and stored in another. An end in a skipped hour, or a start in the second pass of a repeated one, is refused with a rule; an end in that second pass is taken with its offset. A month or year without the start\'s date (the 31st, 29 February) has no occurrence. ' +
      rules,
    properties: {
      frequency: { type: 'string', description: '"daily", "weekly", "monthly" or "yearly". Weekly alone repeats on the weekday of `start`, monthly alone on its day of the month.' },
      interval: { type: ['integer', 'string'], description: 'Every how many days, weeks, months or years; default 1. On a weekly rule a week runs Monday to Sunday.' },
      byDay: {
        type: ['array', 'string'],
        items: { type: 'string' },
        description: 'Weekly: every weekday it repeats on, by name (["saturday", "sunday"]). Monthly: one weekday of the month, "1st" to "5th" or "last" (["2nd tuesday"]); a month with no 5th has no occurrence. It must include the day `start` falls on in the event\'s zone. Not for daily or yearly.' + LENIENT_LIST_DESC,
      },
      count: { type: ['integer', 'string'], description: 'How many occurrences, the first included. Not with until.' },
      until: {
        type: 'string',
        description: `When the series ends. A date includes that whole day in the event's zone, and is the only form an all-day event takes; a time with no Z or offset is on the ${CONFIGURED_TIMEZONE} clock, as reads show it, whatever \`timeZone\` says, except on a floating event, which has a clock of its own and takes no other time; it takes the spellings \`start\` takes; an occurrence starting at that time is included.`,
      },
    },
  };
}

/** The `reminders` parameter of the two calendar write tools (#200); `rules` is each tool's own. */
function remindersSchemaProperty(rules: string) {
  return {
    type: ['array', 'string'],
    items: {
      type: 'object',
      properties: {
        amount: { type: ['integer', 'string'], description: 'Timed event: how many of `unit`; 0 is at the start itself.' },
        unit: { type: 'string', enum: ['minutes', 'hours', 'days', 'weeks'], description: 'Timed event: the unit of `amount`.' },
        when: { type: 'string', enum: ['before', 'after'], description: 'Timed event: "before" (default) or "after" the start.' },
        daysBefore: { type: ['integer', 'string'], description: 'All-day event: days before the day it starts; 0 is that day.' },
        at: { type: 'string', description: 'All-day event: 24-hour clock time on that day, such as "09:00".' },
        action: { type: 'string', enum: ['display', 'email'], description: '"display" (default) or "email".' },
        relativeTo: { type: 'string', enum: ['start', 'end'], description: 'Timed event: "end" counts `amount` before or after the end.' },
        unsupported: { type: 'boolean', description: 'Only on an entry get_calendar_event showed with it: pass that entry back unchanged.' },
        trigger: { type: 'string', description: 'Only beside `unsupported`, as shown. It cannot set a reminder.' },
      },
    },
    description:
      `Reminders (at most ${MAX_REMINDERS}). On a timed event each is { amount, unit, when? }: { amount: 30, unit: "minutes" } is 30 minutes before the start, ` +
      '{ amount: 1, unit: "days" } or 24 hours the same clock time the day before, { amount: 10, unit: "minutes", when: "after" } 10 minutes after it, and adding `relativeTo: "end"` to that one makes it 10 minutes after the end. ' +
      'On an all-day event each is { daysBefore, at }, both required: { daysBefore: 1, at: "09:00" } is 9am the day before, { daysBefore: 0, at: "08:00" } 8am on the day. The form for the other kind of event is refused. ' +
      '`action` is "display" (a notification, the default) or "email": the server emails this account at that time, with no send_draft call. ' +
      `${rules} The whole array may also be sent as a JSON string.`,
  };
}

/**
 * How `calendarId` is matched, said ONCE for the two tools that take one: the read and the
 * write path resolve it through ONE function, so everything below holds on both (#173).
 * `update_calendar_event` takes no calendarId, so these two are the whole set.
 */
const CALENDAR_ID_MATCHING_DESC =
  'The calendar\'s `id`/URL from list_calendars, or its display name, matched case-sensitively with surrounding ' +
  'whitespace ignored. A value matching no calendar, or a name matching more than one, is refused naming the ' +
  'candidates, or, where an error cannot show one whole, the call that returns it; the URL form is never ambiguous.';

/**
 * What `eventId` accepts, on all four tools that take one, written once because all four
 * resolve the id through one lookup (#137).
 */
const CALENDAR_EVENT_ID_DESC =
  ' Takes the event\'s `id` or the `url` from a list_calendar_events row, which addresses one record.';

/**
 * How the three write tools refuse an id (#101, #239, #347). get_calendar_event answers these cases
 * instead, and says so in its own description.
 */
const CALENDAR_WRITE_ID_DESC =
  ' An id two calendars share, a url that is also another record\'s id, or an id matched to a record that did not ' +
  'come back whole, or that came back at an address not asked for or not inside the calendar read, is refused with ' +
  'nothing changed, naming each record and, where one exists, the id or url that reaches one alone, or, where an error cannot show that whole, the call that returns it.';

// How both calendar reads show a series' repeat (#257, #167); `parseRecurrenceRule` in ical-recurrence-rule.ts.
const CALENDAR_RECURRENCE_RULE =
  '`recurrenceRule` is the repeat rule as an object of the parts it states, named in full (`byDay` such as "1st monday" or "last friday"; `byMonth` is numbered under a non-gregorian `rscale`), with `until` shown like `start` and `interval` 1 and `firstDayOfWeek` monday left out; a rule this server cannot read whole is in `unparsedRecurrenceRule` as stored. ' +
  '`recurrenceDates` joins the extra occurrence dates, each on its own line\'s clock (the configured one, a floating clock or an unresolved zone\'s) with nothing saying which: proof that other dates exist, not a timetable. ' +
  'A series that only lists its dates (`recurrenceDates`, no rule) is matched by a list_calendar_events window over its own start alone, so a window that misses that start returns nothing for it, unmarked.';

// How both calendar reads show a time (#257); `presentCalendarEvent` in caldav-event-display.ts.
const CALENDAR_READ_TIMES =
  `Times are on the ${CONFIGURED_TIMEZONE} clock: \`start\`/\`end\` is a plain local time, or a date when all-day, whatever zone the event is stored in. Only a time in the second pass of an hour repeated when daylight saving ends carries an offset; a year outside 0001-9999 is UTC with Z; a series master stored in UTC keeps its UTC times with Z. An event stored in that zone, in UTC or as all-day carries nothing more. A side stored in another named zone adds \`native\` ({ timeZone, start, end, endTimeZone }: that side on its own clock). \`floating: true\` means \`start\` has no zone and is shown as written, as is \`end\` unless zoned; \`endFloating: true\` means only \`end\` is. \`recurrenceId\` follows the same rule and is what \`occurrence\` takes.`;

// How a call names one occurrence (#146); `resolveOccurrence` in caldav-occurrence-resolve.ts.
const CALENDAR_OCCURRENCE_DESC =
  `pass that occurrence's \`recurrenceId\` from list_calendar_events, or for the first occurrence, whose row has none, the row's \`start\`. Spellings: a date (YYYY-MM-DD) for an all-day series and only for one, a Z or offset instant, or a time with no Z/offset read on the ${CONFIGURED_TIMEZONE} clock, as list_calendar_events shows it; for a floating series, its own clock as the row shows it, never Z or an offset. One that is not an occurrence of the series, a deleted one included, is refused. null reads as omitted.`;

// What a write to a repeating event does with values it already has (#146).
const CALENDAR_NO_CHANGE_DESC = ' Where it already has every value passed, nothing is written and the response says so.';

// How a write says which part of a repeating event it is for (#146); `writeScope` in caldav-write-scope.ts.
const CALENDAR_SCOPE_DESC =
  'On a repeating event a call names exactly one part: `occurrence` for one occurrence, `fromOccurrence` for one and every later one, or `series: true` for all. None or more than one is refused, and so is any on an event that does not repeat.';

export const CALENDAR_TOOLS = [
      {
        name: 'list_calendars',
        description:
          'List all calendars. Task lists are left out; list_task_lists shows them. ' +
          'A collection in the calendar home that the server failed to describe cannot be a row, so it is named in a trailing "Note:" line containing "' + BROKEN_COLLECTION_PHRASE + '" and its path; match that phrase, not the whole line, whose opening counts the collections. The note does not say the collection was a calendar: treat the list as the calendars that answered. A list built while one was broken is never cached, so the next calendar call asks again. ' +
          'A healthy list is cached until the server restarts, so a calendar that breaks after it was built stays listed.',
        inputSchema: {
          type: 'object',
          properties: {},
        },
      },
      {
        name: 'list_calendar_events',
        description:
          'List events, one row per occurrence in the window (default: from the start of today in the configured zone for 31 days; one bound alone gets the other 31 days away; a trailing "Note:" line names the range searched). ' +
          'A repeating event is expanded: each occurrence is a row at its own dates, and every row of a series carries the series\' `id` and `url`. `recurrenceId` means start/end are that occurrence; `recurrenceRule`, `unparsedRecurrenceRule` or `recurrenceDates` means a series master at its original start, maybe years before the window, which the window filter never drops: check each `start`. `isRecurring` marks a series, and its absence means no repeat, except on an `unreadable` or `malformedStructure` row. ' + CALENDAR_RECURRENCE_RULE + ' ' +
          '`unreadable: true` marks an "Untitled" row with no dates, from a record with no readable event: its times, busy state and repeat are unknown. `malformedStructure: true` marks data that is not well formed, so a missing field may be unread; an all-day series the listing does not re-read can go unmarked (get_calendar_event marks it). Each adds a "Note:" line. ' +
          'Rows never carry `participants` or `organizer`, so a missing attendee list does not mean none: call get_calendar_event before any write to see who it can mail. ' +
          `${CALENDAR_READ_TIMES} A series' row gives an \`end\` in a second pass in its stored zone too early. On a row, a floating end beside a zoned start is on the start's zone, and an unresolvable stored zone is named as \`native: { timeZone }\` with no clock, the times converted by the calendar server. ` +
          '`transparency` appears only on an event that does not block time ("free", or a nonstandard stored token, verbatim); a row without it is busy, unless `unreadable` or `malformedStructure`. ' +
          'Rows are filtered exactly against the window: an event overlapping it by its listed times is returned, an all-day event judged by its local days and a floating event by its own clock in the configured zone. An empty result is not proof of a free day: see the dates-only series above and the broken collection below. ' +
          `A series with more than ${CALENDAR_MAX_OCCURRENCES_PER_SERIES} occurrences in the range fails the whole call, naming it; narrow the window. ` +
          'A discovery failure, or a calendar that fails when its events are read, fails the call. A collection broken in the calendar-home listing is left out and named in a trailing "Note:" line containing "' + BROKEN_COLLECTION_PHRASE + '" with its path; if it was a calendar, its events are missing from the rows and the total. A list built while one was broken is never cached. A collection this account cannot see leaves no trace.',
        inputSchema: {
          type: 'object',
          properties: {
            calendarId: {
              type: 'string',
              description: `Which calendar to read; omit it to read every calendar (an empty string is refused, not read as all). ${CALENDAR_ID_MATCHING_DESC}`,
            },
            startDate: {
              type: 'string',
              description:
                'Start of the window, inclusive. A date (2027-03-01) is local midnight in the configured zone (FASTMAIL_TIMEZONE, else this server\'s own), not UTC; a datetime with Z or an offset is that instant, and one with neither is local time. A relative date is the local date it names: today, yesterday, tomorrow, or a whole number then d, w, m or y (7d, 2w, 3m, 1y) counted back from today in the configured zone, + counting ahead (+7d); a month or year step clamps to the month\'s last day. A trailing "Note:" line gives what each relative bound resolved to. Other spellings and days a month does not have are refused, listing the accepted forms, and so is a startDate that does not resolve before endDate.',
            },
            endDate: {
              type: 'string',
              description:
                'End of the window, exclusive; the same forms as startDate. A date (or relative date) covers that whole local day (2027-03-10 runs to midnight starting the 11th), so one day is startDate and endDate on the same date; a datetime is taken literally as the exclusive end.',
            },
            limit: {
              type: ['number', 'string'],
              description: 'Maximum number of events to return (default: 50, max: 100); a larger value is reduced to 100.',
              default: 50,
            },
            position: {
              type: ['number', 'string'],
              description: '0-based offset into one earliest-first list across every calendar read. The summary states the total that matched, and a `nextPosition` to pass back here while more remain; it is absent after the last page. Each page re-reads every calendar, so an event added, moved or deleted between calls can repeat or skip a row at a page boundary. A whole number, 0 or more.',
            },
          },
        },
      },
      {
        name: 'get_calendar_event',
        description:
          'Get one calendar event by id, with its `organizer` and `participants`, which list_calendar_events does not return: call it before changing or deleting an event to see who the server can mail. A participant shown `silent: true` is not mailed; the write tools\' `notify` decides when the rest are. `malformedStructure: true` means the event\'s data is not well formed and the details shown may be incomplete. ' +
          'A repeating event comes back as the series master, unexpanded: `isRecurring` is set and start/end are the series\' original dates, not the next occurrence; list_calendar_events with a window gives the occurrences. A record holding only edited occurrences returns one of them with a `recurrenceId`. ' + CALENDAR_RECURRENCE_RULE + ' Its id is the series id: update_calendar_event, delete_calendar_event and respond_to_calendar_event take one with `occurrence` or all with `series`, and the first two `fromOccurrence`. ' +
          `${CALENDAR_READ_TIMES} \`unresolvedTimeZone\` names a zone this server cannot resolve that \`start\` is in: \`start\`, and \`end\` unless stored otherwise, are on that zone's clock, unconverted (\`unresolvedEndTimeZone\` for an \`end\` in another zone). ` +
          '`transparency` is always present: "busy" or "free", or a nonstandard stored token verbatim; a record that says nothing is reported "busy" by default. ' +
          '`reminders` lists each reminder as update_calendar_event takes it, { amount, unit, when } timed and { daysBefore, at } all-day: `default: true` marks one the calendar\'s default reminders supply, `unsupported: true` one this server cannot write, shown with its stored `trigger`. `usesDefaultReminders` says the event follows its calendar\'s defaults, which may be none. ' +
          'An id two calendars share returns the first copy (the one at the url, when a url is passed) and adds `otherCopies`, each with its calendar and `url`, and a "Note:" line; the write tools refuse that id, so pass a copy\'s `url` (unless it is another record\'s id) to act on it alone. A record for the id that this server could not use as the event is named in `unreadableCopies` beside the event it could use, and the write tools refuse the id while one is there; `misdirected: true` marks some, not all, of those at an address not asked for or not inside that calendar. With no usable event the call fails naming them. ' +
          'A collection broken in the calendar listing was not searched: a trailing "Note:" line containing "' + BROKEN_COLLECTION_PHRASE + '" gives its path, and a "Calendar event not found" error carries it too, since the event may be there. An answer that cannot be parsed fails the call, never reads as not found.',
        inputSchema: {
          type: 'object',
          properties: {
            eventId: {
              type: 'string',
              description: 'ID of the event to read.' + CALENDAR_EVENT_ID_DESC,
            },
            occurrence: {
              // 'null' is admitted because it reads as omitted; a validating client would refuse it first.
              type: ['string', 'null'],
              description: 'Read one occurrence of a repeating event, with its own start, end and content whether or not it has been edited on its own: ' + CALENDAR_OCCURRENCE_DESC + ' Refused on an event that does not repeat, and on a series this server cannot read one occurrence of (one with `recurrenceDates`, among others); the error says why.',
            },
          },
          required: ['eventId'],
        },
      },
      {
        name: 'create_calendar_event',
        description: `Create an event, repeating when \`recurrenceRule\` is given. A date-only start and end make an all-day event, and end is exclusive: a one-day event on 2026-04-01 has end 2026-04-02. An all-day event is created free and a timed one busy, unless \`transparency\` says otherwise. start and end are both dates or both times, end later than start. A time with no Z or offset is a wall clock in \`timeZone\`, or else the configured zone; one with Z or an offset names its own instant. Both are written in that one zone, so an event whose ends sit in different zones cannot be made here. A wall clock the zone skips when daylight saving starts is moved forward by the gap (02:30 is written as 03:30), unless the event repeats (see \`recurrenceRule\`); one it repeats is read as its first pass. A Z/offset value in the second pass of a repeated hour has no clock there: with both values Z/offset, both are written in UTC; beside a wall clock it is refused. Spellings are as \`start\` gives them. The response gives the stored start and end on the configured clock, each with where it was written: a zone (and its clock there, where not the configured one), UTC, floating, or all-day. ` +
          `An error after which the event may be stored says so and gives the event ID to look for, since another try would make a second event; with participants and notify on, it says they may already have been mailed. Participants are emailed an invitation unless notify: false (see \`notify\`). With no \`reminders\`, the event follows its calendar's default reminders (see \`reminders\`). Text over ${MAX_ICAL_FIELD_KB}KB in a field, more than ${MAX_ICAL_PARTICIPANTS} participants, or over ${MAX_ICAL_TOTAL_KB}KB of text in all is refused, never truncated. ` +
          'A collection broken in the calendar listing cannot be the target: naming it is refused as "Calendar not found", listing the calendars that answered and its path. A write elsewhere succeeds with a trailing "Note:" line containing "' + BROKEN_COLLECTION_PHRASE + '" naming it.',
        inputSchema: {
          type: 'object',
          properties: {
            calendarId: {
              type: 'string',
              description: `Which calendar to create the event in (required). ${CALENDAR_ID_MATCHING_DESC}`,
            },
            title: {
              type: 'string',
              description: `Event title (max ${MAX_ICAL_FIELD_KB}KB); trimmed, and a blank one is refused.`,
            },
            description: {
              type: 'string',
              description: `Event description (optional, max ${MAX_ICAL_FIELD_KB}KB); trimmed, and a blank one is refused.`,
            },
            start: {
              type: 'string',
              description: 'Start: a date for an all-day event, or a time, read as the description says. Only these spellings: 2026-04-07, 2026-04-07T14:00:00, 2026-04-07T14:00:00Z or 2026-04-07T14:00:00+10:00 (or +1000); anything else, such as 2026/04/07 or "April 7 2026", is refused. The day must exist in its month, hours run 00-23 (for 24:00:00 pass 00:00:00 the next day), and the year must stay within 0001-9999 on the clock it is written in.',
            },
            end: {
              type: 'string',
              description: 'End, exclusive: the same spellings as start, a date exactly when start is one, and later than start.',
            },
            location: {
              type: 'string',
              description: `Event location (optional, max ${MAX_ICAL_FIELD_KB}KB); trimmed, and a blank one is refused.`,
            },
            transparency: {
              type: 'string',
              enum: [...TRANSPARENCY_VALUES],
              description: 'Whether the event blocks free/busy: "busy" or "free". Omit for the default the description gives.',
            },
            timeZone: {
              // 'null' stays a valid schema type: it is a real input with its own tailored
              // rejection, which a validating client would otherwise pre-empt with a generic
              // schema-mismatch error.
              type: ['string', 'null'],
              description: `IANA zone name (e.g. "Australia/Sydney") that a start/end with no Z, offset or date-only form is read in, and the event written in. Omitted, the account's configured zone (${CONFIGURED_TIMEZONE}) is used. "floating" writes the times with no zone, so they are that clock time wherever they are read. A zone name must contain a region slash or be "UTC", so an abbreviation such as "EST" is refused, and so is a name this server cannot resolve, such as a Windows zone name a read can return. An Etc/GMT name carries the POSIX sign, the inverse of its offset: "Etc/GMT+10" is UTC-10:00. The zone is written in its canonical IANA spelling ("us/pacific" as "America/Los_Angeles"). Refused beside a value with Z, an offset or a date only, and as null or blank. An event spanning more than a century, starting before 3 January of year 2 or ending in year 10000 or later (UTC) cannot carry a time zone definition and is refused, the error stating the bound.`,
            },
            participants: participantsSchemaProperty(
              `Event participants (optional, at most ${MAX_ICAL_PARTICIPANTS}); this account is added as organizer, and, when they are invited, as an accepted participant. Your own addresses are not written as guests, and an address listed twice is written once.`,
              '',
            ),
            notify: {
              type: ['boolean', 'string'],
              description: lenientBool('Whether the participants are emailed an invitation. Default true: the server invites them as soon as the event is written. false writes each attendee silent (get_calendar_event shows `silent: true`), so the server mails them nothing now and nothing on any later update or delete, until update_calendar_event with notify: true invites them. Ignored without participants. The response says which was asked of the server; it cannot say whether mail went'),
            },
            reminders: remindersSchemaProperty('Omitted, the event follows its calendar\'s default reminders, if the calendar has any, as an event made in Fastmail does; [] makes an event with none.'),
            recurrenceRule: recurrenceRuleSchemaProperty(
              'Makes the event repeat',
              'Once made, update_calendar_event can change one occurrence, one and every later one, or the whole series, and delete_calendar_event can delete the same, but for some single occurrences.',
            ),
          },
          required: ['calendarId', 'title', 'start', 'end'],
        },
      },
      {
        name: 'update_calendar_event',
        description: `Update an event, or part or all of a repeating one. ${CALENDAR_SCOPE_DESC} \`recurrenceRule\` on an event that does not repeat makes it repeat. A field left out is unchanged, and everything else stored is kept. An event someone else organises is refused (answer it with respond_to_calendar_event), except that its \`transparency\` and \`reminders\` can be changed, in a call that passes nothing else but the part of a repeating one; that write mails no one. Adding guests to an event that has none besides you invites them and lists you as an accepted participant unless notify is false; on an event with no organizer it also makes you its organizer. A blank title, description or location is refused; clearFields deletes description, location or transparency. ` +
          `A new time is written in the event's own zone: a wall clock (no Z or offset) is read in \`timeZone\`, or else the configured zone, a Z/offset value names its own instant, and either is written as that instant on the clock of the zone that side is stored in, so "06:00" passed on an Australia/Sydney account for an event stored in Pacific/Auckland is written as 08:00 there. On a floating event a wall clock stays floating, and a Z/offset value is written in the configured zone, or refused if the event repeats. A value for a side stored in UTC stays in UTC with \`series\` or \`fromOccurrence\`, and is otherwise written in the configured zone, or in the named zone the other side keeps, and on an event that does not repeat a UTC side left alone is rewritten to the same instant on that clock (both stay in UTC where that instant is a second pass through a repeated hour). A wall clock the zone skips when daylight saving starts is moved forward, unless the event repeats; one it repeats is read as its first pass; a Z/offset value in the second pass is written in UTC only when both values end up in UTC, and is refused otherwise. Spellings are as \`start\` gives them. ` +
          `A new value must end up in the same form as the start or end it sits beside, passed or stored, with end later than start, so moving an event to another day takes both start and end; ends in two different named zones are ordered by instant, or not at all where either cannot be resolved. An event stored with a length instead of an end keeps it when only start changes, so its end moves too; passing end replaces it. A repeating event, or one made to repeat, always works that way, end alone setting the length; where it ends in another zone than it starts in, or start changes between a date and a time (except with \`series\` or \`fromOccurrence\`), pass both. A stored start or end that is malformed, or in a zone this server cannot resolve, refuses a write into it. Free/busy changes only through \`transparency\` or clearFields, and reminders through \`reminders\`, or where a series switches between all-day and timed. The response gives each side written on the configured clock and where it was written: a zone (and its clock there, where not the configured one), UTC, floating or all-day. ` +
          `Mail follows \`notify\`. A changed or rewritten start resets guests' answers to not answered even with no mail, with \`series\` on each edited occurrence too, but not with \`fromOccurrence\`; the response says how many. Warning: \`participants\` replaces the guest list; a guest who stays keeps everything stored of them (silent or not, their answer unless reset), but for a new name you pass (an empty one removes theirs); your own lines (as organizer, and any alias's) are kept, and participants: [] removes every guest. Text over ${MAX_ICAL_FIELD_KB}KB in a field, more than ${MAX_ICAL_PARTICIPANTS} participants, or over ${MAX_ICAL_TOTAL_KB}KB in all is refused, never cut. ` +
          'A collection broken in the calendar listing was not searched: a copy of the event there is not patched, and a trailing "Note:" line containing "' + BROKEN_COLLECTION_PHRASE + '" names its path; a "Calendar event not found" error carries it too.',
        inputSchema: {
          type: 'object',
          properties: {
            eventId: {
              type: 'string',
              description: 'ID of the event to update.' + CALENDAR_EVENT_ID_DESC + CALENDAR_WRITE_ID_DESC +
                ' On an event that does not repeat and lists any attendee, you included, a new start, end, location or participants is refused where the stored revision number cannot be raised; the error says what can still be changed.',
            },
            occurrence: {
              // 'null' is admitted because it reads as omitted; a validating client would refuse it first.
              type: ['string', 'null'],
              description: 'Change one occurrence of the repeating event eventId names and leave the others as they are: ' + CALENDAR_OCCURRENCE_DESC + CALENDAR_NO_CHANGE_DESC +
                ' Every field applies to that occurrence alone, `start` and `end` being its own new times and `participants` its own guest list. A new start daylight saving skips is kept as given and falls later, as `recurrenceRule` says. A new end it skips, or a start in the second pass of an hour daylight saving repeats, is refused, never moved. A start another occurrence already has is taken, both stay listed, and the response says so; it is refused where the repeat rule is not one create_calendar_event could make. On a floating series new times are plain clocks, and Z, an offset or `timeZone` is refused. ' +
                'On an invitation someone else organises, only `transparency` and `reminders` can change. Some series are refused; the error says why. ' +
                'The calendar server is asked before the write whether the occurrence exists, and after it whether that occurrence, and no other within 14 hours of where it was or went, reads as changed, reminders included. If not, the write is undone and the call fails, unless it was sent with mail on (see `notify`), when it is left as it is. A result can start "Not confirmed" (that check could not be made, or the write gave an error and may not be stored) or "Not as asked" (the write was stored wrongly and was not undone, or not shown to be). Once the write is sent, an error, or a result that starts "Not confirmed" or "Not as asked", carries the record from before it, raw, as `previousICalendar`.',
            },
            fromOccurrence: {
              type: ['string', 'null'],
              description: 'Change one occurrence, not the first, and every later one, as the Fastmail web app\'s "This and all future occurrences" does: they become a series of their own with a new event id, and the original series ends before them. ' +
                'Pass that occurrence\'s `recurrenceId` from list_calendar_events, spelled as `occurrence` is. The change is made to the series from there on, as with `series: true`: `start` and `end` are the times the series is to have at that occurrence, on another date too, with no moveSeriesTo, and the later ones follow. ' +
                'So where that occurrence, or a later one, was edited on its own, each value of its own stays (but for its reminders and free/busy where the series switches between all-day and timed) and it goes along as an edited one; the response names what the one passed here keeps, and a start or length a new zone or all-day form gives it that is neither its own nor the series\', and `occurrence` changes it. Where the series has every value passed already, nothing is written and the response says so, whatever an edited occurrence has. ' +
                'A `start` early enough puts the new series on dates the original still has. The response names each date both then have an occurrence on. ' +
                'Later deleted and edited occurrences go to the new series; which are later goes by the occurrence each stands for, so an earlier one moved past this date stays with the original. With no `recurrenceRule` the new series keeps the rule, with the occurrences left of a count, or the same `until`; the stored rule passed back means the same, and a new one counts from the new series\' start. ' +
                'Refused: the first occurrence, or one with none left before it (use `series`), the last (use `occurrence`), recurrenceRule in clearFields, a series someone else organises, and one whose rule create_calendar_event could not make, among others; the error says why. ' +
                'The response gives the new event id, where the original now ends and what went along. The new series is stored first, and the original is ended only once that one reads back as sent. Where the original then cannot be ended, the new series is removed again, unless it was sent with mail on: both are then left stored. An error that starts "Nothing was changed" means that. A result that starts "Not confirmed" or "Not as asked" says what is known of the two records, how to find out the rest, that occurrences are listed twice while both are in full, and how to finish or go back, and carries the record from before, raw, as `previousICalendar` once the new one was sent. ' +
                'To undo a finished one, delete the new series and give the original its old recurrenceRule with `series: true`; its later deleted and edited occurrences are not restored by that.',
            },
            series: {
              type: ['boolean', 'string'],
              description: lenientBool('true changes every occurrence of the repeating event eventId names. A changed field also changes on an occurrence edited on its own whose value was the series\' old one; one with a value of its own keeps it.' + CALENDAR_NO_CHANGE_DESC + ' ' +
                '`start` and `end` are the first occurrence\'s own new times (get_calendar_event shows them), not a later row\'s. Where that start is stored at a time daylight saving skips, the later time shown for it passed back is no change, and the others stay at the stored time. When `start` moves, deleted occurrences stay deleted at the new time, an edited occurrence whose clock time, in whatever zone it is stored, is not the series\' keeps its start (except one whose start, in whatever zone, and `recurrenceId` are both stored at the later time a skipped hour falls at, which moves with the series), and an `until` in the rule becomes the end of its day, which can let in one more occurrence that day. `timeZone` beside both puts the series in that zone: every occurrence keeps its clock time there, except one stored in a third zone, whose start stays, and the start is on another date only where its clock is. `timeZone` "floating" takes every occurrence off the series\' zone, but one stored in any other form than the series\' stays as it is. ' +
                'A `start` that is a date makes a timed series all-day, and one with a time makes an all-day series timed, in `timeZone` or else the configured zone. Every occurrence then gets the length passed, or with no `end` one day or one hour; free/busy as passed, or free when all-day and busy when timed; and the calendar\'s default reminders for that kind of event in place of its own, or the `reminders` passed. An occurrence edited to a time or length of its own keeps it: in a series made all-day it reads as all-day but any default reminders it gets are those for timed events, and in one made timed an occurrence moved to another date starts at midnight there. ' +
                'Refused: another date than the first occurrence\'s without moveSeriesTo, another named time zone for a series stored in UTC or with an all-day occurrence among timed ones, making all-day, or timed other than on floating time, a series that has an occurrence of that kind already, and a series that lists extra dates, among others; the error says why. ' +
                'The response states a new length or time zone of the series and a moved `until`, each before and after, edited occurrences a new zone puts at another time, the ones a new zone leaves where they were, how many edited occurrences keep a length of their own, and how many starts then have more than one occurrence. The event is read back after the write: a result that starts "Not confirmed" could not be shown to have been stored or not, and it, like an error raised once the write was sent, carries the record from before, raw, as `previousICalendar`'),
            },
            moveSeriesTo: {
              type: ['boolean', 'string'],
              description: lenientBool('Beside series: true, lets `start` put the first occurrence on another date, which moves every occurrence by that many days, except one edited to a time of its own. The rule follows as in the Fastmail web app: weekdays it names are changed for, or joined by, the new start\'s, a "2nd tuesday" becomes the new date\'s own, and `until` keeps its day, even where that is before the new start. The response states the rule before and after, deleted occurrences that come back, and how many occurrences the unmoved `until` leaves where that is fewer or more. A rule this server cannot step needs a new recurrenceRule in the same call. Refused without `series` and `start`'),
            },
            recurrenceRule: recurrenceRuleSchemaProperty(
              'With series: true or fromOccurrence, the new repeat rule of the series or of that part of it; without either, makes an event that does not repeat into a repeating one',
              'A new rule replaces the whole old one, so pass every part of it. Deleted occurrences, and ones edited on their own, stay as stored: an edited one on a date the new rule leaves out still shows. An event stored in UTC is made to repeat only with a new start or end. To stop an event repeating, name recurrenceRule in clearFields.',
            ),
            title: {
              type: 'string',
              description: `New event title (max ${MAX_ICAL_FIELD_KB}KB)`,
            },
            description: {
              type: 'string',
              description: `New event description (max ${MAX_ICAL_FIELD_KB}KB)`,
            },
            start: {
              type: 'string',
              description: 'New start: a date for an all-day event, or a time, read and written as the description says. Only these spellings: 2026-04-07, 2026-04-07T14:00:00, 2026-04-07T14:00:00Z or 2026-04-07T14:00:00+10:00 (or +1000); anything else, such as 2026/04/07 or "April 7 2026", is refused. The day must exist in its month, hours run 00-23 (for 24:00:00 pass 00:00:00 the next day), and the year must stay within 0001-9999 on the clock it is written in.',
            },
            end: {
              type: 'string',
              description: 'New end, exclusive: the same spellings as start, in the same form as the start it sits beside and later than it.',
            },
            location: {
              type: 'string',
              description: `New event location (max ${MAX_ICAL_FIELD_KB}KB)`,
            },
            transparency: {
              type: 'string',
              enum: [...TRANSPARENCY_VALUES],
              description: 'Whether the event blocks free/busy: "busy" or "free". Sets or replaces the stored value; omit to leave it. Not with transparency in clearFields.',
            },
            timeZone: {
              // 'null' stays a valid schema type, as on create_calendar_event.
              type: ['string', 'null'],
              description: 'IANA zone name (e.g. "Australia/Sydney") for a start/end with no Z, offset or date-only form passed in this call. With both start and end it re-zones the event, or the whole series or part `series` or `fromOccurrence` names: both are read and written in it. It is refused for one occurrence of a floating series, unless that one has a zone of its own. With one, it only says how to read that value, which is still written in the event\'s own zone (on a floating event, as the configured clock of that instant). To re-zone, pass both as that zone\'s clock times: a read shows the configured clock, so resending those unchanged moves the event. Refused alone, beside a value with Z, an offset or a date only, and as null or blank. "floating" in place of a name takes the time zone off the event, or the part of a repeating one the call names: pass both start and end, the clock times to store, or neither, to keep the ones it has. For an event or series kept in another named zone, and a series or occurrence kept in UTC, those are on that zone\'s clock, not the clock a read shows, so pass neither unless it is to move; the response gives the start it had where that changed. On an event with no time zone it changes nothing. The name must contain a region slash or be "UTC", so an abbreviation such as "EST" is refused, and so is a name this server cannot resolve, such as a Windows zone name a read can return. An Etc/GMT name carries the POSIX sign, the inverse of its offset: "Etc/GMT+10" is UTC-10:00. The zone is written in its canonical IANA spelling ("us/pacific" as "America/Los_Angeles"). An event spanning more than a century, starting before 3 January of year 2 or ending in year 10000 or later (UTC) cannot carry a time zone definition and is refused, the error stating the bound.',
            },
            participants: participantsSchemaProperty(
              `The new attendee list (at most ${MAX_ICAL_PARTICIPANTS}), replacing the stored one as the description says; omit it to keep the stored list. Your own addresses are not written as guests, so a list of only your own addresses removes every guest, and an address listed twice is written once. Refused on an event holding a guest line this server cannot read. On a repeating event, with \`series\` the list also reaches each occurrence edited on its own whose list was the series', and with \`fromOccurrence\` it is the new series'.`,
              'An attendee who stays keeps whether they are silent; a new one is written silent when notify is off for this call and ordinary when it is on, and notify: true makes every attendee ordinary. A removed attendee who was not silent is sent a cancellation only when notify is on. Omitting participants does not stop mail on an update; notify does.',
            ),
            notify: {
              type: ['boolean', 'string'],
              description: lenientBool('Whether the server\'s scheduling mail runs for this change: invitations, updates and cancellations to the attendees of an event you organise. Omitted, it is on when this change adds guests to an event that has none besides you, and otherwise only when the event has not ended (judged on the end this change leaves) and at least one attendee is mailed, that is, not shown `silent: true` by get_calendar_event. When this change adds no guests, it is off for an event with no organizer. Even on, the server may send nothing for an event that ended long ago. false suppresses this one write\'s mail and marks nothing on the event. true on an event you organise also clears the silent mark from every attendee, which invites them; passed alone, that is an update in itself (not with `fromOccurrence`), and notify alone is otherwise refused as changing nothing. On a repeating event it goes by the guests of the part named and by when that part ends: with `occurrence` that occurrence, otherwise the last occurrence; a series with no end has not ended, nor has one with an occurrence to come before this change that this change leaves without. With `occurrence` or `series`, a change to nothing but `reminders` or `transparency` mails no one, even with true. With `fromOccurrence` both series are mailed to their guests, whatever changes. With mail on, nothing is undone when a write goes wrong, since that would mail them again. A result or error after which the change may be stored, on any event, says that the guests may already have been mailed, and another try can mail them again. The response says what was asked of the server and why; it cannot say whether mail went'),
            },
            reminders: remindersSchemaProperty(
              'The whole list: a stored reminder left out is removed, which is refused unless replaceReminders is true, the refusal listing what would go. ' +
              'Pass get_calendar_event\'s `reminders` back with your change (`default` is ignored; an entry shown `unsupported` goes back exactly as shown): a reminder that stays keeps everything stored on it, and a call that only adds needs no flag. Changing a reminder\'s time or action is removing it and adding another, so it needs the flag. ' +
              'One shown `unsupported` is never removed here and need not be passed. Omitted, the reminders are untouched; [] removes every one this server can write. A call that also changes the event between all-day and timed is refused: make that change first. With `series` or `fromOccurrence` it is taken, unless it also clears recurrenceRule: the list, in the new kind\'s form, then replaces every occurrence\'s reminders without the flag, `unsupported` ones included, and omitted, every occurrence goes on the calendar\'s defaults. ' +
              'Any change to an event that follows its calendar\'s defaults ends that: its reminders become the ones stored on it, the response says so, and nothing else here puts it back. On a repeating event it ends for what the change reaches: one occurrence alone, or with `series` or `fromOccurrence` those occurrences and each edited one that had the series\' reminders, or, on an invitation, none.',
            ),
            replaceReminders: {
              type: ['boolean', 'string'],
              description: lenientBool('Lets `reminders` remove stored reminders; the response then returns each removed one as it was stored. Refused without `reminders`'),
            },
            clearFields: {
              type: ['array', 'string'],
              items: { type: 'string', enum: ['description', 'location', 'transparency', 'recurrenceRule'] },
              description: 'Properties to delete: description, location, transparency, recurrenceRule; a field named here is not also passed as a value. recurrenceRule, only with series: true, stops the event repeating: one event is left, at the first occurrence\'s start, every other occurrence is gone, and the response returns the stored record from before, raw, as `previousICalendar`. Where the first occurrence had been deleted or edited on its own, the event left is that occurrence as the series first had it, and the response says so. The call\'s other changes apply to that event as to one that does not repeat, so its date, its time zone, and all-day or timed can change with it. Clearing transparency deletes the stored free/busy statement and leaves the event busy; on a repeating event already busy it changes nothing.' + LENIENT_LIST_DESC,
            },
          },
          required: ['eventId'],
        },
      },
      {
        name: 'delete_calendar_event',
        description:
          'Delete a calendar event by id, or part or all of a repeating one. ' + CALENDAR_SCOPE_DESC +
          ' Deleting is irreversible: nothing goes to Trash, and for a single event only its id and url are echoed back. A wrong id that names a real single event still deletes it, so call get_calendar_event first if the id might be wrong; that response is the only copy you will have, and it shows who will be mailed.' +
          ' Can send mail, as `notify` says: deleting an event you organise asks the server to email its attendees a cancellation from this account, and deleting an invitation you received asks it to email the organizer a decline, with no send_draft call; pass notify: false to drop one quietly. Where a single event\'s delete can mail someone, an error after which it may be gone says so, and who may already have been mailed, and carries the stored record, raw, as `previousICalendar`.' +
          ' With `series: true`, every occurrence goes, past and future. A series that lists extra dates is refused, except an invitation whose rule gives those dates anyway. The response echoes the stored record, raw, as `previousICalendar`, and says when create_calendar_event cannot make a series with those times and that rule again; one it can make comes back without its deleted and edited occurrences and anything it has no parameter for. The server is asked afterwards whether the event is gone: a first line saying "Not confirmed" means that could not be told, and an error raised once the delete was sent carries `previousICalendar` too.' +
          ' With `occurrence`, that occurrence goes, edited on its own or not, and every other survives. The series keeps its rule and gains an exclusion at the start it gave that occurrence. The series is read again afterwards: where that does not show this occurrence alone gone, the earlier record is put back and the call fails. If it was sent with mail on, and so is not put back, or that could not be shown, or the reading could not be made, the call still returns, its first line saying "Not removed" (the server still lists it, and the exclusion may have removed a different one) or "Not confirmed" (what became of it is unknown). The response, or an error raised once the delete was sent, echoes the stored record before the write, raw, as `previousICalendar`, the only place what an edited occurrence had of its own is kept: create_calendar_event can remake the occurrence from it as a single event outside the series, without anything it has no parameter for, but no tool removes an exclusion, so the occurrence cannot be put back into the series.' +
          ' Of an invitation someone else organises, `occurrence` declines that occurrence instead, as the Fastmail web app does: it is stored as declined with no reminder, nothing is excluded, your answer to the series stays, list_calendar_events goes on listing it, and the organizer may be mailed; "Not declined" or "Not as asked" then takes the place of "Not removed". ' +
          'With `fromOccurrence`, that occurrence and every later one go, edited ones included, and the series ends before them. The response says where the series now ends and how many edited and deleted occurrences were dropped, and echoes the stored record from before, raw, as `previousICalendar`: update_calendar_event with `series: true` and the old recurrenceRule brings the later occurrences back, without those edits, and with the deleted ones listed again. "Not confirmed" and an error mean what they do with `series`.' +
          ' A collection broken in the calendar listing was not searched: a copy with the same id there survives, and a trailing "Note:" line containing "' + BROKEN_COLLECTION_PHRASE + '" names its path; a "Calendar event not found" error carries it too.',
        inputSchema: {
          type: 'object',
          properties: {
            eventId: {
              type: 'string',
              description: 'ID of the event to delete.' + CALENDAR_EVENT_ID_DESC + CALENDAR_WRITE_ID_DESC,
            },
            notify: {
              type: ['boolean', 'string'],
              description: lenientBool('Whether the server\'s scheduling mail runs for this delete: a cancellation to the attendees of an event you organise, or a decline to the organizer of an invitation you received. Omitted, it is on only when the event has not ended and, for an event you organise, at least one attendee is mailed, that is, not shown `silent: true` by get_calendar_event; for an invitation you received it is on until the event ends, unless it leaves mail to another client. Of a repeating invitation, with `occurrence` it is on until that occurrence ends, and with `series` it is on only if you have answered the series (or, where it does not list you, an occurrence that does and is neither ended nor cancelled) and its last occurrence has not ended, as far as can be told; it is off for what the organizer has cancelled. It is off for an event with no organizer, whose attendees were never mailed. Even on, the server may send nothing for an event that ended long ago. false suppresses both the cancellation and the decline. Of a repeating event you organise, with `occurrence` it goes by whether that occurrence has ended, otherwise by whether the last one has. Its guests are sent a cancellation with `series`, and otherwise the series without what was deleted; with mail on nothing is undone when that goes wrong, since it would mail them again. The response says what was asked of the server and why; it cannot say whether mail went'),
            },
            series: {
              type: ['boolean', 'string'],
              description: lenientBool('true deletes every occurrence of the repeating event eventId names. Refused on an event that does not repeat, and beside `occurrence` or `fromOccurrence`'),
            },
            occurrence: {
              // 'null' is admitted because it reads as omitted; a validating client would refuse it first.
              type: ['string', 'null'],
              description: 'Delete one occurrence of the repeating event eventId names: ' + CALENDAR_OCCURRENCE_DESC + ' It never falls back to deleting the whole event. Refused, with nothing deleted: the only occurrence left (use `series`), one with no other found within about 8 years of it (8 times the interval on a yearly rule), one not at the series\' own time of day, and a series with `recurrenceDates` its rule does not give anyway, among others; the error says why.',
            },
            fromOccurrence: {
              type: ['string', 'null'],
              description: 'Delete one occurrence of the repeating event eventId names and every later one: pass that occurrence\'s `recurrenceId`, spelled as `occurrence` is. Edited and floating ones are taken. Which are later goes by the occurrence each edited one stands for, so an earlier one moved past this date stays. Refused, with nothing deleted: the first occurrence, or one with none left before it (use `series`), the last (use `occurrence`, unless the error names another way), a series someone else organises, and one whose repeat rule create_calendar_event could not make, among others; the error says why. null reads as omitted.',
            },
          },
          required: ['eventId'],
        },
      },
      {
        name: 'respond_to_calendar_event',
        description:
          'Answer an invitation in this account\'s calendar: accepted, declined or tentative.' +
          ' Sends mail: Fastmail\'s calendar server emails the organizer your reply as soon as it is written, one email for each of your addresses it answers, with no send_draft call.' +
          ' A repeating invitation is answered one part at a time: `occurrence` for one occurrence, or `series: true` for all; neither or both is refused, and so is either on an event that does not repeat. An answer to one occurrence leaves your answer to the series as it is. An answer to all does not change an occurrence you had given another answer by itself, and `keptAnswers` counts those.' +
          ' Only your own attendee status changes, with a few marks kept beside an answer to a repeating one; everything else stays as stored. Each of this account\'s calendar addresses the invitation lists is answered. Answering with the status you already have writes and sends nothing and returns `unchanged: true`; otherwise `answered` lists the addresses answered.' +
          ' Refused, with nothing written: an event or occurrence that has ended, an event that cannot be placed in time, your own event, one with no organizer, one not listing you, a cancelled one, and one whose organizer or your line leaves scheduling to another client.' +
          ' An answer to a repeating event is read back: `unconfirmed` in place of `answered` means it was not shown to be stored as asked, and holds what is known in `failure` and the stored record from before, raw, in `previousICalendar`, as an error raised once it was sent also does. Nothing is written back then, and the organizer may already have been mailed.' +
          ' A collection broken in the calendar listing was not searched: the copy found is answered, with a trailing "Note:" line containing "' + BROKEN_COLLECTION_PHRASE + '" naming its path; a "Calendar event not found" error carries it too.',
        inputSchema: {
          type: 'object',
          properties: {
            eventId: {
              type: 'string',
              description: 'ID of the event to answer.' + CALENDAR_EVENT_ID_DESC + CALENDAR_WRITE_ID_DESC,
            },
            response: {
              type: 'string',
              enum: ['accepted', 'declined', 'tentative'],
              description: 'Your answer. Read in any case.',
            },
            occurrence: {
              // 'null' is admitted because it reads as omitted; a validating client would refuse it first.
              type: ['string', 'null'],
              description: 'Answer one occurrence of the repeating invitation eventId names: ' + CALENDAR_OCCURRENCE_DESC,
            },
            series: {
              type: ['boolean', 'string'],
              description: lenientBool('true answers every occurrence of the repeating invitation eventId names'),
            },
          },
          required: ['eventId', 'response'],
        },
      },
];
