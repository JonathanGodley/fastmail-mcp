import type { DAVCalendarObject } from 'tsdav';
import type { DroppedParts, FromOccurrence, ReminderChanges, ReminderOutcome, SeriesShift } from './caldav-series-types.js';
import type { BrokenCollections, CalendarEvent, CalendarEventCopy, CalendarRecurrenceRule, CalendarZoneWriteInfo, SchedulingFacts, SchedulingRole, UnusableCopy } from './caldav-types.js';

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

/** What became of a write, by a read after it; `held` is what that read gave. */
export type JudgedWrite =
  | { state: 'done'; held?: DAVCalendarObject }
  /** The server said no; with `readsRefusal`, a read has also shown the record as it was, or not there where it was to be created. */
  | { state: 'refused'; message: string; isChanged?: true }
  /** The record is as it was, or not there where it was to be created, but the write may still land. */
  | { state: 'unchanged'; sendError?: Error; isChanged?: true }
  /** `isChanged`, above: of a delete, the record is still there but not as it was. */
  | { state: 'unknown'; why: string; sendError?: Error; held?: DAVCalendarObject };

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
export interface NoChange {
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

/** A skipped start: when it really falls, as a read shows it, and the clock stored, in its zone. */
export interface SkippedStart { falls: string; clock: string; zone: string }

/** What one call on a series asks of the server's scheduling, for every request it makes. */
export interface SeriesMail {
  /** The requests go with scheduling on, so that nothing may be written back after the first of them. */
  isOn: boolean;
  outcome?: SchedulingOutcome;
  /** The ORGANIZER line for each block without one: the server mails for a record only if its first block has it (derived from the Cyrus source, `add_attendees`). */
  organizer?: string;
  plan: Omit<WritePlan, 'reminders'>;
  /** The series is an invitation, so that its organizer is the one who can be mailed. */
  isReceived?: true;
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
