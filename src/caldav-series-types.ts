import type { CalendarRecurrenceRule } from './caldav-types.js';
import type { CalendarReminder, coerceReminders } from './calendar-reminders.js';
import type { InvalidInputError } from './coerce.js';

/** What a call asks of a whole series beside the fields a single event takes. */
export interface WholeSeriesRequest {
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
export interface SeriesShift {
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

export interface PastEnd {
  /** The rule's end as a read shows it. */
  until: string;
  /** How many edited occurrences the server lists: those that stand for one at the first start or after it, wherever they start themselves. */
  edited: number;
  /** The first occurrence is deleted, or edited to another start, so Fastmail is not known to show the series. */
  firstGone?: true;
}

/** A series' change of zone (#146), null standing for none, since a stored zone can have any name. */
export interface ZoneChange {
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
export interface KindSwitch {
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

export interface OtherDates {
  count: number;
  atLeast?: true;
  /** The first of them: the date a listing showed, and the one it is on now. */
  first: Array<{ of: string; start: string }>;
  isMoved?: true;
}

/** What moving a series to another date does that its caller may not expect (#146). */
export interface DateMove {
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

export interface Recount {
  before: number;
  after: number;
  until: string;
}

/** The deleted and edited occurrences of a series that a write does away with. */
export interface DroppedParts {
  exclusions: number;
  edited: number;
  /** What had become of the first occurrence, where a repeat taken off leaves it as the series first had it. */
  firstWas?: 'deleted' | 'edited' | 'unknown';
}

// ---- an occurrence and every later one (#146) ----

/** Where a series that was cut short ends: after so many occurrences, deleted ones counted, or at a time as a read shows it. */
export type SeriesEnd = { count: number } | { until: string };

/** A write to an occurrence and every later one, as its plan and its result tell it. */
export interface FromOccurrence {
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

// ---- the guests of a repeating event (#146) ----

/** What a call on a repeating event asks of its guests, with what the record's people are judged by. */
export interface SeriesPeopleRequest {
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

/** Why a write may not be made, or this account's addresses where the record names an organizer. */
export type PeopleGate = { reason: string } | { own?: Map<string, string>; /** One other person organises the whole of it. */ isReceived?: true };

/** What a call asks of a series, before its record is read. */
export type AskedOfSeries = Pick<WholeSeriesRequest, 'rule' | 'endsRepeat' | 'moveSeriesTo' | 'reminders' | 'replaceReminders'> & { notify: boolean | undefined };
