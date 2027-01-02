// Reminders on a calendar event (#200): the `reminders` parameter, what a stored VALARM
// reads as, and which stored alarms a write keeps, adds and removes. Pure: `caldav-event-reminders.ts`
// owns the text surgery. What Fastmail does with each shape is measured in
// docs/fastmail-action-availability.md.

import { InvalidInputError, describeUntrusted, joinCapped, toolJson } from './coerce.js';
import { splitPropertyLine } from './ical-line.js';

export type ReminderUnit = 'minutes' | 'hours' | 'days' | 'weeks';

/**
 * A reminder as `get_calendar_event` shows it, in one of three forms: on a timed event
 * `amount`, `unit` and `when`; on an all-day event `daysBefore` and `at`; and `trigger`, as
 * stored, on one marked `unsupported`. The first two are also the write shape.
 */
export interface CalendarReminder {
  amount?: number;
  unit?: ReminderUnit;
  /** Absent when `amount` is 0: the reminder is at the start (or the end) itself. */
  when?: 'before' | 'after';
  /** 0 is the day the event starts. */
  daysBefore?: number;
  /** 24-hour `HH:MM` on that day. */
  at?: string;
  /** `display` or `email`; the stored action, lower-cased, when unsupported. */
  action: string;
  /** Set when a timed reminder counts from the event's end. */
  relativeTo?: 'end';
  /** The server supplies this one from the calendar's default reminders. */
  default?: true;
  /** This server cannot write this reminder, so it never removes it. */
  unsupported?: true;
  /** The stored TRIGGER value of an unsupported reminder. */
  trigger?: string;
}

/**
 * How far a reminder is from the event's start (or end), both parts negative for before it.
 * A stored duration has both; one that is read, matched or written has been through
 * `clientOffset`, which leaves at most one of them set.
 */
export interface ReminderOffset { days: number; seconds: number }

/**
 * One entry of the `reminders` parameter, validated. `form` is the event frame the entry was
 * written for, which `assertReminderForms` holds it to.
 */
export type ReminderSpec =
  | { form: 'timed' | 'allDay'; offset: ReminderOffset; action: string; relativeTo?: 'end' }
  /** Passed back from a read: matches a stored unsupported reminder and nothing else. */
  | { form: 'unsupported'; trigger: string; action: string; relativeTo?: 'end' };

export type WritableReminderSpec = Exclude<ReminderSpec, { form: 'unsupported' }>;

/** A stored VALARM, classified. `key` is set exactly when this server could write it back. */
export interface StoredReminder {
  reminder: CalendarReminder;
  key?: string;
}

/**
 * About twice the most alarms found on one resource when the account behind
 * docs/fastmail-action-availability.md was surveyed (9).
 */
export const MAX_REMINDERS = 20;

const MINUTE = 60, HOUR = 3600, DAY = 86400;
const UNIT_NAMES: Record<string, ReminderUnit> = {
  minute: 'minutes', minutes: 'minutes', hour: 'hours', hours: 'hours', day: 'days', days: 'days', week: 'weeks', weeks: 'weeks',
};
const WRITABLE_ACTIONS = new Set(['display', 'email']);
const ENTRY_KEYS = new Set(['amount', 'unit', 'when', 'daysBefore', 'at', 'action', 'relativeTo', 'default', 'unsupported', 'trigger']);
const TIMED_SHAPE = '{ amount, unit, when? }';
const ALL_DAY_SHAPE = '{ daysBefore, at }';
const TIMED_HELP = `${TIMED_SHAPE}, such as { amount: 30, unit: "minutes" } for 30 minutes before the start`;
const ALL_DAY_HELP = `${ALL_DAY_SHAPE}, such as { daysBefore: 1, at: "09:00" } for 9am the day before`;

// RFC 5545 §3.3.6 dur-value: weeks alone, or days and/or a time part, which is never a bare T.
const DURATION = /^([+-]?)P(?:(\d+)W|(?:(\d+)D)?(?:T(?=\d)(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?)?)$/;

/** A stored duration's two parts, or undefined when it is not one. A week is 7 days. */
export function parseDuration(value: string): ReminderOffset | undefined {
  const m = DURATION.exec(value.trim().toUpperCase());
  if (!m) return undefined;
  const [, sign, weeks, days, hours, minutes, seconds] = m;
  if (weeks === undefined && days === undefined && hours === undefined && minutes === undefined && seconds === undefined) return undefined;
  const signed = (n: number) => (sign === '-' && n > 0 ? -n : n);
  return {
    days: signed(Number(weeks ?? 0) * 7 + Number(days ?? 0)),
    seconds: signed(Number(hours ?? 0) * HOUR + Number(minutes ?? 0) * MINUTE + Number(seconds ?? 0)),
  };
}

/**
 * The offset as the Fastmail client counts it, or undefined for a part of a minute: a day is
 * 24 hours, so a whole number of days is days however it was given and anything else is a
 * time. The client stores 24 hours and 1440 minutes as `-P1D` and 48 hours as `-P2D`
 * (measured, docs/fastmail-action-availability.md).
 */
export function clientOffset(offset: ReminderOffset): ReminderOffset | undefined {
  return offset.seconds % MINUTE === 0 ? movedOffset(offset, 0) : undefined;
}

/** `offset` and `seconds` more, in whole days where it comes to those, else as a time. */
export function movedOffset(offset: ReminderOffset, seconds: number): ReminderOffset {
  const total = offset.days * DAY + offset.seconds + seconds;
  return total % DAY === 0 ? { days: total / DAY, seconds: 0 } : { days: 0, seconds: total };
}

/**
 * A `clientOffset` as the Fastmail client writes it: days in weeks when they divide, a time
 * in hours and minutes, and `PT0S` for none. A `movedOffset` can have seconds too.
 */
export function formatDuration(offset: ReminderOffset): string {
  const days = Math.abs(offset.days), time = Math.abs(offset.seconds);
  if (days === 0 && time === 0) return 'PT0S';
  const sign = offset.days < 0 || offset.seconds < 0 ? '-' : '';
  if (days !== 0) return days % 7 === 0 ? `${sign}P${days / 7}W` : `${sign}P${days}D`;
  const hours = Math.floor(time / HOUR), minutes = Math.floor((time % HOUR) / MINUTE), seconds = time % MINUTE;
  return `${sign}PT${hours ? `${hours}H` : ''}${minutes ? `${minutes}M` : ''}${seconds ? `${seconds}S` : ''}`;
}

const clock = (secondsIntoDay: number) =>
  `${String(Math.floor(secondsIntoDay / HOUR)).padStart(2, '0')}:${String((secondsIntoDay % HOUR) / MINUTE).padStart(2, '0')}`;

/**
 * The plain fields a `clientOffset` reads as on an event of that frame, or undefined when the form cannot say it: on an
 * all-day event a time after the day it starts, or one counted from its end.
 */
export function plainFields(offset: ReminderOffset, allDay: boolean, relativeTo?: 'end'): Pick<CalendarReminder, 'amount' | 'unit' | 'when' | 'daysBefore' | 'at'> | undefined {
  if (allDay) {
    if (relativeTo === 'end') return undefined;
    const total = offset.days * DAY + offset.seconds;
    const intoDay = ((total % DAY) + DAY) % DAY;
    const daysBefore = (intoDay - total) / DAY;
    return daysBefore < 0 ? undefined : { daysBefore, at: clock(intoDay) };
  }
  const days = Math.abs(offset.days), time = Math.abs(offset.seconds);
  if (days === 0 && time === 0) return { amount: 0, unit: 'minutes' };
  const when = offset.days < 0 || offset.seconds < 0 ? 'before' : 'after';
  if (days !== 0) return days % 7 === 0 ? { amount: days / 7, unit: 'weeks', when } : { amount: days, unit: 'days', when };
  return time % HOUR === 0 ? { amount: time / HOUR, unit: 'hours', when } : { amount: time / MINUTE, unit: 'minutes', when };
}

const reminderKey = (action: string, relativeTo: 'end' | undefined, offset: ReminderOffset): string =>
  `${action}|${relativeTo ?? 'start'}|${offset.days}d|${offset.seconds}s`;

/** A whole number of at least 0, from a number or a string of digits. */
function wholeNumber(value: unknown): number | undefined {
  const n = typeof value === 'number' ? value : typeof value === 'string' && /^\d+$/.test(value.trim()) ? Number(value) : NaN;
  return Number.isSafeInteger(n) && n >= 0 ? n : undefined;
}

/**
 * The `reminders` parameter as a list, or undefined when it was not passed. A blank string is
 * "not passed", never the empty list, which on an update removes reminders. Entries are built
 * fresh from the validated keys; `default` is read-only and dropped.
 */
export function coerceReminders(value: unknown): ReminderSpec[] | undefined {
  if (value === undefined || value === null) return undefined;
  const shapeError = () => new InvalidInputError(`reminders must be an array of ${TIMED_SHAPE} objects, or ${ALL_DAY_SHAPE} on an all-day event.`);
  let list: unknown = value;
  if (typeof value === 'string') {
    if (!value.trim()) return undefined;
    try { list = JSON.parse(value); } catch { throw shapeError(); }
  }
  if (!Array.isArray(list)) throw shapeError();
  if (list.length > MAX_REMINDERS) {
    throw new InvalidInputError(`reminders has ${list.length} entries; at most ${MAX_REMINDERS} are accepted.`);
  }
  return list.map((item, i) => {
    const at = `reminders[${i}]`;
    if (typeof item !== 'object' || item === null || Array.isArray(item)) {
      throw new InvalidInputError(`${at} must be an object: ${TIMED_HELP}, or on an all-day event ${ALL_DAY_HELP}.`);
    }
    const entry = item as Record<string, unknown>;
    const unknown = Object.keys(entry).filter(k => !ENTRY_KEYS.has(k));
    if (unknown.length > 0) {
      throw new InvalidInputError(`${at} has unknown key(s): ${joinCapped(unknown.map(k => `"${describeUntrusted(k)}"`))}. Valid: amount, unit, when, daysBefore, at, action, relativeTo.`);
    }
    const action = entry.action === undefined ? 'display' : entry.action;
    if (typeof action !== 'string') throw new InvalidInputError(`${at}.action must be "display" or "email".`);
    const normalizedAction = action.trim().toLowerCase();
    if (entry.relativeTo !== undefined && entry.relativeTo !== 'start' && entry.relativeTo !== 'end') {
      throw new InvalidInputError(`${at}.relativeTo must be "start" or "end".`);
    }
    const relativeTo = entry.relativeTo === 'end' ? { relativeTo: 'end' as const } : {};
    if (entry.unsupported === true) {
      // An empty string is what a stored reminder with no TRIGGER line is shown with.
      if (typeof entry.trigger !== 'string') {
        throw new InvalidInputError(`${at} is marked unsupported and has no 'trigger': pass the entry as get_calendar_event showed it.`);
      }
      return { form: 'unsupported' as const, trigger: entry.trigger.trim(), action: normalizedAction, ...relativeTo };
    }
    if (entry.trigger !== undefined) {
      throw new InvalidInputError(`${at}.trigger cannot set a reminder. Give ${TIMED_HELP}, or on an all-day event ${ALL_DAY_HELP}.`);
    }
    if (!WRITABLE_ACTIONS.has(normalizedAction)) throw new InvalidInputError(`${at}.action must be "display" or "email".`);
    const timed = entry.amount !== undefined || entry.unit !== undefined || entry.when !== undefined;
    const allDay = entry.daysBefore !== undefined || entry.at !== undefined;
    if (timed === allDay) {
      throw new InvalidInputError(`${at} must be ${TIMED_HELP}, or on an all-day event ${ALL_DAY_HELP}${timed ? ', never both forms at once' : ''}.`);
    }
    if (allDay) {
      const daysBefore = wholeNumber(entry.daysBefore);
      if (daysBefore === undefined) throw new InvalidInputError(`${at}.daysBefore must be a whole number of days, 0 for the day the event starts.`);
      const time = typeof entry.at === 'string' ? /^([01]?\d|2[0-3]):([0-5]\d)$/.exec(entry.at.trim()) : null;
      if (!time) throw new InvalidInputError(`${at}.at must be a 24-hour clock time such as "09:00" or "17:30".`);
      if (relativeTo.relativeTo) throw new InvalidInputError(`${at}.relativeTo cannot go with daysBefore: an all-day reminder is placed on a day, at a clock time.`);
      const offset = clientOffset({ days: 0, seconds: Number(time[1]) * HOUR + Number(time[2]) * MINUTE - daysBefore * DAY })!;
      return { form: 'allDay' as const, offset, action: normalizedAction };
    }
    const amount = wholeNumber(entry.amount);
    if (amount === undefined) throw new InvalidInputError(`${at}.amount must be a whole number, 0 for a reminder at the start itself.`);
    const unit = typeof entry.unit === 'string' ? UNIT_NAMES[entry.unit.trim().toLowerCase()] : undefined;
    if (unit === undefined) throw new InvalidInputError(`${at}.unit must be "minutes", "hours", "days" or "weeks".`);
    const when = entry.when === undefined ? 'before' : typeof entry.when === 'string' ? entry.when.trim().toLowerCase() : '';
    if (when !== 'before' && when !== 'after') throw new InvalidInputError(`${at}.when must be "before" or "after".`);
    const signed = when === 'before' && amount > 0 ? -amount : amount;
    const offset = clientOffset(unit === 'weeks' ? { days: signed * 7, seconds: 0 }
      : unit === 'days' ? { days: signed, seconds: 0 }
        : { days: 0, seconds: signed * (unit === 'hours' ? HOUR : MINUTE) })!;
    return { form: 'timed' as const, offset, action: normalizedAction, ...relativeTo };
  });
}

/**
 * Refuse an entry written for the other frame: `{ amount, unit }` on an all-day event would
 * count from midnight, and `{ daysBefore, at }` has no day to stand on in a timed one.
 */
export function assertReminderForms(specs: ReminderSpec[], allDay: boolean): void {
  specs.forEach((spec, i) => {
    if (spec.form === 'timed' && allDay) {
      throw new InvalidInputError(`reminders[${i}] gives amount and unit, and this event is all-day: give ${ALL_DAY_HELP}.`);
    }
    if (spec.form === 'allDay' && !allDay) {
      throw new InvalidInputError(`reminders[${i}] gives daysBefore and at, and this event is not all-day: give ${TIMED_HELP}.`);
    }
  });
}

/** The entries of a new event's list, each refused unless this server can write it in that frame. */
export function newEventReminders(specs: ReminderSpec[], allDay: boolean): WritableReminderSpec[] {
  const unwritable = specs.findIndex(spec => spec.form === 'unsupported');
  if (unwritable !== -1) {
    throw new InvalidInputError(`reminders[${unwritable}] is marked unsupported; a new event takes only reminders this server can write.`);
  }
  assertReminderForms(specs, allDay);
  return specs as WritableReminderSpec[];
}

/** A validated entry in the shape a read shows it, for the approval preview. */
export function specReminder(spec: ReminderSpec): CalendarReminder {
  if (spec.form === 'unsupported') {
    return { action: spec.action, ...(spec.relativeTo ? { relativeTo: spec.relativeTo } : {}), unsupported: true, trigger: spec.trigger };
  }
  return { ...plainFields(spec.offset, spec.form === 'allDay', spec.relativeTo), action: spec.action, ...(spec.relativeTo ? { relativeTo: spec.relativeTo } : {}) };
}

/** A reminder in words, for a person approving the call. The stored text in it is untrusted. */
export function describeReminder(reminder: CalendarReminder): string {
  const how = reminder.action === 'display' ? 'pop-up' : reminder.action;
  const mark = reminder.default ? ' (calendar default)' : '';
  if (reminder.unsupported) return `${how || 'unknown'} reminder this server cannot write (${reminder.trigger})${mark}`;
  if (reminder.daysBefore !== undefined) {
    const day = reminder.daysBefore === 0 ? 'on the day' : `${reminder.daysBefore} ${reminder.daysBefore === 1 ? 'day' : 'days'} before`;
    return `${how} ${day} at ${reminder.at}${mark}`;
  }
  const edge = reminder.relativeTo === 'end' ? 'end' : 'start';
  if (reminder.amount === 0) return `${how} at the ${edge}${mark}`;
  const unit = reminder.amount === 1 ? reminder.unit!.slice(0, -1) : reminder.unit;
  return `${how} ${reminder.amount} ${unit} ${reminder.when}${edge === 'end' ? ' the end' : ''}${mark}`;
}

/** The lines that say which stored copy of a reminder this is, or that it was dismissed, not what it does. */
export const REMINDER_COPY_PROPERTIES: ReadonlySet<string> = new Set(['UID', 'X-JMAP-ID', 'ACKNOWLEDGED']);

// Properties a reminder this server writes, or the Fastmail client writes, can carry without
// meaning anything this server would lose the ability to restore.
const PLAIN_PROPERTIES = new Set([...REMINDER_COPY_PROPERTIES, 'ACTION', 'TRIGGER', 'X-JMAP-DEFAULT-ALARM', 'DESCRIPTION', 'SUMMARY', 'ATTENDEE']);

interface PropertyLine {
  name: string;
  params: string[];
  value: string;
  /**
   * Whitespace beside the name or a parameter's name, or at either end of a TRIGGER parameter: not a well-formed line
   * (#289). Not set for whitespace beside a TRIGGER parameter's `=`, which `classifyAlarm`'s exact match refuses.
   */
  padded: boolean;
}

function splitLine(line: string): PropertyLine | undefined {
  const split = splitPropertyLine(line);
  if (split === undefined) return undefined;
  const [rawName, ...params] = split.head;
  const name = rawName.trim().toUpperCase();
  const isPadded = (text: string) => text !== text.trim();
  // Another property's parameter value can hold whitespace legally: ATTENDEE;CN=Me :mailto:me@example.com.
  const padded = isPadded(rawName) || params.some(p => isPadded(name === 'TRIGGER' ? p : p.split('=', 1)[0]));
  return { name, params: params.map(p => p.trim().toUpperCase()), value: split.value.trim(), padded };
}

/**
 * Classify one stored VALARM from its unfolded lines, BEGIN and END excluded, on an event of
 * the frame `allDay` gives. It is writable (`key` set) only when every line is one this server
 * could write back (see `PLAIN_PROPERTIES`; an email reminder must go to `login` alone) and
 * its offset reads in plain fields. `nested` says the alarm holds a component. `startsAt` is how
 * many seconds into its day an all-day event's stored start is, which its offsets count from.
 */
export function classifyAlarm(lines: string[], login: string, followsDefaults: boolean, nested: boolean, allDay: boolean, startsAt = 0): StoredReminder {
  const props = lines.filter(l => l.trim() !== '').map(splitLine);
  const all = (name: string) => props.filter((p): p is PropertyLine => p?.name === name);
  const [actionLine] = all('ACTION');
  const [triggerLine] = all('TRIGGER');
  const action = (actionLine?.value ?? '').toLowerCase();
  const trigger = triggerLine?.value ?? '';
  const relativeTo = triggerLine?.params.includes('RELATED=END') ? { relativeTo: 'end' as const } : {};
  const isDefault = followsDefaults && all('X-JMAP-DEFAULT-ALARM').some(p => p.value.toUpperCase() === 'TRUE');
  const attendees = all('ATTENDEE');
  const plain = !nested
    && props.every(p => p !== undefined && !p.padded && PLAIN_PROPERTIES.has(p.name))
    && all('ACTION').length === 1 && all('TRIGGER').length === 1
    && WRITABLE_ACTIONS.has(action)
    && triggerLine.params.every(p => p === 'RELATED=START' || p === 'RELATED=END' || p === 'VALUE=DURATION')
    && (action === 'email'
      ? attendees.length === 1 && attendees[0].value.toLowerCase() === `mailto:${login.toLowerCase()}`
      : attendees.length === 0);
  const stored = plain ? parseDuration(trigger) : undefined;
  const offset = stored && clientOffset({ days: stored.days, seconds: stored.seconds + startsAt });
  const fields = offset && plainFields(offset, allDay, relativeTo.relativeTo);
  const marks = isDefault ? { default: true as const } : {};
  if (!offset || !fields) {
    return { reminder: { action, ...relativeTo, ...marks, unsupported: true, trigger } };
  }
  return { reminder: { ...fields, action, ...relativeTo, ...marks }, key: reminderKey(action, relativeTo.relativeTo, offset) };
}

export interface ReminderPlan {
  /** Indexes into the stored list of the alarms the write removes. */
  remove: number[];
  /** Entries with no stored partner, in the order passed. */
  add: WritableReminderSpec[];
  /** Stored reminders this server cannot write, all kept. */
  unsupportedKept: number;
}

/** A `reminders` list that would remove a stored reminder, passed without `replaceReminders`. */
export class ReminderRemovalError extends InvalidInputError {
  /** The reminders that would go, as a read shows them. */
  readonly wouldRemove: CalendarReminder[];
  constructor(message: string, wouldRemove: CalendarReminder[]) {
    super(message);
    this.wouldRemove = wouldRemove;
  }
}

/**
 * Which stored alarms a `reminders` list keeps, adds and removes. Each passed entry takes one
 * stored partner of the same action, edge and offset, so stored duplicates are matched
 * one for one. An unsupported stored reminder is never removed and need not be passed.
 * Removing a writable one is refused without `replace`, naming what would go so the retry can
 * keep it (docs/conventions.md, "Writing a record the tool can only partly see").
 */
export function planReminders(stored: StoredReminder[], wanted: ReminderSpec[], replace: boolean): ReminderPlan {
  const taken = new Set<number>();
  const add: WritableReminderSpec[] = [];
  wanted.forEach((spec, i) => {
    const partner = stored.findIndex((s, at) => !taken.has(at) && (spec.form === 'unsupported'
      ? s.key === undefined && s.reminder.trigger === spec.trigger && s.reminder.action === spec.action && s.reminder.relativeTo === spec.relativeTo
      : s.key === reminderKey(spec.action, spec.relativeTo, spec.offset)));
    if (partner !== -1) taken.add(partner);
    else if (spec.form === 'unsupported') {
      throw new InvalidInputError(`reminders[${i}] is marked unsupported and matches no reminder stored on this event; an unsupported reminder can be kept, never added.`);
    } else add.push(spec);
  });
  const remove = stored.flatMap((s, at) => (s.key !== undefined && !taken.has(at) ? [at] : []));
  if (remove.length > 0 && !replace) {
    const going = remove.map(at => stored[at].reminder);
    throw new ReminderRemovalError(
      `This would remove ${remove.length === 1 ? 'a reminder' : `${remove.length} reminders`} stored on the event: `
      + `${toolJson(going)}. Nothing was changed. `
      + 'Pass them in reminders as well to keep them, or pass replaceReminders: true to remove them.',
      going,
    );
  }
  return { remove, add, unsupportedKept: stored.filter(s => s.key === undefined).length };
}

/**
 * The unfolded lines of a new VALARM, exactly as the Fastmail web client writes one
 * (docs/fastmail-action-availability.md). An email reminder goes to `login` and, as the
 * client's does, carries no SUMMARY or DESCRIPTION though RFC 5545 §3.6.6 asks for both: the
 * server composes the mail, and text written here could only replace what it would say. `startsAt`
 * is as `classifyAlarm` takes it, in whole minutes.
 */
export function reminderLines(spec: WritableReminderSpec, login: string, uid: string, startsAt = 0): string[] {
  return [
    'BEGIN:VALARM',
    `UID:${uid}`,
    `TRIGGER;RELATED=${spec.relativeTo === 'end' ? 'END' : 'START'}:${formatDuration(clientOffset({ days: spec.offset.days, seconds: spec.offset.seconds - startsAt })!)}`,
    `ACTION:${spec.action.toUpperCase()}`,
    spec.action === 'email' ? `ATTENDEE:mailto:${login}` : 'DESCRIPTION:Reminder',
    'END:VALARM',
  ];
}
