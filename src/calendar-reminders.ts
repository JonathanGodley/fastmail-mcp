// Reminders on a calendar event (#200): the `reminders` parameter, what a stored VALARM reads
// as, and which stored alarms a write keeps, adds and removes. Pure: `caldav-client.ts` owns
// the text surgery. What Fastmail does with each shape is measured in
// docs/fastmail-action-availability.md.

import { InvalidInputError, describeUntrusted, joinCapped, toolJson } from './coerce.js';

/** A reminder as `get_calendar_event` shows it. The first three keys are also the write shape. */
export interface CalendarReminder {
  /** The iCalendar duration, signed: `-PT30M` is 30 minutes before. As stored when unsupported. */
  trigger: string;
  /** `display` or `email`; the stored action, lower-cased, when unsupported. */
  action: string;
  /** Set when the trigger counts from the event's end. */
  relativeTo?: 'end';
  /** The server supplies this one from the calendar's default reminders. */
  default?: true;
  /** This server cannot write this reminder, so it never removes it. */
  unsupported?: true;
}

/** One entry of the `reminders` parameter, validated. */
export interface ReminderSpec {
  trigger: string;
  action: string;
  relativeTo?: 'end';
  /** Passed back from a read: matches a stored unsupported reminder and nothing else. */
  unsupported?: true;
}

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

const WRITABLE_ACTIONS = new Set(['display', 'email']);
const ENTRY_KEYS = new Set(['trigger', 'action', 'relativeTo', 'default', 'unsupported']);
const ENTRY_SHAPE = '{ trigger, action?, relativeTo? }';
const TRIGGER_HELP = 'a signed iCalendar duration such as "-PT30M" (30 minutes before), "-P1D" (a day before) or "PT0S" (at the start)';

// RFC 5545 §3.3.6 dur-value: weeks alone, or days and/or a time part, which is never a bare T.
const DURATION = /^([+-]?)P(?:(\d+)W|(?:(\d+)D)?(?:T(?=\d)(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?)?)$/;

/**
 * A duration as (sign, days, seconds), or undefined when it is not one. Days stay apart from
 * the time part because a day is nominal (§3.3.6): `-P1D` and `-PT24H` differ across a
 * daylight-saving change, while `-PT60M` and `-PT1H` never do.
 */
export function durationKey(value: string): string | undefined {
  const m = DURATION.exec(value.trim().toUpperCase());
  if (!m) return undefined;
  const [, sign, weeks, days, hours, minutes, seconds] = m;
  if (weeks === undefined && days === undefined && hours === undefined && minutes === undefined && seconds === undefined) return undefined;
  const totalDays = Number(weeks ?? 0) * 7 + Number(days ?? 0);
  const totalSeconds = Number(hours ?? 0) * 3600 + Number(minutes ?? 0) * 60 + Number(seconds ?? 0);
  const negative = sign === '-' && (totalDays > 0 || totalSeconds > 0);
  return `${negative ? '-' : '+'}${totalDays}d${totalSeconds}s`;
}

const reminderKey = (action: string, relativeTo: 'end' | undefined, trigger: string): string | undefined => {
  const duration = durationKey(trigger);
  return duration === undefined ? undefined : `${action}|${relativeTo ?? 'start'}|${duration}`;
};

/**
 * The `reminders` parameter as a list, or undefined when it was not passed. A blank string is
 * "not passed", never the empty list, which on an update removes reminders. Entries are built
 * fresh from the validated keys; `default` is read-only and dropped.
 */
export function coerceReminders(value: unknown): ReminderSpec[] | undefined {
  if (value === undefined || value === null) return undefined;
  const shapeError = () => new InvalidInputError(`reminders must be an array of ${ENTRY_SHAPE} objects.`);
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
    if (typeof item !== 'object' || item === null || Array.isArray(item)) {
      throw new InvalidInputError(`reminders[${i}] must be an object ${ENTRY_SHAPE}.`);
    }
    const entry = item as Record<string, unknown>;
    const unknown = Object.keys(entry).filter(k => !ENTRY_KEYS.has(k));
    if (unknown.length > 0) {
      throw new InvalidInputError(`reminders[${i}] has unknown key(s): ${joinCapped(unknown.map(k => `"${describeUntrusted(k)}"`))}. Valid: trigger, action, relativeTo.`);
    }
    if (typeof entry.trigger !== 'string' || !entry.trigger.trim()) {
      throw new InvalidInputError(`reminders[${i}] is missing 'trigger': ${TRIGGER_HELP}.`);
    }
    const action = entry.action === undefined ? 'display' : entry.action;
    if (typeof action !== 'string') throw new InvalidInputError(`reminders[${i}].action must be "display" or "email".`);
    if (entry.relativeTo !== undefined && entry.relativeTo !== 'start' && entry.relativeTo !== 'end') {
      throw new InvalidInputError(`reminders[${i}].relativeTo must be "start" or "end".`);
    }
    const relativeTo = entry.relativeTo === 'end' ? { relativeTo: 'end' as const } : {};
    if (entry.unsupported === true) {
      return { trigger: entry.trigger.trim(), action: action.trim().toLowerCase(), ...relativeTo, unsupported: true as const };
    }
    const normalizedAction = action.trim().toLowerCase();
    if (!WRITABLE_ACTIONS.has(normalizedAction)) {
      throw new InvalidInputError(`reminders[${i}].action must be "display" or "email".`);
    }
    const trigger = entry.trigger.trim().toUpperCase();
    if (durationKey(trigger) === undefined) {
      throw new InvalidInputError(`reminders[${i}].trigger must be ${TRIGGER_HELP}; a reminder at a fixed date and time cannot be set here.`);
    }
    return { trigger, action: normalizedAction, ...relativeTo };
  });
}

// Properties a reminder this server writes, or the Fastmail client writes, can carry without
// meaning anything this server would lose the ability to restore.
const PLAIN_PROPERTIES = new Set(['ACTION', 'TRIGGER', 'UID', 'X-JMAP-ID', 'X-JMAP-DEFAULT-ALARM', 'DESCRIPTION', 'SUMMARY', 'ACKNOWLEDGED', 'ATTENDEE']);

interface PropertyLine { name: string; params: string[]; value: string }

function splitLine(line: string): PropertyLine | undefined {
  let inQuote = false;
  let boundary = -1;
  for (let i = 0; i < line.length; i++) {
    if (line[i] === '"') inQuote = !inQuote;
    else if (line[i] === ':' && !inQuote) { boundary = i; break; }
  }
  if (boundary === -1) return undefined;
  const head: string[] = [];
  let current = '';
  inQuote = false;
  for (const ch of line.slice(0, boundary)) {
    if (ch === '"') inQuote = !inQuote;
    if (ch === ';' && !inQuote) { head.push(current); current = ''; } else current += ch;
  }
  head.push(current);
  return { name: head[0].trim().toUpperCase(), params: head.slice(1).map(p => p.trim().toUpperCase()), value: line.slice(boundary + 1).trim() };
}

/**
 * Classify one stored VALARM from its unfolded lines, BEGIN and END excluded. It is writable
 * (`key` set) only when every line is one this server could write back: see `PLAIN_PROPERTIES`,
 * and an email reminder must go to `login` alone. `nested` says the alarm holds a component.
 */
export function classifyAlarm(lines: string[], login: string, followsDefaults: boolean, nested = false): StoredReminder {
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
    && props.every(p => p !== undefined && PLAIN_PROPERTIES.has(p.name))
    && all('ACTION').length === 1 && all('TRIGGER').length === 1
    && WRITABLE_ACTIONS.has(action)
    && triggerLine.params.every(p => p === 'RELATED=START' || p === 'RELATED=END' || p === 'VALUE=DURATION')
    && (action === 'email'
      ? attendees.length === 1 && attendees[0].value.toLowerCase() === `mailto:${login.toLowerCase()}`
      : attendees.length === 0);
  const key = plain ? reminderKey(action, relativeTo.relativeTo, trigger) : undefined;
  return {
    reminder: {
      trigger: key === undefined ? trigger : trigger.toUpperCase(),
      action,
      ...relativeTo,
      ...(isDefault ? { default: true as const } : {}),
      ...(key === undefined ? { unsupported: true as const } : {}),
    },
    ...(key === undefined ? {} : { key }),
  };
}

export interface ReminderPlan {
  /** Indexes into the stored list of the alarms the write removes. */
  remove: number[];
  /** Entries with no stored partner, in the order passed. */
  add: ReminderSpec[];
  /** Stored reminders this server cannot write, all kept. */
  unsupportedKept: number;
}

/**
 * Which stored alarms a `reminders` list keeps, adds and removes. Each passed entry takes one
 * stored partner, so stored duplicates are matched one for one. An unsupported stored reminder
 * is never removed and need not be passed. Removing a writable one is refused without `replace`,
 * naming what would go so the retry can keep it (docs/conventions.md, "Writing a record the
 * tool can only partly see").
 */
export function planReminders(stored: StoredReminder[], wanted: ReminderSpec[], replace: boolean): ReminderPlan {
  const taken = new Set<number>();
  const add: ReminderSpec[] = [];
  wanted.forEach((spec, i) => {
    const partner = stored.findIndex((s, at) => !taken.has(at) && (spec.unsupported
      ? s.key === undefined && s.reminder.trigger === spec.trigger && s.reminder.action === spec.action && s.reminder.relativeTo === spec.relativeTo
      : s.key !== undefined && s.key === reminderKey(spec.action, spec.relativeTo, spec.trigger)));
    if (partner !== -1) taken.add(partner);
    else if (spec.unsupported) {
      throw new InvalidInputError(`reminders[${i}] is marked unsupported and matches no reminder stored on this event; an unsupported reminder can be kept, never added.`);
    } else add.push(spec);
  });
  const remove = stored.flatMap((s, at) => (s.key !== undefined && !taken.has(at) ? [at] : []));
  if (remove.length > 0 && !replace) {
    throw new InvalidInputError(
      `This would remove ${remove.length === 1 ? 'a reminder' : `${remove.length} reminders`} stored on the event: `
      + `${toolJson(remove.map(at => stored[at].reminder))}. Nothing was changed. `
      + 'Pass them in reminders as well to keep them, or pass replaceReminders: true to remove them.',
    );
  }
  return { remove, add, unsupportedKept: stored.filter(s => s.key === undefined).length };
}

/**
 * The unfolded lines of a new VALARM, exactly as the Fastmail web client writes one
 * (docs/fastmail-action-availability.md). An email reminder goes to `login` and, as the
 * client's does, carries no SUMMARY or DESCRIPTION though RFC 5545 §3.6.6 asks for both: the
 * server composes the mail, and text written here could only replace what it would say.
 */
export function reminderLines(spec: ReminderSpec, login: string, uid: string): string[] {
  return [
    'BEGIN:VALARM',
    `UID:${uid}`,
    `TRIGGER;RELATED=${spec.relativeTo === 'end' ? 'END' : 'START'}:${spec.trigger}`,
    `ACTION:${spec.action.toUpperCase()}`,
    spec.action === 'email' ? `ATTENDEE:mailto:${login}` : 'DESCRIPTION:Reminder',
    'END:VALARM',
  ];
}
