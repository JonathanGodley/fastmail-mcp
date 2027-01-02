// What the task tools store and how they read it back (#197), decided without a server: building a
// record, reading one, ticking it and editing it. The clock and the configured zone are passed in.
//
// A task is one VTODO whose DTSTART equals its DUE, in a named zone or date-only, or that has
// neither. That breaks the letter of RFC 5545 (a DUE is later than its DTSTART), which the server
// takes (measured, scripts/probes/calendar-task-shape.probe.mjs): a task has one time, and an RRULE
// needs a DTSTART.
//
// Helpers shared with the event tools word their refusals for an event. Each one a task can reach
// is caught or forestalled here, so that no caller of a task tool is told about one.

import {
  InvalidInputError, ZONE_ECHO_LIMIT, canonicalZoneName, coerceStringArrayStrict, describeUntrusted, describeUntrustedAt, echoCallerText,
  isUsableTimezone, resolveCalendarInstantMs, validateCallerTimezone, validateClearFields, zoneOffsetMsAt,
} from './coerce.js';
import { describeDateProperty, skippedClock } from './caldav-date-frames.js';
import { quoteParamValue } from './ical-attendees.js';
import { componentMarker } from './ical-content-lines.js';
import { formatICalDate, formatWallClockIso, icalUtc, isStoredTime, plainClockIn, validateAndFormatICalDate } from './ical-dates.js';
import { detectLineEnding, icalProperties } from './ical-properties.js';
import { coerceRecurrenceRule, parseRecurrenceRule, recurrenceRuleLine } from './ical-recurrence-rule.js';
import { raisedSequence } from './ical-revision.js';
import { assertTextType, escapeICalText, requireNonEmptyText, unescapeICalText } from './ical-text.js';
import { regenerateVTimezones, removeOrphanedVTimezones, stripVTimezoneBlockFor } from './ical-vtimezone.js';
import type { CalendarRecurrenceRule } from './caldav-types.js';
import { foldICalLine } from './ical-fold.js';
import { MAX_ICAL_FIELD_BYTES } from './ical-limits.js';
import { findValueBoundary } from './ical-line.js';
import { SeriesTooLongError, menuRuleProblem, walk } from './recurrence-step.js';
import { MAX_VTIMEZONE_SPAN_DAYS } from './vtimezone.js';

/** What a function here takes in place of reading the clock or the settings itself. */
export interface TaskClock {
  now: number;
  configuredZone: string;
}

/** A task as a result shows it. A field that is empty or absent is left out. */
export interface TaskRow {
  id?: string;
  title?: string;
  notes?: string;
  /** A date, or the clock stored, with no offset. */
  due?: string;
  timeZone?: string;
  /** A time in `until` is on the clock of `timeZone`. The stored text, for a rule that cannot be read. */
  recurrenceRule?: CalendarRecurrenceRule | string;
  status: 'open' | 'completed';
  completedAt?: string;
  /** Why the task cannot be ticked or edited, as a clause about "it". */
  outOfShape?: string;
}

export type TaskRead = { kind: 'task'; row: TaskRow } | { kind: 'unreadable'; reason: string };

export interface NewTask {
  title: unknown;
  notes?: unknown;
  due?: unknown;
  timeZone?: unknown;
  recurrenceRule?: unknown;
}

export interface TaskChanges extends Partial<NewTask> {
  clearFields?: unknown;
}

/** `skipped` says when the task really falls, where daylight saving skips its clock that day. */
export interface TaskWrite {
  data: string;
  skipped?: string;
}

export type TaskTick =
  | { kind: 'no-change'; reason: string }
  /** `finished`: a repeating task with no occurrence left. */
  | { kind: 'done' | 'reopened' | 'finished'; data: string }
  | ({ kind: 'moved'; due: { from: string; to: string }; count?: { before: number; after: number } } & TaskWrite);

export type TaskEdit = { kind: 'no-change'; reason: string } | ({ kind: 'edited' } & TaskWrite);

/** A date with no zone, or a clock in one. */
interface Due {
  start: string;
  zone?: string;
}

/** `due` and `ruleLine` are there only where they are in shape. */
interface StoredTask {
  data: string;
  /** The task block's physical lines. */
  block: string[];
  /** Where the block's first line is in the record's. */
  at: number;
  row: TaskRow;
  due?: Due;
  rule?: CalendarRecurrenceRule;
  /** The rule's line as stored, and as this server writes the same rule. */
  storedRuleLine?: string;
  ruleLine?: string;
}

const refuse = (message: string): never => {
  throw new InvalidInputError(message);
};
const shownZone = (zone: string) => `"${describeUntrustedAt(zone, ZONE_ECHO_LIMIT)}"`;
const valueOf = (line: string) => line.slice(findValueBoundary(line) + 1);

// ---- Times ----

function timeLine(name: 'DTSTART' | 'DUE', { start, zone }: Due): string {
  const value = start.replace(/[-:]/g, '');
  return zone === undefined ? `${name};VALUE=DATE:${value}` : `${name};TZID=${quoteParamValue(zone)}:${value}`;
}

const secondPassProblem = (what: string, zone: string) =>
  `${what} falls in the second pass through the hour that comes twice when daylight saving finishes in time zone ${shownZone(zone)}, so no clock time there names it.`;

function taskZone(value: unknown): string {
  if (value === null || (typeof value === 'string' && value.trim() === '')) {
    refuse('timeZone cannot be null or empty. Leave it out to use the time zone the task has, or the configured one on a new task.');
  }
  if (typeof value === 'string' && value.trim().toLowerCase() === 'floating') {
    refuse('A task with a time always has a time zone, so timeZone cannot be "floating". Pass a zone such as "Australia/Sydney", or a due that is a date alone.');
  }
  // What `validateCallerTimezone` refuses as an offset, in words about an event.
  if (typeof value === 'string' && /^\/?([+-]|\d|(GMT|UTC?)[+-])/i.test(value.trim())) {
    refuse(`timeZone must be the name of a zone, such as "Australia/Sydney" or "America/New_York", not an offset (${shownZone(value.trim())}). Pass the zone the due is in, or put the offset on the due itself.`);
  }
  return validateCallerTimezone(value);
}

function readDue(due: unknown, timeZone: unknown, defaultZone: string): Due {
  const callerZone = timeZone === undefined ? undefined : taskZone(timeZone);
  if (due === undefined) return refuse('timeZone is the zone a due is read in. Pass it together with a due that has a time.');
  const start = formatICalDate(validateAndFormatICalDate(due as string, 'due'))!;
  const hasTime = start.length > 10;
  const isInstant = start.endsWith('Z');
  if (callerZone !== undefined && !hasTime) refuse('timeZone cannot be passed with a due that is a date alone, which has no time to read in it.');
  if (callerZone !== undefined && isInstant) refuse('timeZone cannot be passed with a due that carries Z or an offset, which already says when it falls. Pass one or the other.');
  if (!hasTime) return { start };
  const zone = callerZone ?? defaultZone;
  if (!isInstant) return { start, zone };

  const shown = `due "${echoCallerText(due)}"`;
  const clock = plainClockIn(Date.parse(start), zone);
  if (clock === 'second-pass') return refuse(`${secondPassProblem(shown, zone)} Pass it with no Z or offset and with timeZone "UTC".`);
  if (clock === 'out-of-range') return refuse(`${shown} is outside the years 0001-9999 on the clock of time zone ${shownZone(zone)}.`);
  return { start: clock, zone };
}

function skippedNote(due: Due | undefined): { skipped?: string } {
  const skipped = due?.zone === undefined ? undefined : skippedClock(timeLine('DUE', due));
  if (!skipped) return {};
  return {
    skipped: `Daylight saving skips ${skipped.clock} in time zone ${shownZone(skipped.zone)}, so the task falls at ${plainClockIn(skipped.ms, skipped.zone)} there.`,
  };
}

/** The lines of the definition of `due`'s zone, reaching as far as the event tools' does for the same start and rule. */
function zoneDefinition(due: Due, ruleLine: string | undefined): string[] {
  // Sized by the event tools' own function, on an event that has the task's time for its start.
  const event = [timeLine('DTSTART', due), ...(ruleLine === undefined ? [] : [ruleLine])];
  const record = ['BEGIN:VCALENDAR', 'BEGIN:VEVENT', ...event, 'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
  let sized: string[];
  try {
    sized = regenerateVTimezones(record, '\r\n').split('\r\n');
  } catch (err) {
    if (err instanceof SeriesTooLongError) return refuse(`${RULE_TOO_LONG}.`);
    if (!(err instanceof InvalidInputError)) throw err;
    return refuse(`This server cannot write a time zone for a due as far back or ahead as ${due.start}. It must fall from 3 January of year 2 up to the last day of year 9999, in UTC.`);
  }
  return sized.slice(1, sized.indexOf('BEGIN:VEVENT'));
}

// ---- Repeat rules ----

const RULE_PARTS = new Set(['frequency', 'interval', 'byDay', 'count', 'until']);
const RULE_TOO_LONG = `recurrenceRule runs past the year 9999 or for more than ${MAX_VTIMEZONE_SPAN_DAYS} days (about 100 years), `
  + 'further than this server can write; give it a lower count or an earlier until, or neither';

/** A rule's line for a task due at `due`, or why it cannot have one, as a sentence with no full stop. */
function ruleLineOf(rule: CalendarRecurrenceRule, due: Due): { line: string } | { problem: string } {
  const fault = menuRuleProblem(rule, due);
  if (fault && !RULE_PARTS.has(fault.part)) {
    return { problem: `recurrenceRule "${describeUntrusted(fault.part)}" is not supported; a repeating task takes frequency, interval, byDay, and count or until` };
  }
  const dueDate = `the due date (${due.start.slice(0, 10)})`;
  if (fault) return { problem: `recurrenceRule.${fault.part} ${fault.problem.replace('the start', dueDate)}` };
  try {
    return { line: recurrenceRuleLine(rule, due) };
  } catch (err) {
    if (err instanceof SeriesTooLongError) return { problem: RULE_TOO_LONG };
    throw err;
  }
}

function newRuleLine(rule: CalendarRecurrenceRule, due: Due): string {
  const written = ruleLineOf(rule, due);
  if ('problem' in written) return refuse(`${written.problem}.`);
  const { until } = rule;
  if (until?.endsWith('Z') && plainClockIn(Date.parse(until), due.zone!) === 'second-pass') {
    const shown = `recurrenceRule.until "${echoCallerText(until)}"`;
    refuse(`${secondPassProblem(shown, due.zone!)} Pass an earlier or later time.`);
  }
  return written.line;
}

/** A stored rule as a row shows it: its `until` on the task's own clock, or with a Z where it has none. */
function readRule(text: string, due: ReturnType<typeof describeDateProperty> | undefined): CalendarRecurrenceRule | undefined {
  const zone = due?.frame === 'zoned' && isUsableTimezone(due.tzid!) ? due.tzid! : undefined;
  const frame = due?.frame ?? 'utc';
  const rule = parseRecurrenceRule(text, zone ?? 'UTC', frame);
  if (rule?.until === undefined) return rule;
  if (zone !== undefined) {
    // The last second of a day whose last hour comes twice has no clock of its own; the day names it.
    return { ...rule, until: rule.until.replace(/T23:59:59[+-].*$/, '') };
  }
  const isInstant = (frame === 'utc' || frame === 'zoned') && /UNTIL=\d{8}T\d{6}Z/i.test(text);
  return isInstant ? { ...rule, until: `${rule.until}Z` } : rule;
}

// ---- Reading ----

/**
 * How many blocks of a kind a record opens, damaged or not. A marker counts whether it is one only
 * as its lines are stored or only once they are unfolded, so that nothing hides a block.
 */
export function countBlocks(data: string | undefined, name: 'VEVENT' | 'VTODO'): number {
  const opened = (text: string) => text.split(/\r?\n/).map(componentMarker).filter(marker => marker?.begin && marker.name === name).length;
  return data === undefined ? 0 : Math.max(opened(data), opened(data.replace(/\r?\n[ \t]/g, '')));
}

/** Each task block's first and last line; undefined for a record whose components are not properly closed. */
function taskSpans(lines: string[]): Array<{ first: number; last: number }> | undefined {
  // The scan below cannot see a marker split across a fold; a closing one leaves its part open.
  if (icalProperties(lines).some(({ name }) => name === 'BEGIN')) return undefined;
  // Nor can it tell what a marker with a continuation line is, which the writes refuse in an event's words.
  if (lines.some((line, at) => componentMarker(line) && /^[ \t]/.test(lines[at + 1] ?? ''))) return undefined;
  const spans: Array<{ first: number; last: number }> = [];
  const open: Array<{ name: string; first: number }> = [];
  for (const [at, line] of lines.entries()) {
    const marker = componentMarker(line);
    if (marker?.begin) open.push({ name: marker.name, first: at });
    if (!marker || marker.begin) continue;
    const closed = open.pop();
    if (closed?.name !== marker.name) return undefined;
    if (closed.name === 'VTODO') spans.push({ first: closed.first, last: at });
  }
  return open.length === 0 ? spans : undefined;
}

type BlockProperties = (name: string) => string[];

const SINGLE: Array<[string, string]> = [
  ['DUE', 'due'], ['DTSTART', 'time to begin'], ['RRULE', 'repeat rule'], ['STATUS', 'status'],
  ['COMPLETED', 'completion time'], ['PERCENT-COMPLETE', 'percentage done'],
];

/** A date or time line as read, and what is wrong where it is marked as the other of the two. A bare date with no mark is a date. */
function readTimeLine(line: string) {
  const read = describeDateProperty(line);
  if (read.frame !== 'date' || !isStoredTime(read.value)) return { ...read, mismatch: undefined };
  if (read.value.includes('T')) return { ...read, mismatch: 'is marked as a date but holds a time' };
  const isMarkedTime = /;VALUE="?DATE-TIME"?(?:;|$)/i.test(line.slice(0, findValueBoundary(line)));
  return { ...read, mismatch: isMarkedTime ? 'is marked as a time but holds a date' : undefined };
}

function timesFault(lines: BlockProperties): string | undefined {
  const [due, begins] = ['DUE', 'DTSTART'].map(name => lines(name).map(readTimeLine)[0]);
  if (!due) return begins && 'it has a time to begin but no due';
  if (!isStoredTime(due.value)) return 'its due cannot be read';
  if (due.mismatch) return `its due ${due.mismatch}`;
  if (due.frame === 'utc') return 'its due is a time in UTC, with no time zone named';
  if (due.frame === 'floating') return 'its due is a time with no time zone';
  if (due.frame === 'zoned' && !isUsableTimezone(due.tzid!)) return `its time zone ${shownZone(due.tzid!)} is not one this server can resolve`;
  if (!begins) return 'it has a due but no time to begin, which a task made here has at the same moment';
  if (begins.mismatch) return `its time to begin ${begins.mismatch}`;
  const zoneOf = ({ tzid }: typeof due) => tzid === undefined ? undefined : canonicalZoneName(tzid);
  const isSame = begins.value === due.value && zoneOf(begins) === zoneOf(due);
  return isSame ? undefined : 'its time to begin is not its due, in the same time zone';
}

function ruleFault(lines: BlockProperties, due: Due | undefined, written: ReturnType<typeof ruleLineOf> | undefined): string | undefined {
  if (lines('RECURRENCE-ID').length > 0) return 'it is one changed occurrence of a repeating task, stored by itself';
  if (lines('EXDATE').length > 0) return 'it has dates excluded from its repeats';
  if (lines('RDATE').length > 0) return 'it has extra dates added to its repeats';
  if (lines('EXRULE').length > 0) return 'it has a rule that excludes some of its repeats';
  if (lines('RRULE').length === 0) return undefined;
  if (!due) return 'it repeats but has no due';
  if (!written) return 'its repeat rule is not one this server can read';
  return 'problem' in written ? `its repeat rule is not one a task here can have: ${written.problem}` : undefined;
}

function stateFault(lines: BlockProperties): string | undefined {
  const [status, completed, percent] = ['STATUS', 'COMPLETED', 'PERCENT-COMPLETE'].map(name => lines(name).map(line => valueOf(line).trim())[0]);
  switch (status?.toUpperCase()) {
    case undefined: return 'it has no status';
    case 'NEEDS-ACTION':
      if (completed !== undefined) return 'it is open but has a completion time';
      return percent === undefined ? undefined : 'it is open but has a percentage done';
    case 'COMPLETED':
      if (!isCompletionTime(completed)) return 'it is completed but has no completion time in UTC';
      return percent === '100' ? undefined : 'it is completed but is not marked 100 percent done';
    default: return `its status is "${describeUntrusted(status)}", which is neither open nor completed`;
  }
}

const isCompletionTime = (value: string | undefined): value is string => value !== undefined && value.endsWith('Z') && isStoredTime(value);

function findTask(data: string | undefined): { data: string; block: string[]; at: number; blockCount: number } | { unreadable: string } {
  if (!data?.trim()) return { unreadable: 'the server gave no record for it' };
  const lines = data.split(/\r?\n/);
  const spans = taskSpans(lines);
  if (!spans) return { unreadable: 'its record is damaged' };
  const blocks = spans.map(({ first, last }) => lines.slice(first, last + 1));
  if (blocks.length === 0) return { unreadable: 'its record holds no task' };

  // Beside changed occurrences, the task is the block that is not one.
  const isTask = (block: string[]) => !icalProperties(block).some(p => p.name === 'RECURRENCE-ID');
  const which = Math.max(0, blocks.findIndex(isTask));
  return { data, block: blocks[which], at: spans[which].first, blockCount: blocks.length };
}

/** When a task is due and how it repeats, as far as each can be read. */
function readTimes(lines: BlockProperties) {
  const dueLine = lines('DUE').map(line => describeDateProperty(line))[0];
  const [storedRuleLine] = lines('RRULE');
  const ruleText = storedRuleLine === undefined ? undefined : valueOf(storedRuleLine).trim();
  return {
    start: dueLine && isStoredTime(dueLine.value) ? formatICalDate(dueLine.value) : undefined,
    zone: dueLine?.tzid,
    storedRuleLine, ruleText, rule: ruleText === undefined ? undefined : readRule(ruleText, dueLine),
  };
}

function basicFault(data: string, lines: BlockProperties, blockCount: number): string | undefined {
  if (countBlocks(data, 'VEVENT') > 0) return 'its record also holds a calendar event';
  if (blockCount > 1) return `it is stored in ${blockCount} parts, where a task here has one`;
  const repeated = SINGLE.find(([name]) => lines(name).length > 1);
  return repeated ? `it states its ${repeated[1]} more than once` : timesFault(lines);
}

/** A stored record, its row saying why where it is out of shape; or why it cannot be read at all. */
function parseTask(stored: string | undefined): StoredTask | { unreadable: string } {
  const found = findTask(stored);
  if ('unreadable' in found) return found;
  const { data, block, at, blockCount } = found;
  const own = icalProperties(block).filter(p => p.own);
  const linesOf: BlockProperties = name => own.filter(p => p.name === name).map(p => p.text);
  const text = (name: string) => linesOf(name).map(line => unescapeICalText(valueOf(line)))[0];

  const { start, zone, rule, ruleText, storedRuleLine } = readTimes(linesOf);
  const fault = basicFault(data, linesOf, blockCount);
  const due = fault === undefined && start !== undefined ? { start, zone } : undefined;
  const written = rule && due && ruleLineOf(rule, due);
  const isDone = linesOf('STATUS').some(line => valueOf(line).trim().toUpperCase() === 'COMPLETED');
  const completedAt = linesOf('COMPLETED').map(line => valueOf(line).trim()).find(value => isDone && isCompletionTime(value));

  const fields: Array<[keyof TaskRow, unknown]> = [
    ['id', text('UID')?.trim()], ['title', text('SUMMARY')], ['notes', text('DESCRIPTION')],
    ['due', start], ['timeZone', zone], ['recurrenceRule', rule ?? ruleText],
    ['status', isDone ? 'completed' : 'open'], ['completedAt', formatICalDate(completedAt)],
    ['outOfShape', fault ?? ruleFault(linesOf, due, written) ?? stateFault(linesOf)],
  ];
  const row = Object.fromEntries(fields.filter(([, value]) => value !== undefined && value !== '')) as unknown as TaskRow;
  return { data, block, at, row, due, rule, storedRuleLine, ruleLine: written && 'line' in written ? written.line : undefined };
}

/** A stored record as its row, without the `url` and list, which only the caller knows. */
export function readTask(data: string | undefined): TaskRead {
  const task = parseTask(data);
  return 'unreadable' in task ? { kind: 'unreadable', reason: task.unreadable } : { kind: 'task', row: task.row };
}

/** The id a stored record is found by: the one its row shows, or the first task's in a record that cannot be read, whose row shows none. */
export function taskIdOf(data: string): string | undefined {
  const task = parseTask(data);
  if (!('unreadable' in task)) return task.row.id;
  const uid = icalProperties(data.split(/\r?\n/)).find(p => p.name === 'UID' && p.components.at(-1) === 'VTODO');
  return uid && unescapeICalText(valueOf(uid.text)).trim();
}

/** Whether a stored record names an organizer or a guest, which only another app writes: the server may mail them about a delete. */
export function namesPeople(data: string | undefined): boolean {
  return icalProperties((data ?? '').split(/\r?\n/)).some(({ name }) => name === 'ORGANIZER' || name === 'ATTENDEE');
}

/**
 * Rows by when they are due, undated last. A date-only task is due as its day begins in the
 * configured zone, before a timed one of the same moment. Ties go by title, then id.
 */
export function orderTasks<T extends Partial<TaskRow>>(rows: T[], configuredZone: string): T[] {
  const keyed = rows.map((row) => {
    const { due, timeZone, title = '', id = '' } = row;
    const zone = timeZone !== undefined && isUsableTimezone(timeZone) ? timeZone : configuredZone;
    const dueMs = due === undefined ? Infinity : resolveCalendarInstantMs(due, zone);
    return { row, key: [dueMs, due?.length ?? 0, title, id] };
  });
  keyed.sort((a, b) => {
    const at = a.key.findIndex((part, i) => part !== b.key[i]);
    if (at === -1) return 0;
    return a.key[at] < b.key[at] ? -1 : 1;
  });
  return keyed.map(({ row }) => row);
}

// ---- Writing ----

function textLine(field: 'title' | 'notes', value: unknown, hint: string): string {
  assertTextType(field, value);
  const size = typeof value === 'string' ? Buffer.byteLength(value, 'utf8') : 0;
  if (size > MAX_ICAL_FIELD_BYTES) {
    refuse(`${field} is too large: ${size} bytes; the limit is ${MAX_ICAL_FIELD_BYTES} bytes (${MAX_ICAL_FIELD_BYTES / 1024} KB). Shorten it, or keep the long text somewhere the task can link to.`);
  }
  return `${field === 'title' ? 'SUMMARY' : 'DESCRIPTION'}:${escapeICalText(requireNonEmptyText(value, field, hint))}`;
}

const NEEDS_DUE = 'A recurrenceRule needs a due to repeat from.';

/** The record of a new, open task. `skipped` is `TaskWrite`'s. */
export function buildTask(task: NewTask, uid: string, { now, configuredZone }: TaskClock): TaskWrite {
  const given = (value: unknown) => value !== undefined && value !== null;
  const title = textLine('title', task.title, 'pass the title of the task');
  const notes = given(task.notes) ? [textLine('notes', task.notes, 'leave it out for no notes')] : [];
  const due = given(task.due) || task.timeZone !== undefined ? readDue(task.due ?? undefined, task.timeZone, configuredZone) : undefined;
  const rule = coerceRecurrenceRule(task.recurrenceRule);
  if (rule && !due) refuse(NEEDS_DUE);
  const ruleLine = rule && newRuleLine(rule, due!);
  const stamp = icalUtc(now);
  const lines = [
    'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//fastmail-mcp//CalDAV//EN',
    ...(due?.zone === undefined ? [] : zoneDefinition(due, ruleLine)),
    ...[
      'BEGIN:VTODO', `UID:${uid}`, `DTSTAMP:${stamp}`, `LAST-MODIFIED:${stamp}`, 'SEQUENCE:0', title, ...notes,
      ...(due ? [timeLine('DTSTART', due), timeLine('DUE', due)] : []),
      ...(ruleLine === undefined ? [] : [ruleLine]),
      'STATUS:NEEDS-ACTION', 'END:VTODO', 'END:VCALENDAR', '',
    ].map(line => foldICalLine(line)),
  ];
  return { data: lines.join('\r\n'), ...skippedNote(due) };
}

function changeableTask(data: string | undefined): StoredTask {
  const task = parseTask(data);
  if ('unreadable' in task) return refuse(`This task cannot be read (${task.unreadable}), so it cannot be changed here.`);
  if (task.row.outOfShape === undefined) return task;
  return refuse(`This task is not in the form these tools write, so it cannot be changed here: ${task.row.outOfShape}. Change it in the app that made it.`);
}

/** Lines by property name; undefined takes the property out. */
type Lines = Record<string, string | undefined>;

/** The record with these lines in its task, and the bookkeeping every write does. What they do not name stays as stored. */
function rewritten({ data, block, at }: StoredTask, lines: Lines, now: number): string {
  const sequence = raisedSequence([block.join('\n')]);
  if (sequence === undefined) refuse('This task holds a revision number that this server cannot read or raise, so it cannot be changed here. Change it in the app that made it.');
  const stamp = icalUtc(now);
  const written = new Map(Object.entries({ ...lines, DTSTAMP: `DTSTAMP:${stamp}`, 'LAST-MODIFIED': `LAST-MODIFIED:${stamp}`, SEQUENCE: `SEQUENCE:${sequence}` }));
  const folded = (line: string | undefined) => (line === undefined ? [] : foldICalLine(line).split('\r\n'));

  const own = icalProperties(block).filter(p => p.own);
  const added = [...written].filter(([name]) => !own.some(p => p.name === name)).flatMap(([, line]) => folded(line));
  const out = [...block];
  out.splice(own.at(-1)!.last + 1, 0, ...added);
  // Last first, so that the indices of those before still hold.
  for (const [i, property] of [...own.entries()].reverse()) {
    if (!written.has(property.name)) continue;
    const isFirst = own.findIndex(p => p.name === property.name) === i;
    out.splice(property.first, property.last - property.first + 1, ...(isFirst ? folded(written.get(property.name)) : []));
  }
  const record = data.split(/\r?\n/);
  record.splice(at, block.length, ...out);
  return record.join(detectLineEnding(data));
}

/** `data` with the definition of the zone of a time or a rule just written, and with none this write left unused. */
function rezoned(data: string, before: string, due: Due | undefined, ruleLine: string | undefined): string {
  if (due?.zone === undefined) return removeOrphanedVTimezones(data, before);
  const lines = stripVTimezoneBlockFor(data, due.zone).split(/\r?\n/);
  const isTask = (line: string) => componentMarker(line)?.name === 'VTODO';
  lines.splice(lines.findIndex(isTask), 0, ...zoneDefinition(due, ruleLine));
  return removeOrphanedVTimezones(lines.join(detectLineEnding(data)), before);
}

/** The first occurrence after the stored one that is not already past, and how many it is on; or why there is none. */
function nextOccurrence({ rule, due }: { rule: CalendarRecurrenceRule; due: Due }, { now, configuredZone }: TaskClock): { start: string; passed: number } | 'ended' | 'limit' {
  const { zone } = due;
  const today = formatWallClockIso(now + zoneOffsetMsAt(now, configuredZone)).slice(0, 10);
  const isToCome = (start: string) => (zone === undefined ? start >= today : resolveCalendarInstantMs(start, zone) > now);
  let next: { start: string; passed: number } | undefined;
  const outcome = walk(rule, due, (wallMs, position) => {
    const start = formatWallClockIso(wallMs).slice(0, due.start.length);
    if (position > 1 && isToCome(start)) next = { start, passed: position - 1 };
    return next !== undefined;
  });
  return next ?? (outcome === 'ended' ? 'ended' : 'limit');
}

/**
 * A task ticked, or unticked with `completed` false. A repeating one moves to its next occurrence
 * still to come, keeping its clock time even where daylight saving skips it that day. Throws an
 * `InvalidInputError` for a record it cannot change.
 */
export function tickTask(data: string | undefined, completed: boolean | undefined, clock: TaskClock): TaskTick {
  const task = changeableTask(data);
  const { due, rule, storedRuleLine } = task;
  const isDone = task.row.status === 'completed';
  if (isDone !== (completed === false)) {
    return { kind: 'no-change', reason: `The task is already ${isDone ? 'completed' : 'open'}, so nothing was changed.` };
  }
  if (isDone) {
    return { kind: 'reopened', data: rewritten(task, { STATUS: 'STATUS:NEEDS-ACTION', COMPLETED: undefined, 'PERCENT-COMPLETE': undefined }, clock.now) };
  }
  const done = () => rewritten(task, { STATUS: 'STATUS:COMPLETED', COMPLETED: `COMPLETED:${icalUtc(clock.now)}`, 'PERCENT-COMPLETE': 'PERCENT-COMPLETE:100' }, clock.now);
  if (!rule || !due) return { kind: 'done', data: done() };

  const next = nextOccurrence({ rule, due }, clock);
  if (next === 'ended') return { kind: 'finished', data: done() };
  if (next === 'limit') {
    return refuse('This task repeats further on than this server can follow, so its next due cannot be worked out and nothing was changed. Give it a new due and recurrenceRule instead.');
  }
  const moved = { start: next.start, zone: due.zone };
  const count = rule.count === undefined ? undefined : { before: rule.count, after: rule.count - next.passed };
  // The value alone: a quoted parameter before it can hold the same text.
  const value = valueOf(storedRuleLine!);
  const lowered = count ? value.replace(/(COUNT=)\d+/i, (_, name) => `${name}${count.after}`) : value;
  const ruleLine = `${storedRuleLine!.slice(0, -value.length)}${lowered}`;
  const written = rewritten(task, { DTSTART: timeLine('DTSTART', moved), DUE: timeLine('DUE', moved), RRULE: ruleLine }, clock.now);
  return {
    kind: 'moved', data: rezoned(written, task.data, moved, ruleLine),
    due: { from: due.start, to: moved.start }, ...(count && { count }), ...skippedNote(moved),
  };
}

const EDITABLE = ['title', 'due', 'notes', 'timeZone', 'recurrenceRule'] as const;
const CLEARABLE = new Set(['due', 'notes', 'recurrenceRule']);

/** What two records must share for an edit from one to the other to change nothing. */
const contentOf = ({ row, due, ruleLine }: StoredTask) =>
  JSON.stringify([row.title, row.notes, due?.start, due?.zone && canonicalZoneName(due.zone), ruleLine].map(part => part?.trim()));

function readChanges(changes: TaskChanges): { given: Set<string>; clear: Set<string>; rule?: CalendarRecurrenceRule } {
  const clear = coerceStringArrayStrict(changes.clearFields, 'clearFields') ?? [];
  const rule = coerceRecurrenceRule(changes.recurrenceRule);
  const given = new Set<string>(EDITABLE.filter(name => (name === 'recurrenceRule' ? rule : changes[name]) !== undefined));
  if (given.size === 0 && clear.length === 0) refuse('Nothing to change was named. Pass title, due, notes, timeZone, recurrenceRule or clearFields.');
  validateClearFields(clear, CLEARABLE, given);
  return { given, clear: new Set(clear), rule };
}

/** When the task is due once edited; refused where its repeat rule cannot go with that. */
function dueAfter(task: StoredTask, changes: TaskChanges, { given, clear, rule }: ReturnType<typeof readChanges>, configuredZone: string): Due | undefined {
  if (task.rule && !rule && !clear.has('recurrenceRule')) {
    if (given.has('due')) {
      refuse('This task repeats, so a new due needs a recurrenceRule in the same call, which it then repeats by from that due. To stop it repeating, list recurrenceRule in clearFields.');
    }
    if (clear.has('due')) refuse('This task repeats, so its due cannot be cleared by itself. List recurrenceRule in clearFields too.');
  }
  let due = clear.has('due') ? undefined : task.due;
  if (given.has('due') || given.has('timeZone')) due = readDue(changes.due, changes.timeZone, task.due?.zone ?? configuredZone);
  if (rule && !due) refuse(NEEDS_DUE);
  return due;
}

/**
 * A task with the fields named changed and nothing else. Throws an `InvalidInputError` for a
 * record it cannot change or fields that cannot go together.
 */
export function editTask(data: string | undefined, changes: TaskChanges, { now, configuredZone }: TaskClock): TaskEdit {
  const task = changeableTask(data);
  const named = readChanges(changes);
  const { given, clear, rule } = named;
  const due = dueAfter(task, changes, named, configuredZone);

  const lines: Lines = {};
  if (given.has('title')) lines.SUMMARY = textLine('title', changes.title, 'leave it out to keep the title the task has');
  if (given.has('notes')) lines.DESCRIPTION = textLine('notes', changes.notes, 'leave it out to keep the notes, or list notes in clearFields to remove them');
  if (rule) lines.RRULE = newRuleLine(rule, due!);
  if (due && (given.has('due') || rule)) Object.assign(lines, { DTSTART: timeLine('DTSTART', due), DUE: timeLine('DUE', due) });
  if (clear.has('due')) Object.assign(lines, { DTSTART: undefined, DUE: undefined });
  if (clear.has('notes')) lines.DESCRIPTION = undefined;
  if (clear.has('recurrenceRule')) lines.RRULE = undefined;

  const written = rewritten(task, lines, now);
  if (contentOf(parseTask(written) as StoredTask) === contentOf(task)) {
    return { kind: 'no-change', reason: 'The task already has every value given, so nothing was changed.' };
  }
  const zoned = 'DUE' in lines ? rezoned(written, task.data, due, lines.RRULE) : written;
  return { kind: 'edited', data: zoned, ...(given.has('due') ? skippedNote(due) : {}) };
}
