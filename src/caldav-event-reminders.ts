import { randomUUID } from 'node:crypto';
import { comparisonState } from './caldav-comparison.js';
import { isDayStoredAsClock, startsOnADate } from './caldav-series-length.js';
import type { ReminderChanges, ReminderOutcome } from './caldav-series-types.js';
import { assertReminderForms, classifyAlarm, formatDuration, movedOffset, parseDuration, planReminders, REMINDER_COPY_PROPERTIES, reminderLines, specReminder } from './calendar-reminders.js';
import type { coerceReminders, StoredReminder, WritableReminderSpec } from './calendar-reminders.js';
import { paramName, paramValue, validateOrganizerUsername } from './ical-attendees.js';
import { editVEvents, extractVEvent } from './ical-components.js';
import { refuseFoldedComponentMarkers, unfoldedICalLines, unfoldLines } from './ical-content-lines.js';
import { foldICalLine } from './ical-fold.js';
import { splitPropertyLine } from './ical-line.js';
import { asciiLower, detectLineEnding, firstVEventSpan, icalProperties, mapICalProperties, parseICalValue } from './ical-properties.js';

/**
 * A block's reminders in a form two blocks are compared on. `ownOnly` leaves out the alarms the
 * server supplies to a block that follows the calendar's defaults, which it rewrites by itself.
 * One of the block's own that this server cannot write is its whole text, so a change to a part no
 * read shows counts. Its id and its being dismissed do not, as they do not on one it can write.
 */
export const reminderState = (block: string, login: string, ownOnly = false) => {
  const { stored, followsDefaults, allDay } = storedReminders(block, login);
  const supplied = ownOnly ? [] : stored.filter(s => s.reminder.default).map(s => s.reminder);
  const text = textAsStored(block)!;
  const lines = text.split(/\r?\n/);
  const spans = scanAlarmBlocks(lines).blocks;
  const own = storedReminders(text, login).stored.map(({ key, reminder }, i) =>
    (key === undefined ? lines.slice(spans[i].start, spans[i].end + 1).filter(line => !REMINDER_COPY_PROPERTIES.has(line.split(/[;:]/, 1)[0].trim().toUpperCase())) : reminder));
  return [...[...supplied, ...own].map(comparisonState).sort(), followsDefaults, allDay].join('\n');
};

/** A record's text as two reads of it are compared: without its folds. */
export const recordText = (data: unknown) => (typeof data === 'string' ? unfoldedICalLines(data).join('\n') : undefined);

/** `block` without the alarms the server supplied to it from the calendar's defaults, but for the lines of theirs `keeps` accepts. */
export function withoutDefaultAlarms(block: string, keeps: (line: string) => boolean = () => false): string {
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
export const textAsStored = (data: unknown) => (typeof data !== 'string' ? undefined : recordText(editVEvents(data, (block) => {
  if (!followsDefaultReminders(block)) return block;
  // Someone's dismissal of one is kept: the server carries it over and adds none to these.
  return mapICalProperties(withoutDefaultAlarms(block, line => /^ACKNOWLEDGED[;:]/i.test(line)), 'X-JMAP-USEDEFAULTALERTS', (line) => {
    const split = splitPropertyLine(line);
    return split ? `${split.head.filter((p, i) => i === 0 || paramName(p) !== 'X-JMAP-ATAG').join(';')}:${split.value}` : line;
  });
})));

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
export function scanAlarmBlocks(lines: string[]): { blocks: AlarmBlock[]; veventEnd: number } {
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
export const DEFAULT_REMINDERS_FLAG = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE';
export const OWN_REMINDERS_FLAG = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:FALSE';

// Sent with every update of a stored series. Without it a changed alarm on one block makes the
// server end the defaults on all of them (measured, docs/fastmail-action-availability.md), so
// `patchBlockReminders` and `patchSeriesReminders` end them on the changed block instead.
export const KEEP_DEFAULT_REMINDERS = { 'X-Cyrus-rewrite-usedefaultalerts': 'F' };

export function followsDefaultReminders(vevent: string): boolean {
  return parseICalValue(vevent, 'X-JMAP-USEDEFAULTALERTS')?.trim().toUpperCase() === 'TRUE';
}

/** The seconds from midnight to the clock an `isDayStoredAsClock` block stores, which its reminders count from; 0 for any other block. */
export function secondsIntoDay(block: string): number {
  if (!isDayStoredAsClock(block)) return 0;
  const clock = parseICalValue(block, 'DTSTART')!.trim();
  // A reminder is given in whole minutes.
  return Number(clock.slice(9, 11)) * 3600 + Number(clock.slice(11, 13)) * 60;
}

/** `block`, which now starts `by` seconds earlier in its day, with each reminder of its own at the moment it was. */
export function remindersHeld(block: string, by: number): string {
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

export function storedReminders(text: string, login: string): { stored: StoredReminder[]; followsDefaults: boolean; allDay: boolean; startsAt: number } {
  const vevent = extractVEvent(text) ?? '';
  const followsDefaults = followsDefaultReminders(vevent);
  const allDay = startsOnADate(vevent);
  const startsAt = secondsIntoDay(vevent);
  const { blocks } = scanAlarmBlocks(text.split(/\r?\n/));
  return { stored: blocks.map(b => classifyAlarm(b.lines, login, followsDefaults, b.nested, allDay, startsAt)), followsDefaults, allDay, startsAt };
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
