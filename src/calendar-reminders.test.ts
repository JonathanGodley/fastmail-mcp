import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import {
  MAX_REMINDERS, ReminderRemovalError, assertReminderForms, classifyAlarm, coerceReminders, describeReminder,
  durationSeconds, formatDuration, plainFields, planReminders, reminderLines, specReminder,
} from './calendar-reminders.js';
import type { CalendarReminder, ReminderSpec, StoredReminder, WritableReminderSpec } from './calendar-reminders.js';
import { InvalidInputError } from './coerce.js';

const LOGIN = 'owner@example.com';
const MIN = 60, HOUR = 3600, DAY = 86400, WEEK = 604800;

// The class is asserted with the message: a plain Error maps to InternalError, not InvalidParams.
function refused(fn: () => unknown, message: RegExp): void {
  assert.throws(fn, (e: unknown) => {
    assert.ok(e instanceof InvalidInputError, `expected InvalidInputError, got ${String(e)}`);
    assert.match(e.message, message);
    return true;
  });
}

const display = (trigger: string, extra: string[] = []) => [`TRIGGER:${trigger}`, 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', ...extra];
const stored = (lines: string[], followsDefaults = false, allDay = false): StoredReminder => classifyAlarm(lines, LOGIN, followsDefaults, false, allDay);
const wanted = (list: unknown) => coerceReminders(list) ?? [];
const one = (entry: unknown): ReminderSpec => wanted([entry])[0];

describe('durationSeconds', () => {
  it('reads equal lengths written differently as one, a day as 24 hours and a week as 7 days', () => {
    assert.equal(durationSeconds('-PT60M'), -HOUR);
    assert.equal(durationSeconds('-PT1H'), -HOUR);
    assert.equal(durationSeconds('-P1D'), -DAY);
    assert.equal(durationSeconds('-PT24H'), -DAY);
    assert.equal(durationSeconds('-P1W'), -WEEK);
    assert.equal(durationSeconds('-P7D'), -WEEK);
    assert.equal(durationSeconds('-P1DT2H'), -(DAY + 2 * HOUR));
  });

  it('reads every unit at any width and in any case, ignoring surrounding space, and a sign only on a length', () => {
    assert.equal(durationSeconds('PT5M'), 5 * MIN);
    assert.equal(durationSeconds('+PT5M'), 5 * MIN);
    assert.equal(durationSeconds('-pt15m'), -15 * MIN);
    assert.equal(durationSeconds(' -P1D '), -DAY);
    assert.equal(durationSeconds('-PT90S'), -90);
    assert.equal(durationSeconds('-P10W'), -10 * WEEK);
    assert.equal(durationSeconds('-P10DT10H10M10S'), -(10 * DAY + 10 * HOUR + 10 * MIN + 10));
    assert.ok(Object.is(durationSeconds('-PT0S'), 0));
    assert.ok(Object.is(durationSeconds('PT0S'), 0));
  });

  it('keeps before apart from after', () => {
    assert.equal(durationSeconds('-PT30M'), -30 * MIN);
    assert.equal(durationSeconds('PT30M'), 30 * MIN);
  });

  it('is undefined for anything that is not a duration', () => {
    for (const value of ['', 'P', 'PT', '-P', '-P1DT', '30', 'X-PT30M', '30 minutes', '-PT30', '20270112T090000Z', '-P1W2D', 'PT1.5H', '-PT30M x']) {
      assert.equal(durationSeconds(value), undefined, value);
    }
  });
});

describe('formatDuration', () => {
  it('writes each length as the Fastmail web app stores it', () => {
    const cases: Array<[number, string]> = [
      [0, 'PT0S'],
      [-120 * MIN, '-PT2H'],
      [90 * MIN, 'PT1H30M'],
      [-36 * HOUR, '-PT36H'],
      [25 * HOUR, 'PT25H'],
      [-2 * DAY, '-P2D'],
      [-3 * DAY, '-P3D'],
      [-14 * DAY, '-P2W'],
      [-WEEK, '-P1W'],
      [9 * HOUR, 'PT9H'],
      [-15 * HOUR, '-PT15H'],
      [-DAY, '-P1D'],
      [-159 * HOUR, '-PT159H'],
      [-10 * MIN, '-PT10M'],
      [-(DAY + 2 * HOUR), '-PT26H'],
    ];
    for (const [seconds, expected] of cases) assert.equal(formatDuration(seconds), expected, String(seconds));
  });

  it('reads back as the length it was given', () => {
    for (const seconds of [0, -30 * MIN, 90 * MIN, -DAY, -8 * DAY, 3 * WEEK, -(DAY + MIN)]) {
      assert.equal(durationSeconds(formatDuration(seconds)), seconds, String(seconds));
    }
  });
});

describe('plainFields', () => {
  it('reads a timed offset in the largest unit that divides it, with its direction', () => {
    assert.deepEqual(plainFields(-90 * MIN, false), { amount: 90, unit: 'minutes', when: 'before' });
    assert.deepEqual(plainFields(-2 * HOUR, false), { amount: 2, unit: 'hours', when: 'before' });
    assert.deepEqual(plainFields(25 * HOUR, false), { amount: 25, unit: 'hours', when: 'after' });
    assert.deepEqual(plainFields(-DAY, false), { amount: 1, unit: 'days', when: 'before' });
    assert.deepEqual(plainFields(-14 * DAY, false), { amount: 2, unit: 'weeks', when: 'before' });
    assert.deepEqual(plainFields(-15 * MIN, false, 'end'), { amount: 15, unit: 'minutes', when: 'before' });
  });

  it('reads no offset as at the start, with no direction', () => {
    assert.deepEqual(plainFields(0, false), { amount: 0, unit: 'minutes' });
  });

  it('reads an all-day offset as a day before the start and a clock time on it', () => {
    assert.deepEqual(plainFields(-15 * HOUR, true), { daysBefore: 1, at: '09:00' });
    assert.deepEqual(plainFields(9 * HOUR, true), { daysBefore: 0, at: '09:00' });
    assert.deepEqual(plainFields(-DAY, true), { daysBefore: 1, at: '00:00' });
    assert.deepEqual(plainFields(-159 * HOUR, true), { daysBefore: 7, at: '09:00' });
    assert.deepEqual(plainFields(0, true), { daysBefore: 0, at: '00:00' });
    assert.deepEqual(plainFields(23 * HOUR + 59 * MIN, true), { daysBefore: 0, at: '23:59' });
    assert.deepEqual(plainFields(-(DAY + 5 * MIN), true), { daysBefore: 2, at: '23:55' });
  });

  it('is undefined for a part of a minute, and on an all-day event for after the day or from the end', () => {
    assert.equal(plainFields(-30, false), undefined);
    assert.equal(plainFields(-30, true), undefined);
    assert.equal(plainFields(DAY, true), undefined);
    assert.equal(plainFields(25 * HOUR, true), undefined);
    assert.equal(plainFields(-15 * MIN, true, 'end'), undefined);
    assert.equal(plainFields(0, true, 'end'), undefined);
  });
});

describe('coerceReminders', () => {
  it('reads nothing, null and a blank string as not passed', () => {
    assert.equal(coerceReminders(undefined), undefined);
    assert.equal(coerceReminders(null), undefined);
    assert.equal(coerceReminders('  '), undefined);
  });

  it('keeps the empty list apart from not passed', () => {
    assert.deepEqual(coerceReminders([]), []);
    assert.deepEqual(coerceReminders('[]'), []);
  });

  it('reads the timed form as signed seconds, before by default, and defaults the action to display', () => {
    assert.deepEqual(wanted([
      { amount: 30, unit: 'minutes' },
      { amount: 1, unit: 'days', action: 'EMAIL' },
      { amount: 10, unit: 'minutes', when: 'after' },
      { amount: 2, unit: 'weeks', when: 'before' },
      { amount: 0, unit: 'hours' },
      { amount: 5, unit: 'minutes', relativeTo: 'end' },
    ]), [
      { form: 'timed', seconds: -30 * MIN, action: 'display' },
      { form: 'timed', seconds: -DAY, action: 'email' },
      { form: 'timed', seconds: 10 * MIN, action: 'display' },
      { form: 'timed', seconds: -2 * WEEK, action: 'display' },
      { form: 'timed', seconds: 0, action: 'display' },
      { form: 'timed', seconds: -5 * MIN, action: 'display', relativeTo: 'end' },
    ]);
  });

  it('reads the all-day form as the clock time less the days before', () => {
    assert.deepEqual(wanted([
      { daysBefore: 1, at: '09:00' },
      { daysBefore: 0, at: '09:00', action: 'email' },
      { daysBefore: 1, at: '00:00' },
      { daysBefore: 7, at: '09:00' },
      { daysBefore: 0, at: '23:59' },
    ]), [
      { form: 'allDay', seconds: -15 * HOUR, action: 'display' },
      { form: 'allDay', seconds: 9 * HOUR, action: 'email' },
      { form: 'allDay', seconds: -DAY, action: 'display' },
      { form: 'allDay', seconds: -159 * HOUR, action: 'display' },
      { form: 'allDay', seconds: 23 * HOUR + 59 * MIN, action: 'display' },
    ]);
  });

  it('reads leniently: a number as a string, a singular or capitalised unit, a padded when and action, a one-digit hour', () => {
    assert.deepEqual(one({ amount: '30', unit: 'Minute', when: ' After ', action: ' Email ' }), { form: 'timed', seconds: 30 * MIN, action: 'email' });
    assert.deepEqual(one({ amount: ' 2 ', unit: 'HOUR' }), { form: 'timed', seconds: -2 * HOUR, action: 'display' });
    assert.deepEqual(one({ amount: 1, unit: 'week' }), { form: 'timed', seconds: -WEEK, action: 'display' });
    assert.deepEqual(one({ amount: 1, unit: ' day ' }), { form: 'timed', seconds: -DAY, action: 'display' });
    assert.deepEqual(one({ daysBefore: '1', at: '9:05' }), { form: 'allDay', seconds: 9 * HOUR + 5 * MIN - DAY, action: 'display' });
    assert.deepEqual(one({ daysBefore: 0, at: ' 17:30 ' }), { form: 'allDay', seconds: 17 * HOUR + 30 * MIN, action: 'display' });
  });

  it('carries relativeTo only when it is the end', () => {
    assert.deepEqual(wanted([{ amount: 0, unit: 'minutes', relativeTo: 'end' }, { amount: 0, unit: 'minutes', relativeTo: 'start' }]), [
      { form: 'timed', seconds: 0, action: 'display', relativeTo: 'end' },
      { form: 'timed', seconds: 0, action: 'display' },
    ]);
    assert.deepEqual(one({ daysBefore: 1, at: '09:00', relativeTo: 'start' }), { form: 'allDay', seconds: -15 * HOUR, action: 'display' });
  });

  it('accepts the whole list as a JSON string', () => {
    assert.deepEqual(coerceReminders('[{"amount":10,"unit":"minutes","action":"email"}]'), [{ form: 'timed', seconds: -10 * MIN, action: 'email' }]);
  });

  it('drops the read-only default mark', () => {
    assert.deepEqual(one({ amount: 1, unit: 'hours', when: 'before', action: 'display', default: true }), { form: 'timed', seconds: -HOUR, action: 'display' });
  });

  it('reads an entry marked unsupported by its trigger alone, trimmed, with any action and its edge', () => {
    assert.deepEqual(one({ trigger: ' -PT30S ', action: ' AUDIO ', unsupported: true }), { form: 'unsupported', trigger: '-PT30S', action: 'audio' });
    assert.deepEqual(one({ trigger: '20270112T090000Z', action: 'display', unsupported: true, relativeTo: 'end' }), {
      form: 'unsupported', trigger: '20270112T090000Z', action: 'display', relativeTo: 'end',
    });
    assert.deepEqual(one({ trigger: '-PT5M', unsupported: true, default: true }), { form: 'unsupported', trigger: '-PT5M', action: 'display' });
  });

  it('refuses an unsupported entry with no trigger', () => {
    for (const trigger of [undefined, ' ', 30]) {
      refused(() => coerceReminders([{ action: 'audio', unsupported: true, trigger }]), /reminders\[0\] is marked unsupported and has no 'trigger': pass the entry as get_calendar_event showed it\./);
    }
  });

  it('refuses a trigger on an entry not marked unsupported, naming both forms', () => {
    for (const entry of [{ trigger: '-PT30M' }, { trigger: '-PT30M', unsupported: false }, { trigger: '-PT30M', amount: 30, unit: 'minutes' }]) {
      refused(() => coerceReminders([entry]), /reminders\[0\]\.trigger cannot set a reminder\. Give \{ amount, unit, when\? \}, such as \{ amount: 30, unit: "minutes" \} for 30 minutes before the start, or on an all-day event \{ daysBefore, at \}, such as \{ daysBefore: 1, at: "09:00" \} for 9am the day before\./);
    }
  });

  it('refuses both forms in one entry, and neither, naming both', () => {
    refused(() => coerceReminders([{ amount: 30, unit: 'minutes', daysBefore: 1, at: '09:00' }]), /reminders\[0\] must be \{ amount, unit, when\? \}, .* or on an all-day event \{ daysBefore, at \}, .*for 9am the day before, never both forms at once\.$/);
    refused(() => coerceReminders([{ when: 'after', at: '09:00' }]), /never both forms at once\.$/);
    refused(() => coerceReminders([{ amount: 5, unit: 'minutes' }, { action: 'email' }]), /^reminders\[1\] must be \{ amount, unit, when\? \}, such as .* or on an all-day event \{ daysBefore, at \}, such as \{ daysBefore: 1, at: "09:00" \} for 9am the day before\.$/);
    refused(() => coerceReminders([{}]), /^reminders\[0\] must be \{ amount, unit, when\? \}/);
  });

  it('refuses an amount that is not a whole number of at least 0', () => {
    for (const amount of [-1, 1.5, 'abc', '-5', '1.5', '1e3', true, null, Number.MAX_SAFE_INTEGER + 1]) {
      refused(() => coerceReminders([{ amount, unit: 'minutes' }]), /reminders\[0\]\.amount must be a whole number, 0 for a reminder at the start itself\./);
    }
    refused(() => coerceReminders([{ unit: 'minutes' }]), /reminders\[0\]\.amount must be a whole number/);
  });

  it('refuses a daysBefore that is not a whole number of at least 0', () => {
    for (const daysBefore of [-1, 0.5, 'one', '-1', false]) {
      refused(() => coerceReminders([{ daysBefore, at: '09:00' }]), /reminders\[0\]\.daysBefore must be a whole number of days, 0 for the day the event starts\./);
    }
    refused(() => coerceReminders([{ at: '09:00' }]), /reminders\[0\]\.daysBefore must be a whole number/);
  });

  it('refuses a unit, a when or an at outside what it reads', () => {
    for (const unit of ['fortnights', 'm', 5, undefined]) {
      refused(() => coerceReminders([{ amount: 5, unit }]), /reminders\[0\]\.unit must be "minutes", "hours", "days" or "weeks"\./);
    }
    for (const when of ['during', '', 7]) {
      refused(() => coerceReminders([{ amount: 5, unit: 'minutes', when }]), /reminders\[0\]\.when must be "before" or "after"\./);
    }
    for (const at of ['9am', '24:00', '09:60', '0900', '09:00:00', '', 900, undefined]) {
      refused(() => coerceReminders([{ daysBefore: 1, at }]), /reminders\[0\]\.at must be a 24-hour clock time such as "09:00" or "17:30"\./);
    }
  });

  it('refuses relativeTo: "end" beside daysBefore', () => {
    refused(() => coerceReminders([{ daysBefore: 1, at: '09:00', relativeTo: 'end' }]), /reminders\[0\]\.relativeTo cannot go with daysBefore: an all-day reminder is placed on a day, at a clock time\./);
  });

  it('refuses a value that is not a list of objects', () => {
    refused(() => coerceReminders('-PT30M'), /^reminders must be an array of \{ amount, unit, when\? \} objects, or \{ daysBefore, at \} on an all-day event\.$/);
    refused(() => coerceReminders({ amount: 30, unit: 'minutes' }), /reminders must be an array/);
    refused(() => coerceReminders(['-PT30M']), /reminders\[0\] must be an object: \{ amount, unit, when\? \}, such as .* or on an all-day event \{ daysBefore, at \}/);
    refused(() => coerceReminders([null]), /reminders\[0\] must be an object/);
    refused(() => coerceReminders([[]]), /reminders\[0\] must be an object/);
  });

  it('names every unknown key and the valid ones', () => {
    refused(() => coerceReminders([{ amount: 30, unit: 'minutes', minutes: 30, sound: 'x' }]), /reminders\[0\] has unknown key\(s\): "minutes", "sound"\. Valid: amount, unit, when, daysBefore, at, action, relativeTo\./);
  });

  it('refuses an action or relativeTo outside the two it writes', () => {
    refused(() => coerceReminders([{ amount: 5, unit: 'minutes', action: 'audio' }]), /reminders\[0\]\.action must be "display" or "email"/);
    refused(() => coerceReminders([{ amount: 5, unit: 'minutes', action: 7 }]), /reminders\[0\]\.action must be "display" or "email"/);
    refused(() => coerceReminders([{ trigger: '-PT5M', unsupported: true, action: 7 }]), /reminders\[0\]\.action must be "display" or "email"/);
    refused(() => coerceReminders([{ amount: 5, unit: 'minutes', relativeTo: 'middle' }]), /reminders\[0\]\.relativeTo must be "start" or "end"/);
  });

  it('accepts the cap and refuses one more', () => {
    const entry = { amount: 5, unit: 'minutes' };
    assert.equal(coerceReminders(Array(MAX_REMINDERS).fill(entry))?.length, MAX_REMINDERS);
    refused(() => coerceReminders(Array(MAX_REMINDERS + 1).fill(entry)), new RegExp(`has ${MAX_REMINDERS + 1} entries; at most ${MAX_REMINDERS}`));
  });
});

describe('assertReminderForms', () => {
  it('passes each form on its own frame, and an unsupported entry on either', () => {
    const unsupported = one({ trigger: '-PT30S', unsupported: true });
    assert.doesNotThrow(() => assertReminderForms([one({ amount: 5, unit: 'minutes' }), unsupported], false));
    assert.doesNotThrow(() => assertReminderForms([one({ daysBefore: 1, at: '09:00' }), unsupported], true));
    assert.doesNotThrow(() => assertReminderForms([], true));
  });

  it('refuses the timed form on an all-day event, naming its position and the all-day form', () => {
    refused(
      () => assertReminderForms(wanted([{ daysBefore: 0, at: '08:00' }, { amount: 1, unit: 'days' }]), true),
      /^reminders\[1\] gives amount and unit, and this event is all-day: give \{ daysBefore, at \}, such as \{ daysBefore: 1, at: "09:00" \} for 9am the day before\.$/,
    );
  });

  it('refuses the all-day form on a timed event, naming its position and the timed form', () => {
    refused(
      () => assertReminderForms(wanted([{ daysBefore: 1, at: '09:00' }]), false),
      /^reminders\[0\] gives daysBefore and at, and this event is not all-day: give \{ amount, unit, when\? \}, such as \{ amount: 30, unit: "minutes" \} for 30 minutes before the start\.$/,
    );
  });
});

describe('specReminder', () => {
  it('shows a validated entry in the form a read shows it', () => {
    assert.deepEqual(specReminder(one({ amount: 30, unit: 'minutes' })), { amount: 30, unit: 'minutes', when: 'before', action: 'display' });
    assert.deepEqual(specReminder(one({ amount: 120, unit: 'minutes', action: 'email' })), { amount: 2, unit: 'hours', when: 'before', action: 'email' });
    assert.deepEqual(specReminder(one({ amount: 14, unit: 'days', when: 'after', relativeTo: 'end' })), { amount: 2, unit: 'weeks', when: 'after', action: 'display', relativeTo: 'end' });
    assert.deepEqual(specReminder(one({ amount: 0, unit: 'hours' })), { amount: 0, unit: 'minutes', action: 'display' });
    assert.deepEqual(specReminder(one({ daysBefore: 1, at: '9:00' })), { daysBefore: 1, at: '09:00', action: 'display' });
    assert.deepEqual(specReminder(one({ daysBefore: 0, at: '17:30', action: 'email' })), { daysBefore: 0, at: '17:30', action: 'email' });
  });

  it('shows an unsupported entry with its trigger and edge', () => {
    assert.deepEqual(specReminder(one({ trigger: '-PT30S', action: 'audio', unsupported: true })), { action: 'audio', unsupported: true, trigger: '-PT30S' });
    assert.deepEqual(specReminder(one({ trigger: '-PT15M', unsupported: true, relativeTo: 'end' })), { action: 'display', relativeTo: 'end', unsupported: true, trigger: '-PT15M' });
  });
});

describe('describeReminder', () => {
  const r = (fields: Partial<CalendarReminder>): CalendarReminder => ({ action: 'display', ...fields });

  it('words a timed reminder, singular and plural, before and after, from the start and from the end', () => {
    assert.equal(describeReminder(r({ amount: 30, unit: 'minutes', when: 'before' })), 'pop-up 30 minutes before');
    assert.equal(describeReminder(r({ amount: 1, unit: 'minutes', when: 'before' })), 'pop-up 1 minute before');
    assert.equal(describeReminder(r({ amount: 1, unit: 'hours', when: 'after' })), 'pop-up 1 hour after');
    assert.equal(describeReminder(r({ amount: 2, unit: 'days', when: 'before', action: 'email' })), 'email 2 days before');
    assert.equal(describeReminder(r({ amount: 1, unit: 'weeks', when: 'before' })), 'pop-up 1 week before');
    assert.equal(describeReminder(r({ amount: 15, unit: 'minutes', when: 'before', relativeTo: 'end' })), 'pop-up 15 minutes before the end');
    assert.equal(describeReminder(r({ amount: 1, unit: 'hours', when: 'after', relativeTo: 'end', action: 'email' })), 'email 1 hour after the end');
  });

  it('words a reminder at the start or the end itself', () => {
    assert.equal(describeReminder(r({ amount: 0, unit: 'minutes' })), 'pop-up at the start');
    assert.equal(describeReminder(r({ amount: 0, unit: 'minutes', relativeTo: 'end', action: 'email' })), 'email at the end');
  });

  it('words an all-day reminder on the day and days before, singular and plural', () => {
    assert.equal(describeReminder(r({ daysBefore: 0, at: '09:00' })), 'pop-up on the day at 09:00');
    assert.equal(describeReminder(r({ daysBefore: 1, at: '09:00' })), 'pop-up 1 day before at 09:00');
    assert.equal(describeReminder(r({ daysBefore: 7, at: '00:00', action: 'email' })), 'email 7 days before at 00:00');
  });

  it('marks a calendar default', () => {
    assert.equal(describeReminder(r({ amount: 1, unit: 'hours', when: 'before', default: true })), 'pop-up 1 hour before (calendar default)');
    assert.equal(describeReminder(r({ daysBefore: 1, at: '09:00', default: true })), 'pop-up 1 day before at 09:00 (calendar default)');
    assert.equal(describeReminder(r({ amount: 0, unit: 'minutes', default: true })), 'pop-up at the start (calendar default)');
    assert.equal(describeReminder({ action: 'audio', unsupported: true, trigger: '-PT5M', default: true }), 'audio reminder this server cannot write (-PT5M) (calendar default)');
  });

  it('words an unsupported reminder with its stored trigger and action', () => {
    assert.equal(describeReminder({ action: 'display', unsupported: true, trigger: '-PT30S' }), 'pop-up reminder this server cannot write (-PT30S)');
    assert.equal(describeReminder({ action: 'audio', unsupported: true, trigger: '20270112T090000Z' }), 'audio reminder this server cannot write (20270112T090000Z)');
    assert.equal(describeReminder({ action: '', unsupported: true, trigger: '-PT5M' }), 'unknown reminder this server cannot write (-PT5M)');
  });
});

describe('classifyAlarm', () => {
  it('reads a pop-up reminder in the write shape', () => {
    assert.deepEqual(stored(display('-PT30M')), { reminder: { amount: 30, unit: 'minutes', when: 'before', action: 'display' }, key: 'display|start|-1800' });
  });

  it('reads the Fastmail client shape, RELATED and UID included', () => {
    const got = stored(['UID:11111111-2222-3333-4444-555555555555', 'TRIGGER;RELATED=START:-PT1H', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder']);
    assert.deepEqual(got.reminder, { amount: 1, unit: 'hours', when: 'before', action: 'display' });
  });

  it('reads property names and parameters in any case', () => {
    assert.deepEqual(stored(['trigger;related=end:PT0S', 'action:DISPLAY']).reminder, { amount: 0, unit: 'minutes', action: 'display', relativeTo: 'end' });
  });

  it('reads a name or parameter with whitespace beside it as the bare one', () => {
    assert.deepEqual(stored(['TRIGGER ; RELATED=END :PT0S', 'ACTION:DISPLAY']).reminder, { amount: 0, unit: 'minutes', action: 'display', relativeTo: 'end' });
  });

  it('reads an email reminder to the login alone, in any case', () => {
    const got = stored(['TRIGGER:-P1D', 'ACTION:EMAIL', 'ATTENDEE:MAILTO:Owner@Example.com', 'SUMMARY:Reminder', 'DESCRIPTION:Reminder']);
    assert.deepEqual(got, { reminder: { amount: 1, unit: 'days', when: 'before', action: 'email' }, key: 'email|start|-86400' });
  });

  it('marks an email reminder to anyone else, or to two addresses, unsupported', () => {
    for (const attendees of [['ATTENDEE:mailto:other@example.com'], ['ATTENDEE:mailto:owner@example.com', 'ATTENDEE:mailto:other@example.com'], []]) {
      const got = stored(['TRIGGER:-P1D', 'ACTION:EMAIL', ...attendees]);
      assert.deepEqual(got, { reminder: { action: 'email', unsupported: true, trigger: '-P1D' } });
    }
  });

  it('marks a pop-up reminder carrying an attendee unsupported', () => {
    assert.equal(stored(display('-PT5M', ['ATTENDEE:mailto:owner@example.com'])).reminder.unsupported, true);
  });

  it('marks unsupported, as stored, whatever it could not write back', () => {
    const cases: Array<[string[], string, string]> = [
      [['TRIGGER;VALUE=DATE-TIME:20270112T090000Z', 'ACTION:DISPLAY'], '20270112T090000Z', 'display'],
      [['TRIGGER:-PT5M', 'ACTION:AUDIO'], '-PT5M', 'audio'],
      [display('-PT5M', ['REPEAT:2', 'DURATION:PT5M']), '-PT5M', 'display'],
      [display('-PT5M', ['ATTACH:https://example.com/chime.wav']), '-PT5M', 'display'],
      [display('-PT5M', ['X-OTHER-CLIENT:1']), '-PT5M', 'display'],
      [['TRIGGER:-PT5M', 'TRIGGER:-PT9M', 'ACTION:DISPLAY'], '-PT5M', 'display'],
      [['ACTION:DISPLAY'], '', 'display'],
      [['TRIGGER:-PT5M'], '-PT5M', ''],
      [display('-PT5M', ['not a property line']), '-PT5M', 'display'],
      [display('-PT30S'), '-PT30S', 'display'],
      [display('-PT1M30S'), '-PT1M30S', 'display'],
    ];
    for (const [lines, trigger, action] of cases) {
      assert.deepEqual(stored(lines), { reminder: { action, unsupported: true, trigger } }, lines.join(' / '));
    }
  });

  it('reads property names and parameters in any case, past padding and blank lines', () => {
    assert.deepEqual(stored(['trigger;related=end:-pt5m', '', 'action:display ', ' ']), {
      reminder: { amount: 5, unit: 'minutes', when: 'before', action: 'display', relativeTo: 'end' }, key: 'display|end|-300',
    });
    assert.ok(stored(['TRIGGER;VALUE=DURATION:-PT5M', 'ACTION:DISPLAY']).key);
  });

  it('accepts every property the Fastmail client and server put on a reminder', () => {
    const got = stored(['UID:u', 'X-JMAP-ID:u', 'TRIGGER:-PT5M', 'ACTION:EMAIL', `ATTENDEE:mailto:${LOGIN}`, 'SUMMARY:s', 'DESCRIPTION:d', 'ACKNOWLEDGED:20270101T000000Z', 'X-JMAP-DEFAULT-ALARM:FALSE'], true);
    assert.deepEqual(got, { reminder: { amount: 5, unit: 'minutes', when: 'before', action: 'email' }, key: 'email|start|-300' });
  });

  it('marks unsupported a trigger with an unknown parameter, a trigger that is no duration, and a second action', () => {
    assert.deepEqual(stored(['TRIGGER;X-OTHER=1:-PT5M', 'ACTION:DISPLAY']), { reminder: { action: 'display', unsupported: true, trigger: '-PT5M' } });
    assert.deepEqual(stored(['TRIGGER:soon', 'ACTION:DISPLAY']), { reminder: { action: 'display', unsupported: true, trigger: 'soon' } });
    assert.deepEqual(stored(['TRIGGER:-PT5M', 'ACTION:DISPLAY', 'ACTION:AUDIO']), { reminder: { action: 'display', unsupported: true, trigger: '-PT5M' } });
    assert.deepEqual(stored(['TRIGGER:-pt5m', 'ACTION:AUDIO']), { reminder: { action: 'audio', unsupported: true, trigger: '-pt5m' } });
  });

  it('marks an alarm holding a component unsupported', () => {
    assert.equal(classifyAlarm(display('-PT5M'), LOGIN, false, true).reminder.unsupported, true);
  });

  it('marks a default only while the event follows its calendar, on a writable and an unsupported reminder', () => {
    const lines = display('-PT1H', ['X-JMAP-DEFAULT-ALARM:TRUE']);
    assert.deepEqual(stored(lines, true).reminder, { amount: 1, unit: 'hours', when: 'before', action: 'display', default: true });
    assert.deepEqual(stored(lines, false).reminder, { amount: 1, unit: 'hours', when: 'before', action: 'display' });
    assert.deepEqual(stored(display('-PT1H'), true).reminder, { amount: 1, unit: 'hours', when: 'before', action: 'display' });
    assert.deepEqual(stored(display('-PT30S', ['X-JMAP-DEFAULT-ALARM:TRUE']), true), { reminder: { action: 'display', default: true, unsupported: true, trigger: '-PT30S' } });
  });

  it('finds the value past a colon inside a quoted parameter', () => {
    const got = stored(['TRIGGER:-PT5M', 'ACTION:EMAIL', 'ATTENDEE;CN="Owner: home":mailto:owner@example.com']);
    assert.ok(got.key);
  });

  it('reads an all-day reminder as a day and a clock time, keyed by its length', () => {
    assert.deepEqual(stored(display('-PT15H'), false, true), { reminder: { daysBefore: 1, at: '09:00', action: 'display' }, key: 'display|start|-54000' });
    assert.deepEqual(stored(['TRIGGER;RELATED=START:PT9H', 'ACTION:EMAIL', `ATTENDEE:mailto:${LOGIN}`], false, true), {
      reminder: { daysBefore: 0, at: '09:00', action: 'email' }, key: 'email|start|32400',
    });
  });

  it('marks unsupported on an all-day event one after the day it starts and one counted from the end', () => {
    assert.deepEqual(stored(display('PT25H'), false, true), { reminder: { action: 'display', unsupported: true, trigger: 'PT25H' } });
    assert.deepEqual(stored(['TRIGGER;RELATED=END:-PT15M', 'ACTION:DISPLAY'], false, true), {
      reminder: { action: 'display', relativeTo: 'end', unsupported: true, trigger: '-PT15M' },
    });
  });
});

// Every reminder a read shows, passed back as JSON through the write path's own coercion,
// matches the alarm it was read from: nothing is added and nothing removed.
describe('a reminder read and passed back is the one stored (#200)', () => {
  function passedBack(s: StoredReminder, allDay: boolean): ReminderSpec[] {
    const back = coerceReminders(JSON.parse(JSON.stringify([s.reminder])))!;
    assertReminderForms(back, allDay);
    return back;
  }

  const timed: Array<[string, Omit<CalendarReminder, 'action'>, boolean?]> = [
    ['-PT90M', { amount: 90, unit: 'minutes', when: 'before' }],
    ['-PT1H30M', { amount: 90, unit: 'minutes', when: 'before' }],
    ['-P1D', { amount: 1, unit: 'days', when: 'before' }],
    ['-PT24H', { amount: 1, unit: 'days', when: 'before' }],
    ['-P1W', { amount: 1, unit: 'weeks', when: 'before' }],
    ['-P7D', { amount: 1, unit: 'weeks', when: 'before' }],
    ['-P2W', { amount: 2, unit: 'weeks', when: 'before' }],
    ['-P14D', { amount: 2, unit: 'weeks', when: 'before' }],
    ['PT0S', { amount: 0, unit: 'minutes' }],
    ['-PT36H', { amount: 36, unit: 'hours', when: 'before' }],
    ['PT25H', { amount: 25, unit: 'hours', when: 'after' }],
    ['PT10M', { amount: 10, unit: 'minutes', when: 'after' }],
    ['-P1DT2H', { amount: 26, unit: 'hours', when: 'before' }],
    ['-PT15M', { amount: 15, unit: 'minutes', when: 'before', relativeTo: 'end' }, true],
  ];
  for (const [trigger, fields, fromEnd] of timed) {
    it(`timed ${fromEnd ? 'RELATED=END ' : ''}${trigger} reads as ${JSON.stringify(fields)} and matches itself`, () => {
      const s = stored([`TRIGGER${fromEnd ? ';RELATED=END' : ''}:${trigger}`, 'ACTION:DISPLAY']);
      assert.deepEqual(s.reminder, { ...fields, action: 'display' });
      assert.ok(s.key);
      assert.deepEqual(planReminders([s], passedBack(s, false), false), { remove: [], add: [], unsupportedKept: 0 });
    });
  }

  const allDay: Array<[string, { daysBefore: number; at: string }]> = [
    ['-PT15H', { daysBefore: 1, at: '09:00' }],
    ['PT9H', { daysBefore: 0, at: '09:00' }],
    ['-P1D', { daysBefore: 1, at: '00:00' }],
    ['-PT159H', { daysBefore: 7, at: '09:00' }],
    ['-P1W', { daysBefore: 7, at: '00:00' }],
    ['PT0S', { daysBefore: 0, at: '00:00' }],
  ];
  for (const [trigger, fields] of allDay) {
    it(`all-day ${trigger} reads as ${JSON.stringify(fields)} and matches itself`, () => {
      const s = stored(display(trigger), false, true);
      assert.deepEqual(s.reminder, { ...fields, action: 'display' });
      assert.ok(s.key);
      assert.deepEqual(planReminders([s], passedBack(s, true), false), { remove: [], add: [], unsupportedKept: 0 });
    });
  }

  const unsupported: Array<[string, string[], boolean]> = [
    ['timed -PT30S', ['TRIGGER:-PT30S', 'ACTION:DISPLAY'], false],
    ['all-day PT25H', ['TRIGGER:PT25H', 'ACTION:DISPLAY'], true],
    ['all-day RELATED=END -PT15M', ['TRIGGER;RELATED=END:-PT15M', 'ACTION:EMAIL', `ATTENDEE:mailto:${LOGIN}`], true],
    ['timed absolute date-time', ['TRIGGER;VALUE=DATE-TIME:20270112T090000Z', 'ACTION:DISPLAY'], false],
    ['all-day absolute date-time', ['TRIGGER;VALUE=DATE-TIME:20270112T090000Z', 'ACTION:DISPLAY'], true],
  ];
  for (const [label, lines, onAllDay] of unsupported) {
    it(`${label} reads as unsupported with its trigger, matches itself, and is never removed`, () => {
      const s = stored(lines, false, onAllDay);
      assert.equal(s.key, undefined);
      assert.equal(s.reminder.unsupported, true);
      assert.equal(s.reminder.trigger, lines[0].slice(lines[0].lastIndexOf(':') + 1));
      const back = passedBack(s, onAllDay);
      assert.equal(back[0].form, 'unsupported');
      assert.deepEqual(specReminder(back[0]), s.reminder);
      assert.deepEqual(planReminders([s], back, false), { remove: [], add: [], unsupportedKept: 1 });
      assert.deepEqual(planReminders([s], [], false), { remove: [], add: [], unsupportedKept: 1 });
      assert.deepEqual(planReminders([s], [], true), { remove: [], add: [], unsupportedKept: 1 });
    });
  }
});

describe('planReminders', () => {
  const three = [stored(display('-PT1H')), stored(display('-P1D')), stored(['TRIGGER:-PT5M', 'ACTION:AUDIO'])];

  it('keeps every stored reminder passed back and adds the rest', () => {
    const plan = planReminders(three, wanted([{ amount: 60, unit: 'minutes' }, { amount: 1, unit: 'days', action: 'display' }, { amount: 10, unit: 'minutes', action: 'email' }]), false);
    assert.deepEqual(plan, { remove: [], add: [{ form: 'timed', seconds: -10 * MIN, action: 'email' }], unsupportedKept: 1 });
  });

  it('matches by length of time: 14 days a stored -P2W, 24 hours a stored -P1D, and the reverse', () => {
    const weeks = [stored(display('-P2W'))];
    assert.deepEqual(planReminders(weeks, wanted([{ amount: 14, unit: 'days' }]), false).add, []);
    assert.deepEqual(planReminders(weeks, wanted([{ amount: 336, unit: 'hours' }]), false).add, []);
    const day = [stored(display('-P1D'))];
    assert.deepEqual(planReminders(day, wanted([{ amount: 24, unit: 'hours' }]), false).add, []);
    assert.deepEqual(planReminders(day, wanted([{ amount: 1440, unit: 'minutes' }]), false).add, []);
    assert.deepEqual(planReminders([stored(display('-PT24H'))], wanted([{ amount: 1, unit: 'days' }]), false).add, []);
    assert.deepEqual(planReminders([stored(display('-P14D'))], wanted([{ amount: 2, unit: 'weeks' }]), false).add, []);
  });

  it('matches an all-day entry by its length too', () => {
    const s = [stored(display('-PT15H'), false, true)];
    assert.deepEqual(planReminders(s, wanted([{ daysBefore: 1, at: '09:00' }]), false), { remove: [], add: [], unsupportedKept: 0 });
    refused(() => planReminders(s, wanted([{ daysBefore: 1, at: '09:01' }]), false), /This would remove a reminder/);
  });

  it('refuses a removal without the flag with a ReminderRemovalError listing what would go', () => {
    assert.throws(() => planReminders(three, wanted([{ amount: 1, unit: 'hours' }]), false), (e: unknown) => {
      assert.ok(e instanceof ReminderRemovalError);
      assert.ok(e instanceof InvalidInputError);
      assert.equal(e.message, 'This would remove a reminder stored on the event: [{"amount":1,"unit":"days","when":"before","action":"display"}]. Nothing was changed. '
        + 'Pass them in reminders as well to keep them, or pass replaceReminders: true to remove them.');
      assert.deepEqual(e.wouldRemove, [{ amount: 1, unit: 'days', when: 'before', action: 'display' }]);
      return true;
    });
    assert.throws(() => planReminders(three, [], false), (e: unknown) => {
      assert.ok(e instanceof ReminderRemovalError);
      assert.match(e.message, /^This would remove 2 reminders stored on the event/);
      assert.deepEqual(e.wouldRemove, [three[0].reminder, three[1].reminder]);
      return true;
    });
  });

  it('removes with the flag, and never an unsupported reminder', () => {
    assert.deepEqual(planReminders(three, [], true), { remove: [0, 1], add: [], unsupportedKept: 1 });
  });

  it('does not match across action, edge, direction or length', () => {
    const only = [stored(display('-PT1H'))];
    for (const entry of [
      { amount: 1, unit: 'hours', action: 'email' }, { amount: 1, unit: 'hours', relativeTo: 'end' },
      { amount: 1, unit: 'hours', when: 'after' }, { amount: 61, unit: 'minutes' },
    ]) {
      const plan = planReminders(only, wanted([entry]), true);
      assert.deepEqual(plan.remove, [0], JSON.stringify(entry));
      assert.equal(plan.add.length, 1, JSON.stringify(entry));
    }
  });

  it('matches stored duplicates one for one', () => {
    const twins = [stored(display('-PT1H')), stored(display('-PT1H'))];
    const hour = { amount: 1, unit: 'hours' };
    assert.deepEqual(planReminders(twins, wanted([hour, hour]), false).add, []);
    assert.deepEqual(planReminders(twins, wanted([hour]), true).remove, [1]);
    assert.equal(planReminders(twins, wanted([hour, hour, hour]), false).add.length, 1);
  });

  it('matches an unsupported entry to the stored unsupported reminder it was read from', () => {
    const plan = planReminders(three, wanted([{ amount: 1, unit: 'hours' }, { amount: 1, unit: 'days' }, { trigger: '-PT5M', action: 'audio', unsupported: true }]), false);
    assert.deepEqual(plan, { remove: [], add: [], unsupportedKept: 1 });
  });

  it('refuses an unsupported entry that matches nothing stored, and never matches it to a writable one', () => {
    const message = /reminders\[0\] is marked unsupported and matches no reminder stored on this event; an unsupported reminder can be kept, never added\./;
    refused(() => planReminders(three, wanted([{ trigger: '-PT9M', action: 'audio', unsupported: true }]), true), message);
    refused(() => planReminders(three, wanted([{ trigger: '-PT1H', action: 'display', unsupported: true }]), true), message);
    refused(() => planReminders(three, wanted([{ trigger: '-PT5M', action: 'audio', relativeTo: 'end', unsupported: true }]), true), message);
    refused(() => planReminders(three, wanted([{ trigger: '-PT5M', action: 'procedure', unsupported: true }]), true), message);
  });

  it('does not match a writable entry to an unsupported stored reminder of the same length', () => {
    const odd = [stored(display('-PT5M', ['REPEAT:2', 'DURATION:PT5M']))];
    assert.deepEqual(planReminders(odd, wanted([{ amount: 5, unit: 'minutes' }]), false), {
      remove: [], add: [{ form: 'timed', seconds: -5 * MIN, action: 'display' }], unsupportedKept: 1,
    });
  });
});

describe('reminderLines', () => {
  const triggerOf = (entry: unknown) => reminderLines(one(entry) as WritableReminderSpec, LOGIN, 'u')[2];

  it('writes a pop-up reminder as the Fastmail client does', () => {
    assert.deepEqual(reminderLines(one({ amount: 30, unit: 'minutes' }) as WritableReminderSpec, LOGIN, 'u-1'), [
      'BEGIN:VALARM', 'UID:u-1', 'TRIGGER;RELATED=START:-PT30M', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM',
    ]);
  });

  it('writes an email reminder to the login, with no text of its own, as the Fastmail client does', () => {
    assert.deepEqual(reminderLines(one({ amount: 0, unit: 'minutes', action: 'email', relativeTo: 'end' }) as WritableReminderSpec, LOGIN, 'u-2'), [
      'BEGIN:VALARM', 'UID:u-2', 'TRIGGER;RELATED=END:PT0S', 'ACTION:EMAIL', `ATTENDEE:mailto:${LOGIN}`, 'END:VALARM',
    ]);
  });

  it('writes each trigger as the Fastmail web app stores the same entry', () => {
    const cases: Array<[unknown, string]> = [
      [{ amount: 120, unit: 'minutes' }, '-PT2H'],
      [{ amount: 90, unit: 'minutes', when: 'after' }, 'PT1H30M'],
      [{ amount: 36, unit: 'hours' }, '-PT36H'],
      [{ amount: 25, unit: 'hours', when: 'after' }, 'PT25H'],
      [{ amount: 14, unit: 'days' }, '-P2W'],
      [{ amount: 3, unit: 'days' }, '-P3D'],
      [{ amount: 1, unit: 'weeks' }, '-P1W'],
      [{ amount: 0, unit: 'minutes' }, 'PT0S'],
      [{ amount: 0, unit: 'days', when: 'after' }, 'PT0S'],
      [{ daysBefore: 1, at: '09:00' }, '-PT15H'],
      [{ daysBefore: 0, at: '09:00' }, 'PT9H'],
      [{ daysBefore: 1, at: '00:00' }, '-P1D'],
      [{ daysBefore: 7, at: '09:00' }, '-PT159H'],
    ];
    for (const [entry, trigger] of cases) assert.equal(triggerOf(entry), `TRIGGER;RELATED=START:${trigger}`, JSON.stringify(entry));
  });

  it('writes what it reads back as writable and equal, on each frame', () => {
    const cases: Array<[unknown[], boolean]> = [
      [[{ amount: 30, unit: 'minutes' }, { amount: 1, unit: 'days', action: 'email' }, { amount: 0, unit: 'minutes', relativeTo: 'end' }, { amount: 90, unit: 'minutes', when: 'after' }], false],
      [[{ daysBefore: 1, at: '09:00' }, { daysBefore: 0, at: '17:30', action: 'email' }, { daysBefore: 7, at: '00:00' }], true],
    ];
    for (const [entries, allDay] of cases) {
      for (const spec of wanted(entries) as WritableReminderSpec[]) {
        const got = classifyAlarm(reminderLines(spec, LOGIN, 'u-3').slice(1, -1), LOGIN, false, false, allDay);
        assert.deepEqual(got.reminder, specReminder(spec));
        assert.ok(got.key);
        assert.deepEqual(planReminders([got], [spec], false), { remove: [], add: [], unsupportedKept: 0 });
      }
    }
  });
});
