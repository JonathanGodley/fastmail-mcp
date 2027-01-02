import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import {
  MAX_REMINDERS, assertReminderForms, classifyAlarm, coerceReminders, describeReminder, clientOffset,
  formatDuration, parseDuration, plainFields, planReminders, specReminder,
} from './calendar-reminders.js';
import type { CalendarReminder, ReminderOffset } from './calendar-reminders.js';
import { LOGIN, MIN, one, refused, s, wanted } from './testing/calendar-reminders-helpers.js';

const HOUR = 3600, DAY = 86400;

// An offset of days.
const d = (days: number): ReminderOffset => ({ days, seconds: 0 });

describe('parseDuration', () => {
  it('keeps calendar days apart from hours: -P1D is a day, -PT24H is 24 hours', () => {
    assert.deepEqual(parseDuration('-P1D'), d(-1));
    assert.deepEqual(parseDuration('-PT24H'), s(-DAY));
    assert.deepEqual(parseDuration('-P1DT2H'), { days: -1, seconds: -2 * HOUR });
  });

  it('reads equal times written differently as one, and a week as 7 days', () => {
    assert.deepEqual(parseDuration('-PT60M'), s(-HOUR));
    assert.deepEqual(parseDuration('-PT1H'), s(-HOUR));
    assert.deepEqual(parseDuration('-P1W'), d(-7));
    assert.deepEqual(parseDuration('-P7D'), d(-7));
  });

  it('reads every unit at any width and in any case, ignoring surrounding space, and a sign only on a length', () => {
    assert.deepEqual(parseDuration('PT5M'), s(5 * MIN));
    assert.deepEqual(parseDuration('+PT5M'), s(5 * MIN));
    assert.deepEqual(parseDuration('-pt15m'), s(-15 * MIN));
    assert.deepEqual(parseDuration(' -P1D '), d(-1));
    assert.deepEqual(parseDuration('-PT90S'), s(-90));
    assert.deepEqual(parseDuration('-P10W'), d(-70));
    assert.deepEqual(parseDuration('-P10DT10H10M10S'), { days: -10, seconds: -(10 * HOUR + 10 * MIN + 10) });
    for (const zero of ['-PT0S', 'PT0S', '-P0D']) {
      const got = parseDuration(zero)!;
      assert.ok(Object.is(got.days, 0) && Object.is(got.seconds, 0), zero);
    }
  });

  it('keeps before apart from after', () => {
    assert.deepEqual(parseDuration('-PT30M'), s(-30 * MIN));
    assert.deepEqual(parseDuration('PT30M'), s(30 * MIN));
  });

  it('is undefined for anything that is not a duration', () => {
    for (const value of ['', 'P', 'PT', '-P', '-P1DT', '30', 'X-PT30M', '30 minutes', '-PT30', '20270112T090000Z', '-P1W2D', 'PT1.5H', '-PT30M x']) {
      assert.equal(parseDuration(value), undefined, value);
    }
  });
});

describe('clientOffset', () => {
  it('passes days alone and a time that is not a whole number of days unchanged', () => {
    for (const offset of [d(-1), d(-14), d(8), s(25 * HOUR), s(-36 * HOUR), s(-90 * MIN), s(-15 * HOUR), s(0)]) {
      assert.deepEqual(clientOffset(offset), offset, JSON.stringify(offset));
    }
  });

  it('reads a time of a whole number of days as days: 24, 48 and 168 hours, 1440 minutes', () => {
    assert.deepEqual(clientOffset(s(-DAY)), d(-1));
    assert.deepEqual(clientOffset(s(-2 * DAY)), d(-2));
    assert.deepEqual(clientOffset(s(-7 * DAY)), d(-7));
    assert.deepEqual(clientOffset(s(-1440 * MIN)), d(-1));
    assert.deepEqual(clientOffset(s(3 * DAY)), d(3));
  });

  it('folds days and a time together into one: days when they make whole days, else a time', () => {
    assert.deepEqual(clientOffset({ days: -1, seconds: -2 * HOUR }), s(-26 * HOUR));
    assert.deepEqual(clientOffset({ days: -1, seconds: -9 * HOUR }), s(-33 * HOUR));
    assert.deepEqual(clientOffset({ days: -1, seconds: 15 * HOUR }), s(-9 * HOUR));
    assert.deepEqual(clientOffset({ days: -1, seconds: -DAY }), d(-2));
  });

  it('is undefined for a part of a minute', () => {
    assert.equal(clientOffset(s(-30)), undefined);
    assert.equal(clientOffset(s(-(HOUR + 30 * MIN + 10))), undefined);
    assert.equal(clientOffset({ days: -1, seconds: -10 }), undefined);
  });
});

describe('formatDuration', () => {
  it('writes each offset as the Fastmail web app stores it, days as days and a time as hours and minutes', () => {
    const cases: Array<[ReminderOffset, string]> = [
      [s(0), 'PT0S'],
      [d(0), 'PT0S'],
      [s(-120 * MIN), '-PT2H'],
      [s(90 * MIN), 'PT1H30M'],
      [s(-36 * HOUR), '-PT36H'],
      [s(25 * HOUR), 'PT25H'],
      [s(-DAY), '-PT24H'],
      [s(-7 * DAY), '-PT168H'],
      [d(-1), '-P1D'],
      [d(-2), '-P2D'],
      [d(-3), '-P3D'],
      [d(-14), '-P2W'],
      [d(-7), '-P1W'],
      [d(8), 'P8D'],
      [s(9 * HOUR), 'PT9H'],
      [s(-15 * HOUR), '-PT15H'],
      [s(-159 * HOUR), '-PT159H'],
      [s(-10 * MIN), '-PT10M'],
    ];
    for (const [offset, expected] of cases) assert.equal(formatDuration(offset), expected, JSON.stringify(offset));
  });

  it('reads back as the offset it was given', () => {
    for (const offset of [s(0), s(-30 * MIN), s(90 * MIN), s(-DAY), s(-(DAY + MIN)), d(-1), d(-8), d(21)]) {
      assert.deepEqual(parseDuration(formatDuration(offset)), offset, JSON.stringify(offset));
    }
  });
});

describe('plainFields', () => {
  it('reads a timed offset with its direction: days as weeks or days, a time as hours or minutes', () => {
    assert.deepEqual(plainFields(s(-90 * MIN), false), { amount: 90, unit: 'minutes', when: 'before' });
    assert.deepEqual(plainFields(s(-2 * HOUR), false), { amount: 2, unit: 'hours', when: 'before' });
    assert.deepEqual(plainFields(s(25 * HOUR), false), { amount: 25, unit: 'hours', when: 'after' });
    assert.deepEqual(plainFields(d(-1), false), { amount: 1, unit: 'days', when: 'before' });
    assert.deepEqual(plainFields(d(-14), false), { amount: 2, unit: 'weeks', when: 'before' });
    assert.deepEqual(plainFields(d(-10), false), { amount: 10, unit: 'days', when: 'before' });
    assert.deepEqual(plainFields(s(-15 * MIN), false, 'end'), { amount: 15, unit: 'minutes', when: 'before' });
  });

  it('reads 24 hours, through clientOffset, as 1 day, and 168 hours as 1 week', () => {
    assert.deepEqual(plainFields(clientOffset(s(-DAY))!, false), { amount: 1, unit: 'days', when: 'before' });
    assert.deepEqual(plainFields(clientOffset(s(-7 * DAY))!, false), { amount: 1, unit: 'weeks', when: 'before' });
    assert.deepEqual(plainFields(clientOffset({ days: -1, seconds: -2 * HOUR })!, false), { amount: 26, unit: 'hours', when: 'before' });
  });

  it('reads no offset as at the start, with no direction', () => {
    assert.deepEqual(plainFields(s(0), false), { amount: 0, unit: 'minutes' });
  });

  it('reads an all-day offset as a day before the start and a clock time on it', () => {
    assert.deepEqual(plainFields(s(-15 * HOUR), true), { daysBefore: 1, at: '09:00' });
    assert.deepEqual(plainFields(s(9 * HOUR), true), { daysBefore: 0, at: '09:00' });
    assert.deepEqual(plainFields(d(-1), true), { daysBefore: 1, at: '00:00' });
    assert.deepEqual(plainFields(s(-159 * HOUR), true), { daysBefore: 7, at: '09:00' });
    assert.deepEqual(plainFields(s(0), true), { daysBefore: 0, at: '00:00' });
    assert.deepEqual(plainFields(s(23 * HOUR + 59 * MIN), true), { daysBefore: 0, at: '23:59' });
    assert.deepEqual(plainFields(s(-(DAY + 5 * MIN)), true), { daysBefore: 2, at: '23:55' });
  });

  it('is undefined on an all-day event for after the day or from the end', () => {
    assert.equal(plainFields(d(1), true), undefined);
    assert.equal(plainFields(s(25 * HOUR), true), undefined);
    assert.equal(plainFields(s(-15 * MIN), true, 'end'), undefined);
    assert.equal(plainFields(s(0), true, 'end'), undefined);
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

  it('reads the timed form as an offset, before by default, and defaults the action to display', () => {
    assert.deepEqual(wanted([
      { amount: 30, unit: 'minutes' },
      { amount: 1, unit: 'days', action: 'EMAIL' },
      { amount: 10, unit: 'minutes', when: 'after' },
      { amount: 2, unit: 'weeks', when: 'before' },
      { amount: 0, unit: 'hours' },
      { amount: 5, unit: 'minutes', relativeTo: 'end' },
    ]), [
      { form: 'timed', offset: s(-30 * MIN), action: 'display' },
      { form: 'timed', offset: d(-1), action: 'email' },
      { form: 'timed', offset: s(10 * MIN), action: 'display' },
      { form: 'timed', offset: d(-14), action: 'display' },
      { form: 'timed', offset: s(0), action: 'display' },
      { form: 'timed', offset: s(-5 * MIN), action: 'display', relativeTo: 'end' },
    ]);
  });

  it('reads a whole number of days as days however it is given, and anything else as seconds', () => {
    assert.deepEqual(one({ amount: 24, unit: 'hours' }), { form: 'timed', offset: d(-1), action: 'display' });
    assert.deepEqual(one({ amount: 1440, unit: 'minutes' }), { form: 'timed', offset: d(-1), action: 'display' });
    assert.deepEqual(one({ amount: 48, unit: 'hours' }), { form: 'timed', offset: d(-2), action: 'display' });
    assert.deepEqual(one({ amount: 168, unit: 'hours' }), { form: 'timed', offset: d(-7), action: 'display' });
    assert.deepEqual(one({ amount: 36, unit: 'hours' }), { form: 'timed', offset: s(-36 * HOUR), action: 'display' });
    assert.deepEqual(one({ amount: 1, unit: 'days' }), { form: 'timed', offset: d(-1), action: 'display' });
    assert.deepEqual(one({ amount: 7, unit: 'days' }), { form: 'timed', offset: d(-7), action: 'display' });
    assert.deepEqual(one({ amount: 1, unit: 'weeks' }), { form: 'timed', offset: d(-7), action: 'display' });
  });

  it('reads the all-day form as the clock time less the days before, a whole number of days as days', () => {
    assert.deepEqual(wanted([
      { daysBefore: 1, at: '09:00' },
      { daysBefore: 0, at: '09:00', action: 'email' },
      { daysBefore: 1, at: '00:00' },
      { daysBefore: 7, at: '09:00' },
      { daysBefore: 0, at: '23:59' },
    ]), [
      { form: 'allDay', offset: s(-15 * HOUR), action: 'display' },
      { form: 'allDay', offset: s(9 * HOUR), action: 'email' },
      { form: 'allDay', offset: d(-1), action: 'display' },
      { form: 'allDay', offset: s(-159 * HOUR), action: 'display' },
      { form: 'allDay', offset: s(23 * HOUR + 59 * MIN), action: 'display' },
    ]);
  });

  it('reads leniently: a number as a string, a singular or capitalised unit, a padded when and action, a one-digit hour', () => {
    assert.deepEqual(one({ amount: '30', unit: 'Minute', when: ' After ', action: ' Email ' }), { form: 'timed', offset: s(30 * MIN), action: 'email' });
    assert.deepEqual(one({ amount: ' 2 ', unit: 'HOUR' }), { form: 'timed', offset: s(-2 * HOUR), action: 'display' });
    assert.deepEqual(one({ amount: 1, unit: 'week' }), { form: 'timed', offset: d(-7), action: 'display' });
    assert.deepEqual(one({ amount: 1, unit: ' day ' }), { form: 'timed', offset: d(-1), action: 'display' });
    assert.deepEqual(one({ daysBefore: '1', at: '9:05' }), { form: 'allDay', offset: s(9 * HOUR + 5 * MIN - DAY), action: 'display' });
    assert.deepEqual(one({ daysBefore: 0, at: ' 17:30 ' }), { form: 'allDay', offset: s(17 * HOUR + 30 * MIN), action: 'display' });
  });

  it('carries relativeTo only when it is the end', () => {
    assert.deepEqual(wanted([{ amount: 0, unit: 'minutes', relativeTo: 'end' }, { amount: 0, unit: 'minutes', relativeTo: 'start' }]), [
      { form: 'timed', offset: s(0), action: 'display', relativeTo: 'end' },
      { form: 'timed', offset: s(0), action: 'display' },
    ]);
    assert.deepEqual(one({ daysBefore: 1, at: '09:00', relativeTo: 'start' }), { form: 'allDay', offset: s(-15 * HOUR), action: 'display' });
  });

  it('accepts the whole list as a JSON string', () => {
    assert.deepEqual(coerceReminders('[{"amount":10,"unit":"minutes","action":"email"}]'), [{ form: 'timed', offset: s(-10 * MIN), action: 'email' }]);
  });

  it('drops the read-only default mark', () => {
    assert.deepEqual(one({ amount: 1, unit: 'hours', when: 'before', action: 'display', default: true }), { form: 'timed', offset: s(-HOUR), action: 'display' });
  });

  it('reads an entry marked unsupported by its trigger alone, trimmed, with any action and its edge', () => {
    assert.deepEqual(one({ trigger: ' -PT30S ', action: ' AUDIO ', unsupported: true }), { form: 'unsupported', trigger: '-PT30S', action: 'audio' });
    assert.deepEqual(one({ trigger: '20270112T090000Z', action: 'display', unsupported: true, relativeTo: 'end' }), {
      form: 'unsupported', trigger: '20270112T090000Z', action: 'display', relativeTo: 'end',
    });
    assert.deepEqual(one({ trigger: '-PT5M', unsupported: true, default: true }), { form: 'unsupported', trigger: '-PT5M', action: 'display' });
  });

  it('refuses an unsupported entry with no trigger', () => {
    for (const trigger of [undefined, 30]) {
      refused(() => coerceReminders([{ action: 'audio', unsupported: true, trigger }]), /reminders\[0\] is marked unsupported and has no 'trigger': pass the entry as get_calendar_event showed it\./);
    }
  });

  it('passes a stored reminder with no TRIGGER line back as it is shown', () => {
    const noTrigger = classifyAlarm(['ACTION:DISPLAY', 'DESCRIPTION:Reminder'], LOGIN, false, false, false);
    assert.deepEqual(noTrigger.reminder, { action: 'display', unsupported: true, trigger: '' });
    const back = coerceReminders(JSON.parse(JSON.stringify([noTrigger.reminder])))!;
    assert.deepEqual(planReminders([noTrigger], back, false), { remove: [], add: [], unsupportedKept: 1 });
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
