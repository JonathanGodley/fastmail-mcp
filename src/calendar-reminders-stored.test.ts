import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import {
  ReminderRemovalError, assertReminderForms, classifyAlarm, coerceReminders, planReminders,
  reminderLines, specReminder,
} from './calendar-reminders.js';
import type {
  CalendarReminder, ReminderSpec, StoredReminder, WritableReminderSpec,
} from './calendar-reminders.js';
import { InvalidInputError } from './coerce.js';
import { LOGIN, MIN, one, refused, s, wanted } from './testing/calendar-reminders-helpers.js';

const display = (trigger: string, extra: string[] = []) => [`TRIGGER:${trigger}`, 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', ...extra];
const stored = (lines: string[], followsDefaults = false, allDay = false): StoredReminder => classifyAlarm(lines, LOGIN, followsDefaults, false, allDay);

describe('classifyAlarm', () => {
  it('reads a pop-up reminder in the write shape', () => {
    assert.deepEqual(stored(display('-PT30M')), { reminder: { amount: 30, unit: 'minutes', when: 'before', action: 'display' }, key: 'display|start|0d|-1800s' });
  });

  it('reads the Fastmail client shape, RELATED and UID included', () => {
    const got = stored(['UID:11111111-2222-3333-4444-555555555555', 'TRIGGER;RELATED=START:-PT1H', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder']);
    assert.deepEqual(got.reminder, { amount: 1, unit: 'hours', when: 'before', action: 'display' });
  });

  it('reads property names and parameters in any case', () => {
    assert.deepEqual(stored(['trigger;related=end:PT0S', 'action:DISPLAY']).reminder, { amount: 0, unit: 'minutes', action: 'display', relativeTo: 'end' });
  });

  describe('whitespace on an alarm line (#289)', () => {
    const end = { action: 'display', relativeTo: 'end' as const, unsupported: true as const, trigger: 'PT0S' };
    const cases: Array<[string, string[], StoredReminder['reminder']]> = [
      ['after the name', ['TRIGGER ;RELATED=END:PT0S', 'ACTION:DISPLAY'], end],
      ['before the name', [' TRIGGER;RELATED=END:PT0S', 'ACTION:DISPLAY'], end],
      ['before a parameter name', ['TRIGGER; RELATED=END:PT0S', 'ACTION:DISPLAY'], end],
      ['after the last trigger parameter value', ['TRIGGER;RELATED=END :PT0S', 'ACTION:DISPLAY'], end],
      ['after a trigger parameter value and before the next', ['TRIGGER;VALUE=DURATION ;RELATED=END:PT0S', 'ACTION:DISPLAY'], end],
      ['in three places at once', ['TRIGGER ; RELATED=END :PT0S', 'ACTION:DISPLAY'], end],
      ['after the name of the action', ['TRIGGER;RELATED=END:PT0S', 'ACTION :DISPLAY'], end],
      ['before a parameter name on another line', ['TRIGGER;RELATED=END:PT0S', 'ACTION:DISPLAY', 'DESCRIPTION; LANGUAGE=en:Reminder'], end],
      ['after a parameter name on another line', ['TRIGGER;RELATED=END:PT0S', 'ACTION:DISPLAY', 'DESCRIPTION;LANGUAGE =en:Reminder'], end],
      // Neither is the exact parameter, so the edge is not read from it.
      ['after a trigger parameter name', ['TRIGGER;RELATED =END:PT0S', 'ACTION:DISPLAY'], { action: 'display', unsupported: true, trigger: 'PT0S' }],
      ['before a trigger parameter value', ['TRIGGER;RELATED= END:PT0S', 'ACTION:DISPLAY'], { action: 'display', unsupported: true, trigger: 'PT0S' }],
    ];
    for (const [where, lines, reminder] of cases) {
      it(`marks the alarm unsupported: ${where}`, () => {
        assert.deepEqual(stored(lines), { reminder });
      });
    }

    it('reads whitespace in or beside another line\'s parameter value as before', () => {
      for (const param of ['CN=Me ', 'CN= Me', 'CN=Me Too', 'CN=" Me = You "']) {
        assert.deepEqual(stored(['TRIGGER:-P1D', 'ACTION:EMAIL', `ATTENDEE;${param}:mailto:${LOGIN}`]), {
          reminder: { amount: 1, unit: 'days', when: 'before', action: 'email' }, key: 'email|start|-1d|0s',
        }, param);
      }
    });

    it('reads whitespace beside a line\'s value as before', () => {
      assert.deepEqual(stored(['TRIGGER: PT0S ', 'ACTION: DISPLAY ']), { reminder: { amount: 0, unit: 'minutes', action: 'display' }, key: 'display|start|0d|0s' });
    });
  });

  it('reads an email reminder to the login alone, in any case', () => {
    const got = stored(['TRIGGER:-P1D', 'ACTION:EMAIL', 'ATTENDEE:MAILTO:Owner@Example.com', 'SUMMARY:Reminder', 'DESCRIPTION:Reminder']);
    assert.deepEqual(got, { reminder: { amount: 1, unit: 'days', when: 'before', action: 'email' }, key: 'email|start|-1d|0s' });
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
      reminder: { amount: 5, unit: 'minutes', when: 'before', action: 'display', relativeTo: 'end' }, key: 'display|end|0d|-300s',
    });
    assert.ok(stored(['TRIGGER;VALUE=DURATION:-PT5M', 'ACTION:DISPLAY']).key);
  });

  it('accepts every property the Fastmail client and server put on a reminder', () => {
    const got = stored(['UID:u', 'X-JMAP-ID:u', 'TRIGGER:-PT5M', 'ACTION:EMAIL', `ATTENDEE:mailto:${LOGIN}`, 'SUMMARY:s', 'DESCRIPTION:d', 'ACKNOWLEDGED:20270101T000000Z', 'X-JMAP-DEFAULT-ALARM:FALSE'], true);
    assert.deepEqual(got, { reminder: { amount: 5, unit: 'minutes', when: 'before', action: 'email' }, key: 'email|start|0d|-300s' });
  });

  it('marks unsupported a trigger with an unknown parameter, a trigger that is no duration, and a second action', () => {
    assert.deepEqual(stored(['TRIGGER;X-OTHER=1:-PT5M', 'ACTION:DISPLAY']), { reminder: { action: 'display', unsupported: true, trigger: '-PT5M' } });
    assert.deepEqual(stored(['TRIGGER:soon', 'ACTION:DISPLAY']), { reminder: { action: 'display', unsupported: true, trigger: 'soon' } });
    assert.deepEqual(stored(['TRIGGER:-PT5M', 'ACTION:DISPLAY', 'ACTION:AUDIO']), { reminder: { action: 'display', unsupported: true, trigger: '-PT5M' } });
    assert.deepEqual(stored(['TRIGGER:-pt5m', 'ACTION:AUDIO']), { reminder: { action: 'audio', unsupported: true, trigger: '-pt5m' } });
  });

  it('marks an alarm holding a component unsupported', () => {
    assert.equal(classifyAlarm(display('-PT5M'), LOGIN, false, true, false).reminder.unsupported, true);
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

  it('reads an all-day reminder as a day and a clock time, keyed by its offset in that frame', () => {
    assert.deepEqual(stored(display('-PT15H'), false, true), { reminder: { daysBefore: 1, at: '09:00', action: 'display' }, key: 'display|start|0d|-54000s' });
    assert.deepEqual(stored(['TRIGGER;RELATED=START:PT9H', 'ACTION:EMAIL', `ATTENDEE:mailto:${LOGIN}`], false, true), {
      reminder: { daysBefore: 0, at: '09:00', action: 'email' }, key: 'email|start|0d|32400s',
    });
    assert.deepEqual(stored(display('-PT24H'), false, true), { reminder: { daysBefore: 1, at: '00:00', action: 'display' }, key: 'display|start|-1d|0s' });
    assert.deepEqual(stored(display('-P1DT9H'), false, true), { reminder: { daysBefore: 2, at: '15:00', action: 'display' }, key: 'display|start|0d|-118800s' });
  });

  it('reads a timed reminder of 24 hours as 1 day and of 48 hours as 2 days, keyed as days', () => {
    assert.deepEqual(stored(display('-P1D')), { reminder: { amount: 1, unit: 'days', when: 'before', action: 'display' }, key: 'display|start|-1d|0s' });
    assert.deepEqual(stored(display('-PT24H')), { reminder: { amount: 1, unit: 'days', when: 'before', action: 'display' }, key: 'display|start|-1d|0s' });
    assert.deepEqual(stored(display('-PT48H')), { reminder: { amount: 2, unit: 'days', when: 'before', action: 'display' }, key: 'display|start|-2d|0s' });
  });

  it('reads a timed trigger of days and a time together as hours, and marks one with seconds unsupported', () => {
    assert.deepEqual(stored(display('-P1DT2H')), { reminder: { amount: 26, unit: 'hours', when: 'before', action: 'display' }, key: 'display|start|0d|-93600s' });
    assert.deepEqual(stored(display('-PT1H30M10S')), { reminder: { action: 'display', unsupported: true, trigger: '-PT1H30M10S' } });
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
    ['-PT1440M', { amount: 1, unit: 'days', when: 'before' }],
    ['-PT48H', { amount: 2, unit: 'days', when: 'before' }],
    ['-PT168H', { amount: 1, unit: 'weeks', when: 'before' }],
    ['-P1DT2H', { amount: 26, unit: 'hours', when: 'before' }],
    ['-P2D', { amount: 2, unit: 'days', when: 'before' }],
    ['-P1W', { amount: 1, unit: 'weeks', when: 'before' }],
    ['-P7D', { amount: 1, unit: 'weeks', when: 'before' }],
    ['-P2W', { amount: 2, unit: 'weeks', when: 'before' }],
    ['-P14D', { amount: 2, unit: 'weeks', when: 'before' }],
    ['PT0S', { amount: 0, unit: 'minutes' }],
    ['-PT36H', { amount: 36, unit: 'hours', when: 'before' }],
    ['PT25H', { amount: 25, unit: 'hours', when: 'after' }],
    ['PT10M', { amount: 10, unit: 'minutes', when: 'after' }],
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
    ['-PT24H', { daysBefore: 1, at: '00:00' }],
    ['-P1DT9H', { daysBefore: 2, at: '15:00' }],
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
    ['timed -PT1H30M10S', ['TRIGGER:-PT1H30M10S', 'ACTION:DISPLAY'], false],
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
    assert.deepEqual(plan, { remove: [], add: [{ form: 'timed', offset: s(-10 * MIN), action: 'email' }], unsupportedKept: 1 });
  });

  it('matches equal offsets written differently: 60 minutes a stored -PT1H, 14 days a stored -P2W, 7 days a stored -P1W', () => {
    const nothing = { remove: [], add: [], unsupportedKept: 0 };
    assert.deepEqual(planReminders([stored(display('-PT1H'))], wanted([{ amount: 60, unit: 'minutes' }]), false), nothing);
    assert.deepEqual(planReminders([stored(display('-P2W'))], wanted([{ amount: 14, unit: 'days' }]), false), nothing);
    assert.deepEqual(planReminders([stored(display('-P1W'))], wanted([{ amount: 7, unit: 'days' }]), false), nothing);
    assert.deepEqual(planReminders([stored(display('-P14D'))], wanted([{ amount: 2, unit: 'weeks' }]), false), nothing);
    assert.deepEqual(planReminders([stored(display('-PT24H'))], wanted([{ amount: 1440, unit: 'minutes' }]), false), nothing);
  });

  it('matches days against the same length in hours: 1 day and a stored -PT24H, 24 hours and a stored -P1D, 26 hours and a stored -P1DT2H', () => {
    const nothing = { remove: [], add: [], unsupportedKept: 0 };
    const cases: Array<[string, unknown]> = [
      ['-PT24H', { amount: 1, unit: 'days' }],
      ['-P1D', { amount: 24, unit: 'hours' }],
      ['-P1D', { amount: 1440, unit: 'minutes' }],
      ['-PT48H', { amount: 2, unit: 'days' }],
      ['-P2W', { amount: 336, unit: 'hours' }],
      ['-P1DT2H', { amount: 26, unit: 'hours' }],
    ];
    for (const [trigger, entry] of cases) {
      assert.deepEqual(planReminders([stored(display(trigger))], wanted([entry]), false), nothing, `${JSON.stringify(entry)} against ${trigger}`);
    }
  });

  it('does not match a day against a day and a minute', () => {
    const plan = planReminders([stored(display('-PT24H'))], wanted([{ amount: 1441, unit: 'minutes' }]), true);
    assert.deepEqual(plan, { remove: [0], add: [{ form: 'timed', offset: s(-1441 * MIN), action: 'display' }], unsupportedKept: 0 });
  });

  it('matches an all-day entry by its offset too', () => {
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
      remove: [], add: [{ form: 'timed', offset: s(-5 * MIN), action: 'display' }], unsupportedKept: 1,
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
      [{ amount: 2, unit: 'weeks' }, '-P2W'],
      [{ amount: 1, unit: 'days' }, '-P1D'],
      [{ amount: 2, unit: 'days' }, '-P2D'],
      [{ amount: 7, unit: 'days' }, '-P1W'],
      [{ amount: 24, unit: 'hours' }, '-P1D'],
      [{ amount: 48, unit: 'hours' }, '-P2D'],
      [{ amount: 168, unit: 'hours' }, '-P1W'],
      [{ amount: 1440, unit: 'minutes' }, '-P1D'],
      [{ amount: 26, unit: 'hours' }, '-PT26H'],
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
      [[{ amount: 30, unit: 'minutes' }, { amount: 1, unit: 'days', action: 'email' }, { amount: 0, unit: 'minutes', relativeTo: 'end' }, { amount: 90, unit: 'minutes', when: 'after' },
        { amount: 24, unit: 'hours' }, { amount: 7, unit: 'days' }], false],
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
