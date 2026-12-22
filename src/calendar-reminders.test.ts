import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import {
  MAX_REMINDERS, classifyAlarm, coerceReminders, durationKey, planReminders, reminderLines,
} from './calendar-reminders.js';
import type { StoredReminder } from './calendar-reminders.js';
import { InvalidInputError } from './coerce.js';

const LOGIN = 'owner@example.com';

// The class is asserted with the message: a plain Error maps to InternalError, not InvalidParams.
function refused(fn: () => unknown, message: RegExp): void {
  assert.throws(fn, (e: unknown) => {
    assert.ok(e instanceof InvalidInputError, `expected InvalidInputError, got ${String(e)}`);
    assert.match(e.message, message);
    return true;
  });
}

const display = (trigger: string, extra: string[] = []) => [`TRIGGER:${trigger}`, 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', ...extra];
const stored = (lines: string[], followsDefaults = false): StoredReminder => classifyAlarm(lines, LOGIN, followsDefaults);

describe('durationKey', () => {
  it('reads equal lengths written differently as one duration', () => {
    assert.equal(durationKey('-PT60M'), durationKey('-PT1H'));
    assert.equal(durationKey('-P1W'), durationKey('-P7D'));
    assert.equal(durationKey('-pt15m'), durationKey('-PT15M'));
    assert.equal(durationKey('+PT5M'), durationKey('PT5M'));
    assert.equal(durationKey('-PT0S'), durationKey('PT0S'));
    assert.equal(durationKey('-P1DT2H'), '-1d7200s');
  });

  it('reads every unit at any width, ignoring surrounding space', () => {
    assert.equal(durationKey('PT5M'), '+0d300s');
    assert.equal(durationKey(' -P1D '), '-1d0s');
    assert.equal(durationKey('-PT90S'), '-0d90s');
    assert.equal(durationKey('-P10W'), '-70d0s');
    assert.equal(durationKey('-P10DT10H10M10S'), '-10d36610s');
  });

  it('keeps a nominal day apart from 24 hours, and before apart from after', () => {
    assert.notEqual(durationKey('-P1D'), durationKey('-PT24H'));
    assert.notEqual(durationKey('-PT30M'), durationKey('PT30M'));
  });

  it('is undefined for anything that is not a duration', () => {
    for (const value of ['', 'P', 'PT', '-P', '-P1DT', '30', 'X-PT30M', '30 minutes', '-PT30', '20270112T090000Z', '-P1W2D', 'PT1.5H', '-PT30M x']) {
      assert.equal(durationKey(value), undefined, value);
    }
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

  it('defaults the action to display and normalises case', () => {
    assert.deepEqual(coerceReminders([{ trigger: ' -pt30m ' }, { trigger: '-P1D', action: 'EMAIL' }]), [
      { trigger: '-PT30M', action: 'display' },
      { trigger: '-P1D', action: 'email' },
    ]);
  });

  it('trims the action, and both fields of an entry marked unsupported', () => {
    assert.deepEqual(coerceReminders([{ trigger: '-PT5M', action: ' Email ' }]), [{ trigger: '-PT5M', action: 'email' }]);
    assert.deepEqual(coerceReminders([{ trigger: ' -PT5M ', action: ' AUDIO ', unsupported: true }]), [{ trigger: '-PT5M', action: 'audio', unsupported: true }]);
  });

  it('names every unknown key', () => {
    refused(() => coerceReminders([{ trigger: '-PT30M', minutes: 30, sound: 'x' }]), /unknown key\(s\): "minutes", "sound"\./);
  });

  it('carries relativeTo only when it is the end', () => {
    assert.deepEqual(coerceReminders([{ trigger: 'PT0S', relativeTo: 'end' }, { trigger: 'PT0S', relativeTo: 'start' }]), [
      { trigger: 'PT0S', action: 'display', relativeTo: 'end' },
      { trigger: 'PT0S', action: 'display' },
    ]);
  });

  it('accepts the whole list as a JSON string', () => {
    assert.deepEqual(coerceReminders('[{"trigger":"-PT10M","action":"email"}]'), [{ trigger: '-PT10M', action: 'email' }]);
  });

  it('drops the read-only default mark and keeps the unsupported one', () => {
    assert.deepEqual(coerceReminders([{ trigger: '-PT1H', action: 'display', default: true }]), [{ trigger: '-PT1H', action: 'display' }]);
    assert.deepEqual(coerceReminders([{ trigger: '20270112T090000Z', action: 'AUDIO', unsupported: true }]), [
      { trigger: '20270112T090000Z', action: 'audio', unsupported: true },
    ]);
  });

  it('refuses a value that is not a list of objects', () => {
    refused(() => coerceReminders('-PT30M'), /reminders must be an array of \{ trigger, action\?, relativeTo\? \} objects\./);
    refused(() => coerceReminders({ trigger: '-PT30M' }), /reminders must be an array/);
    refused(() => coerceReminders(['-PT30M']), /reminders\[0\] must be an object/);
    refused(() => coerceReminders([null]), /reminders\[0\] must be an object/);
    refused(() => coerceReminders([[]]), /reminders\[0\] must be an object/);
  });

  it('refuses an unknown key by name', () => {
    refused(() => coerceReminders([{ trigger: '-PT30M', minutes: 30 }]), /reminders\[0\] has unknown key\(s\): "minutes"\. Valid: trigger, action, relativeTo\./);
  });

  it('refuses a missing, blank or non-duration trigger, naming the position', () => {
    refused(() => coerceReminders([{ trigger: '-PT5M' }, { action: 'display' }]), /reminders\[1\] is missing 'trigger'/);
    refused(() => coerceReminders([{ trigger: ' ' }]), /reminders\[0\] is missing 'trigger'/);
    refused(() => coerceReminders([{ trigger: 30 }]), /reminders\[0\] is missing 'trigger'/);
    refused(() => coerceReminders([{ trigger: '30 minutes' }]), /reminders\[0\]\.trigger must be a signed iCalendar duration/);
    refused(() => coerceReminders([{ trigger: '20270112T090000Z' }]), /fixed date and time cannot be set here/);
  });

  it('refuses an action or relativeTo outside the two it writes', () => {
    refused(() => coerceReminders([{ trigger: '-PT5M', action: 'audio' }]), /reminders\[0\]\.action must be "display" or "email"/);
    refused(() => coerceReminders([{ trigger: '-PT5M', action: 7 }]), /reminders\[0\]\.action must be "display" or "email"/);
    refused(() => coerceReminders([{ trigger: '-PT5M', relativeTo: 'middle' }]), /reminders\[0\]\.relativeTo must be "start" or "end"/);
  });

  it('accepts the cap and refuses one more', () => {
    const entry = { trigger: '-PT5M' };
    assert.equal(coerceReminders(Array(MAX_REMINDERS).fill(entry))?.length, MAX_REMINDERS);
    refused(() => coerceReminders(Array(MAX_REMINDERS + 1).fill(entry)), new RegExp(`has ${MAX_REMINDERS + 1} entries; at most ${MAX_REMINDERS}`));
  });
});

describe('classifyAlarm', () => {
  it('reads a pop-up reminder in the write shape', () => {
    assert.deepEqual(stored(display('-PT30M')), { reminder: { trigger: '-PT30M', action: 'display' }, key: 'display|start|-0d1800s' });
  });

  it('reads the Fastmail client shape, RELATED and UID included', () => {
    const got = stored(['UID:11111111-2222-3333-4444-555555555555', 'TRIGGER;RELATED=START:-PT1H', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder']);
    assert.deepEqual(got.reminder, { trigger: '-PT1H', action: 'display' });
  });

  it('reads property names and parameters in any case', () => {
    assert.deepEqual(stored(['trigger;related=end:PT0S', 'action:DISPLAY']).reminder, { trigger: 'PT0S', action: 'display', relativeTo: 'end' });
  });

  it('reads a name or parameter with whitespace beside it as the bare one', () => {
    assert.deepEqual(stored(['TRIGGER ; RELATED=END :PT0S', 'ACTION:DISPLAY']).reminder, { trigger: 'PT0S', action: 'display', relativeTo: 'end' });
  });

  it('reports a trigger counted from the end', () => {
    assert.deepEqual(stored(['TRIGGER;RELATED=END:PT0S', 'ACTION:DISPLAY']).reminder, { trigger: 'PT0S', action: 'display', relativeTo: 'end' });
  });

  it('reads an email reminder to the login alone, in any case', () => {
    const got = stored(['TRIGGER:-P1D', 'ACTION:EMAIL', 'ATTENDEE:MAILTO:Owner@Example.com', 'SUMMARY:Reminder', 'DESCRIPTION:Reminder']);
    assert.deepEqual(got.reminder, { trigger: '-P1D', action: 'email' });
    assert.ok(got.key);
  });

  it('marks an email reminder to anyone else, or to two addresses, unsupported', () => {
    for (const attendees of [['ATTENDEE:mailto:other@example.com'], ['ATTENDEE:mailto:owner@example.com', 'ATTENDEE:mailto:other@example.com'], []]) {
      const got = stored(['TRIGGER:-P1D', 'ACTION:EMAIL', ...attendees]);
      assert.deepEqual(got, { reminder: { trigger: '-P1D', action: 'email', unsupported: true } });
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
    ];
    for (const [lines, trigger, action] of cases) {
      assert.deepEqual(stored(lines), { reminder: { trigger, action, unsupported: true } }, lines.join(' / '));
    }
  });

  it('reads property names and parameters in any case, past padding and blank lines', () => {
    assert.deepEqual(stored(['trigger;related=end:-pt5m', '', 'action:display ', ' ']), { reminder: { trigger: '-PT5M', action: 'display', relativeTo: 'end' }, key: 'display|end|-0d300s' });
    assert.ok(stored(['TRIGGER;VALUE=DURATION:-PT5M', 'ACTION:DISPLAY']).key);
  });

  it('accepts every property the Fastmail client and server put on a reminder', () => {
    const got = stored(['UID:u', 'X-JMAP-ID:u', 'TRIGGER:-PT5M', 'ACTION:EMAIL', `ATTENDEE:mailto:${LOGIN}`, 'SUMMARY:s', 'DESCRIPTION:d', 'ACKNOWLEDGED:20270101T000000Z', 'X-JMAP-DEFAULT-ALARM:FALSE'], true);
    assert.deepEqual(got, { reminder: { trigger: '-PT5M', action: 'email' }, key: 'email|start|-0d300s' });
  });

  it('marks unsupported a trigger with an unknown parameter, a trigger that is no duration, and a second action', () => {
    assert.deepEqual(stored(['TRIGGER;X-OTHER=1:-PT5M', 'ACTION:DISPLAY']), { reminder: { trigger: '-PT5M', action: 'display', unsupported: true } });
    assert.deepEqual(stored(['TRIGGER:soon', 'ACTION:DISPLAY']), { reminder: { trigger: 'soon', action: 'display', unsupported: true } });
    assert.deepEqual(stored(['TRIGGER:-PT5M', 'ACTION:DISPLAY', 'ACTION:AUDIO']), { reminder: { trigger: '-PT5M', action: 'display', unsupported: true } });
    assert.deepEqual(stored(['TRIGGER:-pt5m', 'ACTION:AUDIO']), { reminder: { trigger: '-pt5m', action: 'audio', unsupported: true } });
  });

  it('marks an alarm holding a component unsupported', () => {
    assert.equal(classifyAlarm(display('-PT5M'), LOGIN, false, true).reminder.unsupported, true);
  });

  it('marks a default only while the event follows its calendar', () => {
    const lines = display('-PT1H', ['X-JMAP-DEFAULT-ALARM:TRUE']);
    assert.deepEqual(stored(lines, true).reminder, { trigger: '-PT1H', action: 'display', default: true });
    assert.deepEqual(stored(lines, false).reminder, { trigger: '-PT1H', action: 'display' });
    assert.deepEqual(stored(display('-PT1H'), true).reminder, { trigger: '-PT1H', action: 'display' });
  });

  it('finds the value past a colon inside a quoted parameter', () => {
    const got = stored(['TRIGGER:-PT5M', 'ACTION:EMAIL', 'ATTENDEE;CN="Owner: home":mailto:owner@example.com']);
    assert.ok(got.key);
  });
});

describe('planReminders', () => {
  const wanted = (list: unknown) => coerceReminders(list) ?? [];
  const three = [stored(display('-PT1H')), stored(display('-P1D')), stored(['TRIGGER:-PT5M', 'ACTION:AUDIO'])];

  it('keeps every stored reminder passed back and adds the rest', () => {
    const plan = planReminders(three, wanted([{ trigger: '-PT60M' }, { trigger: '-P1D', action: 'display' }, { trigger: '-PT10M', action: 'email' }]), false);
    assert.deepEqual(plan, { remove: [], add: [{ trigger: '-PT10M', action: 'email' }], unsupportedKept: 1 });
  });

  it('refuses a removal without the flag, listing what would go', () => {
    refused(
      () => planReminders(three, wanted([{ trigger: '-PT1H' }]), false),
      /This would remove a reminder stored on the event: \[\{"trigger":"-P1D","action":"display"\}\]\. Nothing was changed\. Pass them in reminders as well to keep them, or pass replaceReminders: true to remove them\./,
    );
    refused(() => planReminders(three, [], false), /This would remove 2 reminders stored on the event/);
  });

  it('removes with the flag, and never an unsupported reminder', () => {
    assert.deepEqual(planReminders(three, [], true), { remove: [0, 1], add: [], unsupportedKept: 1 });
  });

  it('does not match across action, anchor or direction', () => {
    const one = [stored(display('-PT1H'))];
    for (const entry of [{ trigger: '-PT1H', action: 'email' }, { trigger: '-PT1H', relativeTo: 'end' }, { trigger: 'PT1H' }, { trigger: '-PT1H1S' }]) {
      const plan = planReminders(one, wanted([entry]), true);
      assert.deepEqual(plan.remove, [0], JSON.stringify(entry));
      assert.equal(plan.add.length, 1, JSON.stringify(entry));
    }
  });

  it('matches stored duplicates one for one', () => {
    const twins = [stored(display('-PT1H')), stored(display('-PT1H'))];
    assert.deepEqual(planReminders(twins, wanted([{ trigger: '-PT1H' }, { trigger: '-PT1H' }]), false).add, []);
    assert.deepEqual(planReminders(twins, wanted([{ trigger: '-PT1H' }]), true).remove, [1]);
    assert.equal(planReminders(twins, wanted([{ trigger: '-PT1H' }, { trigger: '-PT1H' }, { trigger: '-PT1H' }]), false).add.length, 1);
  });

  it('matches an unsupported entry to the stored unsupported reminder it was read from', () => {
    const plan = planReminders(three, wanted([{ trigger: '-PT1H' }, { trigger: '-P1D' }, { trigger: '-PT5M', action: 'audio', unsupported: true }]), false);
    assert.deepEqual(plan, { remove: [], add: [], unsupportedKept: 1 });
  });

  it('refuses an unsupported entry that matches nothing stored, and never matches it to a writable one', () => {
    refused(() => planReminders(three, wanted([{ trigger: '-PT9M', action: 'audio', unsupported: true }]), true), /reminders\[0\] is marked unsupported and matches no reminder stored/);
    refused(() => planReminders(three, wanted([{ trigger: '-PT1H', action: 'display', unsupported: true }]), true), /reminders\[0\] is marked unsupported/);
    refused(() => planReminders(three, wanted([{ trigger: '-PT5M', action: 'audio', relativeTo: 'end', unsupported: true }]), true), /reminders\[0\] is marked unsupported/);
    refused(() => planReminders(three, wanted([{ trigger: '-PT5M', action: 'procedure', unsupported: true }]), true), /reminders\[0\] is marked unsupported/);
  });

  it('does not match a writable entry to an unsupported stored reminder with the same trigger', () => {
    const odd = [stored(display('-PT5M', ['REPEAT:2', 'DURATION:PT5M']))];
    assert.deepEqual(planReminders(odd, wanted([{ trigger: '-PT5M' }]), false), { remove: [], add: [{ trigger: '-PT5M', action: 'display' }], unsupportedKept: 1 });
  });
});

describe('reminderLines', () => {
  it('writes a pop-up reminder as the Fastmail client does', () => {
    assert.deepEqual(reminderLines({ trigger: '-PT30M', action: 'display' }, LOGIN, 'u-1'), [
      'BEGIN:VALARM', 'UID:u-1', 'TRIGGER;RELATED=START:-PT30M', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM',
    ]);
  });

  it('writes an email reminder to the login, with no text of its own, as the Fastmail client does', () => {
    assert.deepEqual(reminderLines({ trigger: 'PT0S', action: 'email', relativeTo: 'end' }, LOGIN, 'u-2'), [
      'BEGIN:VALARM', 'UID:u-2', 'TRIGGER;RELATED=END:PT0S', 'ACTION:EMAIL', `ATTENDEE:mailto:${LOGIN}`, 'END:VALARM',
    ]);
  });

  it('writes what it reads back as writable and equal', () => {
    for (const spec of coerceReminders([{ trigger: '-PT30M' }, { trigger: '-P1D', action: 'email' }, { trigger: 'PT0S', relativeTo: 'end' }]) ?? []) {
      const got = classifyAlarm(reminderLines(spec, LOGIN, 'u-3').slice(1, -1), LOGIN, false);
      assert.deepEqual(got.reminder, spec);
      assert.ok(got.key);
    }
  });
});
