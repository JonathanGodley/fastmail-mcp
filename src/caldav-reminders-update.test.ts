// Reminders through the calendar client (#200): what an update keeps, adds and removes. The rules
// themselves are in the calendar-reminders-*.test.ts files.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { applyReminders } from './caldav-event-reminders.js';
import { updateCalendarEventContent } from './caldav-write-text.js';
import { ReminderRemovalError, coerceReminders } from './calendar-reminders.js';
import { InvalidInputError } from './coerce.js';
import { callArguments } from './testing/mock-calls.js';
import {
  alarm, ALL_DAY_ON_TIMED, allDayWith, AUDIO, clientOver, DAY_BEFORE_EMAIL, DEFAULT_1H, EMAIL_1D,
  eventWith, FLAG, HOUR_BEFORE, LOGIN, POPUP_1H, refused, TIMED_ON_ALL_DAY, UID,
} from './testing/caldav-reminders-helpers.js';

const written = (dav: ReturnType<typeof clientOver>['dav']) => callArguments(dav.updateCalendarObject)[0].calendarObject.data as string;
const block = (lines: string[]) => lines.join('\r\n');
const triggers = (data: string) => data.split('\r\n').filter(l => l.startsWith('TRIGGER'));
const SWITCHES_FRAME = /^This call changes the event between all-day and timed/;

describe('update_calendar_event changes reminders (#200)', () => {
  it('adds a reminder with no flag, keeping every stored alarm byte for byte', async () => {
    const { client, dav } = clientOver(eventWith(POPUP_1H, AUDIO));
    const result = await client.updateCalendarEvent(UID, { reminders: [{ amount: 60, unit: 'minutes' }, { amount: 10, unit: 'minutes', action: 'email' }] });
    const data = written(dav);
    assert.ok(data.includes(block(POPUP_1H)) && data.includes(block(AUDIO)));
    assert.match(data, /END:VALARM\r\nBEGIN:VALARM\r\nUID:[0-9a-f-]{36}\r\nTRIGGER;RELATED=START:-PT10M\r\nACTION:EMAIL\r\nATTENDEE:mailto:owner@example\.com\r\nEND:VALARM\r\nEND:VEVENT/);
    assert.deepEqual(result.reminders, { removed: [], leftDefaults: false, unsupportedKept: 0 });
  });

  it('leaves SEQUENCE alone on an event with guests', async () => {
    const guests = [`ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:guest@example.com'];
    const { client, dav } = clientOver(eventWith(guests, POPUP_1H));
    await client.updateCalendarEvent(UID, { reminders: [], replaceReminders: true });
    const data = written(dav);
    assert.ok(!data.includes('BEGIN:VALARM'));
    assert.ok(data.includes('SEQUENCE:0') && !data.includes('SEQUENCE:1'));
  });

  it('refuses to drop a stored reminder without replaceReminders, and writes nothing', async () => {
    const { client, dav } = clientOver(eventWith(POPUP_1H, EMAIL_1D));
    await assert.rejects(
      () => client.updateCalendarEvent(UID, { title: 'Moved', reminders: [{ amount: 1, unit: 'hours' }] }),
      (e: unknown) => {
        assert.ok(e instanceof ReminderRemovalError);
        assert.match(e.message, /^This would remove a reminder stored on the event: \[\{"amount":1,"unit":"days","when":"before","action":"email"\}\]\. Nothing was changed\./);
        assert.deepEqual(e.wouldRemove, [DAY_BEFORE_EMAIL]);
        return true;
      },
    );
    assert.equal(dav.updateCalendarObject.mock.calls.length, 0);
  });

  it('removes with replaceReminders, returns what it removed raw, and keeps what it cannot write', async () => {
    const { client, dav } = clientOver(eventWith(POPUP_1H, AUDIO, EMAIL_1D));
    const result = await client.updateCalendarEvent(UID, { reminders: [], replaceReminders: 'true' });
    const data = written(dav);
    assert.ok(!data.includes('TRIGGER:-PT1H') && !data.includes('ACTION:EMAIL'));
    assert.equal(data.split('BEGIN:VALARM').length, 2);
    assert.ok(data.includes(`${block(AUDIO)}\r\nEND:VEVENT`));
    assert.deepEqual(result.reminders, { removed: [block(POPUP_1H), block(EMAIL_1D)], leftDefaults: false, unsupportedKept: 1 });

    const content = updateCalendarEventContent(result, '');
    assert.equal(content.length, 2);
    assert.match(content[0].text, /^Calendar event updated\. Event ID: "reminders@fixture\.invalid"\. One reminder this server cannot write was kept; remove it in Fastmail\.$/);
    assert.deepEqual(JSON.parse(content[1].text), { removedReminders: [block(POPUP_1H), block(EMAIL_1D)] });
  });

  for (const flag of [{}, { replaceReminders: true }]) {
    it(`keeps an alarm with whitespace beside a name as stored, given ${JSON.stringify(flag)} (#289)`, async () => {
      const PADDED = ['BEGIN:VALARM', 'TRIGGER ; RELATED=END :PT0S', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
      const { client, dav } = clientOver(eventWith(PADDED));
      const result = await client.updateCalendarEvent(UID, { reminders: [{ amount: 30, unit: 'minutes' }], ...flag });
      assert.ok(written(dav).includes(block(PADDED)));
      assert.equal(written(dav).split('BEGIN:VALARM').length, 3);
      assert.deepEqual(result.reminders, { removed: [], leftDefaults: false, unsupportedKept: 0 });
    });
  }

  it('changes no alarm and reports nothing when the list passed back is the one stored', async () => {
    const { client, dav } = clientOver(eventWith([FLAG], DEFAULT_1H));
    const { event } = await client.getCalendarEventById(UID);
    const result = await client.updateCalendarEvent(UID, { reminders: event.reminders, replaceReminders: false });
    // The PUT carries the stored alarm and flag untouched: only the stamps moved.
    const data = written(dav);
    assert.ok(data.includes(`${FLAG}\r\n`) && data.includes(`${block(DEFAULT_1H)}\r\nEND:VEVENT`));
    assert.equal(data.split('BEGIN:VALARM').length, 2);
    assert.equal(result.reminders, undefined);
    assert.deepEqual(updateCalendarEventContent(result, ' NOTE'), [{ type: 'text', text: `Calendar event updated. Event ID: "${UID}" NOTE` }]);
  });

  it('passes back every form a read shows, as JSON, and changes nothing, on a timed and an all-day event', async () => {
    const cases: Array<[string, string[][]]> = [
      ['timed', [alarm('-PT90M'), alarm('-P1D'), alarm('-PT24H'), alarm('-PT48H'), alarm('-P7D'), alarm('-P1W'), alarm('-P2W'), alarm('PT0S'), alarm('PT25H'), alarm('-P1DT2H'), alarm('-PT1H30M10S'), alarm('-PT15M', 'END'), alarm('-PT30S'), EMAIL_1D, AUDIO]],
      ['all-day', [alarm('-PT15H'), alarm('PT9H'), alarm('-P1D'), alarm('-PT24H'), alarm('-P1DT9H'), alarm('-PT159H'), alarm('PT25H'), alarm('-PT15M', 'END'), EMAIL_1D, AUDIO]],
    ];
    for (const [label, alarms] of cases) {
      const stored = label === 'timed' ? eventWith(...alarms) : allDayWith(...alarms);
      const { client, dav } = clientOver(stored);
      const { event } = await client.getCalendarEventById(UID);
      const result = await client.updateCalendarEvent(UID, { reminders: JSON.stringify(event.reminders), replaceReminders: false });
      assert.equal(result.reminders, undefined, label);
      assert.deepEqual(triggers(written(dav)), triggers(stored), label);
      for (const a of alarms) assert.ok(written(dav).includes(block(a)), `${label}: ${a.join(' ')}`);
      const plan = await client.planCalendarUpdate(UID, { reminders: event.reminders });
      assert.deepEqual(plan.reminders, { added: [], removed: [] }, label);
    }
  });

  it('matches a stored reminder of the same offset written differently: 14 days a -P2W, 7 days a -P1W, 60 minutes a -PT1H', async () => {
    const { client, dav } = clientOver(eventWith(alarm('-P2W'), alarm('-P1W'), alarm('-PT1H')));
    const result = await client.updateCalendarEvent(UID, { reminders: [{ amount: 14, unit: 'days' }, { amount: 7, unit: 'days' }, { amount: 60, unit: 'minutes' }] });
    assert.equal(result.reminders, undefined);
    assert.deepEqual(triggers(written(dav)), ['TRIGGER;RELATED=START:-P2W', 'TRIGGER;RELATED=START:-P1W', 'TRIGGER;RELATED=START:-PT1H']);
  });

  it('matches days against the same length in hours, keeping the stored bytes: 1 day a -PT24H, 24 hours a -P1D, 26 hours a -P1DT2H', async () => {
    const cases: Array<[string, unknown]> = [
      ['-PT24H', { amount: 1, unit: 'days' }],
      ['-P1D', { amount: 24, unit: 'hours' }],
      ['-P1DT2H', { amount: 26, unit: 'hours' }],
    ];
    for (const [trigger, entry] of cases) {
      const label = `${JSON.stringify(entry)} against ${trigger}`;
      const { client, dav } = clientOver(eventWith(alarm(trigger)));
      const plan = await client.planCalendarUpdate(UID, { reminders: [entry], replaceReminders: false });
      assert.deepEqual(plan.reminders, { added: [], removed: [] }, label);
      const result = await client.updateCalendarEvent(UID, { reminders: [entry], replaceReminders: false });
      assert.equal(result.reminders, undefined, label);
      assert.ok(written(dav).includes(`${block(alarm(trigger))}\r\nEND:VEVENT`), label);
      assert.deepEqual(triggers(written(dav)), [`TRIGGER;RELATED=START:${trigger}`], label);
    }
  });

  it('says the event left its calendar\'s defaults, and never edits the flag line', async () => {
    const { client, dav } = clientOver(eventWith([FLAG], DEFAULT_1H));
    const result = await client.updateCalendarEvent(UID, { reminders: [{ amount: 1, unit: 'hours', default: true }, { amount: 5, unit: 'minutes' }] });
    const data = written(dav);
    assert.ok(data.includes(FLAG) && data.includes(block(DEFAULT_1H)));
    assert.deepEqual(result.reminders, { removed: [], leftDefaults: true, unsupportedKept: 0 });
    assert.match(updateCalendarEventContent(result, '')[0].text, /\. The event no longer follows its calendar's default reminders: its reminders are now the ones stored on it\.$/);
  });

  it('says both things, as two text items, when a removal lands on an event that followed the defaults', async () => {
    const { client } = clientOver(eventWith([FLAG], DEFAULT_1H, AUDIO));
    const result = await client.updateCalendarEvent(UID, { reminders: [], replaceReminders: true, notify: false });
    const content = updateCalendarEventContent(result, '');
    assert.deepEqual(content.map(c => c.type), ['text', 'text']);
    assert.match(content[0].text, /are now the ones stored on it\. One reminder this server cannot write was kept; remove it in Fastmail\.$/);
    assert.deepEqual(updateCalendarEventContent({ eventId: UID }, '').map(c => c.type), ['text']);
  });

  it('names replaceReminders when its value is not a boolean', async () => {
    const { client } = clientOver(eventWith(POPUP_1H));
    await refused(() => client.updateCalendarEvent(UID, { reminders: [], replaceReminders: 'perhaps' }), /replaceReminders/);
  });

  it('counts several kept reminders in the plural', async () => {
    const { client } = clientOver(eventWith(POPUP_1H, AUDIO, AUDIO));
    const result = await client.updateCalendarEvent(UID, { reminders: [], replaceReminders: true });
    assert.match(updateCalendarEventContent(result, '')[0].text, /2 reminders this server cannot write were kept; remove them in Fastmail\.$/);
  });

  it('refuses replaceReminders with no reminders list', async () => {
    const { client, dav } = clientOver(eventWith(POPUP_1H));
    await refused(() => client.updateCalendarEvent(UID, { replaceReminders: true }), /replaceReminders changes nothing by itself/);
    await refused(() => client.updateCalendarEvent(UID, { title: 'x', replaceReminders: false }), /Pass reminders too/);
    assert.equal(dav.updateCalendarObject.mock.calls.length, 0);
  });

  it('leaves stored reminders alone when reminders is not passed', async () => {
    const { client, dav } = clientOver(eventWith(POPUP_1H, EMAIL_1D));
    const result = await client.updateCalendarEvent(UID, { title: 'Moved', reminders: ' ' });
    assert.ok(written(dav).includes(`${block(POPUP_1H)}\r\n${block(EMAIL_1D)}\r\nEND:VEVENT`));
    assert.equal(result.reminders, undefined);
  });

  it('will not address a new email reminder to a login that is not an address', async () => {
    const { client, dav } = clientOver(eventWith(), 'test');
    await assert.rejects(() => client.updateCalendarEvent(UID, { reminders: [{ amount: 5, unit: 'minutes', action: 'email' }] }), /configured CalDAV username is not usable/);
    assert.equal(dav.updateCalendarObject.mock.calls.length, 0);
  });
});

describe('update_calendar_event holds each entry to the event\'s frame, and refuses reminders in a call that changes it (#200)', () => {
  const toAllDay = { start: '2027-01-12', end: '2027-01-13' };
  const toTimed = { start: '2027-01-12T09:00:00Z', end: '2027-01-12T10:00:00Z' };

  it('refuses the timed form on an all-day event and the all-day form on a timed one, writing nothing', async () => {
    const onAllDay = clientOver(allDayWith());
    await refused(() => onAllDay.client.updateCalendarEvent(UID, { reminders: [{ amount: 30, unit: 'minutes' }] }), TIMED_ON_ALL_DAY);
    await refused(() => onAllDay.client.planCalendarUpdate(UID, { reminders: [{ amount: 30, unit: 'minutes' }] }), TIMED_ON_ALL_DAY);
    assert.equal(onAllDay.dav.updateCalendarObject.mock.calls.length, 0);
    const onTimed = clientOver(eventWith());
    await refused(() => onTimed.client.updateCalendarEvent(UID, { reminders: [{ daysBefore: 1, at: '09:00' }] }), ALL_DAY_ON_TIMED);
    assert.equal(onTimed.dav.updateCalendarObject.mock.calls.length, 0);
  });

  it('adds each form on its own frame, as the web app stores it', async () => {
    const onAllDay = clientOver(allDayWith());
    await onAllDay.client.updateCalendarEvent(UID, { reminders: [{ daysBefore: 1, at: '09:00' }, { daysBefore: 0, at: '9:00', action: 'email' }] });
    assert.deepEqual(triggers(written(onAllDay.dav)), ['TRIGGER;RELATED=START:-PT15H', 'TRIGGER;RELATED=START:PT9H']);
    const onTimed = clientOver(eventWith());
    await onTimed.client.updateCalendarEvent(UID, { reminders: [{ amount: '120', unit: 'Minute', when: ' Before ' }] });
    assert.deepEqual(triggers(written(onTimed.dav)), ['TRIGGER;RELATED=START:-PT2H']);
  });

  it('refuses reminders, in either form, in a call that makes a timed event all-day, writing nothing', async () => {
    for (const fields of [
      { reminders: [{ amount: 30, unit: 'minutes' }] },
      { reminders: [{ daysBefore: 1, at: '09:00' }] },
      { reminders: [], replaceReminders: true },
    ]) {
      const { client, dav } = clientOver(eventWith(alarm('-PT1H')));
      await refused(() => client.updateCalendarEvent(UID, { ...toAllDay, ...fields }), SWITCHES_FRAME);
      await refused(() => client.planCalendarUpdate(UID, { ...toAllDay, ...fields }), SWITCHES_FRAME);
      assert.equal(dav.updateCalendarObject.mock.calls.length, 0, JSON.stringify(fields));
    }
  });

  // PT25H is unsupported on the all-day event and would read as writable on the timed one.
  it('refuses reminders, in either form, in a call that makes an all-day event timed, and leaves the stored alarm untouched', async () => {
    for (const fields of [
      { reminders: [{ daysBefore: 1, at: '09:00' }] },
      { reminders: [{ amount: 30, unit: 'minutes' }] },
      { reminders: [], replaceReminders: true },
    ]) {
      const { client, dav } = clientOver(allDayWith(['BEGIN:VALARM', 'TRIGGER:PT25H', 'ACTION:DISPLAY', 'END:VALARM']));
      await refused(() => client.updateCalendarEvent(UID, { ...toTimed, ...fields }), SWITCHES_FRAME);
      await refused(() => client.planCalendarUpdate(UID, { ...toTimed, ...fields }), SWITCHES_FRAME);
      assert.equal(dav.updateCalendarObject.mock.calls.length, 0, JSON.stringify(fields));
    }
  });

  it('makes the switch in either direction when reminders is not passed, keeping every stored alarm byte for byte', async () => {
    const toTimedCall = clientOver(allDayWith(alarm('PT25H'), alarm('-PT15H')));
    await toTimedCall.client.updateCalendarEvent(UID, toTimed);
    const timedData = written(toTimedCall.dav);
    assert.ok(!timedData.includes('VALUE=DATE'), timedData);
    assert.ok(timedData.includes(`${block(alarm('PT25H'))}\r\n${block(alarm('-PT15H'))}`), timedData);
    const toAllDayCall = clientOver(eventWith(alarm('-PT24H'), alarm('-P1DT2H')));
    await toAllDayCall.client.updateCalendarEvent(UID, toAllDay);
    const allDayData = written(toAllDayCall.dav);
    assert.ok(allDayData.includes('DTSTART;VALUE=DATE:20270112'), allDayData);
    assert.ok(allDayData.includes(`${block(alarm('-PT24H'))}\r\n${block(alarm('-P1DT2H'))}`), allDayData);
  });
});

describe('planCalendarUpdate says which reminders the write adds and removes (#200)', () => {
  it('lists the added and removed reminders as a read shows them', async () => {
    const { client, dav } = clientOver(eventWith(POPUP_1H, EMAIL_1D, AUDIO));
    const plan = await client.planCalendarUpdate(UID, { reminders: [{ amount: 1, unit: 'hours' }, { amount: 0, unit: 'minutes', relativeTo: 'end' }], replaceReminders: true });
    assert.deepEqual(plan.reminders, {
      added: [{ amount: 0, unit: 'minutes', action: 'display', relativeTo: 'end' }],
      removed: [DAY_BEFORE_EMAIL],
    });
    assert.equal(dav.updateCalendarObject.mock.calls.length, 0);
  });

  it('carries no reminders when the call passes none', async () => {
    const plan = await clientOver(eventWith(POPUP_1H)).client.planCalendarUpdate(UID, { title: 'Moved' });
    assert.ok(!('reminders' in plan));
  });

  it('refuses a removal without replaceReminders as the write would, naming what would go', async () => {
    const { client } = clientOver(eventWith(POPUP_1H, EMAIL_1D));
    await assert.rejects(() => client.planCalendarUpdate(UID, { reminders: [{ amount: 1, unit: 'days', action: 'email' }] }), (e: unknown) => {
      assert.ok(e instanceof ReminderRemovalError);
      assert.deepEqual(e.wouldRemove, [HOUR_BEFORE]);
      return true;
    });
  });
});

describe('applyReminders', () => {
  const wanted = (list: unknown) => coerceReminders(list) ?? [];
  const NONE = { added: [], removed: [] };

  it('returns the text untouched when nothing is added or removed', () => {
    const data = eventWith(POPUP_1H, AUDIO);
    assert.deepEqual(applyReminders(data, wanted([{ amount: 1, unit: 'hours' }]), false, LOGIN, '\r\n'), { data, changes: NONE });
  });

  it('removes the right alarm of several and adds after the ones that stay, saying which', () => {
    const out = applyReminders(eventWith(POPUP_1H, EMAIL_1D, AUDIO), wanted([{ amount: 1, unit: 'hours' }, { amount: 0, unit: 'minutes', relativeTo: 'end' }]), true, LOGIN, '\r\n', () => 'new-1');
    assert.equal(out.data, eventWith(POPUP_1H, AUDIO, ['BEGIN:VALARM', 'UID:new-1', 'TRIGGER;RELATED=END:PT0S', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM']));
    assert.deepEqual(out.changes, { added: [{ amount: 0, unit: 'minutes', action: 'display', relativeTo: 'end' }], removed: [DAY_BEFORE_EMAIL] });
  });

  it('reads the stored alarms in the frame of the event it is given', () => {
    const out = applyReminders(allDayWith(alarm('-PT15H')), wanted([{ daysBefore: 0, at: '08:30' }]), true, LOGIN, '\r\n', () => 'n');
    assert.deepEqual(out.changes, { added: [{ daysBefore: 0, at: '08:30', action: 'display' }], removed: [{ daysBefore: 1, at: '09:00', action: 'display' }] });
    assert.ok(out.data.includes('TRIGGER;RELATED=START:PT8H30M'));
    const refusedNow = (run: () => unknown, message: RegExp) => assert.throws(run, (e: unknown) => {
      assert.ok(e instanceof InvalidInputError, `expected InvalidInputError, got ${String(e)}`);
      assert.match(e.message, message);
      return true;
    });
    refusedNow(() => applyReminders(allDayWith(), wanted([{ amount: 5, unit: 'minutes' }]), false, LOGIN, '\r\n'), TIMED_ON_ALL_DAY);
    refusedNow(() => applyReminders(eventWith(), wanted([{ daysBefore: 0, at: '08:30' }]), false, LOGIN, '\r\n'), ALL_DAY_ON_TIMED);
  });

  it('touches only the first event\'s alarms, and no alarm of another component', () => {
    const todo = ['BEGIN:VTODO', 'UID:t', ...POPUP_1H, 'END:VTODO'];
    const data = eventWith(POPUP_1H).replace('END:VCALENDAR', [...todo, 'END:VCALENDAR'].join('\r\n'));
    const out = applyReminders(data, [], true, LOGIN, '\r\n');
    assert.equal(out.outcome?.removed.length, 1);
    assert.ok(out.data.includes(todo.join('\r\n')));
    assert.ok(!out.data.slice(0, out.data.indexOf('END:VEVENT')).includes('BEGIN:VALARM'));
  });

  it('keeps an alarm that holds a component of its own', () => {
    const nested = ['BEGIN:VALARM', 'TRIGGER:-PT1H', 'ACTION:DISPLAY', 'BEGIN:X-INNER', 'X-A:1', 'END:X-INNER', 'END:VALARM'];
    const out = applyReminders(eventWith(nested), [], true, LOGIN, '\r\n');
    assert.deepEqual(out, { data: eventWith(nested), changes: NONE });
  });

  it('reads a folded action or trigger whole', () => {
    const folded = ['BEGIN:VALARM', 'TRIGGER:-PT', ' 1H', 'ACTION:DIS', ' PLAY', 'END:VALARM'];
    const data = eventWith(['DESCRIPTION:An event-level line', ' folded before any alarm'], folded);
    assert.deepEqual(applyReminders(data, wanted([{ amount: 1, unit: 'hours' }]), false, LOGIN, '\r\n'), { data, changes: NONE });
  });

  it('counts only a VALARM directly inside the event', () => {
    const wrapped = ['BEGIN:X-WRAP', 'X-A:1', ...POPUP_1H, 'END:X-WRAP'];
    const other = ['BEGIN:X-OTHER', 'TRIGGER:-PT1H', 'ACTION:DISPLAY', 'END:X-OTHER'];
    const data = eventWith(wrapped, other);
    assert.deepEqual(applyReminders(data, [], true, LOGIN, '\r\n'), { data, changes: NONE });
  });

  it('refuses a resource whose event never opens or never closes, and one with a folded marker', () => {
    assert.throws(() => applyReminders('BEGIN:VCALENDAR\r\nEND:VCALENDAR', [], true, LOGIN, '\r\n'), /^Error: The calendar data cannot be read: it holds no event\.$/);
    assert.throws(() => applyReminders('BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nUID:x', [], true, LOGIN, '\r\n'), /^Error: The calendar data of "Untitled" cannot be read: an event in it, or a part of one such as a reminder, is never closed\.$/);
    const hidden = eventWith(['BEGIN:VALARM', 'TRIGGER:-PT1H', 'ACTION:DISPLAY', 'END:VAL', ' ARM']);
    assert.throws(() => applyReminders(hidden, [], true, LOGIN, '\r\n'), /component boundary hidden behind a folded line/);
  });

  it('checks the login only when an email reminder is being added', () => {
    assert.ok(applyReminders(eventWith(), wanted([{ amount: 5, unit: 'minutes' }]), false, 'test', '\r\n').outcome);
    assert.throws(() => applyReminders(eventWith(), wanted([{ amount: 5, unit: 'minutes' }, { amount: 9, unit: 'minutes', action: 'email' }]), false, 'test', '\r\n'), /configured CalDAV username is not usable/);
  });

  it('folds a long recipient line with the line ending it is given', () => {
    const login = `${'a'.repeat(70)}@example.com`;
    const out = applyReminders(eventWith().replace(/\r\n/g, '\n'), wanted([{ amount: 5, unit: 'minutes', action: 'email' }]), false, login, '\n', () => 'u');
    assert.ok(!out.data.includes('\r'));
    assert.match(out.data, /\nATTENDEE:mailto:a+\n a+@example\.com\nEND:VALARM\n/);
    assert.ok(out.data.split('\n').every(line => line.length <= 75));
  });

  it('writes the line ending it is given', () => {
    const data = eventWith().replace(/\r\n/g, '\n');
    const out = applyReminders(data, wanted([{ amount: 5, unit: 'minutes' }]), false, LOGIN, '\n', () => 'u');
    assert.ok(!out.data.includes('\r'));
    assert.ok(out.data.includes('DESCRIPTION:Reminder\nEND:VALARM\nEND:VEVENT\nEND:VCALENDAR'));
  });
});
