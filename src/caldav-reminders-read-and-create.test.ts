// Reminders through the calendar client (#200): what a read shows and what a create writes. The rules
// themselves are in the calendar-reminders-*.test.ts files.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { callArguments } from './testing/mock-calls.js';
import {
  alarm, ALL_DAY_ON_TIMED, allDayWith, AUDIO, clientOver, DAY_BEFORE_EMAIL, DEFAULT_1H, EMAIL_1D,
  eventWith, FLAG, HOUR_BEFORE, LOGIN, POPUP_1H, refused, TIMED_ON_ALL_DAY, UID,
} from './testing/caldav-reminders-helpers.js';

const AUDIO_READ = { action: 'audio', unsupported: true, trigger: '-PT5M' };

describe('get_calendar_event shows reminders (#200)', () => {
  it('lists each stored reminder in the write shape, and marks what it cannot write', async () => {
    const { client } = clientOver(eventWith(POPUP_1H, EMAIL_1D, AUDIO));
    const { event } = await client.getCalendarEventById(UID);
    assert.deepEqual(event.reminders, [HOUR_BEFORE, DAY_BEFORE_EMAIL, AUDIO_READ]);
    assert.equal(event.usesDefaultReminders, undefined);
  });

  it('still lists the reminders of a record with no start, in the timed form', async () => {
    const noStart = eventWith(POPUP_1H).replace('DTSTART:20270112T090000Z\r\n', '');
    const { event } = await clientOver(noStart).client.getCalendarEventById(UID);
    assert.deepEqual(event.reminders, [HOUR_BEFORE]);
  });

  it('marks a default reminder and says the event follows its calendar', async () => {
    const { client } = clientOver(eventWith([FLAG], DEFAULT_1H));
    const { event } = await client.getCalendarEventById(UID);
    assert.deepEqual(event.reminders, [{ ...HOUR_BEFORE, default: true }]);
    assert.equal(event.usesDefaultReminders, true);
  });

  it('says the event follows its calendar when the calendar has no default', async () => {
    const { event } = await clientOver(eventWith([FLAG])).client.getCalendarEventById(UID);
    assert.equal(event.usesDefaultReminders, true);
    assert.ok(!('reminders' in event));
  });

  it('omits both fields on an event with neither, and when the flag is FALSE', async () => {
    const plain = (await clientOver(eventWith()).client.getCalendarEventById(UID)).event;
    assert.ok(!('reminders' in plain) && !('usesDefaultReminders' in plain));
    const off = (await clientOver(eventWith(['X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:FALSE'], DEFAULT_1H)).client.getCalendarEventById(UID)).event;
    assert.deepEqual(off.reminders, [HOUR_BEFORE]);
    assert.ok(!('usesDefaultReminders' in off));
  });

  it('reads reminders on an event that has a DURATION instead of an end', async () => {
    const data = eventWith(POPUP_1H).replace('DTEND:20270112T100000Z', 'DURATION:PT1H');
    const { event } = await clientOver(data).client.getCalendarEventById(UID);
    assert.deepEqual(event.reminders, [HOUR_BEFORE]);
  });

  it('judges an email reminder against the configured login', async () => {
    const { event } = await clientOver(eventWith(EMAIL_1D), 'someone-else@example.com').client.getCalendarEventById(UID);
    assert.deepEqual(event.reminders, [{ action: 'email', unsupported: true, trigger: '-P1D' }]);
  });

  it('unfolds a folded alarm line before reading it', async () => {
    const folded = ['BEGIN:VALARM', 'TRIGGER:-PT1H', 'ACTION:DISPLAY', 'DESCRIPTION:Stored', ' text', 'END:VALARM'];
    const { event } = await clientOver(eventWith(folded)).client.getCalendarEventById(UID);
    assert.deepEqual(event.reminders, [HOUR_BEFORE]);
  });

  it('keeps a lone CR before a fold in the value, so the alarm stays one it cannot write', async () => {
    const strayCr = ['BEGIN:VALARM', 'TRIGGER:-PT1\r', ' 5M', 'ACTION:DISPLAY', 'DESCRIPTION:Stored', 'END:VALARM'];
    const { event } = await clientOver(eventWith(strayCr)).client.getCalendarEventById(UID);
    assert.deepEqual(event.reminders, [{ action: 'display', unsupported: true, trigger: '-PT1\r5M' }]);
  });

  it('reads only an alarm\'s own lines, before and after a component inside it', async () => {
    const holding = ['BEGIN:VALARM', 'BEGIN:X-INNER', 'TRIGGER:-PT5M', 'END:X-INNER', 'TRIGGER:-PT1H', 'ACTION:DISPLAY', 'END:VALARM'];
    const { event } = await clientOver(eventWith(holding)).client.getCalendarEventById(UID);
    assert.deepEqual(event.reminders, [{ action: 'display', unsupported: true, trigger: '-PT1H' }]);
  });

  it('does not read a continuation of an alarm\'s BEGIN line as a line of the alarm', async () => {
    const folded = ['BEGIN:VALARM', ' X', 'TRIGGER:-PT1H', 'ACTION:DISPLAY', 'END:VALARM'];
    const { event } = await clientOver(eventWith(folded)).client.getCalendarEventById(UID);
    assert.deepEqual(event.reminders, [HOUR_BEFORE]);
  });

  it('does not count a VALARM nested inside another component', async () => {
    const { event } = await clientOver(eventWith(['BEGIN:X-WRAP', ...POPUP_1H, 'END:X-WRAP'])).client.getCalendarEventById(UID);
    assert.ok(!('reminders' in event));
  });

  it('leaves reminders off list rows', async () => {
    const { events } = await clientOver(eventWith(POPUP_1H)).client.getCalendarEvents(undefined, 50, '2027-01-12T00:00:00Z', '2027-01-13T00:00:00Z');
    assert.equal(events.length, 1);
    assert.ok(!('reminders' in events[0]));
  });

  it('reads each reminder on an all-day event as a day and a clock time, and marks what neither form can say', async () => {
    const data = allDayWith(alarm('-PT15H'), alarm('PT9H'), alarm('-P1D'), alarm('-PT159H'), alarm('PT25H'), alarm('-PT15M', 'END'), alarm('-PT30S'));
    const { event } = await clientOver(data).client.getCalendarEventById(UID);
    assert.deepEqual(event.reminders, [
      { daysBefore: 1, at: '09:00', action: 'display' },
      { daysBefore: 0, at: '09:00', action: 'display' },
      { daysBefore: 1, at: '00:00', action: 'display' },
      { daysBefore: 7, at: '09:00', action: 'display' },
      { action: 'display', unsupported: true, trigger: 'PT25H' },
      { action: 'display', relativeTo: 'end', unsupported: true, trigger: '-PT15M' },
      { action: 'display', unsupported: true, trigger: '-PT30S' },
    ]);
  });

  it('reads the same stored offsets on a timed event in the timed form', async () => {
    const data = eventWith(alarm('-PT15H'), alarm('PT25H'), alarm('-PT15M', 'END'), alarm('-P1D'));
    const { event } = await clientOver(data).client.getCalendarEventById(UID);
    assert.deepEqual(event.reminders, [
      { amount: 15, unit: 'hours', when: 'before', action: 'display' },
      { amount: 25, unit: 'hours', when: 'after', action: 'display' },
      { amount: 15, unit: 'minutes', when: 'before', action: 'display', relativeTo: 'end' },
      { amount: 1, unit: 'days', when: 'before', action: 'display' },
    ]);
  });

  it('reads a whole number of days as days on a timed event however it is stored, anything else as hours or minutes, and marks seconds unsupported', async () => {
    const data = eventWith(alarm('-PT24H'), alarm('-P1D'), alarm('-PT48H'), alarm('-P7D'), alarm('-P1W'), alarm('-PT90M'), alarm('PT25H'), alarm('-P1DT2H'), alarm('-PT1H30M10S'));
    const { event } = await clientOver(data).client.getCalendarEventById(UID);
    assert.deepEqual(event.reminders, [
      { amount: 1, unit: 'days', when: 'before', action: 'display' },
      { amount: 1, unit: 'days', when: 'before', action: 'display' },
      { amount: 2, unit: 'days', when: 'before', action: 'display' },
      { amount: 1, unit: 'weeks', when: 'before', action: 'display' },
      { amount: 1, unit: 'weeks', when: 'before', action: 'display' },
      { amount: 90, unit: 'minutes', when: 'before', action: 'display' },
      { amount: 25, unit: 'hours', when: 'after', action: 'display' },
      { amount: 26, unit: 'hours', when: 'before', action: 'display' },
      { action: 'display', unsupported: true, trigger: '-PT1H30M10S' },
    ]);
  });
});

describe('create_calendar_event writes reminders (#200)', () => {
  const base = { calendarId: 'Personal', title: 'Planning', start: '2027-01-12T09:00:00Z', end: '2027-01-12T10:00:00Z' };
  const allDay = { ...base, start: '2027-01-12', end: '2027-01-13' };
  const createdWith = async (reminders: unknown, username = LOGIN, fields: typeof base = base) => {
    const { client, dav } = clientOver(eventWith(), username);
    await client.createCalendarEvent({ ...fields, reminders });
    return (callArguments(dav.createCalendarObject)[0].iCalString as string).split('\r\n');
  };

  it('follows the calendar\'s defaults when no list is passed, with no alarm of its own', async () => {
    const lines = await createdWith(undefined);
    assert.ok(lines.includes('X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE'));
    assert.ok(!lines.includes('BEGIN:VALARM'));
  });

  it('writes neither flag nor alarm for an empty list', async () => {
    const lines = await createdWith([]);
    assert.ok(!lines.some(l => l.startsWith('X-JMAP-USEDEFAULTALERTS')));
    assert.ok(!lines.includes('BEGIN:VALARM'));
  });

  it('writes the listed reminders inside the event, without the flag', async () => {
    const lines = await createdWith([{ amount: 30, unit: 'minutes' }, { amount: 1, unit: 'days', action: 'email' }]);
    assert.ok(!lines.some(l => l.startsWith('X-JMAP-USEDEFAULTALERTS')));
    const from = lines.indexOf('BEGIN:VALARM');
    const alarmLines = lines.slice(from, lines.indexOf('END:VEVENT')).map(l => (l.startsWith('UID:') ? 'UID:*' : l));
    assert.deepEqual(alarmLines, [
      'BEGIN:VALARM', 'UID:*', 'TRIGGER;RELATED=START:-PT30M', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM',
      'BEGIN:VALARM', 'UID:*', 'TRIGGER;RELATED=START:-P1D', 'ACTION:EMAIL', `ATTENDEE:mailto:${LOGIN}`, 'END:VALARM',
    ]);
    const uids = lines.filter(l => l.startsWith('UID:')).slice(1);
    assert.equal(new Set(uids).size, 2);
  });

  it('writes each timed trigger as the web app stores it', async () => {
    const lines = await createdWith([
      { amount: 120, unit: 'minutes' }, { amount: 90, unit: 'minutes', when: 'after' }, { amount: 36, unit: 'hours' },
      { amount: 14, unit: 'days' }, { amount: 3, unit: 'days' }, { amount: 0, unit: 'minutes' }, { amount: 15, unit: 'minutes', relativeTo: 'end' },
      { amount: 24, unit: 'hours' }, { amount: 48, unit: 'hours' }, { amount: 168, unit: 'hours' }, { amount: 1440, unit: 'minutes' },
      { amount: 25, unit: 'hours', when: 'after' },
    ]);
    assert.deepEqual(lines.filter(l => l.startsWith('TRIGGER')), [
      'TRIGGER;RELATED=START:-PT2H', 'TRIGGER;RELATED=START:PT1H30M', 'TRIGGER;RELATED=START:-PT36H',
      'TRIGGER;RELATED=START:-P2W', 'TRIGGER;RELATED=START:-P3D', 'TRIGGER;RELATED=START:PT0S', 'TRIGGER;RELATED=END:-PT15M',
      'TRIGGER;RELATED=START:-P1D', 'TRIGGER;RELATED=START:-P2D', 'TRIGGER;RELATED=START:-P1W', 'TRIGGER;RELATED=START:-P1D',
      'TRIGGER;RELATED=START:PT25H',
    ]);
  });

  it('writes each all-day trigger as the web app stores it', async () => {
    const lines = await createdWith([
      { daysBefore: 1, at: '09:00' }, { daysBefore: 0, at: '09:00' }, { daysBefore: 1, at: '00:00' }, { daysBefore: 7, at: '09:00' },
    ], LOGIN, allDay);
    assert.ok(lines.includes('DTSTART;VALUE=DATE:20270112'), lines.join('\n'));
    assert.deepEqual(lines.filter(l => l.startsWith('TRIGGER')), [
      'TRIGGER;RELATED=START:-PT15H', 'TRIGGER;RELATED=START:PT9H', 'TRIGGER;RELATED=START:-P1D', 'TRIGGER;RELATED=START:-PT159H',
    ]);
  });

  it('refuses the form for the other kind of event, before writing', async () => {
    const { client, dav } = clientOver(eventWith());
    await refused(() => client.createCalendarEvent({ ...allDay, reminders: [{ amount: 30, unit: 'minutes' }] }), TIMED_ON_ALL_DAY);
    await refused(() => client.createCalendarEvent({ ...base, reminders: [{ daysBefore: 1, at: '09:00' }] }), ALL_DAY_ON_TIMED);
    assert.equal(dav.createCalendarObject.mock.calls.length, 0);
  });

  it('refuses an entry marked unsupported, and a malformed list, before writing', async () => {
    const { client, dav } = clientOver(eventWith());
    await refused(() => client.createCalendarEvent({ ...base, reminders: [{ trigger: '-PT5M', action: 'audio', unsupported: true }] }), /reminders\[0\] is marked unsupported; a new event takes only reminders this server can write/);
    await refused(() => client.createCalendarEvent({ ...base, reminders: [{ trigger: '-PT5M' }] }), /reminders\[0\]\.trigger cannot set a reminder/);
    await refused(() => client.createCalendarEvent({ ...base, reminders: [{ amount: 'soon', unit: 'minutes' }] }), /reminders\[0\]\.amount must be a whole number/);
    assert.equal(dav.createCalendarObject.mock.calls.length, 0);
  });

  it('will not address an email reminder to a login that is not an address', async () => {
    await assert.rejects(() => createdWith([{ amount: 5, unit: 'minutes', action: 'email' }], 'test'), /configured CalDAV username is not usable/);
    await assert.rejects(() => createdWith([{ amount: 9, unit: 'minutes' }, { amount: 5, unit: 'minutes', action: 'email' }], 'test'), /configured CalDAV username is not usable/);
    assert.ok((await createdWith([{ amount: 5, unit: 'minutes' }], 'test')).includes('ACTION:DISPLAY'));
  });
});
