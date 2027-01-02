// Reminders through the calendar client (#200): what a read shows, what a create writes, and
// what an update keeps, adds and removes. The rules themselves are in calendar-reminders.test.ts.

import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import type { DAVClient } from 'tsdav';
import { CalDAVCalendarClient } from './caldav-client.js';
import { applyReminders } from './caldav-event-reminders.js';
import { updateCalendarEventContent } from './caldav-write-text.js';
import { ReminderRemovalError, coerceReminders } from './calendar-reminders.js';
import { InvalidInputError } from './coerce.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { callArguments } from './testing/mock-calls.js';

type CreateObjectParams = Parameters<DAVClient['createCalendarObject']>[0];
type UpdateObjectParams = Parameters<DAVClient['updateCalendarObject']>[0];

const LOGIN = 'owner@example.com';
const UID = 'reminders@fixture.invalid';
const FLAG = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN;X-JMAP-ATAG=abc:TRUE';

const POPUP_1H = ['BEGIN:VALARM', 'TRIGGER:-PT1H', 'ACTION:DISPLAY', 'DESCRIPTION:Stored text', 'X-JMAP-ID:keep-me', 'END:VALARM'];
const EMAIL_1D = ['BEGIN:VALARM', 'UID:e-1', 'TRIGGER;RELATED=START:-P1D', 'ACTION:EMAIL', `ATTENDEE:mailto:${LOGIN}`, 'END:VALARM'];
const AUDIO = ['BEGIN:VALARM', 'TRIGGER:-PT5M', 'ACTION:AUDIO', 'ATTACH:https://example.com/chime.wav', 'END:VALARM'];
const DEFAULT_1H = ['BEGIN:VALARM', 'UID:d-1', 'X-JMAP-ID:d-1', 'TRIGGER:-PT1H', 'ACTION:DISPLAY', 'DESCRIPTION:Planning', 'X-JMAP-DEFAULT-ALARM:TRUE', 'END:VALARM'];
const alarm = (trigger: string, related = 'START') => ['BEGIN:VALARM', `TRIGGER;RELATED=${related}:${trigger}`, 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];

const HOUR_BEFORE = { amount: 1, unit: 'hours', when: 'before', action: 'display' };
const DAY_BEFORE_EMAIL = { amount: 1, unit: 'days', when: 'before', action: 'email' };
const AUDIO_READ = { action: 'audio', unsupported: true, trigger: '-PT5M' };

function eventWith(...inside: string[][]): string {
  return [
    'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20270101T000000Z',
    'DTSTART:20270112T090000Z', 'DTEND:20270112T100000Z', 'SUMMARY:Planning', 'SEQUENCE:0',
    ...inside.flat(), 'END:VEVENT', 'END:VCALENDAR',
  ].join('\r\n');
}

/** The same event on 12 January 2027 as an all-day one. */
const allDayWith = (...inside: string[][]) =>
  eventWith(...inside).replace('DTSTART:20270112T090000Z', 'DTSTART;VALUE=DATE:20270112').replace('DTEND:20270112T100000Z', 'DTEND;VALUE=DATE:20270113');

function clientOver(data: string, username = LOGIN) {
  const client = new CalDAVCalendarClient({ username, password: 'test' });
  const dav = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
    fetchCalendarObjects: mock.fn(async () => [{ data, url: '/cal/personal/r.ics', etag: '"e1"' }]),
    createCalendarObject: mock.fn(async (_p: CreateObjectParams) => ({ status: 201 })),
    updateCalendarObject: mock.fn(async (_p: UpdateObjectParams) => ({ status: 204 })),
  });
  (client as any).client = dav;
  return { client, dav };
}

const written = (dav: ReturnType<typeof clientOver>['dav']) => callArguments(dav.updateCalendarObject)[0].calendarObject.data as string;
const block = (lines: string[]) => lines.join('\r\n');
const triggers = (data: string) => data.split('\r\n').filter(l => l.startsWith('TRIGGER'));

async function refused(run: () => Promise<unknown>, message: RegExp): Promise<void> {
  await assert.rejects(run, (e: unknown) => {
    assert.ok(e instanceof InvalidInputError, `expected InvalidInputError, got ${String(e)}`);
    assert.match(e.message, message);
    return true;
  });
}

const TIMED_ON_ALL_DAY = /^reminders\[0\] gives amount and unit, and this event is all-day: give \{ daysBefore, at \}/;
const ALL_DAY_ON_TIMED = /^reminders\[0\] gives daysBefore and at, and this event is not all-day: give \{ amount, unit, when\? \}/;
const SWITCHES_FRAME = /^This call changes the event between all-day and timed/;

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
