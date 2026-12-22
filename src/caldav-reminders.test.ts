// Reminders through the calendar client (#200): what a read shows, what a create writes, and
// what an update keeps, adds and removes. The rules themselves are in calendar-reminders.test.ts.

import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import type { DAVClient } from 'tsdav';
import { CalDAVCalendarClient, applyReminders, updateCalendarEventContent } from './caldav-client.js';
import { coerceReminders } from './calendar-reminders.js';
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

function eventWith(...inside: string[][]): string {
  return [
    'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20270101T000000Z',
    'DTSTART:20270112T090000Z', 'DTEND:20270112T100000Z', 'SUMMARY:Planning', 'SEQUENCE:0',
    ...inside.flat(), 'END:VEVENT', 'END:VCALENDAR',
  ].join('\r\n');
}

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

async function refused(run: () => Promise<unknown>, message: RegExp): Promise<void> {
  await assert.rejects(run, (e: unknown) => {
    assert.ok(e instanceof InvalidInputError, `expected InvalidInputError, got ${String(e)}`);
    assert.match(e.message, message);
    return true;
  });
}

describe('get_calendar_event shows reminders (#200)', () => {
  it('lists each stored reminder in the write shape, and marks what it cannot write', async () => {
    const { client } = clientOver(eventWith(POPUP_1H, EMAIL_1D, AUDIO));
    const { event } = await client.getCalendarEventById(UID);
    assert.deepEqual(event.reminders, [
      { trigger: '-PT1H', action: 'display' },
      { trigger: '-P1D', action: 'email' },
      { trigger: '-PT5M', action: 'audio', unsupported: true },
    ]);
    assert.equal(event.usesDefaultReminders, undefined);
  });

  it('marks a default reminder and says the event follows its calendar', async () => {
    const { client } = clientOver(eventWith([FLAG], DEFAULT_1H));
    const { event } = await client.getCalendarEventById(UID);
    assert.deepEqual(event.reminders, [{ trigger: '-PT1H', action: 'display', default: true }]);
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
    assert.deepEqual(off.reminders, [{ trigger: '-PT1H', action: 'display' }]);
    assert.ok(!('usesDefaultReminders' in off));
  });

  it('reads reminders on an event that has a DURATION instead of an end', async () => {
    const data = eventWith(POPUP_1H).replace('DTEND:20270112T100000Z', 'DURATION:PT1H');
    const { event } = await clientOver(data).client.getCalendarEventById(UID);
    assert.deepEqual(event.reminders, [{ trigger: '-PT1H', action: 'display' }]);
  });

  it('judges an email reminder against the configured login', async () => {
    const { event } = await clientOver(eventWith(EMAIL_1D), 'someone-else@example.com').client.getCalendarEventById(UID);
    assert.deepEqual(event.reminders, [{ trigger: '-P1D', action: 'email', unsupported: true }]);
  });

  it('unfolds a folded alarm line before reading it', async () => {
    const folded = ['BEGIN:VALARM', 'TRIGGER:-PT1H', 'ACTION:DISPLAY', 'DESCRIPTION:Stored', ' text', 'END:VALARM'];
    const { event } = await clientOver(eventWith(folded)).client.getCalendarEventById(UID);
    assert.deepEqual(event.reminders, [{ trigger: '-PT1H', action: 'display' }]);
  });

  it('keeps a lone CR before a fold in the value, so the alarm stays one it cannot write', async () => {
    const strayCr = ['BEGIN:VALARM', 'TRIGGER:-PT1\r', ' 5M', 'ACTION:DISPLAY', 'DESCRIPTION:Stored', 'END:VALARM'];
    const { event } = await clientOver(eventWith(strayCr)).client.getCalendarEventById(UID);
    assert.deepEqual(event.reminders, [{ trigger: '-PT1\r5M', action: 'display', unsupported: true }]);
  });

  it('reads only an alarm\'s own lines, before and after a component inside it', async () => {
    const holding = ['BEGIN:VALARM', 'BEGIN:X-INNER', 'TRIGGER:-PT5M', 'END:X-INNER', 'TRIGGER:-PT1H', 'ACTION:DISPLAY', 'END:VALARM'];
    const { event } = await clientOver(eventWith(holding)).client.getCalendarEventById(UID);
    assert.deepEqual(event.reminders, [{ trigger: '-PT1H', action: 'display', unsupported: true }]);
  });

  it('does not read a continuation of an alarm\'s BEGIN line as a line of the alarm', async () => {
    const folded = ['BEGIN:VALARM', ' X', 'TRIGGER:-PT1H', 'ACTION:DISPLAY', 'END:VALARM'];
    const { event } = await clientOver(eventWith(folded)).client.getCalendarEventById(UID);
    assert.deepEqual(event.reminders, [{ trigger: '-PT1H', action: 'display' }]);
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
});

describe('create_calendar_event writes reminders (#200)', () => {
  const base = { calendarId: 'Personal', title: 'Planning', start: '2027-01-12T09:00:00Z', end: '2027-01-12T10:00:00Z' };
  const createdWith = async (reminders: unknown, username = LOGIN) => {
    const { client, dav } = clientOver(eventWith(), username);
    await client.createCalendarEvent({ ...base, reminders });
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
    const lines = await createdWith([{ trigger: '-PT30M' }, { trigger: '-P1D', action: 'email' }]);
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

  it('refuses an entry marked unsupported, and a malformed list, before writing', async () => {
    const { client, dav } = clientOver(eventWith());
    await refused(() => client.createCalendarEvent({ ...base, reminders: [{ trigger: '-PT5M', action: 'audio', unsupported: true }] }), /reminders\[0\] is marked unsupported; a new event takes only reminders this server can write/);
    await refused(() => client.createCalendarEvent({ ...base, reminders: [{ trigger: 'soon' }] }), /reminders\[0\]\.trigger/);
    assert.equal(dav.createCalendarObject.mock.calls.length, 0);
  });

  it('will not address an email reminder to a login that is not an address', async () => {
    await assert.rejects(() => createdWith([{ trigger: '-PT5M', action: 'email' }], 'test'), /configured CalDAV username is not usable/);
    await assert.rejects(() => createdWith([{ trigger: '-PT9M' }, { trigger: '-PT5M', action: 'email' }], 'test'), /configured CalDAV username is not usable/);
    assert.ok((await createdWith([{ trigger: '-PT5M' }], 'test')).includes('ACTION:DISPLAY'));
  });
});

describe('update_calendar_event changes reminders (#200)', () => {
  it('adds a reminder with no flag, keeping every stored alarm byte for byte', async () => {
    const { client, dav } = clientOver(eventWith(POPUP_1H, AUDIO));
    const result = await client.updateCalendarEvent(UID, { reminders: [{ trigger: '-PT60M' }, { trigger: '-PT10M', action: 'email' }] });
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
    await refused(
      () => client.updateCalendarEvent(UID, { title: 'Moved', reminders: [{ trigger: '-PT1H' }] }),
      /This would remove a reminder stored on the event: \[\{"trigger":"-P1D","action":"email"\}\]\. Nothing was changed\./,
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

  it('says the event left its calendar\'s defaults, and never edits the flag line', async () => {
    const { client, dav } = clientOver(eventWith([FLAG], DEFAULT_1H));
    const result = await client.updateCalendarEvent(UID, { reminders: [{ trigger: '-PT1H', default: true }, { trigger: '-PT5M' }] });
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
    await assert.rejects(() => client.updateCalendarEvent(UID, { reminders: [{ trigger: '-PT5M', action: 'email' }] }), /configured CalDAV username is not usable/);
    assert.equal(dav.updateCalendarObject.mock.calls.length, 0);
  });
});

describe('applyReminders', () => {
  const wanted = (list: unknown) => coerceReminders(list) ?? [];

  it('returns the text untouched when nothing is added or removed', () => {
    const data = eventWith(POPUP_1H, AUDIO);
    assert.deepEqual(applyReminders(data, wanted([{ trigger: '-PT1H' }]), false, LOGIN, '\r\n'), { data });
  });

  it('removes the right alarm of several and adds after the ones that stay', () => {
    const { data } = applyReminders(eventWith(POPUP_1H, EMAIL_1D, AUDIO), wanted([{ trigger: '-PT1H' }, { trigger: 'PT0S', relativeTo: 'end' }]), true, LOGIN, '\r\n', () => 'new-1');
    assert.equal(data, eventWith(POPUP_1H, AUDIO, ['BEGIN:VALARM', 'UID:new-1', 'TRIGGER;RELATED=END:PT0S', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM']));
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
    assert.deepEqual(out, { data: eventWith(nested) });
  });

  it('reads a folded action or trigger whole', () => {
    const folded = ['BEGIN:VALARM', 'TRIGGER:-PT', ' 1H', 'ACTION:DIS', ' PLAY', 'END:VALARM'];
    const data = eventWith(['DESCRIPTION:An event-level line', ' folded before any alarm'], folded);
    assert.deepEqual(applyReminders(data, wanted([{ trigger: '-PT1H' }]), false, LOGIN, '\r\n'), { data });
  });

  it('counts only a VALARM directly inside the event', () => {
    const wrapped = ['BEGIN:X-WRAP', 'X-A:1', ...POPUP_1H, 'END:X-WRAP'];
    const other = ['BEGIN:X-OTHER', 'TRIGGER:-PT1H', 'ACTION:DISPLAY', 'END:X-OTHER'];
    const data = eventWith(wrapped, other);
    assert.deepEqual(applyReminders(data, [], true, LOGIN, '\r\n'), { data });
  });

  it('refuses a resource whose event never opens or never closes, and one with a folded marker', () => {
    assert.throws(() => applyReminders('BEGIN:VCALENDAR\r\nEND:VCALENDAR', [], true, LOGIN, '\r\n'), /^Error: scanAlarmBlocks: the stored record holds no event$/);
    assert.throws(() => applyReminders('BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nUID:x', [], true, LOGIN, '\r\n'), /^Error: scanAlarmBlocks: the stored event is never closed$/);
    const hidden = eventWith(['BEGIN:VALARM', 'TRIGGER:-PT1H', 'ACTION:DISPLAY', 'END:VAL', ' ARM']);
    assert.throws(() => applyReminders(hidden, [], true, LOGIN, '\r\n'), /component boundary hidden behind a folded line/);
  });

  it('checks the login only when an email reminder is being added', () => {
    assert.ok(applyReminders(eventWith(), wanted([{ trigger: '-PT5M' }]), false, 'test', '\r\n').outcome);
    assert.throws(() => applyReminders(eventWith(), wanted([{ trigger: '-PT5M' }, { trigger: '-PT9M', action: 'email' }]), false, 'test', '\r\n'), /configured CalDAV username is not usable/);
  });

  it('folds a long recipient line with the line ending it is given', () => {
    const login = `${'a'.repeat(70)}@example.com`;
    const out = applyReminders(eventWith().replace(/\r\n/g, '\n'), wanted([{ trigger: '-PT5M', action: 'email' }]), false, login, '\n', () => 'u');
    assert.ok(!out.data.includes('\r'));
    assert.match(out.data, /\nATTENDEE:mailto:a+\n a+@example\.com\nEND:VALARM\n/);
    assert.ok(out.data.split('\n').every(line => line.length <= 75));
  });

  it('writes the line ending it is given', () => {
    const data = eventWith().replace(/\r\n/g, '\n');
    const out = applyReminders(data, wanted([{ trigger: '-PT5M' }]), false, LOGIN, '\n', () => 'u');
    assert.ok(!out.data.includes('\r'));
    assert.ok(out.data.includes('DESCRIPTION:Reminder\nEND:VALARM\nEND:VEVENT\nEND:VCALENDAR'));
  });
});
