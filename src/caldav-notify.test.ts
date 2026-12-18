// The calendar writes' `notify` switch (#271, #114): what each branch puts on the wire, as
// request headers and as ATTENDEE lines, and what the result says it asked of the server. What
// each mechanism does on Fastmail was measured by scripts/probes/calendar-schedule-agent.probe.mjs.

import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import type { DAVClient } from 'tsdav';
import {
  CalDAVCalendarClient,
  deleteCalendarEventContent,
  describeCreateCalendarEventResult,
  describeUpdateCalendarEventResult,
  describeScheduling,
  eventSchedulingFacts,
  defaultNotify,
  parseAttendee,
} from './caldav-client.js';
import { callArguments } from './testing/mock-calls.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { setDefaultTimezone } from './email-formatter.js';

type FetchObjectsParams = Parameters<DAVClient['fetchCalendarObjects']>[0];
type UpdateObjectParams = Parameters<DAVClient['updateCalendarObject']>[0];
type CreateObjectParams = Parameters<DAVClient['createCalendarObject']>[0];
type DeleteObjectParams = Parameters<DAVClient['deleteCalendarObject']>[0];

const ME = 'me@example.com';
// The fixed clock: 2026-12-18T00:00:00Z.
const NOW = Date.UTC(2026, 11, 18);
const FUTURE_END = 'DTEND:20270110T100000Z';
const PAST_END = 'DTEND:20261217T100000Z';
const SUPPRESS = { 'Scheduling-Enabled': 'F' };
const SUPPRESS_DELETE = { 'Scheduling-Enabled': 'F', 'Schedule-Reply': 'F' };

function ical(uid: string, lines: string[]): string {
  return [
    'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//test//EN', 'BEGIN:VEVENT',
    `UID:${uid}`, 'DTSTAMP:20261201T000000Z', 'SUMMARY:Planning', ...lines,
    'END:VEVENT', 'END:VCALENDAR',
  ].join('\r\n');
}

const organised = (guests: string[], end = FUTURE_END) =>
  ['DTSTART:20270110T090000Z', end, `ORGANIZER;CN=Me:mailto:${ME}`, ...guests];
const received = (end = FUTURE_END) =>
  ['DTSTART:20270110T090000Z', end, 'ORGANIZER;CN=Boss:mailto:boss@example.com',
    'ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:me@example.com'];
const MAILED_ALICE = 'ATTENDEE;CN=Alice;PARTSTAT=NEEDS-ACTION:mailto:alice@example.com';
const SILENT_BOB = 'ATTENDEE;CN=Bob;SCHEDULE-AGENT=NONE:mailto:bob@example.com';

function makeClient(stored?: string) {
  const client = new CalDAVCalendarClient({ username: ME, password: 'x', now: () => NOW });
  const dav = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
    fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) =>
      stored === undefined ? [] : [{ data: stored, url: '/cal/personal/e.ics', etag: '"e"' }]),
    createCalendarObject: mock.fn(async (_p: CreateObjectParams) => ({ status: 201 })),
    updateCalendarObject: mock.fn(async (_p: UpdateObjectParams) => ({ status: 204 })),
    deleteCalendarObject: mock.fn(async (_p: DeleteObjectParams) => ({ status: 204 })),
  });
  (client as any).client = dav;
  return { client, dav };
}

const attendeeLines = (data: string) =>
  data.replace(/\r\n[ \t]/g, '').split(/\r?\n/).filter(l => l.startsWith('ATTENDEE'));

async function create(participants: Array<{ email: string; name?: string }> | undefined, notify?: boolean) {
  const { client, dav } = makeClient();
  const result = await client.createCalendarEvent({
    calendarId: 'Personal', title: 'T', start: '2027-01-10T09:00:00Z', end: '2027-01-10T10:00:00Z',
    participants, notify,
  });
  const params = callArguments(dav.createCalendarObject)[0];
  return { result, params, lines: attendeeLines(params.iCalString) };
}

async function update(stored: string, fields: Parameters<CalDAVCalendarClient['updateCalendarEvent']>[1]) {
  const { client, dav } = makeClient(stored);
  const result = await client.updateCalendarEvent('e1', fields);
  const params = callArguments(dav.updateCalendarObject)[0];
  return { result, params, lines: attendeeLines(params.calendarObject.data!) };
}

async function remove(stored: string, notify?: unknown) {
  const { client, dav } = makeClient(stored);
  const result = await client.deleteCalendarEvent('e1', undefined, notify);
  return { result, params: callArguments(dav.deleteCalendarObject)[0] };
}

describe('create_calendar_event notify', () => {
  it('by default writes each guest silent and suppresses scheduling on the request', async () => {
    const { result, params, lines } = await create([{ email: 'alice@example.com', name: 'Alice' }, { email: 'bob@example.com' }]);
    assert.deepEqual(lines, [
      'ATTENDEE;CN=Alice;SCHEDULE-AGENT=NONE:mailto:alice@example.com',
      'ATTENDEE;SCHEDULE-AGENT=NONE:mailto:bob@example.com',
    ]);
    assert.deepEqual(params.headers, SUPPRESS);
    assert.deepEqual(result.scheduling, { notify: false, source: 'default', reason: 'create', role: 'organised', silentGuests: 2 });
  });

  it('with notify: true writes plain guest lines and no header', async () => {
    const { result, params, lines } = await create([{ email: 'alice@example.com', name: 'Alice' }], true);
    assert.deepEqual(lines, ['ATTENDEE;CN=Alice:mailto:alice@example.com']);
    assert.equal(params.headers, undefined);
    assert.deepEqual(result.scheduling, { notify: true, source: 'caller', role: 'organised' });
  });

  it('with no participants accepts notify and does nothing with it', async () => {
    for (const notify of [true, false, undefined]) {
      const { result, params, lines } = await create(undefined, notify);
      assert.deepEqual(lines, []);
      assert.equal('headers' in params, false);
      assert.equal(result.scheduling, undefined);
    }
  });

  it('coerces notify leniently and rejects junk before writing', async () => {
    const { client, dav } = makeClient();
    const base = { calendarId: 'Personal', title: 'T', start: '2027-01-10T09:00:00Z', end: '2027-01-10T10:00:00Z', participants: [{ email: 'a@example.com' }] };
    await client.createCalendarEvent({ ...base, notify: 'false' });
    assert.deepEqual(callArguments(dav.createCalendarObject)[0].headers, SUPPRESS);
    await client.createCalendarEvent({ ...base, notify: 'TRUE' });
    assert.equal(callArguments(dav.createCalendarObject, 1)[0].headers, undefined);
    await client.createCalendarEvent({ ...base, notify: null });
    assert.deepEqual(callArguments(dav.createCalendarObject, 2)[0].headers, SUPPRESS);
    await assert.rejects(client.createCalendarEvent({ ...base, notify: 'yes' }), /notify must be true or false/);
    assert.equal(dav.createCalendarObject.mock.callCount(), 3);
  });
});

describe('update_calendar_event notify default', () => {
  it('follows a mailed guest on an organised event that has not ended: no header, lines kept', async () => {
    const { result, params, lines } = await update(ical('e1', organised([MAILED_ALICE, SILENT_BOB])), { title: 'New' });
    assert.equal(params.headers, undefined);
    assert.deepEqual(lines, [MAILED_ALICE, SILENT_BOB]);
    assert.deepEqual(result.scheduling, { notify: true, source: 'default', reason: 'mailed-guests', role: 'organised' });
  });

  it('suppresses when every guest is silent', async () => {
    const { result, params } = await update(ical('e1', organised([SILENT_BOB])), { title: 'New' });
    assert.deepEqual(params.headers, SUPPRESS);
    assert.deepEqual(result.scheduling, { notify: false, source: 'default', reason: 'no-mailed-guests', role: 'organised' });
  });

  it('counts a guest whose agent is SERVER as mailed, and any other agent as silent', async () => {
    const server = await update(ical('e1', organised(['ATTENDEE;SCHEDULE-AGENT=SERVER:mailto:c@example.com'])), { title: 'New' });
    assert.equal(server.params.headers, undefined);
    const client = await update(ical('e1', organised(['ATTENDEE;SCHEDULE-AGENT=CLIENT:mailto:c@example.com'])), { title: 'New' });
    assert.deepEqual(client.params.headers, SUPPRESS);
  });

  it('does not count the organizer\'s own attendee line as a guest', async () => {
    // As the Fastmail web app writes an event: the organizer listed among the attendees.
    const self = `ATTENDEE;PARTSTAT=ACCEPTED:MAILTO:${ME.toUpperCase()}`;
    const { result, params } = await update(ical('e1', organised([self, SILENT_BOB])), { title: 'New' });
    assert.deepEqual(params.headers, SUPPRESS);
    assert.deepEqual(result.scheduling, { notify: false, source: 'default', reason: 'no-mailed-guests', role: 'organised' });
    const facts = eventSchedulingFacts(ical('e1', organised([self, SILENT_BOB])), ME, 'UTC', NOW);
    assert.deepEqual([facts.mailed.length, facts.silent.map(p => p.email)], [0, ['bob@example.com']]);
  });

  it('suppresses on an event that has ended', async () => {
    const { result, params } = await update(ical('e1', organised([MAILED_ALICE], PAST_END)), { title: 'New' });
    assert.deepEqual(params.headers, SUPPRESS);
    assert.deepEqual(result.scheduling, { notify: false, source: 'default', reason: 'ended', role: 'organised' });
  });

  it('judges "ended" on the end after the change', async () => {
    const moved = await update(ical('e1', organised([MAILED_ALICE])), { start: '2026-12-01T09:00:00Z', end: '2026-12-01T10:00:00Z' });
    assert.deepEqual(moved.params.headers, SUPPRESS);
    const revived = await update(ical('e1', organised([MAILED_ALICE], PAST_END)), { start: '2027-02-01T09:00:00Z', end: '2027-02-01T10:00:00Z' });
    assert.equal(revived.params.headers, undefined);
  });

  it('reads the end from start plus DURATION when there is no DTEND', async () => {
    const ended = await update(ical('e1', ['DTSTART:20261210T090000Z', 'DURATION:PT1H', `ORGANIZER:mailto:${ME}`, MAILED_ALICE]), { title: 'New' });
    assert.deepEqual(ended.params.headers, SUPPRESS);
    // The same start runs past now with a long enough DURATION.
    const running = await update(ical('e1', ['DTSTART:20261210T090000Z', 'DURATION:P10D', `ORGANIZER:mailto:${ME}`, MAILED_ALICE]), { title: 'New' });
    assert.equal(running.params.headers, undefined);
  });

  it('reads an all-day end in the configured zone', async () => {
    // Ends at local midnight starting 2026-12-18 in Sydney, which is 2026-12-17T13:00Z: ended.
    const lines = ['DTSTART;VALUE=DATE:20261217', 'DTEND;VALUE=DATE:20261218', `ORGANIZER:mailto:${ME}`, MAILED_ALICE];
    setDefaultTimezone('Australia/Sydney');
    try {
      const sydney = await update(ical('e1', lines), { title: 'New' });
      assert.deepEqual(sydney.params.headers, SUPPRESS);
    } finally {
      setDefaultTimezone(undefined);
    }
    setDefaultTimezone('America/Los_Angeles');
    try {
      // The same date ends at 2026-12-18T08:00Z there: not yet.
      const la = await update(ical('e1', lines), { title: 'New' });
      assert.equal(la.params.headers, undefined);
    } finally {
      setDefaultTimezone(undefined);
    }
  });

  it('counts an end it cannot read as not ended', async () => {
    const noEnd = await update(ical('e1', ['DTSTART:20200101T090000Z', `ORGANIZER:mailto:${ME}`, MAILED_ALICE]), { title: 'New' });
    assert.equal(noEnd.params.headers, undefined);
    const badZone = await update(ical('e1', ['DTSTART;TZID=Not/AZone:20200101T090000', 'DTEND;TZID=Not/AZone:20200101T100000', `ORGANIZER:mailto:${ME}`, MAILED_ALICE]), { title: 'New' });
    assert.equal(badZone.params.headers, undefined);
  });

  it('leaves scheduling on for a received invitation that has not ended, and changes no line', async () => {
    const stored = ical('e1', received());
    const { result, params, lines } = await update(stored, { title: 'New' });
    assert.equal(params.headers, undefined);
    assert.deepEqual(lines, ['ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:me@example.com']);
    assert.deepEqual(result.scheduling, { notify: true, source: 'default', reason: 'received', role: 'received' });
  });

  it('says nothing about mail for an event with no organiser and no guests', async () => {
    const { result, params } = await update(ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END]), { title: 'New' });
    assert.deepEqual(params.headers, SUPPRESS);
    assert.equal(result.scheduling, undefined);
  });
});

describe('update_calendar_event explicit notify', () => {
  it('notify: false suppresses even with mailed guests', async () => {
    const { result, params } = await update(ical('e1', organised([MAILED_ALICE])), { title: 'New', notify: false });
    assert.deepEqual(params.headers, SUPPRESS);
    assert.deepEqual(result.scheduling, { notify: false, source: 'caller', role: 'organised' });
  });

  it('notify: true on an organised event un-silences every silent guest', async () => {
    const { result, params, lines } = await update(ical('e1', organised([MAILED_ALICE, SILENT_BOB])), { title: 'New', notify: true });
    assert.equal(params.headers, undefined);
    assert.deepEqual(lines, [MAILED_ALICE, 'ATTENDEE;CN=Bob:mailto:bob@example.com']);
    assert.deepEqual(result.scheduling, { notify: true, source: 'caller', role: 'organised', unsilenced: 1 });
  });

  it('notify: true on a received invitation changes no line and sends no header', async () => {
    const stored = ical('e1', [...received(), 'ATTENDEE;SCHEDULE-AGENT=NONE:mailto:x@example.com']);
    const { params, lines } = await update(stored, { title: 'New', notify: true });
    assert.equal(params.headers, undefined);
    assert.ok(lines.includes('ATTENDEE;SCHEDULE-AGENT=NONE:mailto:x@example.com'));
  });

  it('notify: true alone is a valid update when there is a silent guest to invite', async () => {
    const { lines, params } = await update(ical('e1', organised([SILENT_BOB])), { notify: true });
    assert.deepEqual(lines, ['ATTENDEE;CN=Bob:mailto:bob@example.com']);
    assert.equal(params.headers, undefined);
  });

  it('coerces a string notify and rejects junk before writing', async () => {
    assert.deepEqual((await update(ical('e1', organised([MAILED_ALICE])), { title: 'New', notify: 'FALSE' })).params.headers, SUPPRESS);
    const { client, dav } = makeClient(ical('e1', organised([MAILED_ALICE])));
    await assert.rejects(client.updateCalendarEvent('e1', { title: 'New', notify: 'maybe' }), /notify must be true or false/);
    assert.equal(dav.updateCalendarObject.mock.callCount(), 0);
  });

  it('un-silencing leaves an attendee inside an alarm alone', async () => {
    const stored = ical('e1', [...organised([SILENT_BOB]),
      'BEGIN:VALARM', 'ACTION:EMAIL', 'TRIGGER:-PT15M', 'SUMMARY:R', 'DESCRIPTION:R',
      'ATTENDEE;SCHEDULE-AGENT=NONE:mailto:alarm@example.com', 'END:VALARM']);
    const { params } = await update(stored, { notify: true });
    assert.match(params.calendarObject.data!, /BEGIN:VALARM[\s\S]*ATTENDEE;SCHEDULE-AGENT=NONE:mailto:alarm@example\.com[\s\S]*END:VALARM/);
    assert.match(params.calendarObject.data!, /\r\nATTENDEE;CN=Bob:mailto:bob@example\.com\r\n/);
  });

  it('rejects notify alone when it would change nothing', async () => {
    for (const [stored, notify] of [
      [ical('e1', organised([MAILED_ALICE])), true],
      [ical('e1', organised([SILENT_BOB])), false],
      [ical('e1', received()), true],
      [ical('e1', organised([SILENT_BOB])), null],
    ] as const) {
      const { client, dav } = makeClient(stored);
      await assert.rejects(client.updateCalendarEvent('e1', { notify }), /notify on its own changes nothing/);
      assert.equal(dav.updateCalendarObject.mock.callCount(), 0);
    }
  });
});

describe('update_calendar_event participants under notify', () => {
  it('a guest who stays keeps their stored agent; a new guest follows the effective notify', async () => {
    // Default true here (Alice is mailed): Bob stays silent, Carol is added plain.
    const { lines } = await update(ical('e1', organised([MAILED_ALICE, SILENT_BOB])), {
      participants: [{ email: 'alice@example.com', name: 'Alice' }, { email: 'BOB@example.com', name: 'Bob' }, { email: 'carol@example.com' }],
    });
    assert.deepEqual(lines, [
      'ATTENDEE;CN=Alice:mailto:alice@example.com',
      'ATTENDEE;CN=Bob;SCHEDULE-AGENT=NONE:mailto:BOB@example.com',
      'ATTENDEE:mailto:carol@example.com',
    ]);
  });

  it('a retained guest keeps an agent other than NONE verbatim', async () => {
    const { lines } = await update(ical('e1', organised([MAILED_ALICE, 'ATTENDEE;SCHEDULE-AGENT=CLIENT:mailto:c@example.com'])), {
      participants: [{ email: 'c@example.com' }],
    });
    assert.deepEqual(lines, ['ATTENDEE;SCHEDULE-AGENT=CLIENT:mailto:c@example.com']);
  });

  it('a new guest is written silent when the effective notify is false', async () => {
    const { lines, params } = await update(ical('e1', organised([SILENT_BOB])), {
      participants: [{ email: 'bob@example.com' }, { email: 'carol@example.com' }],
    });
    assert.deepEqual(lines, [
      'ATTENDEE;SCHEDULE-AGENT=NONE:mailto:bob@example.com',
      'ATTENDEE;SCHEDULE-AGENT=NONE:mailto:carol@example.com',
    ]);
    assert.deepEqual(params.headers, SUPPRESS);
  });

  it('a retained mailed guest is never re-marked silent under notify: false', async () => {
    const { lines, params } = await update(ical('e1', organised([MAILED_ALICE])), {
      participants: [{ email: 'alice@example.com' }, { email: 'carol@example.com' }], notify: false,
    });
    assert.deepEqual(lines, ['ATTENDEE:mailto:alice@example.com', 'ATTENDEE;SCHEDULE-AGENT=NONE:mailto:carol@example.com']);
    assert.deepEqual(params.headers, SUPPRESS);
  });

  it('explicit notify: true makes every line plain', async () => {
    const { lines } = await update(ical('e1', organised([SILENT_BOB])), {
      participants: [{ email: 'bob@example.com' }, { email: 'carol@example.com' }], notify: true,
    });
    assert.deepEqual(lines, ['ATTENDEE:mailto:bob@example.com', 'ATTENDEE:mailto:carol@example.com']);
  });

  it('adding guests to an event with none defaults to silent, as create does', async () => {
    const { lines, params, result } = await update(ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END]), {
      participants: [{ email: 'carol@example.com' }],
    });
    assert.deepEqual(lines, ['ATTENDEE;SCHEDULE-AGENT=NONE:mailto:carol@example.com']);
    assert.deepEqual(params.headers, SUPPRESS);
    assert.deepEqual(result.scheduling, { notify: false, source: 'default', reason: 'no-mailed-guests', role: 'organised', silentGuests: 1 });
  });
});

describe('delete_calendar_event notify', () => {
  it('by default follows a mailed guest: no header', async () => {
    const { result, params } = await remove(ical('e1', organised([MAILED_ALICE])));
    assert.equal(params.headers, undefined);
    assert.deepEqual(result.scheduling, { notify: true, source: 'default', reason: 'mailed-guests', role: 'organised' });
  });

  it('by default suppresses both the cancel and the reply when every guest is silent', async () => {
    const { params } = await remove(ical('e1', organised([SILENT_BOB])));
    assert.deepEqual(params.headers, SUPPRESS_DELETE);
  });

  it('by default suppresses on an event that has ended', async () => {
    const { result, params } = await remove(ical('e1', organised([MAILED_ALICE], PAST_END)));
    assert.deepEqual(params.headers, SUPPRESS_DELETE);
    assert.equal(result.scheduling?.reason, 'ended');
  });

  it('on a received invitation defaults to sending the decline', async () => {
    const { result, params } = await remove(ical('e1', received()));
    assert.equal(params.headers, undefined);
    assert.deepEqual(result.scheduling, { notify: true, source: 'default', reason: 'received', role: 'received' });
  });

  it('on an ended received invitation defaults to quiet', async () => {
    const { params } = await remove(ical('e1', received(PAST_END)));
    assert.deepEqual(params.headers, SUPPRESS_DELETE);
  });

  it('notify: false sends both headers, on either role', async () => {
    assert.deepEqual((await remove(ical('e1', received()), false)).params.headers, SUPPRESS_DELETE);
    assert.deepEqual((await remove(ical('e1', organised([MAILED_ALICE])), false)).params.headers, SUPPRESS_DELETE);
  });

  it('notify: true sends no header even on an ended event', async () => {
    const { result, params } = await remove(ical('e1', organised([SILENT_BOB], PAST_END)), true);
    assert.equal(params.headers, undefined);
    assert.deepEqual(result.scheduling, { notify: true, source: 'caller', role: 'organised' });
  });

  it('coerces a string notify', async () => {
    assert.deepEqual((await remove(ical('e1', organised([MAILED_ALICE])), 'False')).params.headers, SUPPRESS_DELETE);
    const { client, dav } = makeClient(ical('e1', organised([MAILED_ALICE])));
    await assert.rejects(client.deleteCalendarEvent('e1', undefined, 'no'), /notify must be true or false/);
    assert.equal(dav.deleteCalendarObject.mock.callCount(), 0);
  });

  it('reads an alias organiser as received', async () => {
    const stored = ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END, 'ORGANIZER:mailto:alias@example.com', MAILED_ALICE]);
    const { result } = await remove(stored);
    assert.equal(result.scheduling?.role, 'received');
  });

  it('matches the organiser case-insensitively, without mailto:', async () => {
    const stored = ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END, `ORGANIZER:MAILTO:${ME.toUpperCase()}`, SILENT_BOB]);
    const { result, params } = await remove(stored);
    assert.equal(result.scheduling?.role, 'organised');
    assert.deepEqual(params.headers, SUPPRESS_DELETE);
  });
});

describe('scheduling facts and the default rule', () => {
  it('parseAttendee marks a guest silent by its agent', () => {
    assert.equal(parseAttendee(SILENT_BOB).silent, true);
    assert.equal(parseAttendee('ATTENDEE;SCHEDULE-AGENT=client:mailto:c@example.com').silent, true);
    assert.equal(parseAttendee('ATTENDEE;SCHEDULE-AGENT=SERVER:mailto:c@example.com').silent, undefined);
    assert.equal(parseAttendee(MAILED_ALICE).silent, undefined);
    // An organiser's agent says who schedules for the organiser, not whether a guest is mailed.
    assert.equal(parseAttendee('ORGANIZER;SCHEDULE-AGENT=CLIENT:mailto:boss@example.com').silent, undefined);
  });

  it('get_calendar_event shows a silent participant, and hands the preview the facts', async () => {
    const { client } = makeClient(ical('e1', organised([MAILED_ALICE, SILENT_BOB], PAST_END)));
    const { event, scheduling } = await client.getCalendarEventById('e1');
    assert.deepEqual(event.participants?.map(p => [p.email, p.silent]), [['alice@example.com', undefined], ['bob@example.com', true]]);
    assert.equal(scheduling.role, 'organised');
    assert.equal(scheduling.ended, true);
  });

  it('defaultNotify', () => {
    assert.equal(defaultNotify({ role: 'organised', mailed: 1, ended: false }), true);
    assert.equal(defaultNotify({ role: 'organised', mailed: 0, ended: false }), false);
    assert.equal(defaultNotify({ role: 'organised', mailed: 1, ended: true }), false);
    assert.equal(defaultNotify({ role: 'received', mailed: 0, ended: false }), true);
    assert.equal(defaultNotify({ role: 'received', mailed: 0, ended: true }), false);
    assert.equal(defaultNotify({ role: 'none', mailed: 0, ended: false }), false);
  });

  it('eventSchedulingFacts separates mailed and silent guests and reads the end', () => {
    const vevent = ical('e1', organised([MAILED_ALICE, SILENT_BOB], PAST_END));
    const facts = eventSchedulingFacts(vevent, ME, 'UTC', NOW);
    assert.equal(facts.role, 'organised');
    assert.deepEqual(facts.mailed.map(p => p.email), ['alice@example.com']);
    assert.deepEqual(facts.silent.map(p => p.email), ['bob@example.com']);
    assert.equal(facts.ended, true);
    assert.equal(facts.endMs, Date.UTC(2026, 11, 17, 10));
  });
});

describe('describeScheduling', () => {
  it('never says mail was sent, and names the choice and its reason', () => {
    const texts = [
      describeScheduling({ notify: false, source: 'default', reason: 'create', role: 'organised', silentGuests: 2 }),
      describeScheduling({ notify: true, source: 'caller', role: 'organised' }),
      describeScheduling({ notify: true, source: 'default', reason: 'mailed-guests', role: 'organised' }),
      describeScheduling({ notify: false, source: 'default', reason: 'no-mailed-guests', role: 'organised' }),
      describeScheduling({ notify: false, source: 'default', reason: 'ended', role: 'received' }),
      describeScheduling({ notify: true, source: 'default', reason: 'received', role: 'received' }),
      describeScheduling({ notify: false, source: 'caller', role: 'organised' }),
      describeScheduling({ notify: true, source: 'caller', role: 'organised', unsilenced: 1 }),
    ];
    for (const t of texts) {
      assert.doesNotMatch(t, /\b(was|were) (sent|emailed|mailed)\b/i);
      assert.match(t, /scheduling/i);
    }
    assert.match(texts[0], /2 guests were written silent/);
    assert.match(texts[0], /by default/);
    assert.match(texts[1], /as you asked/);
    assert.match(texts[3], /no guest/);
    assert.match(texts[4], /ended/);
    assert.match(texts[5], /decline|reply/);
    assert.match(texts[7], /1 silent guest/);
    assert.equal(describeScheduling(undefined), '');
  });

  it('is carried by each write\'s result text', async () => {
    const outcome = { notify: false, source: 'caller', role: 'organised' } as const;
    const sentence = describeScheduling(outcome);
    const created = await create([{ email: 'alice@example.com' }]);
    assert.ok(describeCreateCalendarEventResult(created.result).endsWith(` ${describeScheduling(created.result.scheduling)}`));
    assert.equal(describeUpdateCalendarEventResult({ eventId: 'e1', scheduling: outcome }), `. ${sentence}`);
    const [deleted] = deleteCalendarEventContent({ eventId: 'e1', url: '/cal/e.ics', scheduling: outcome }, '');
    assert.equal(deleted.text, `Calendar event deleted. Event ID: "e1", resource url: "/cal/e.ics". ${sentence}`);
    const [plain] = deleteCalendarEventContent({ eventId: 'e1', url: '/cal/e.ics' }, '');
    assert.equal(plain.text, 'Calendar event deleted. Event ID: "e1", resource url: "/cal/e.ics"');
  });
});
