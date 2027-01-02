// The calendar writes' `notify` switch (#271, #114): what each branch puts on the wire, as
// request headers and as ATTENDEE lines, and what the result says it asked of the server. What
// each mechanism does on Fastmail was measured by scripts/probes/calendar-schedule-agent.probe.mjs.

import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import type { DAVClient } from 'tsdav';
import { CalDAVCalendarClient } from './caldav-client.js';
import { describeScheduling, defaultNotify } from './caldav-notify.js';
import { eventSchedulingFacts, UpdateNotOrganisedError } from './caldav-scheduling.js';
import { deleteCalendarEventContent, describeCreateCalendarEventResult, describeUpdateCalendarEventResult } from './caldav-write-text.js';
import { parseAttendee } from './ical-attendees.js';
import { callArguments } from './testing/mock-calls.js';
import { makeMockDAVClient, scheduleAddressStubs } from './testing/caldav-mock.js';
import { setDefaultTimezone } from './email-formatter.js';
import { approvalPreview, assertPreviewMatches, splitPreview } from './approval-preview.js';
import type { PreviewSources } from './approval-preview.js';

type FetchObjectsParams = Parameters<DAVClient['fetchCalendarObjects']>[0];
type UpdateObjectParams = Parameters<DAVClient['updateCalendarObject']>[0];
type CreateObjectParams = Parameters<DAVClient['createCalendarObject']>[0];
type DeleteObjectParams = Parameters<DAVClient['deleteCalendarObject']>[0];

const ME = 'me@example.com';
const IS_ME = (key: string) => key === ME;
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

// An event ending at `end`, starting an hour before it.
const startFor = (end: string) => (end === PAST_END ? 'DTSTART:20261217T090000Z' : 'DTSTART:20270110T090000Z');
const organised = (guests: string[], end = FUTURE_END) =>
  [startFor(end), end, `ORGANIZER;CN=Me:mailto:${ME}`, ...guests];
const received = (end = FUTURE_END) =>
  [startFor(end), end, 'ORGANIZER;CN=Boss:mailto:boss@example.com',
    'ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:me@example.com'];
// An event organised under the configured login, read as received because the address set lacks
// the login. Its own line is the alias.
const LOGIN_MISSING = ['mailto:alias@example.com'];
const loginReceived = (end = FUTURE_END) =>
  [startFor(end), end, `ORGANIZER;CN=Me:mailto:${ME}`, 'ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:alias@example.com'];
const MAILED_ALICE = 'ATTENDEE;CN=Alice;PARTSTAT=NEEDS-ACTION:mailto:alice@example.com';
const SILENT_BOB = 'ATTENDEE;CN=Bob;SCHEDULE-AGENT=NONE:mailto:bob@example.com';

// The account's scheduling address set: its login and one alias.
const ADDRESSES = [`mailto:${ME}`, 'mailto:alias@example.com'];

function makeClient(stored?: string, addresses = ADDRESSES, username = ME) {
  const client = new CalDAVCalendarClient({ username, password: 'x', now: () => NOW });
  const dav = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
    ...scheduleAddressStubs(addresses),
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

async function update(stored: string, fields: Parameters<CalDAVCalendarClient['updateCalendarEvent']>[1], addresses = ADDRESSES) {
  const { client, dav } = makeClient(stored, addresses);
  const result = await client.updateCalendarEvent('e1', fields);
  const params = callArguments(dav.updateCalendarObject)[0];
  return { result, params, lines: attendeeLines(params.calendarObject.data!) };
}

async function remove(stored: string, notify?: unknown) {
  const { client, dav } = makeClient(stored);
  const result = await client.deleteCalendarEvent('e1', undefined, notify);
  return { result, params: callArguments(dav.deleteCalendarObject)[0] };
}

// The organizer's own attendee line create writes beside invited guests, as the Fastmail web app does.
const ORGANIZER_ACCEPTED = `ATTENDEE;CN=${ME};PARTSTAT=ACCEPTED:mailto:${ME}`;

describe('create_calendar_event notify', () => {
  it('by default invites each guest and lists the organizer as an accepted attendee (#282)', async () => {
    const { result, params, lines } = await create([{ email: 'alice@example.com', name: 'Alice' }, { email: 'bob@example.com' }]);
    assert.deepEqual(lines, [
      ORGANIZER_ACCEPTED,
      'ATTENDEE;CN=Alice;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:alice@example.com',
      'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:bob@example.com',
    ]);
    assert.equal(params.headers, undefined);
    assert.deepEqual(result.scheduling, { notify: true, source: 'default', reason: 'create', role: 'organised' });
  });

  it('stores a new guest as the web app does, asked for an answer not yet given, and adds that to no guest stored without it', async () => {
    const asked = (cn: string, address: string, agent = '') => `ATTENDEE${cn};RSVP=TRUE;PARTSTAT=NEEDS-ACTION${agent}:mailto:${address}`;
    const guests = [{ email: 'alice@example.com', name: 'Alice' }, { email: 'bob@example.com' }];
    assert.deepEqual((await create(guests)).lines, [ORGANIZER_ACCEPTED, asked(';CN=Alice', 'alice@example.com'), asked('', 'bob@example.com')]);
    assert.deepEqual((await create(guests, false)).lines,
      [asked(';CN=Alice', 'alice@example.com', ';SCHEDULE-AGENT=NONE'), asked('', 'bob@example.com', ';SCHEDULE-AGENT=NONE')]);
    const added = await update(ical('e1', organised([MAILED_ALICE])), { participants: guests });
    assert.deepEqual(added.lines, [MAILED_ALICE, asked('', 'bob@example.com')]);
  });

  it('with notify: true writes the same as the default', async () => {
    const { result, params, lines } = await create([{ email: 'alice@example.com', name: 'Alice' }], true);
    assert.deepEqual(lines, [ORGANIZER_ACCEPTED, 'ATTENDEE;CN=Alice;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:alice@example.com']);
    assert.equal(params.headers, undefined);
    assert.deepEqual(result.scheduling, { notify: true, source: 'caller', role: 'organised' });
  });

  it('writes one accepted line for a participant at the organizer\'s own address', async () => {
    const { lines } = await create([{ email: 'ME@example.com', name: 'Me' }, { email: 'alice@example.com' }]);
    assert.deepEqual(lines, [ORGANIZER_ACCEPTED, 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:alice@example.com']);
    const quiet = await create([{ email: 'ME@example.com' }, { email: 'alice@example.com' }], false);
    assert.deepEqual(quiet.lines, ['ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION;SCHEDULE-AGENT=NONE:mailto:alice@example.com']);
  });

  it('with notify: false writes each guest silent, no organizer attendee line, and suppresses the request', async () => {
    const { result, params, lines } = await create([{ email: 'alice@example.com', name: 'Alice' }, { email: 'bob@example.com' }], false);
    assert.deepEqual(lines, [
      'ATTENDEE;CN=Alice;RSVP=TRUE;PARTSTAT=NEEDS-ACTION;SCHEDULE-AGENT=NONE:mailto:alice@example.com',
      'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION;SCHEDULE-AGENT=NONE:mailto:bob@example.com',
    ]);
    assert.deepEqual(params.headers, SUPPRESS);
    assert.deepEqual(result.scheduling, { notify: false, source: 'caller', role: 'organised', silentGuests: 2 });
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
    assert.equal(callArguments(dav.createCalendarObject, 2)[0].headers, undefined);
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
    const facts = eventSchedulingFacts(ical('e1', organised([self, SILENT_BOB])), IS_ME, 'UTC', NOW);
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

  it('with no DTEND or DURATION, ends at a timed start or the day after a date-only one', async () => {
    const ended = async (start: string) =>
      (await update(ical('e1', [start, `ORGANIZER:mailto:${ME}`, MAILED_ALICE]), { title: 'New' })).params.headers !== undefined;
    assert.equal(await ended('DTSTART:20261217T090000Z'), true);
    assert.equal(await ended('DTSTART:20261218T090000Z'), false);
    // In UTC, the configured zone here: a date-only 2026-12-16 ends at midnight starting the 17th.
    assert.equal(await ended('DTSTART;VALUE=DATE:20261216'), true);
    assert.equal(await ended('DTSTART;VALUE=DATE:20261218'), false);
  });

  it('judges an end in a zone it cannot resolve against the widest zone offset', async () => {
    // As an Outlook invitation names its zone. The fixed clock is 2026-12-18T00:00Z.
    const ended = async (wall: string) => (await update(ical('e1', [
      `DTSTART;TZID=AUS Eastern Standard Time:${wall}`, `DTEND;TZID=AUS Eastern Standard Time:${wall}`,
      `ORGANIZER:mailto:${ME}`, MAILED_ALICE,
    ]), { title: 'New' })).params.headers !== undefined;
    assert.equal(await ended('20261209T100000'), true);
    // Within 14 hours of now it could be either side, so it counts as not ended.
    assert.equal(await ended('20261217T120000'), false);
    assert.equal(await ended('20261219T100000'), false);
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
    for (const [stored, notify, addresses] of [
      [ical('e1', organised([MAILED_ALICE])), true, ADDRESSES],
      [ical('e1', organised([SILENT_BOB])), false, ADDRESSES],
      [ical('e1', organised([SILENT_BOB])), null, ADDRESSES],
    ] as const) {
      const { client, dav } = makeClient(stored, [...addresses]);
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
      MAILED_ALICE,
      SILENT_BOB,
      'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:carol@example.com',
    ]);
  });

  it('a guest who stays keeps their stored line whole, answer included, and only a name passed or an invitation changes it (#325)', async () => {
    const ann = 'ATTENDEE;CN=Ann;RSVP=TRUE;PARTSTAT=ACCEPTED;ROLE=REQ-PARTICIPANT:mailto:ann@example.com';
    const bob = 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:bob@example.com';
    const participants = [{ email: 'ANN@example.com' }, { email: 'bob@example.com' }];
    const stored = ical('e1', organised([ann]));
    assert.deepEqual((await update(stored, { participants })).lines, [ann, bob]);
    assert.deepEqual((await update(stored, { participants, recurrenceRule: { frequency: 'weekly', count: 2 }, start: '2027-01-10T19:00:00', end: '2027-01-10T20:00:00' })).lines, [ann.replace('ACCEPTED', 'NEEDS-ACTION'), bob]);
    const renamed = await update(stored, { participants: [{ email: 'ann@example.com', name: 'Anna' }] });
    assert.deepEqual(renamed.lines, [ann.replace('CN=Ann', 'CN=Anna')]);
    const unnamed = await update(stored, { participants: [{ email: 'ann@example.com', name: '' }] });
    assert.deepEqual(unnamed.lines, [ann.replace(';CN=Ann', '')]);
    const invited = await update(ical('e1', organised([ann.replace(':mailto', ';SCHEDULE-AGENT=NONE:mailto')])), { participants, notify: true });
    assert.deepEqual(invited.lines, [ann, bob]);
    assert.equal(invited.result.scheduling?.unsilenced, 1);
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
      SILENT_BOB,
      'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION;SCHEDULE-AGENT=NONE:mailto:carol@example.com',
    ]);
    assert.deepEqual(params.headers, SUPPRESS);
  });

  it('a retained mailed guest is never re-marked silent under notify: false', async () => {
    const { lines, params } = await update(ical('e1', organised([MAILED_ALICE])), {
      participants: [{ email: 'alice@example.com' }, { email: 'carol@example.com' }], notify: false,
    });
    assert.deepEqual(lines, [MAILED_ALICE, 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION;SCHEDULE-AGENT=NONE:mailto:carol@example.com']);
    assert.deepEqual(params.headers, SUPPRESS);
  });

  it('explicit notify: true makes every line plain', async () => {
    const { lines } = await update(ical('e1', organised([SILENT_BOB])), {
      participants: [{ email: 'bob@example.com' }, { email: 'carol@example.com' }], notify: true,
    });
    assert.deepEqual(lines, ['ATTENDEE;CN=Bob:mailto:bob@example.com', 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:carol@example.com']);
  });

  it('counts as invited only the silent guest, not one already mailed who stays beside them', async () => {
    const { lines, result } = await update(ical('e1', organised([MAILED_ALICE, SILENT_BOB])), {
      participants: [{ email: 'alice@example.com' }, { email: 'bob@example.com' }], notify: true,
    });
    assert.deepEqual(lines, [MAILED_ALICE, 'ATTENDEE;CN=Bob:mailto:bob@example.com']);
    assert.equal(result.scheduling?.unsilenced, 1);
  });

  it('adding guests to an event with none invites them by default, as create does', async () => {
    const stored = ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END]);
    const { fields } = await previewOf(stored, 'update_calendar_event', { participants: ['carol@example.com'] });
    assert.equal(fields['3_email'], 'yes by default: guests added to an event with none are invited');
    assert.equal(fields['4_added'], 'carol@example.com (invited)');
    const { lines, params, result } = await update(stored, {
      participants: [{ email: ME }, { email: 'carol@example.com' }],
    });
    assert.deepEqual(lines, [ORGANIZER_ACCEPTED, 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:carol@example.com']);
    assert.equal(params.headers, undefined);
    assert.deepEqual(result.scheduling, { notify: true, source: 'default', reason: 'create', role: 'organised' });
  });

  it('replacing the guests keeps the organizer\'s own line, once, even when the list names it', async () => {
    const self = `ATTENDEE;CN=Me;PARTSTAT=ACCEPTED:mailto:${ME}`;
    const stored = ical('e1', organised([self, MAILED_ALICE]));
    const replaced = await update(stored, { participants: [{ email: 'bob@example.com' }] });
    assert.deepEqual(replaced.lines, [self, 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:bob@example.com']);
    const named = await update(stored, { participants: [{ email: ME.toUpperCase(), name: 'X' }, { email: 'bob@example.com' }] });
    assert.deepEqual(named.lines, [self, 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:bob@example.com']);
    // With no line of its own stored, the organizer the list names is still not written as a guest.
    const bare = await update(ical('e1', organised([MAILED_ALICE])), { participants: [{ email: ME }, { email: 'bob@example.com' }] });
    assert.deepEqual(bare.lines, ['ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:bob@example.com']);
  });

  it('adding guests to an event with none with notify: false keeps them silent and writes no accepted line', async () => {
    const { lines, params, result } = await update(ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END]), {
      participants: [{ email: 'carol@example.com' }], notify: false,
    });
    assert.deepEqual(lines, ['ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION;SCHEDULE-AGENT=NONE:mailto:carol@example.com']);
    assert.deepEqual(params.headers, SUPPRESS);
    assert.deepEqual(result.scheduling, { notify: false, source: 'caller', role: 'organised', silentGuests: 1 });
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

  it('reads an organiser from the account\'s address set as organised, and any other as received', async () => {
    const alias = await remove(ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END, 'ORGANIZER:mailto:alias@example.com', MAILED_ALICE]));
    assert.deepEqual(alias.result.scheduling, { notify: true, source: 'default', reason: 'mailed-guests', role: 'organised' });
    const other = await remove(ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END, 'ORGANIZER:mailto:someone@example.com', SILENT_BOB]));
    assert.equal(other.result.scheduling?.role, 'received');
  });

  it('refuses to write when the address set cannot be read', async () => {
    for (const write of ['update', 'delete'] as const) {
      const { client, dav } = makeClient(ical('e1', organised([MAILED_ALICE])));
      dav.fetchCalendarUserAddresses.mock.mockImplementation(async () => { throw new Error('offline'); });
      const call = write === 'update' ? client.updateCalendarEvent('e1', { title: 'New' }) : client.deleteCalendarEvent('e1');
      await assert.rejects(call, new RegExp(`^Error: Cannot ${write}: this server could not read this account's calendar addresses`));
      assert.equal(dav.updateCalendarObject.mock.callCount() + dav.deleteCalendarObject.mock.callCount(), 0);
    }
  });

  it('does not ask for the address set when the event has no organizer', async () => {
    const { client, dav } = makeClient(ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END]));
    await client.deleteCalendarEvent('e1');
    assert.equal(dav.propfind.mock.callCount() + dav.fetchCalendarUserAddresses.mock.callCount(), 0);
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
    const facts = eventSchedulingFacts(vevent, IS_ME, 'UTC', NOW);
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
      describeScheduling({ notify: false, source: 'caller', role: 'organised', silentGuests: 2 }),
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
    assert.equal(describeScheduling({ notify: true, source: 'default', reason: 'create', role: 'organised' }),
      'Scheduling was left on, by default: the calendar server decides what to mail.');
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

describe('notify: how agents, organizers and the address set are read', () => {
  it('reads SCHEDULE-AGENT outside quoted values when keeping a guest', async () => {
    const kept = async (line: string) => (await update(ical('e1', organised([line])), {
      participants: [{ email: line.slice(line.lastIndexOf(':mailto:') + ':mailto:'.length) }],
    }));
    // A NONE inside a quoted CN is text, so the guest is mailed and stays plain.
    const quoted = 'ATTENDEE;CN="x;SCHEDULE-AGENT=NONE;y";PARTSTAT=ACCEPTED:mailto:alice@example.com';
    const hiddenNone = await kept(quoted);
    assert.deepEqual(hiddenNone.lines, [quoted]);
    assert.equal(hiddenNone.params.headers, undefined);
    // The same with no parameter after the quoted value.
    const last = await kept('ATTENDEE;CN="x;SCHEDULE-AGENT=NONE":mailto:alice@example.com');
    assert.deepEqual(last.lines, ['ATTENDEE;CN="x;SCHEDULE-AGENT=NONE":mailto:alice@example.com']);
    assert.equal(last.params.headers, undefined);
    // A SERVER inside a quoted CN does not hide the real NONE after it.
    const silent = await kept('ATTENDEE;CN="a;SCHEDULE-AGENT=SERVER;b";SCHEDULE-AGENT=NONE:mailto:bob@example.com');
    assert.deepEqual(silent.lines, ['ATTENDEE;CN="a;SCHEDULE-AGENT=SERVER;b";SCHEDULE-AGENT=NONE:mailto:bob@example.com']);
    assert.deepEqual(silent.params.headers, SUPPRESS);
  });

  it('keeps a guest invited by create plain on a later update, whatever their name holds', async () => {
    const name = 'Ann;SCHEDULE-AGENT=NONE;y';
    const created = await create([{ email: 'ann@example.com', name }], true);
    const { lines, params } = await update(created.params.iCalString.replace(/UID:[^\r\n]+/, 'UID:e1'), {
      participants: [{ email: 'ann@example.com', name }, { email: 'carol@example.com' }],
    });
    assert.deepEqual(lines, [ORGANIZER_ACCEPTED, 'ATTENDEE;CN="Ann;SCHEDULE-AGENT=NONE;y";RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:ann@example.com', 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:carol@example.com']);
    assert.equal(params.headers, undefined);
  });

  it('counts only the first SCHEDULE-AGENT, as Cyrus does', async () => {
    const line = 'ATTENDEE;SCHEDULE-AGENT=SERVER;SCHEDULE-AGENT=NONE:mailto:c@example.com';
    assert.equal(parseAttendee(line).silent, undefined);
    assert.equal(parseAttendee('ATTENDEE;SCHEDULE-AGENT=NONE;SCHEDULE-AGENT=SERVER:mailto:c@example.com').silent, true);
    const { params, lines } = await update(ical('e1', organised([line])), { participants: [{ email: 'c@example.com' }] });
    assert.equal(params.headers, undefined);
    assert.deepEqual(lines, [line]);
  });

  it('on an event organised from an alias, notify: true alone invites its silent guests', async () => {
    const stored = ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END, 'ORGANIZER:mailto:alias@example.com', SILENT_BOB]);
    const { lines, result } = await update(stored, { notify: true });
    assert.deepEqual(lines, ['ATTENDEE;CN=Bob:mailto:bob@example.com']);
    assert.equal(result.scheduling?.unsilenced, 1);
  });

  it('reports the role as unknown on a read whose address set cannot be fetched', async () => {
    const { client, dav } = makeClient(ical('e1', organised([MAILED_ALICE])));
    dav.fetchCalendarUserAddresses.mock.mockImplementation(async () => { throw new Error('offline'); });
    const { event, scheduling } = await client.getCalendarEventById('e1');
    assert.equal(event.title, 'Planning');
    assert.equal(scheduling.role, 'unknown');
  });

  it('counts no guest as mailed on an event with no ORGANIZER', async () => {
    const stored = ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END, MAILED_ALICE]);
    const deleted = await remove(stored);
    assert.deepEqual(deleted.params.headers, SUPPRESS_DELETE);
    assert.equal(deleted.result.scheduling, undefined);
    const facts = eventSchedulingFacts(stored, IS_ME, 'UTC', NOW);
    assert.deepEqual([facts.role, facts.mailed.length], ['none', 0]);
  });

  it('never un-silences or counts the organizer\'s own attendee line', async () => {
    const own = `ATTENDEE;SCHEDULE-AGENT=CLIENT:mailto:${ME}`;
    const { lines, result } = await update(ical('e1', organised([own, SILENT_BOB])), { notify: true });
    assert.deepEqual(lines, [own, 'ATTENDEE;CN=Bob:mailto:bob@example.com']);
    assert.equal(result.scheduling?.unsilenced, 1);
    const withParticipants = await update(ical('e1', organised([own, SILENT_BOB])), {
      participants: [{ email: ME }, { email: 'bob@example.com' }], notify: true,
    });
    assert.equal(withParticipants.result.scheduling?.unsilenced, 1);
  });

  it('defaults quiet when the organizer line is silent', async () => {
    const stored = ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END, 'ORGANIZER;SCHEDULE-AGENT=CLIENT:mailto:boss@example.com',
      'ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:me@example.com']);
    const { params, result } = await remove(stored);
    assert.deepEqual(params.headers, SUPPRESS_DELETE);
    assert.deepEqual(result.scheduling, { notify: false, source: 'default', reason: 'organizer-silent', role: 'received' });
    assert.match(describeScheduling(result.scheduling), /another client/);
  });
});

/** The approval preview of a call, through a real client on the mocked server. */
async function previewOf(stored: string, tool: string, input: Record<string, unknown>, setup?: (c: ReturnType<typeof makeClient>) => void) {
  const made = makeClient(stored);
  setup?.(made);
  const offline = () => { throw new Error('not used'); };
  const sources = { mail: offline, contacts: offline, calendar: () => made.client } as unknown as PreviewSources;
  const [item] = await approvalPreview({ tool: `mcp__fastmail__${tool}`, input: JSON.stringify({ eventId: 'e1', ...input }) }, sources);
  const out = JSON.parse(item.text).hookSpecificOutput;
  return { fields: out.updatedInput as Record<string, string>, asks: out.permissionDecision === 'ask', sources, made };
}

// Runs `fn` with the configured zone pinned, as the preview shows times on that zone's clock.
async function inZone<T>(zone: string, fn: () => Promise<T>): Promise<T> {
  setDefaultTimezone(zone);
  try {
    return await fn();
  } finally {
    setDefaultTimezone(undefined);
  }
}

describe('the hook\'s answer asks only when the write\'s own plan mails someone (#296)', () => {
  const NO_GUESTS = ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END]);
  const updateAsks = async (stored: string, input: Record<string, unknown> = { title: 'New' }) =>
    (await previewOf(stored, 'update_calendar_event', input)).asks;
  const createAsks = async (extra: Record<string, unknown>) => (await previewOf('', 'create_calendar_event', {
    calendarId: 'Personal', title: 'T', start: '2027-01-10T09:00:00Z', end: '2027-01-10T10:00:00Z', ...extra,
  })).asks;

  it('gives no decision for an update that mails nobody', async () => {
    assert.equal(await updateAsks(NO_GUESTS), false);
    assert.equal(await updateAsks(ical('e1', organised([SILENT_BOB]))), false);
    assert.equal(await updateAsks(ical('e1', organised([MAILED_ALICE], PAST_END))), false);
    assert.equal(await updateAsks(ical('e1', organised([MAILED_ALICE])), { title: 'New', notify: false }), false);
  });

  it('asks for an update that mails a guest', async () => {
    assert.equal(await updateAsks(ical('e1', organised([MAILED_ALICE]))), true);
    assert.equal(await updateAsks(NO_GUESTS, { participants: ['carol@example.com'] }), true);
    assert.equal(await updateAsks(ical('e1', organised([MAILED_ALICE])), { participants: [] }), true);
    assert.equal(await updateAsks(ical('e1', organised([SILENT_BOB])), { notify: true }), true);
  });

  // The plan lists only guests it can read, and the write leaves scheduling on for the server.
  it('asks for an update or delete of an event holding a guest line it cannot read', async () => {
    const unreadable = 'ATTENDEE;CN="x:mailto:y@example.com';
    const stored = ical('e1', organised([unreadable]));
    for (const input of [{ title: 'New', notify: true }, { title: 'New' }, { title: 'New', notify: false }]) {
      const { fields, asks } = await previewOf(stored, 'update_calendar_event', input);
      assert.equal(asks, true, JSON.stringify(input));
      assert.match(fields['4_unreadable_guests'], /^1 this server cannot read/);
    }
    const sent = await update(stored, { title: 'New', notify: true });
    assert.notDeepEqual(sent.params.headers, SUPPRESS);
    const beside = await previewOf(ical('e1', organised([unreadable, SILENT_BOB])), 'delete_calendar_event', {});
    assert.match(beside.fields['4_unreadable_guests'], /^1 this server cannot read/);
    assert.ok(!('4_unreadable_guests' in (await previewOf(ical('e1', organised([SILENT_BOB])), 'update_calendar_event', { title: 'New' })).fields));
  });

  it('asks for an update the write refuses', async () => {
    const received = ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END, 'ORGANIZER:mailto:boss@example.com', `ATTENDEE:mailto:${ME}`]);
    assert.equal(await updateAsks(received), true);
  });

  it('asks for a create only when it invites a guest', async () => {
    assert.equal(await createAsks({}), false);
    assert.equal(await createAsks({ participants: [ME] }), false);
    assert.equal(await createAsks({ participants: ['carol@example.com'], notify: false }), false);
    assert.equal(await createAsks({ participants: ['carol@example.com'] }), true);
  });

  it('still asks for a delete that mails nobody', async () => {
    assert.equal((await previewOf(NO_GUESTS, 'delete_calendar_event', {})).asks, true);
  });
});

describe('notify: the preview reads the write\'s own plan', () => {
  it('states the default, its inputs and each guest\'s fate on a delete', async () => {
    const { fields } = await inZone('Australia/Sydney', () => previewOf(ical('e1', organised([MAILED_ALICE, SILENT_BOB])), 'delete_calendar_event', {}));
    assert.equal(fields['2_when'], '2027-01-10T20:00:00 to 2027-01-10T21:00:00, has not ended');
    assert.equal(fields['3_email'], 'yes by default: a guest is one the server mails and the event has not ended');
    assert.equal(fields['4_guests'], 'Alice <alice@example.com> (cancelled), Bob <bob@example.com> (not mailed by this write)');
    assert.equal(fields['6_organizer'], 'Me <me@example.com> (you)');
  });

  it('says it cannot tell when the address set could not be read', async () => {
    const { fields } = await previewOf(ical('e1', received()), 'delete_calendar_event', {}, ({ dav }) => {
      dav.fetchCalendarUserAddresses.mock.mockImplementation(async () => { throw new Error('offline'); });
    });
    assert.equal(fields['3_email'], 'cannot tell: this account\'s calendar addresses could not be read');
    assert.equal(fields['6_organizer'], 'Boss <boss@example.com> (cannot tell whether this is you)');
  });

  it('refuses a call whose event has ended since the prompt', async () => {
    const stored = ical('e1', ['DTSTART:20261217T230000Z', 'DTEND:20261218T010000Z', `ORGANIZER:mailto:${ME}`, MAILED_ALICE]);
    const { fields, sources, made } = await previewOf(stored, 'delete_calendar_event', {});
    assert.match(fields['2_when'], /has not ended$/);
    (made.client as any).config.now = () => NOW + 2 * 60 * 60 * 1000;
    const split = splitPreview('delete_calendar_event', { eventId: 'e1', ...fields });
    await assert.rejects(assertPreviewMatches('delete_calendar_event', split.args, split.preview!, sources), /Nothing was done/);
  });

  it('on a received copy lists the organizer\'s guests as not mailed', async () => {
    const { fields } = await previewOf(ical('e1', [...received(), MAILED_ALICE, SILENT_BOB]), 'delete_calendar_event', {});
    assert.equal(fields['4_guests'], 'Alice <alice@example.com>, Bob <bob@example.com> (the organizer\'s list; not mailed by this write)');
    assert.equal(fields['3_email'], 'yes by default: a received invitation that has not ended');
    assert.equal(fields['6_organizer'], 'Boss <boss@example.com> (not you: an invitation you received)');
  });

  it('shows a kept guest of an event whose organizer line is silent as the write treats them', async () => {
    const stored = ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END, `ORGANIZER;SCHEDULE-AGENT=CLIENT:mailto:${ME}`, 'ATTENDEE:mailto:alice@example.com']);
    const { fields } = await previewOf(stored, 'update_calendar_event', { participants: ['alice@example.com'] });
    assert.equal(fields['4_kept'], 'alice@example.com (may be told of the change; the server decides)');
    const { lines, params } = await update(stored, { participants: [{ email: 'alice@example.com' }] });
    assert.deepEqual(lines, ['ATTENDEE:mailto:alice@example.com']);
    assert.equal(params.headers, undefined);
  });

  it('on the organiser\'s own copy, a silent ORGANIZER line still mails the plain guests', async () => {
    const stored = ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END, `ORGANIZER;SCHEDULE-AGENT=CLIENT:mailto:${ME}`, MAILED_ALICE]);
    const { params, result } = await remove(stored);
    assert.equal(params.headers, undefined);
    assert.deepEqual(result.scheduling, { notify: true, source: 'default', reason: 'mailed-guests', role: 'organised' });
  });

  it('counts an address with any mailed line as mailed, and keeps that line\'s agent', async () => {
    const stored = ical('e1', organised(['ATTENDEE:mailto:alice@example.com', 'ATTENDEE;SCHEDULE-AGENT=NONE:mailto:ALICE@example.com']));
    const { lines, params } = await update(stored, { participants: [{ email: 'alice@example.com' }] });
    assert.deepEqual(lines, ['ATTENDEE:mailto:alice@example.com']);
    assert.equal(params.headers, undefined);
    const facts = eventSchedulingFacts(stored, IS_ME, 'UTC', NOW);
    assert.deepEqual([facts.mailed.length, facts.silent.length], [1, 0]);
  });

  const quietAfter = async (lines: string[]) =>
    (await update(ical('e1', [...lines, `ORGANIZER:mailto:${ME}`, MAILED_ALICE]), { title: 'New' })).params.headers !== undefined;
  it('reads a DTEND before the start as the start', async () => {
    assert.equal(await quietAfter(['DTSTART:20270110T090000Z', 'DTEND:20261201T100000Z']), false);
  });
  it('reads a negative DURATION as the start', async () => {
    assert.equal(await quietAfter(['DTSTART:20270110T090000Z', 'DURATION:-P60D']), false);
  });

  it('judges a move on the new end, and says so beside the stored time', () => inZone('Australia/Sydney', async () => {
    const ended = ical('e1', organised([MAILED_ALICE], PAST_END));
    const revived = (await previewOf(ended, 'update_calendar_event', { start: '2027-02-01T09:00:00Z', end: '2027-02-01T10:00:00Z' })).fields;
    assert.equal(revived['2_when'], '2026-12-17T20:00:00 to 2026-12-17T21:00:00, the new end has not ended');
    assert.equal(revived['3_email'], 'yes by default: a guest is one the server mails and the event has not ended');
    const future = ical('e1', organised([MAILED_ALICE]));
    const past = (await previewOf(future, 'update_calendar_event', { start: '2026-12-01T09:00:00Z', end: '2026-12-01T10:00:00Z' })).fields;
    assert.equal(past['2_when'], '2027-01-10T20:00:00 to 2027-01-10T21:00:00, the new end has ended');
    assert.equal(past['3_email'], 'no by default: the event has ended');
    assert.match((await previewOf(future, 'update_calendar_event', { title: 'New' })).fields['2_when'], /, has not ended$/);
  }));

  it('participants: [] keeps the organizer and its own line, and cancels a mailed guest by default (#283)', async () => {
    // An alias's own line is kept too.
    const self = `ATTENDEE;CN=Me;PARTSTAT=ACCEPTED:MAILTO:${ME.toUpperCase()}`;
    const stored = ical('e1', organised([self, 'ATTENDEE;PARTSTAT=ACCEPTED:mailto:alias@example.com', MAILED_ALICE]));
    const { fields } = await previewOf(stored, 'update_calendar_event', { participants: [] });
    assert.equal(fields['3_email'], 'yes by default: a guest is one the server mails and the event has not ended');
    assert.equal(fields['4_removed'], 'Alice <alice@example.com> (cancelled)');
    const { params, result, lines } = await update(stored, { participants: [] });
    assert.match(params.calendarObject.data!, new RegExp(`\\r\\nORGANIZER;CN=Me:mailto:${ME}\\r\\n`));
    assert.deepEqual(lines, [self, 'ATTENDEE;PARTSTAT=ACCEPTED:mailto:alias@example.com']);
    assert.equal(params.headers, undefined);
    assert.deepEqual(result.scheduling, { notify: true, source: 'default', reason: 'mailed-guests', role: 'organised' });
    assert.match(describeUpdateCalendarEventResult(result), /Scheduling was left on, by default, because the event has a guest the server mails and has not ended/);
  });

  it('participants: [] leaves an email reminder to the organizer inside its alarm, once', async () => {
    const reminder = `ATTENDEE:mailto:${ME}`;
    const stored = ical('e1', organised([MAILED_ALICE,
      'BEGIN:VALARM', 'ACTION:EMAIL', 'TRIGGER:-PT15M', 'SUMMARY:R', 'DESCRIPTION:R', reminder, 'END:VALARM']));
    const { params, lines } = await update(stored, { participants: [] });
    assert.deepEqual(lines, [reminder]);
    assert.match(params.calendarObject.data!, new RegExp(`BEGIN:VALARM(?:\\r\\n[^\\r\\n]*)*\\r\\n${reminder}\\r\\nEND:VALARM`));
  });

  it('participants: [] with no organizer line among the attendees keeps the organizer alone', async () => {
    const stored = ical('e1', organised([MAILED_ALICE]));
    const { params, lines } = await update(stored, { participants: [] });
    assert.match(params.calendarObject.data!, new RegExp(`\\r\\nORGANIZER;CN=Me:mailto:${ME}\\r\\n`));
    assert.deepEqual(lines, []);
    assert.equal(params.headers, undefined);
  });

  it('participants: [] with notify: false keeps the organizer and suppresses the request', async () => {
    const stored = ical('e1', organised([MAILED_ALICE]));
    const { fields } = await previewOf(stored, 'update_calendar_event', { participants: [], notify: false });
    assert.equal(fields['3_email'], 'no: notify is false');
    assert.equal(fields['4_removed'], 'Alice <alice@example.com> (not mailed by this write)');
    const { params, result, lines } = await update(stored, { participants: [], notify: false });
    assert.match(params.calendarObject.data!, new RegExp(`\\r\\nORGANIZER;CN=Me:mailto:${ME}\\r\\n`));
    assert.deepEqual(lines, []);
    assert.deepEqual(params.headers, SUPPRESS);
    assert.deepEqual(result.scheduling, { notify: false, source: 'caller', role: 'organised' });
  });

  it('participants: [] defaults off when every removed guest is silent', async () => {
    const { params, result } = await update(ical('e1', organised([SILENT_BOB])), { participants: [] });
    assert.deepEqual(params.headers, SUPPRESS);
    assert.deepEqual(result.scheduling, { notify: false, source: 'default', reason: 'no-mailed-guests', role: 'organised' });
  });
});

// Every guest the preview names, by address, with the fate it gives them.
function previewFates(fields: Record<string, string>): Map<string, string> {
  const fates = new Map<string, string>();
  for (const key of ['4_added', '4_kept', '4_removed', '4_guests']) {
    const value = fields[key];
    if (!value) continue;
    const organizers = / \(the organizer's list; not mailed by this write\)$/.exec(value);
    const body = organizers ? value.slice(0, organizers.index) : value;
    for (const entry of body.split(', ')) {
      const m = /^(?:.*<)?([^<>\s(]+@[^>\s(]+)>?(?: \((.+)\))?$/.exec(entry);
      assert.ok(m, `unreadable preview entry ${entry}`);
      fates.set(m[1].toLowerCase(), organizers ? 'not mailed by this write' : m[2]);
    }
  }
  return fates;
}

describe('notify: the preview and the write agree for every guest', () => {
  const ROLES: Record<string, string[]> = {
    organised: [`ORGANIZER:mailto:${ME}`],
    'alias-organised': ['ORGANIZER:mailto:alias@example.com'],
    received: ['ORGANIZER:mailto:boss@example.com'],
    none: [],
    'organizer-silent-received': ['ORGANIZER;SCHEDULE-AGENT=CLIENT:mailto:boss@example.com'],
  };
  const STORED_GUESTS = [
    'ATTENDEE:mailto:alice@example.com',
    'ATTENDEE;SCHEDULE-AGENT=NONE:mailto:bob@example.com',
    'ATTENDEE;SCHEDULE-AGENT=SERVER:mailto:carol@example.com',
    'ATTENDEE;SCHEDULE-AGENT=NONE:mailto:dan@example.com',
    'ATTENDEE:mailto:DAN@example.com',
    `ATTENDEE:mailto:${ME}`,
  ];
  const ALL = ['alice@example.com', 'bob@example.com', 'carol@example.com', 'dan@example.com', ME];
  const OPS: Record<string, string[] | undefined> = {
    none: undefined,
    kept: ALL,
    added: [...ALL, 'erin@example.com'],
    removed: ['alice@example.com', ME],
    self: ALL.filter(a => a !== ME),
    cleared: [],
  };
  const NOTIFY: Array<boolean | undefined> = [undefined, true, false];
  // The stored times, and the move an update makes (none on a delete).
  const FUTURE = ['DTSTART:20270110T090000Z', FUTURE_END];
  const PAST = ['DTSTART:20261217T090000Z', PAST_END];
  const TIMES: Record<string, { stored: string[]; move?: { start: string; end: string } }> = {
    future: { stored: FUTURE },
    ended: { stored: PAST },
    'moved into the past': { stored: FUTURE, move: { start: '2026-12-01T09:00:00Z', end: '2026-12-01T10:00:00Z' } },
    'moved into the future': { stored: PAST, move: { start: '2027-02-01T09:00:00Z', end: '2027-02-01T10:00:00Z' } },
  };
  const SELF = new Set([ME, 'alias@example.com', 'boss@example.com']);

  const lineOf = (lines: string[], address: string) => {
    const mine = lines.filter(l => l.toLowerCase().endsWith(`:mailto:${address}`));
    return mine.length === 0 ? undefined : mine.some(l => !parseAttendee(l).silent) ? 'plain' : 'silent';
  };

  let cases = 0;
  const seen = new Set<string>();
  for (const [time, { stored: when, move }] of Object.entries(TIMES)) for (const [role, organizer] of Object.entries(ROLES)) {
    for (const notify of NOTIFY) {
      for (const [op, participants] of [...Object.entries(OPS), ...(move ? [] : [['delete', undefined] as const])]) {
        it(`${time}, ${role}, notify ${notify}, ${op}`, async () => {
          const stored = ical('e1', [...when, ...organizer, ...STORED_GUESTS]);
          const before = attendeeLines(stored);
          const input: Record<string, unknown> = { ...(notify === undefined ? {} : { notify }) };
          // Someone else's invitation, and an event with guests and no ORGANIZER, are refused (#278).
          if (op !== 'delete' && (role.endsWith('received') || role === 'none')) {
            const { client, dav } = makeClient(stored);
            const fields = { title: 'New', ...move, notify, participants: participants?.map(email => ({ email })) };
            await assert.rejects(client.updateCalendarEvent('e1', fields), UpdateNotOrganisedError);
            assert.equal(dav.updateCalendarObject.mock.callCount(), 0);
            Object.assign(input, { title: 'New' }, move, participants ? { participants } : {});
            assert.ok((await previewOf(stored, 'update_calendar_event', input)).fields['3_refused']);
            return;
          }
          let after: string[];
          let headers: Record<string, string> | undefined;
          let organizerAfter: string | undefined;
          if (op === 'delete') {
            const { params } = await remove(stored, notify);
            after = [];
            headers = params.headers as Record<string, string> | undefined;
          } else {
            Object.assign(input, { title: 'New' }, move, participants ? { participants } : {});
            const { params, lines } = await update(stored, { title: 'New', ...move, notify, participants: participants?.map(email => ({ email })) });
            after = lines;
            headers = params.headers as Record<string, string> | undefined;
            organizerAfter = /\r\nORGANIZER[^\r\n]*:mailto:([^\r\n]+)/.exec(params.calendarObject.data!)?.[1];
          }
          const tool = op === 'delete' ? 'delete_calendar_event' : 'update_calendar_event';
          const fields = (await previewOf(stored, tool, input)).fields;
          const fates = previewFates(fields);
          // The yes or no the preview gives is the header the write sends.
          if (/^yes/.test(fields['3_email'] ?? '')) assert.equal(headers, undefined, fields['3_email']);
          if (/^no[: ]/.test(fields['3_email'] ?? '')) assert.notEqual(headers, undefined, fields['3_email']);
          const organiserIsMe = (op === 'delete' ? organizer.join('') : `ORGANIZER:mailto:${organizerAfter ?? ''}`).match(/:mailto:(me|alias)@/);
          const scheduled = !!organiserIsMe && !headers;
          const storedOrganised = /:mailto:(me|alias)@/.test(organizer.join(''));
          // With no ORGANIZER before or after, nothing marks this account's own line as its own.
          const self = organizer.length || organizerAfter ? SELF : new Set<string>();
          const guests = new Set([...before, ...after].map(l => l.slice(l.lastIndexOf(':mailto:') + 8).toLowerCase()).filter(a => !self.has(a)));
          assert.deepEqual([...fates.keys()].sort(), [...guests].sort(), 'the preview names every guest once');
          for (const guest of guests) {
            const was = lineOf(before, guest);
            const now = lineOf(after, guest);
            const invited = storedOrganised && was === 'plain';
            const fate = fates.get(guest);
            seen.add(fate!);
            const why = `${guest}: preview "${fate}", stored ${was}, written ${now}, headers ${JSON.stringify(headers)}`;
            if (fate === 'invited') assert.ok(scheduled && now === 'plain' && !invited, why);
            else if (fate === 'may be told of the change; the server decides') assert.ok(scheduled && now === 'plain' && invited, why);
            else if (fate === 'cancelled') assert.ok(scheduled && now !== 'plain' && invited, why);
            else if (fate === 'silent') assert.ok(now === 'silent' && !invited, why);
            else {
              assert.equal(fate, 'not mailed by this write', why);
              assert.ok(!scheduled || (now === undefined && !invited) || (now === 'silent' && !invited), why);
            }
          }
        });
        cases++;
      }
    }
  }
  it('covers the whole grid, and every fate', () => {
    assert.equal(cases, 390);
    assert.deepEqual([...seen].sort(), ['cancelled', 'invited', 'may be told of the change; the server decides', 'not mailed by this write', 'silent']);
  });
});

// What each fact and message turns on, one input at a time, where nothing above varies it.
describe('notify: the end an event is judged on', () => {
  const facts = (lines: string[], zone = 'UTC', now = NOW) => {
    const { isSelf: _s, ...rest } = eventSchedulingFacts(ical('e1', lines), IS_ME, zone, now);
    return rest;
  };
  const UNKNOWN = { role: 'none', mailed: [], silent: [], ended: false };

  it('reads a DURATION with spaces around it', () => {
    assert.equal(facts(['DTSTART:20261217T090000Z', 'DURATION: PT1H ']).endMs, Date.UTC(2026, 11, 17, 10));
  });

  it('adds an hours DURATION exactly to a zoned start, and on the clock to a floating one', () => {
    // Sydney's clocks went forward an hour at 02:00 on 2026-10-04, inside these 24 hours.
    assert.equal(facts(['DTSTART;TZID=Australia/Sydney:20261003T120000', 'DURATION:PT24H'], 'Australia/Sydney').endMs, Date.UTC(2026, 9, 4, 2));
    assert.equal(facts(['DTSTART:20261003T120000', 'DURATION:PT24H'], 'Australia/Sydney').endMs, Date.UTC(2026, 9, 4, 1));
  });

  it('reads an end with no start, or with a start it cannot read', () => {
    assert.equal(facts(['DTEND:20261201T100000Z']).endMs, Date.UTC(2026, 11, 1, 10));
    assert.equal(facts(['DTSTART:garbage', 'DTEND:20261201T100000Z']).endMs, Date.UTC(2026, 11, 1, 10));
  });

  it('counts an event with no end it can read as not ended, with no instant', () => {
    assert.deepEqual(facts([]), UNKNOWN);
    assert.deepEqual(facts(['DTSTART:20261201T090000Z', 'DTEND:garbage']), UNKNOWN);
    assert.deepEqual(facts(['DTSTART;TZID=Bogus/Zone:20261201T090000', 'DURATION:garbage']), UNKNOWN);
  });

  it('reads a backwards end in a zone it cannot resolve as the start', () => {
    assert.equal(facts(['DTSTART;TZID=Bogus/Zone:20270110T090000', 'DTEND;TZID=Bogus/Zone:20261201T100000']).ended, false);
  });

  it('counts an end at exactly now, or exactly the widest offset behind it, as not ended', () => {
    assert.equal(facts(['DTSTART:20261217T230000Z', 'DTEND:20261218T000000Z']).ended, false);
    const wall = ['DTSTART;TZID=Bogus/Zone:20261217T090000', 'DTEND;TZID=Bogus/Zone:20261217T100000'];
    assert.equal(facts(wall, 'UTC', Date.UTC(2026, 11, 18, 0)).ended, false);
    assert.equal(facts(wall, 'UTC', Date.UTC(2026, 11, 18, 0) + 1).ended, true);
  });
});

describe('notify: how attendee and organizer lines are read', () => {
  it('reads SCHEDULE-AGENT as silencing only on an ATTENDEE line', () => {
    assert.equal(parseAttendee('ORGANIZER;CN=ATTENDEE;SCHEDULE-AGENT=NONE:mailto:x@example.com').silent, undefined);
  });

  it('treats an organizer line whose agent is SERVER as scheduling', async () => {
    const stored = ical('e1', [...received(), 'ATTENDEE:mailto:alice@example.com'].map(l => l.replace('ORGANIZER;CN=Boss', 'ORGANIZER;CN=Boss;SCHEDULE-AGENT=SERVER')));
    const { params, result } = await remove(stored);
    assert.equal(params.headers, undefined);
    assert.deepEqual(result.scheduling, { notify: true, source: 'default', reason: 'received', role: 'received' });
  });

  it('leaves the organizer of a received invitation out of its guests', () => {
    const stored = ical('e1', [...received(), 'ATTENDEE:mailto:boss@example.com', MAILED_ALICE]);
    assert.deepEqual(eventSchedulingFacts(stored, IS_ME, 'UTC', NOW).mailed.map(p => p.email), ['alice@example.com']);
  });

  it('skips an attendee line with no readable value', () => {
    const stored = ical('e1', organised(['ATTENDEE;SCHEDULE-AGENT=NONE;CN="x:mailto:y@example.com', MAILED_ALICE]));
    const facts = eventSchedulingFacts(stored, IS_ME, 'UTC', NOW);
    assert.deepEqual([facts.mailed.map(p => p.email), facts.silent], [['alice@example.com'], []]);
  });

  it('keeps the first of several lines for one address unless a later one is mailed', async () => {
    const plain = ical('e1', organised(['ATTENDEE;CN=First:mailto:alice@example.com', 'ATTENDEE;CN=Second;SCHEDULE-AGENT=SERVER:mailto:alice@example.com']));
    assert.deepEqual((await update(plain, { participants: [{ email: 'alice@example.com' }] })).lines, ['ATTENDEE;CN=First:mailto:alice@example.com']);
    const silent = ical('e1', organised(['ATTENDEE;SCHEDULE-AGENT=NONE:mailto:alice@example.com', 'ATTENDEE;SCHEDULE-AGENT=CLIENT:mailto:alice@example.com']));
    assert.deepEqual((await update(silent, { participants: [{ email: 'alice@example.com' }] })).lines, ['ATTENDEE;SCHEDULE-AGENT=NONE:mailto:alice@example.com']);
  });

  it('notify: true leaves an attendee line with no readable value alone, and does not count it', async () => {
    const odd = 'ATTENDEE;SCHEDULE-AGENT=NONE;CN="x:mailto:y@example.com';
    const { lines, result } = await update(ical('e1', organised([odd, SILENT_BOB])), { notify: true });
    assert.deepEqual(lines, [odd, 'ATTENDEE;CN=Bob:mailto:bob@example.com']);
    assert.equal(result.scheduling?.unsilenced, 1);
  });
});

describe('notify: what a write decides and says', () => {
  it('defaults off for an event whose role is unknown or none, whatever its guests', () => {
    assert.equal(defaultNotify({ role: 'unknown', mailed: 1, ended: false }), false);
    assert.equal(defaultNotify({ role: 'none', mailed: 1, ended: false }), false);
  });

  it('takes an explicit true on an event with no organizer', async () => {
    const { params, result } = await update(ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END]), { title: 'New', notify: true });
    assert.equal(params.headers, undefined);
    assert.equal(result.scheduling, undefined);
  });

  it('words each part of the scheduling sentence', () => {
    const base = { notify: true, source: 'default', reason: 'mailed-guests', role: 'organised' } as const;
    assert.equal(describeScheduling(base),
      'Scheduling was left on, by default, because the event has a guest the server mails and has not ended: the calendar server decides what to mail.');
    assert.match(describeScheduling({ ...base, notify: false, silentGuests: 1 }), / 1 guest was written silent, /);
    assert.match(describeScheduling({ ...base, unsilenced: 2 }), / 2 silent guests had the silent mark removed/);
  });

  it('joins the written times and the scheduling sentence with a space', async () => {
    const { result } = await update(ical('e1', organised([MAILED_ALICE])), { start: '2027-01-10T08:00:00Z' });
    assert.match(describeUpdateCalendarEventResult(result), /"\)\. Scheduling was left on/);
  });

  it('creates an event with an empty participant list as one with none', async () => {
    const { params, result } = await create([]);
    assert.equal(params.headers, undefined);
    assert.equal(result.scheduling, undefined);
  });

  it('reports an explicit false on a create as the caller\'s, with its silent guests', async () => {
    const { result } = await create([{ email: 'alice@example.com' }], false);
    assert.deepEqual(result.scheduling, { notify: false, source: 'caller', role: 'organised', silentGuests: 1 });
  });

  it('accepts notify beside any other field, and refuses it alone unless it invites someone', async () => {
    const stored = ical('e1', organised([MAILED_ALICE]));
    for (const field of [
      { description: 'd' }, { start: '2027-01-10T08:00:00Z' }, { end: '2027-01-10T11:00:00Z' }, { location: 'l' },
      { clearFields: ['location'] }, { timeZone: 'UTC' }, { transparency: 'free' },
    ]) {
      // timeZone alone is refused for its own reason, never as a notify-only call.
      const err = await update(stored, { ...field, notify: false }).then(() => undefined, (e: Error) => e);
      assert.doesNotMatch(String(err?.message), /notify on its own/, JSON.stringify(field));
    }
    await assert.rejects(update(stored, { clearFields: [], notify: false }), /notify on its own changes nothing/);
    await assert.doesNotReject(update(stored, {}));
    await assert.rejects(update(ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END]), { notify: true }),
      /: notify on its own changes nothing on this event: .* Only notify: true on an event you organise that has a silent guest is a change by itself: it invites them\.$/);
  });

  it('participants: [] reports nothing on an event that had no organizer', async () => {
    const none = await update(ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END]), { participants: [] });
    assert.equal(none.result.scheduling, undefined);
  });

  it('counts only the guests notify: true un-silences, not this account\'s own line', async () => {
    const stored = ical('e1', organised([SILENT_BOB, 'ATTENDEE;SCHEDULE-AGENT=NONE:mailto:dan@example.com', `ATTENDEE;SCHEDULE-AGENT=NONE:mailto:${ME}`]));
    const { result } = await update(stored, {
      participants: [{ email: 'bob@example.com' }, { email: 'dan@example.com' }, { email: ME }], notify: true,
    });
    assert.equal(result.scheduling?.unsilenced, 2);
  });

  it('plans participants: [] as leaving the event organised', async () => {
    const { client } = makeClient(ical('e1', organised([MAILED_ALICE])));
    assert.equal((await client.planCalendarUpdate('e1', { participants: [] })).role, 'organised');
  });

  it('names what it could not tell when the address set cannot be read or holds no mail address', async () => {
    const unreadable = makeClient(ical('e1', organised([MAILED_ALICE])));
    unreadable.dav.fetchCalendarUserAddresses.mock.mockImplementation(async () => { throw new Error('offline'); });
    await assert.rejects(unreadable.client.updateCalendarEvent('e1', { title: 'New' }),
      /^Error: Cannot update: .* so it cannot tell how the server schedules this event\. Nothing was changed/);
    await assert.rejects(unreadable.client.deleteCalendarEvent('e1'),
      /^Error: Cannot delete: .* so it cannot tell whether you organise this event\. Nothing was changed/);
    const noMail = makeClient(ical('e1', organised([MAILED_ALICE])), ['/principals/me/']);
    await assert.rejects(noMail.client.updateCalendarEvent('e1', { title: 'New' }), /holds no mail address, so it cannot tell how the server schedules this event\./);
    await assert.rejects(noMail.client.deleteCalendarEvent('e1'), /no organizer line can be yours/);
    const answer = makeClient(ical('e1', received()), ['/principals/me/']);
    await assert.rejects(answer.client.respondToCalendarEvent('e1', 'accepted'), /no attendee line can be yours/);
  });
});

describe('notify: the preview of a delete and of an unreadable end', () => {
  it('says when an end cannot be placed', async () => {
    const bogus = ['DTSTART;TZID=Bogus/Zone:20270110T090000', 'DTEND;TZID=Bogus/Zone:20270110T100000', `ORGANIZER:mailto:${ME}`, MAILED_ALICE];
    assert.match((await previewOf(ical('e1', bogus), 'delete_calendar_event', {})).fields['2_when'], /, end unreadable, so counted as not ended$/);
    assert.match((await previewOf(ical('e1', bogus), 'update_calendar_event', { title: 'New' })).fields['2_when'], /, end unreadable, so counted as not ended$/);
  });
});

describe('update_calendar_event on an event this account does not organise (#278)', () => {
  const SOMEONE_ELSE = '"Planning" is organised by someone else, so only its transparency and reminders can be changed, in a call that passes nothing else. '
    + 'Answer it with respond_to_calendar_event or remove it with delete_calendar_event.';
  const UNREADABLE = '"Planning": its organizer cannot be read, so it cannot be edited. Remove it with delete_calendar_event.';
  const NO_ORGANIZER = '"Planning" has guests but no organizer, so it cannot be edited. Remove it with delete_calendar_event.';
  const LOGIN_NOT_LISTED = 'Guests cannot be added: the CalDAV login is not one of this account\'s calendar addresses, so it cannot be the organizer.';
  const EVERY_FIELD: Array<Parameters<CalDAVCalendarClient['updateCalendarEvent']>[1]> = [
    { title: 'New' }, { description: 'D' }, { location: 'L' }, { start: '2027-01-10T08:00:00Z' },
    { end: '2027-01-10T11:00:00Z' }, { clearFields: ['location'] }, { transparency: 'free' },
    { participants: [{ email: 'alice@example.com' }] }, { participants: [] },
    { notify: true }, { notify: false }, { reminders: [{ amount: 5, unit: 'minutes' }] }, { clearFields: ['transparency'] },
  ];
  /** What an invitation someone else organises refuses: every field but its own free/busy and reminders (#287). */
  const mixed: typeof EVERY_FIELD = [
    { transparency: 'free', title: 'New' }, { transparency: 'free', notify: false }, { reminders: [{ amount: 5, unit: 'minutes' }], notify: true },
    { reminders: [], replaceReminders: true, location: 'L' }, { clearFields: ['transparency', 'location'] }, { transparency: 'free', timeZone: 'UTC' },
    // Nothing of its own to change is not an own-copy edit.
    {}, { clearFields: [] },
  ];
  const NOT_OWN_COPY = [
    ...EVERY_FIELD.filter(f => f.transparency === undefined && f.reminders === undefined && !f.clearFields?.includes('transparency')),
    ...mixed,
  ];
  const NO_GUESTS = [startFor(FUTURE_END), FUTURE_END];

  async function refused(stored: string, fields: Parameters<CalDAVCalendarClient['updateCalendarEvent']>[1], message: string, addresses = ADDRESSES) {
    const { client, dav } = makeClient(stored, addresses);
    const exactly = (e: Error) => {
      assert.equal(e.message, message, JSON.stringify(fields));
      return true;
    };
    await assert.rejects(client.updateCalendarEvent('e1', fields), exactly);
    await assert.rejects(client.planCalendarUpdate('e1', fields), exactly);
    assert.equal(dav.updateCalendarObject.mock.callCount(), 0, JSON.stringify(fields));
  }

  it('refuses every field of an invitation someone else organises but its own free/busy and reminders, notify alone included', async () => {
    for (const fields of NOT_OWN_COPY) {
      await refused(ical('e1', [...received(), MAILED_ALICE]), fields, SOMEONE_ELSE);
    }
  });

  describe('free/busy and reminders on an invitation someone else organises (#287)', () => {
    const stored = ical('e1', [...received(), MAILED_ALICE, 'SEQUENCE:3', 'LAST-MODIFIED:20261202T000000Z']);
    // Everything stored but the lines the two own-copy fields write.
    const rest = (data: string) => data.replace(/BEGIN:VALARM\r\n[\s\S]*?END:VALARM\r\n/g, '').split('\r\n').filter(l => !l.startsWith('TRANSP'));

    it('writes each with scheduling off, reports no scheduling, and leaves every other line, the stamps included', async () => {
      const cases: Array<[Parameters<CalDAVCalendarClient['updateCalendarEvent']>[1], RegExp]> = [
        [{ transparency: 'free' }, /\r\nTRANSP:TRANSPARENT\r\n/],
        [{ transparency: 'busy' }, /\r\nTRANSP:OPAQUE\r\n/],
        [{ reminders: [{ amount: 1, unit: 'hours' }] }, /\r\nBEGIN:VALARM\r\nUID:[0-9a-f-]{36}\r\nTRIGGER;RELATED=START:-PT1H\r\nACTION:DISPLAY\r\nDESCRIPTION:Reminder\r\nEND:VALARM\r\n/],
        [{ transparency: 'free', reminders: [{ amount: 1, unit: 'hours' }] }, /\r\nTRANSP:TRANSPARENT\r\n[\s\S]*BEGIN:VALARM/],
        [{ reminders: [{ amount: 1, unit: 'days', action: 'email' }] }, /\r\nTRIGGER;RELATED=START:-P1D\r\nACTION:EMAIL\r\nATTENDEE:mailto:me@example\.com\r\nEND:VALARM\r\n/],
      ];
      for (const [fields, written] of cases) {
        const { result, params } = await update(stored, fields);
        assert.match(params.calendarObject.data!, written, JSON.stringify(fields));
        assert.deepEqual(rest(params.calendarObject.data!), rest(stored), JSON.stringify(fields));
        assert.deepEqual(params.headers, SUPPRESS, JSON.stringify(fields));
        assert.deepEqual(result.scheduling, { notify: false, source: 'default', reason: 'own-copy', role: 'received' }, JSON.stringify(fields));
      }
    });

    it('removes a reminder with replaceReminders, and clears a stored transparency', async () => {
      const withBoth = ical('e1', [...received(), MAILED_ALICE, 'TRANSP:TRANSPARENT',
        'BEGIN:VALARM', 'UID:00000000-0000-4000-8000-000000000000', 'TRIGGER;RELATED=START:-PT1H', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM']);
      const removed = await update(withBoth, { reminders: [], replaceReminders: true });
      assert.doesNotMatch(removed.params.calendarObject.data!, /VALARM/);
      assert.equal(removed.result.reminders?.removed.length, 1);
      assert.deepEqual(removed.params.headers, SUPPRESS);
      const cleared = await update(withBoth, { clearFields: ['transparency'] });
      assert.doesNotMatch(cleared.params.calendarObject.data!, /TRANSP/);
      assert.match(cleared.params.calendarObject.data!, /\r\nDTSTAMP:20261201T000000Z\r\n/);
    });

    it('gives a copy with no LAST-MODIFIED one equal to its DTSTAMP, as the web app does', async () => {
      const { params } = await update(ical('e1', [...received(), MAILED_ALICE]), { transparency: 'free' });
      const stamps = params.calendarObject.data!.split('\r\n').filter((l: string) => /^(DTSTAMP|LAST-MODIFIED)/.test(l));
      assert.deepEqual(stamps.sort(), ['DTSTAMP:20261201T000000Z', 'LAST-MODIFIED:20261201T000000Z']);
    });

    it('still stamps an event this account organises', async () => {
      const { params } = await update(ical('e1', [...organised([MAILED_ALICE]), 'LAST-MODIFIED:20261202T000000Z']), { transparency: 'free' });
      const stamps = params.calendarObject.data!.split('\r\n').filter((l: string) => /^(DTSTAMP|LAST-MODIFIED)/.test(l));
      assert.equal(stamps.length, 2);
      assert.match(stamps[0], /^DTSTAMP:\d{8}T\d{6}Z$/);
      assert.equal(stamps[1], stamps[0].replace('DTSTAMP', 'LAST-MODIFIED'));
      assert.notEqual(stamps[0], 'DTSTAMP:20261201T000000Z');
    });

    it('is not refused in the approval preview, which says no mail goes', async () => {
      const { fields } = await previewOf(stored, 'update_calendar_event', { transparency: 'free' });
      assert.ok(!('3_refused' in fields));
      assert.equal(fields['3_email'], 'no by default: this changes only your copy of an invitation you received');
      assert.equal(describeScheduling({ notify: false, source: 'default', reason: 'own-copy', role: 'received' }),
        'Scheduling was suppressed, as always for a change to your own copy of an invitation you received (Scheduling-Enabled: F): the calendar server was asked to mail no one about this write.');
    });
  });

  it('refuses it whichever ORGANIZER parameters or case the line carries', async () => {
    const stored = ical('e1', [...NO_GUESTS, 'ORGANIZER;SCHEDULE-AGENT=CLIENT:MAILTO:Boss@Example.com', 'ATTENDEE:mailto:me@example.com']);
    await refused(stored, { title: 'New' }, SOMEONE_ELSE);
  });

  it('treats an event organised under the login, when the address set lacks it, as someone else\'s', async () => {
    for (const fields of NOT_OWN_COPY) await refused(ical('e1', [...loginReceived(), MAILED_ALICE]), fields, SOMEONE_ELSE, LOGIN_MISSING);
    const { client, dav } = makeClient(ical('e1', [...loginReceived(), MAILED_ALICE]), LOGIN_MISSING);
    const result = await client.updateCalendarEvent('e1', { transparency: 'free' });
    assert.deepEqual(result.scheduling, { notify: false, source: 'default', reason: 'own-copy', role: 'received' });
    assert.match(callArguments(dav.updateCalendarObject)[0].calendarObject.data!, /\r\nTRANSP:TRANSPARENT\r\n/);
  });

  it('refuses every field of an event whose ORGANIZER names no mail address', async () => {
    for (const organizer of ['ORGANIZER:urn:uuid:00000000-0000-0000-0000-000000000000', 'ORGANIZER:', 'ORGANIZER:mailto:']) {
      for (const fields of EVERY_FIELD) await refused(ical('e1', [...NO_GUESTS, organizer, MAILED_ALICE]), fields, UNREADABLE);
    }
  });

  it('refuses every field of an event with guests and no ORGANIZER', async () => {
    for (const fields of EVERY_FIELD) await refused(ical('e1', [...NO_GUESTS, MAILED_ALICE]), fields, NO_ORGANIZER);
  });

  it('sees an ORGANIZER whose name is split across a line fold', async () => {
    const stored = ical('e1', [...NO_GUESTS, 'ORGAN', ' IZER;CN=Boss:mailto:boss@example.com', 'ATTENDEE:mailto:me@example.com']);
    await refused(stored, { title: 'New' }, SOMEONE_ELSE);
    assert.equal(eventSchedulingFacts(stored, IS_ME, 'UTC', NOW).role, 'received');
  });

  it('sees an ATTENDEE whose name is split across a line fold', async () => {
    const stored = ical('e1', [...NO_GUESTS, 'ATTEN', ' DEE;CN=Alice:mailto:alice@example.com']);
    await refused(stored, { title: 'New' }, NO_ORGANIZER);
    await refused(stored, { participants: [{ email: 'bob@example.com' }] }, NO_ORGANIZER);
  });

  it('still updates an event with neither an organizer nor a guest, and one this account organises', async () => {
    const plain = await update(ical('e1', NO_GUESTS), { title: 'New' });
    assert.match(plain.params.calendarObject.data!, /\r\nSUMMARY:New\r\n/);
    const own = await update(ical('e1', organised([MAILED_ALICE])), { title: 'New' });
    assert.match(own.params.calendarObject.data!, /\r\nSUMMARY:New\r\n/);
  });

  it('keeps the organizer of an event organised from an alias when it changes the guests', async () => {
    const { params } = await update(ical('e1', [...NO_GUESTS, 'ORGANIZER;CN=Me:mailto:alias@example.com', MAILED_ALICE]),
      { participants: [{ email: 'alice@example.com' }, { email: 'bob@example.com' }] });
    assert.match(params.calendarObject.data!, /\r\nORGANIZER;CN=Me:mailto:alias@example\.com\r\n/);
    assert.doesNotMatch(params.calendarObject.data!, /ORGANIZER[^\r\n]*:mailto:me@example\.com/);
  });

  it('does not count an attendee inside an alarm as a guest, so adding guests makes this account the organiser', async () => {
    const stored = ical('e1', [...NO_GUESTS,
      'BEGIN:VALARM', 'ACTION:EMAIL', 'TRIGGER:-PT15M', 'SUMMARY:R', 'DESCRIPTION:R', 'ATTENDEE:mailto:alarm@example.com', 'END:VALARM']);
    const { params, lines } = await update(stored, { participants: [{ email: 'bob@example.com' }] });
    assert.deepEqual(lines.filter(l => !l.includes('alarm@')), [ORGANIZER_ACCEPTED, 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:bob@example.com']);
    assert.match(params.calendarObject.data!, /\r\nORGANIZER[^\r\n]*:mailto:me@example\.com\r\n/);
  });

  it('reads the organizer line a create writes as this account\'s on a later update', async () => {
    const { params } = await create([{ email: 'alice@example.com' }]);
    const written = params.iCalString.replace(/\r\nUID:[^\r\n]*/, '\r\nUID:e1');
    assert.equal(eventSchedulingFacts(written, IS_ME, 'UTC', NOW).role, 'organised');
    const { params: updated } = await update(written, { title: 'New' });
    assert.match(updated.calendarObject.data!, /\r\nSUMMARY:New\r\n/);
  });

  it('refuses a create with guests when the login is not among the calendar addresses', async () => {
    const { client, dav } = makeClient(undefined, LOGIN_MISSING);
    const event = { calendarId: 'Personal', title: 'T', start: '2027-01-10T09:00:00Z', end: '2027-01-10T10:00:00Z' };
    await assert.rejects(client.createCalendarEvent({ ...event, participants: [{ email: 'alice@example.com' }] }), (e: Error) => {
      assert.equal(e.message, LOGIN_NOT_LISTED);
      return true;
    });
    assert.equal(dav.createCalendarObject.mock.callCount(), 0);
    // A create with no guests writes no organizer, so it reads no addresses.
    await client.createCalendarEvent(event);
    assert.equal(dav.createCalendarObject.mock.callCount(), 1);
    assert.equal(dav.fetchCalendarUserAddresses.mock.callCount(), 1);
  });

  it('refuses a create with guests when the address set cannot be read or holds no mail address', async () => {
    const event = {
      calendarId: 'Personal', title: 'T', start: '2027-01-10T09:00:00Z', end: '2027-01-10T10:00:00Z', participants: [{ email: 'alice@example.com' }],
    };
    const unreadable = makeClient();
    unreadable.dav.fetchCalendarUserAddresses.mock.mockImplementation(async () => { throw new Error('offline'); });
    await assert.rejects(unreadable.client.createCalendarEvent(event), (e: Error) => {
      assert.equal(e.message, 'Cannot create: this server could not read this account\'s calendar addresses, so it cannot tell whether the CalDAV login is one of them. Nothing was changed. Retry the call.');
      return true;
    });
    assert.equal(unreadable.dav.createCalendarObject.mock.callCount(), 0);
    const noMail = makeClient(undefined, ['/principals/me/']);
    await assert.rejects(noMail.client.createCalendarEvent(event), (e: Error) => {
      assert.equal(e.message, 'Cannot create: this account\'s calendar address set holds no mail address, so it cannot tell whether the CalDAV login is one of them. Nothing was changed.');
      return true;
    });
    assert.equal(noMail.dav.createCalendarObject.mock.callCount(), 0);
  });

  it('refuses a login that reads back as no address, as the server cuts it at a NUL', async () => {
    const { client, dav } = makeClient(undefined, ['mailto:me@example.com', 'mailto:me'], 'me%00@example.com');
    await assert.rejects(client.createCalendarEvent({
      calendarId: 'Personal', title: 'T', start: '2027-01-10T09:00:00Z', end: '2027-01-10T10:00:00Z', participants: [{ email: 'alice@example.com' }],
    }), (e: Error) => {
      assert.equal(e.message, LOGIN_NOT_LISTED);
      return true;
    });
    assert.equal(dav.createCalendarObject.mock.callCount(), 0);
  });

  it('refuses adding guests to an event with none when the login is not among the calendar addresses', async () => {
    await refused(ical('e1', NO_GUESTS), { participants: [{ email: 'alice@example.com' }] }, LOGIN_NOT_LISTED, LOGIN_MISSING);
    const { params } = await update(ical('e1', NO_GUESTS), { title: 'New' }, LOGIN_MISSING);
    assert.match(params.calendarObject.data!, /\r\nSUMMARY:New\r\n/);
  });

  it('shows each refusal in the approval preview without the title, instead of saying it cannot tell', async () => {
    const reasonOf = async (lines: string[], input: Record<string, unknown>, setup?: (c: ReturnType<typeof makeClient>) => void) => {
      const { fields } = await previewOf(ical('e1', lines), 'update_calendar_event', input, setup);
      assert.ok(!('3_email' in fields));
      return fields['3_refused'];
    };
    assert.equal(await reasonOf([...received(), MAILED_ALICE], { title: 'New' }), SOMEONE_ELSE.slice('"Planning" '.length));
    assert.equal(await reasonOf([...NO_GUESTS, 'ORGANIZER:urn:uuid:x', MAILED_ALICE], { title: 'New' }), UNREADABLE.slice('"Planning": '.length));
    assert.equal(await reasonOf([...NO_GUESTS, MAILED_ALICE], { title: 'New' }), NO_ORGANIZER.slice('"Planning" '.length));
    const loginMissing = ({ dav }: ReturnType<typeof makeClient>) => {
      dav.fetchCalendarUserAddresses.mock.mockImplementation(async () => LOGIN_MISSING);
    };
    assert.equal(await reasonOf(NO_GUESTS, { participants: ['alice@example.com'] }, loginMissing), LOGIN_NOT_LISTED);
  });
});

describe('an event organised under the login, when the address set lacks it', () => {
  it('is an invitation you received on a delete, in the preview and the outcome', async () => {
    const stored = ical('e1', [...loginReceived(), MAILED_ALICE]);
    const { fields } = await previewOf(stored, 'delete_calendar_event', {}, ({ dav }) => {
      dav.fetchCalendarUserAddresses.mock.mockImplementation(async () => LOGIN_MISSING);
    });
    assert.equal(fields['3_email'], 'yes by default: a received invitation that has not ended');
    assert.equal(fields['6_organizer'], 'Me <me@example.com> (not you: an invitation you received)');
    const { client, dav } = makeClient(stored, LOGIN_MISSING);
    const result = await client.deleteCalendarEvent('e1');
    assert.equal(callArguments(dav.deleteCalendarObject)[0].headers, undefined);
    assert.deepEqual(result.scheduling, { notify: true, source: 'default', reason: 'received', role: 'received' });
  });
});

describe('a property whose name is split across a line fold is read and written whole', () => {
  const FOLDED_ALICE = ['ATTEN', ' DEE;CN=Alice:mailto:alice@example.com'];
  const FOLDED_SILENT_BOB = ['ATTEN', ' DEE;CN=Bob;SCHEDULE-AGENT=NONE:mailto:bob@example.com'];

  it('replaces a folded ATTENDEE on a participants update', async () => {
    const { params, lines } = await update(ical('e1', organised(FOLDED_ALICE)), { participants: [{ email: 'carol@example.com' }] });
    assert.deepEqual(lines, ['ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:carol@example.com']);
    assert.doesNotMatch(params.calendarObject.data!, /alice@example\.com/);
  });

  it('replaces a folded property on a field update', async () => {
    const stored = ical('e1', organised([MAILED_ALICE, 'LOCA', ' TION:Room A']));
    const { params } = await update(stored, { location: 'Room B' });
    assert.doesNotMatch(params.calendarObject.data!, /Room A/);
    assert.match(params.calendarObject.data!, /\r\nLOCATION:Room B\r\n/);
  });

  it('shows a folded ORGANIZER and ATTENDEE on a read', async () => {
    const stored = ical('e1', [startFor(FUTURE_END), FUTURE_END, 'ORGAN', ` IZER;CN=Me:mailto:${ME}`, ...FOLDED_ALICE]);
    const { event } = await makeClient(stored).client.getCalendarEventById('e1');
    assert.equal(event.organizer?.email, ME);
    assert.deepEqual(event.participants?.map(p => p.email), ['alice@example.com']);
  });

  it('reads a folded property value on a read', async () => {
    const stored = ical('e1', [startFor(FUTURE_END), FUTURE_END, 'LOCA', ' TION:Room A']);
    const { event } = await makeClient(stored).client.getCalendarEventById('e1');
    assert.equal(event.location, 'Room A');
  });

  it('reads and writes the same properties unfolded as it does folded', async () => {
    const replaced = await update(ical('e1', organised([MAILED_ALICE])), { participants: [{ email: 'carol@example.com' }] });
    assert.deepEqual(replaced.lines, ['ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:carol@example.com']);
    const relocated = await update(ical('e1', organised([MAILED_ALICE, 'LOCATION:Room A'])), { location: 'Room B' });
    assert.doesNotMatch(relocated.params.calendarObject.data!, /Room A/);
    const { event } = await makeClient(ical('e1', organised([MAILED_ALICE, 'LOCATION:Room A']))).client.getCalendarEventById('e1');
    assert.equal(event.organizer?.email, ME);
    assert.deepEqual(event.participants?.map(p => p.email), ['alice@example.com']);
    assert.equal(event.location, 'Room A');
    const unsilenced = await update(ical('e1', organised([SILENT_BOB])), { notify: true });
    assert.deepEqual(unsilenced.lines, ['ATTENDEE;CN=Bob:mailto:bob@example.com']);
    assert.equal(unsilenced.result.scheduling?.unsilenced, 1);
  });

  it('un-silences a folded silent ATTENDEE under notify: true', async () => {
    const { result, lines } = await update(ical('e1', organised(FOLDED_SILENT_BOB)), { notify: true });
    assert.deepEqual(lines, ['ATTENDEE;CN=Bob:mailto:bob@example.com']);
    assert.equal(result.scheduling?.unsilenced, 1);
  });
});

describe('update refuses what it cannot read as an event this account may change (#278)', () => {
  const NO_GUESTS = [startFor(FUTURE_END), FUTURE_END];
  const MALFORMED = '"Planning" is stored in a malformed form, so this server will not change it.';

  it('makes this account the organizer when it adds guests to an event whose only ORGANIZER is in an alarm', async () => {
    const stored = ical('e1', [...NO_GUESTS,
      'BEGIN:VALARM', 'ACTION:DISPLAY', 'TRIGGER:-PT15M', 'DESCRIPTION:R', 'ORGANIZER:mailto:boss@example.com', 'END:VALARM']);
    const { params } = await update(stored, { participants: [{ email: 'guest@example.com' }] });
    assert.match(params.calendarObject.data!, /\r\nORGANIZER[^\r\n]*:mailto:me@example\.com\r\n(?:[^\r\n]*\r\n)*BEGIN:VALARM/);
  });

  for (const line of ['A.ORGANIZER:mailto:boss@example.com', 'ORGANIZER :mailto:boss@example.com']) {
    it(`refuses an event with a line whose property name cannot be read: ${line}`, async () => {
      const { client, dav } = makeClient(ical('e1', [...NO_GUESTS, line]));
      await assert.rejects(client.updateCalendarEvent('e1', { title: 'New' }), (e: Error) => {
        assert.equal(e.message, MALFORMED);
        return true;
      });
      assert.equal(dav.updateCalendarObject.mock.callCount(), 0);
    });
  }

  // The reader opens a component at these lines, so a guest after one is not the event's own.
  for (const [label, marker] of [['a bare BEGIN:', 'BEGIN:'], ['a name holding U+2028', `BEGIN:X${String.fromCharCode(0x2028)}Y`]]) {
    it(`refuses an event whose guest follows a marker line with ${label}`, async () => {
      const { client, dav } = makeClient(ical('e1', [...NO_GUESTS, marker, MAILED_ALICE]));
      await assert.rejects(client.updateCalendarEvent('e1', { title: 'New' }), (e: Error) => {
        assert.equal(e.message, MALFORMED);
        return true;
      });
      assert.equal(dav.updateCalendarObject.mock.callCount(), 0);
    });
  }

  for (const [label, name] of [['an empty name', ''], ['a name holding U+2028', `X${String.fromCharCode(0x2028)}Y`]]) {
    it(`refuses an event whose guest sits between closed marker lines with ${label}`, async () => {
      const { client, dav } = makeClient(ical('e1', [...NO_GUESTS, `BEGIN:${name}`, MAILED_ALICE, `END:${name}`]));
      await assert.rejects(client.updateCalendarEvent('e1', { title: 'New' }), (e: Error) => {
        assert.equal(e.message, MALFORMED);
        return true;
      });
      assert.equal(dav.updateCalendarObject.mock.callCount(), 0);
    });
  }

  it('names update when it cannot read the addresses it needs to add guests', async () => {
    const { client, dav } = makeClient(ical('e1', NO_GUESTS));
    dav.fetchCalendarUserAddresses.mock.mockImplementation(async () => { throw new Error('offline'); });
    await assert.rejects(client.updateCalendarEvent('e1', { participants: [{ email: 'guest@example.com' }] }),
      /^Error: Cannot update: this server could not read this account's calendar addresses/);
    assert.equal(dav.updateCalendarObject.mock.callCount(), 0);
  });

  it('still updates an event with a blank line, or a nameless line inside an alarm', async () => {
    const blank = await update(ical('e1', [...NO_GUESTS, '']), { title: 'New' });
    assert.match(blank.params.calendarObject.data!, /\r\nSUMMARY:New\r\n/);
    const alarm = await update(ical('e1', [...NO_GUESTS, 'BEGIN:VALARM', 'ACTION:DISPLAY', 'TRIGGER:-PT15M', 'DESCRIPTION:R', 'A.X:1', 'END:VALARM']), { title: 'New' });
    assert.match(alarm.params.calendarObject.data!, /\r\nSUMMARY:New\r\n/);
  });
});

describe('guests added to an event with none of its own, your addresses and repeats (#282)', () => {
  const ORGANIZER_ONLY_ACCEPTED = `ATTENDEE;CN=Me;PARTSTAT=ACCEPTED:mailto:${ME}`;
  const DEFAULT_INVITE = { notify: true, source: 'default', reason: 'create', role: 'organised' };

  it('invites guests re-added after participants: [] cleared a default create, keeping one accepted line', async () => {
    const { params: created } = await create([{ email: 'alice@example.com' }]);
    const emptied = await update(created.iCalString.replace(/UID:[^\r\n]+/, 'UID:e1'), { participants: [] });
    const { lines, params, result } = await update(emptied.params.calendarObject.data!, { participants: [{ email: 'carol@example.com' }] });
    assert.deepEqual(lines, [ORGANIZER_ACCEPTED, 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:carol@example.com']);
    assert.equal(params.headers, undefined);
    assert.deepEqual(result.scheduling, DEFAULT_INVITE);
  });

  it('invites guests added to an event holding only its organizer, and lists the organizer as accepted', async () => {
    const stored = ical('e1', organised([]));
    const { fields } = await previewOf(stored, 'update_calendar_event', { participants: ['carol@example.com'] });
    assert.equal(fields['3_email'], 'yes by default: guests added to an event with none are invited');
    assert.equal(fields['4_added'], 'carol@example.com (invited)');
    const { lines, params, result } = await update(stored, { participants: [{ email: 'carol@example.com' }] });
    assert.deepEqual(lines, [ORGANIZER_ONLY_ACCEPTED, 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:carol@example.com']);
    assert.equal(params.headers, undefined);
    assert.deepEqual(result.scheduling, DEFAULT_INVITE);
    const quiet = await update(stored, { participants: [{ email: 'carol@example.com' }], notify: false });
    assert.deepEqual(quiet.lines, ['ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION;SCHEDULE-AGENT=NONE:mailto:carol@example.com']);
  });

  it('invites guests added to an event created with only your own address', async () => {
    const { params: created } = await create([{ email: ME }]);
    const { lines, result } = await update(created.iCalString.replace(/UID:[^\r\n]+/, 'UID:e1'), { participants: [{ email: 'carol@example.com' }] });
    assert.deepEqual(lines, [ORGANIZER_ACCEPTED, 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:carol@example.com']);
    assert.deepEqual(result.scheduling, DEFAULT_INVITE);
  });

  it('writes none of your addresses as a guest on create, and counts only the guests', async () => {
    const mine = [{ email: 'ALIAS@example.com' }, { email: ME }, { email: 'alice@example.com' }];
    assert.deepEqual((await create(mine)).lines, [ORGANIZER_ACCEPTED, 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:alice@example.com']);
    const quiet = await create(mine, false);
    assert.deepEqual(quiet.lines, ['ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION;SCHEDULE-AGENT=NONE:mailto:alice@example.com']);
    assert.equal(quiet.result.scheduling?.silentGuests, 1);
  });

  it('writes none of your addresses as a guest on update, and plans and counts only the guests', async () => {
    const stored = ical('e1', organised([MAILED_ALICE]));
    const input = { participants: ['alias@example.com', 'alice@example.com', 'bob@example.com'], notify: false };
    const { fields } = await previewOf(stored, 'update_calendar_event', input);
    assert.equal(fields['4_added'], 'bob@example.com (silent)');
    const { lines, result } = await update(stored, {
      participants: [{ email: 'alias@example.com' }, { email: 'alice@example.com' }, { email: 'bob@example.com' }], notify: false,
    });
    assert.deepEqual(lines, [MAILED_ALICE, 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION;SCHEDULE-AGENT=NONE:mailto:bob@example.com']);
    assert.equal(result.scheduling?.silentGuests, 1);
    const fresh = await update(ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END]), {
      participants: [{ email: 'alias@example.com' }, { email: 'carol@example.com' }],
    });
    assert.deepEqual(fresh.lines, [ORGANIZER_ACCEPTED, 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:carol@example.com']);
  });

  it('invites by default on an event that has ended, on create and on an update adding the first guests, as the web app does', async () => {
    const { client, dav } = makeClient();
    const created = await client.createCalendarEvent({
      calendarId: 'Personal', title: 'T', start: '2026-12-17T09:00:00Z', end: '2026-12-17T10:00:00Z',
      participants: [{ email: 'alice@example.com' }],
    });
    assert.equal(callArguments(dav.createCalendarObject)[0].headers, undefined);
    assert.deepEqual(created.scheduling, DEFAULT_INVITE);
    for (const stored of [ical('e1', [startFor(PAST_END), PAST_END]), ical('e1', organised([], PAST_END))]) {
      const { params, result } = await update(stored, { participants: [{ email: 'carol@example.com' }] });
      assert.equal(params.headers, undefined);
      assert.deepEqual(result.scheduling, DEFAULT_INVITE);
    }
  });

  it('writes one line per address, keeping the first entry', async () => {
    const twice = [{ email: 'dan@example.com', name: 'Dan' }, { email: 'DAN@example.com' }, { email: 'dan@example.com' }];
    assert.deepEqual((await create(twice)).lines, [ORGANIZER_ACCEPTED, 'ATTENDEE;CN=Dan;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:dan@example.com']);
    const { lines } = await update(ical('e1', organised([MAILED_ALICE])), { participants: twice });
    assert.deepEqual(lines, ['ATTENDEE;CN=Dan;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:dan@example.com']);
  });
});

describe('a list of only your own addresses, an unreadable guest line, and the create preview (#282, #283)', () => {
  const NO_ORGANIZER = ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END]);
  const hasOrganizer = (data: string) => /\r\nORGANIZER/.test(data);

  it('treats a create whose participants are all your own addresses as one with none', async () => {
    for (const notify of [undefined, false]) {
      const { params, result, lines } = await create([{ email: 'alias@example.com' }, { email: ME }], notify);
      assert.equal(hasOrganizer(params.iCalString), false, String(notify));
      assert.deepEqual(lines, []);
      assert.equal('headers' in params, false);
      assert.equal(result.scheduling, undefined);
    }
  });

  it('treats an update whose participants are all your own addresses as participants: []', async () => {
    for (const notify of [undefined, false]) {
      const { params, result, lines } = await update(NO_ORGANIZER, { participants: [{ email: 'alias@example.com' }], notify });
      assert.equal(hasOrganizer(params.calendarObject.data!), false, String(notify));
      assert.deepEqual(lines, []);
      assert.equal(result.scheduling, undefined);
    }
    const mine = await update(ical('e1', organised([])), { participants: [{ email: ME }] });
    assert.deepEqual(mine.lines, []);
    assert.deepEqual(mine.result.scheduling, { notify: false, source: 'default', reason: 'no-mailed-guests', role: 'organised' });
  });

  it('refuses a participants change on an event holding a guest line it cannot read, and writes other fields', async () => {
    const stored = ical('e1', organised(['ATTENDEE;CN="x:mailto:y@example.com']));
    const malformed = /^"Planning" is stored in a malformed form, so this server will not change it\.$/;
    for (const participants of [[{ email: 'carol@example.com' }], []]) {
      const { client, dav } = makeClient(stored);
      await assert.rejects(client.updateCalendarEvent('e1', { participants }), (e: Error) => malformed.test(e.message));
      await assert.rejects(client.planCalendarUpdate('e1', { participants }), (e: Error) => malformed.test(e.message));
      assert.equal(dav.updateCalendarObject.mock.callCount(), 0);
    }
    const { params } = await update(stored, { title: 'New' });
    assert.match(params.calendarObject.data!, /\r\nATTENDEE;CN="x:mailto:y@example\.com\r\n/);
  });

  const createPreview = (participants: unknown[], setup?: Parameters<typeof previewOf>[3]) =>
    previewOf('', 'create_calendar_event', {
      calendarId: 'Personal', title: 'T', start: '2027-01-10T09:00:00Z', end: '2027-01-10T10:00:00Z', participants,
    }, setup);

  it('lists in the create preview only the guests the write invites', async () => {
    assert.equal((await createPreview(['alias@example.com', 'carol@example.com'])).fields['2_will_email'], 'carol@example.com');
    assert.equal((await createPreview(['carol@example.com', 'Carol@example.com'])).fields['2_will_email'], 'carol@example.com');
    const onlyMe = (await createPreview([ME])).fields;
    assert.ok(!('2_will_email' in onlyMe) && !('2_will_not_email' in onlyMe));
  });

  it('shows a create preview\'s planning refusal itself, not as an unreadable address set', async () => {
    const client = new CalDAVCalendarClient({ username: ME, password: 'x', now: () => NOW });
    (client as any).client = makeMockDAVClient(
      [{ displayName: 'Personal', url: '/cal/personal/' }, { displayName: 'Personal', url: '/cal/shared/' }],
      { ...scheduleAddressStubs(ADDRESSES) },
    );
    const offline = () => { throw new Error('not used'); };
    const sources = { mail: offline, contacts: offline, calendar: () => client } as unknown as PreviewSources;
    const [item] = await approvalPreview({ tool: 'mcp__fastmail__create_calendar_event', input: JSON.stringify({
      calendarId: 'Personal', title: 'T', start: '2027-01-10T09:00:00Z', end: '2027-01-10T10:00:00Z', participants: ['carol@example.com'],
    }) }, sources);
    const fields = JSON.parse(item.text).hookSpecificOutput.updatedInput as Record<string, string>;
    assert.match(fields['2_refused'], /names 2 calendars/);
    assert.ok(!('2_email' in fields));
  });

  it('says the create preview cannot tell who is emailed when the address set cannot be read', async () => {
    const { fields } = await createPreview(['carol@example.com'], made => {
      made.dav.fetchCalendarUserAddresses.mock.mockImplementation(async () => { throw new Error('offline'); });
    });
    assert.equal(fields['2_email'], 'cannot tell: this account\'s calendar addresses could not be read');
    assert.ok(!('2_will_email' in fields));
  });
});

describe('a replacement keeps every line of yours (#283)', () => {
  it('keeps an alias\'s own line, byte for byte, when the guests are replaced, and does not plan it as a guest', async () => {
    const alias = 'ATTENDEE;CN="Me, alias";PARTSTAT=ACCEPTED;X-KEEP=1:mailto:alias@example.com';
    const stored = ical('e1', organised([alias, MAILED_ALICE]));
    const { fields } = await previewOf(stored, 'update_calendar_event', { participants: ['bob@example.com'] });
    assert.equal(fields['4_added'], 'bob@example.com (invited)');
    assert.equal(fields['4_removed'], 'Alice <alice@example.com> (cancelled)');
    assert.ok(!('4_kept' in fields));
    const { lines } = await update(stored, { participants: [{ email: 'bob@example.com' }] });
    assert.deepEqual(lines, [alias, 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:bob@example.com']);
  });
});

describe('guest writes: validation, address reads, kept lines and the shape written (#282, #283)', () => {
  // Every physical line of a written resource is a property or a fold: no blank and no stray line.
  const assertWellFormed = (data: string) => {
    for (const line of data.split('\r\n')) assert.match(line, /^(?:[A-Za-z0-9-]+[;:]|[ \t])/, JSON.stringify(line));
  };

  it('refuses an invalid participant address on an update before writing', async () => {
    const { client, dav } = makeClient(ical('e1', organised([MAILED_ALICE])));
    await assert.rejects(client.updateCalendarEvent('e1', { participants: [{ email: 'not-an-address' }] }),
      /^InvalidInputError: Invalid participant email: "not-an-address"$/);
    assert.equal(dav.updateCalendarObject.mock.callCount(), 0);
  });

  it('reads the address set only to give an event with no organizer its first guests', async () => {
    const none = makeClient(ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END]));
    none.dav.fetchCalendarUserAddresses.mock.mockImplementation(async () => { throw new Error('offline'); });
    await none.client.updateCalendarEvent('e1', { participants: [] });
    assert.equal(none.dav.updateCalendarObject.mock.callCount(), 1);
    const organisedEvent = makeClient(ical('e1', organised([MAILED_ALICE])));
    await organisedEvent.client.updateCalendarEvent('e1', { participants: [{ email: 'bob@example.com' }] });
    assert.equal(organisedEvent.dav.fetchCalendarUserAddresses.mock.callCount(), 1);
  });

  it('writes the organizer\'s accepted line for first guests when only an alias\'s line is kept', async () => {
    const alias = 'ATTENDEE;PARTSTAT=ACCEPTED:mailto:alias@example.com';
    const { lines, params } = await update(ical('e1', organised([alias])), { participants: [{ email: 'carol@example.com' }] });
    assert.deepEqual(lines, [alias, `ATTENDEE;CN=Me;PARTSTAT=ACCEPTED:mailto:${ME}`, 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:carol@example.com']);
    assertWellFormed(params.calendarObject.data!);
  });

  it('copies only the organizer\'s name onto its accepted line, and none when it has none', async () => {
    const accepted = async (organizer: string) => (await update(
      ical('e1', ['DTSTART:20270110T090000Z', FUTURE_END, organizer]), { participants: [{ email: 'carol@example.com' }] },
    )).lines[0];
    assert.equal(await accepted(`ORGANIZER;X-A=1;CN=Me:mailto:${ME}`), `ATTENDEE;CN=Me;PARTSTAT=ACCEPTED:mailto:${ME}`);
    assert.equal(await accepted(`ORGANIZER;X-A=1:mailto:${ME}`), `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${ME}`);
  });

  it('writes no blank or stray line when a replacement keeps nothing, adds nothing, or only replaces guests', async () => {
    assertWellFormed((await update(ical('e1', organised([MAILED_ALICE])), { participants: [] })).params.calendarObject.data!);
    assertWellFormed((await update(ical('e1', organised([MAILED_ALICE])), { participants: [{ email: 'bob@example.com' }] })).params.calendarObject.data!);
    assertWellFormed((await update(ical('e1', organised([`ATTENDEE;PARTSTAT=ACCEPTED:mailto:${ME}`, MAILED_ALICE])), { participants: [] })).params.calendarObject.data!);
  });

  const createPreview = (input: Record<string, unknown>) =>
    previewOf('', 'create_calendar_event', { title: 'T', start: '2027-01-10T09:00:00Z', end: '2027-01-10T10:00:00Z', ...input });

  it('previews a create with no guests, or in a calendar that is not found, without planning guests', async () => {
    const noGuests = await createPreview({ calendarId: 'Personal' });
    assert.deepEqual(Object.keys(noGuests.fields).filter(k => /^\d_/.test(k)), ['1_calendar']);
    assert.equal(noGuests.made.dav.fetchCalendarUserAddresses.mock.callCount(), 0);
    const missing = (await createPreview({ calendarId: 'Nope', participants: ['carol@example.com'] })).fields;
    assert.deepEqual(Object.keys(missing).filter(k => /^\d_/.test(k)), ['1_calendar']);
    assert.equal(missing['1_calendar'], 'not found');
  });
});
