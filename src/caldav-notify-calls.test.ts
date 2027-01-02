// The calendar writes' `notify` switch (#271, #114): what each branch puts on the wire, as
// request headers and as ATTENDEE lines, and what the result says it asked of the server. What
// each mechanism does on Fastmail was measured by scripts/probes/calendar-schedule-agent.probe.mjs.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { eventSchedulingFacts } from './caldav-scheduling.js';
import { callArguments } from './testing/mock-calls.js';
import { setDefaultTimezone } from './email-formatter.js';
import {
  ADDRESSES, create, FUTURE_END, ical, IS_ME, MAILED_ALICE, makeClient, ME, NOW, organised,
  ORGANIZER_ACCEPTED, PAST_END, previewOf, received, remove, SILENT_BOB, SUPPRESS, SUPPRESS_DELETE,
  update,
} from './testing/caldav-notify-helpers.js';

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
