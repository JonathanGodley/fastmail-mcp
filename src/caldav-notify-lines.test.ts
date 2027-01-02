// The calendar writes' `notify` switch (#271, #114): what each branch puts on the wire, as
// request headers and as ATTENDEE lines, and what the result says it asked of the server. What
// each mechanism does on Fastmail was measured by scripts/probes/calendar-schedule-agent.probe.mjs.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { describeScheduling, defaultNotify } from './caldav-notify.js';
import { eventSchedulingFacts } from './caldav-scheduling.js';
import { deleteCalendarEventContent, describeCreateCalendarEventResult, describeUpdateCalendarEventResult } from './caldav-write-text.js';
import { parseAttendee } from './ical-attendees.js';
import {
  create, FUTURE_END, ical, IS_ME, MAILED_ALICE, makeClient, ME, NOW, organised, ORGANIZER_ACCEPTED,
  PAST_END, received, remove, SILENT_BOB, startFor, SUPPRESS, SUPPRESS_DELETE, update,
} from './testing/caldav-notify-helpers.js';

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

// What each fact and message turns on, one input at a time, where no other test varies it.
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
