// The calendar writes' `notify` switch (#271, #114): what each branch puts on the wire, as
// request headers and as ATTENDEE lines, and what the result says it asked of the server. What
// each mechanism does on Fastmail was measured by scripts/probes/calendar-schedule-agent.probe.mjs.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { eventSchedulingFacts, UpdateNotOrganisedError } from './caldav-scheduling.js';
import { describeUpdateCalendarEventResult } from './caldav-write-text.js';
import { parseAttendee } from './ical-attendees.js';
import { setDefaultTimezone } from './email-formatter.js';
import { assertPreviewMatches, splitPreview } from './approval-preview.js';
import {
  attendeeLines, FUTURE_END, ical, IS_ME, MAILED_ALICE, makeClient, ME, NOW, organised, PAST_END,
  previewOf, received, remove, SILENT_BOB, SUPPRESS, update,
} from './testing/caldav-notify-helpers.js';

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

describe('notify: the preview of a delete and of an unreadable end', () => {
  it('says when an end cannot be placed', async () => {
    const bogus = ['DTSTART;TZID=Bogus/Zone:20270110T090000', 'DTEND;TZID=Bogus/Zone:20270110T100000', `ORGANIZER:mailto:${ME}`, MAILED_ALICE];
    assert.match((await previewOf(ical('e1', bogus), 'delete_calendar_event', {})).fields['2_when'], /, end unreadable, so counted as not ended$/);
    assert.match((await previewOf(ical('e1', bogus), 'update_calendar_event', { title: 'New' })).fields['2_when'], /, end unreadable, so counted as not ended$/);
  });
});
