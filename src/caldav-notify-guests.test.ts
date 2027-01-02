// The calendar writes' `notify` switch (#271, #114): what each branch puts on the wire, as
// request headers and as ATTENDEE lines, and what the result says it asked of the server. What
// each mechanism does on Fastmail was measured by scripts/probes/calendar-schedule-agent.probe.mjs.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { describeScheduling, defaultNotify } from './caldav-notify.js';
import { describeUpdateCalendarEventResult } from './caldav-write-text.js';
import { callArguments } from './testing/mock-calls.js';
import { makeMockDAVClient, scheduleAddressStubs } from './testing/caldav-mock.js';
import { approvalPreview } from './approval-preview.js';
import type { PreviewSources } from './approval-preview.js';
import {
  ADDRESSES, create, FUTURE_END, ical, MAILED_ALICE, makeClient, ME, NOW, organised, ORGANIZER_ACCEPTED,
  PAST_END, previewOf, received, SILENT_BOB, startFor, update,
} from './testing/caldav-notify-helpers.js';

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
