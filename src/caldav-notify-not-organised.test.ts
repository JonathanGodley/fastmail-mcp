// The calendar writes' `notify` switch (#271, #114): what each branch puts on the wire, as
// request headers and as ATTENDEE lines, and what the result says it asked of the server. What
// each mechanism does on Fastmail was measured by scripts/probes/calendar-schedule-agent.probe.mjs.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { describeScheduling } from './caldav-notify.js';
import { eventSchedulingFacts } from './caldav-scheduling.js';
import { callArguments } from './testing/mock-calls.js';
import {
  ADDRESSES, create, FUTURE_END, ical, IS_ME, MAILED_ALICE, makeClient, ME, NOW, organised,
  ORGANIZER_ACCEPTED, previewOf, received, startFor, SUPPRESS, update,
} from './testing/caldav-notify-helpers.js';

// An event organised under the configured login, read as received because the address set lacks
// the login. Its own line is the alias.
const LOGIN_MISSING = ['mailto:alias@example.com'];
const loginReceived = (end = FUTURE_END) =>
  [startFor(end), end, `ORGANIZER;CN=Me:mailto:${ME}`, 'ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:alias@example.com'];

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
