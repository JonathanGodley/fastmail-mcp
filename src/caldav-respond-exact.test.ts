// respond_to_calendar_event (#198): its refusals word for word, and how it reads an invitation and an
// address set. Hosts and addresses are synthetic (`example.com`, `.invalid`).

import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { callArguments } from './testing/mock-calls.js';
import { echoCallerText } from './coerce.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import {
  ALIAS, answeredBy, clientFor, collectionSet, invite, ME, MULTISTATUS, one, ORGANISER, refused,
  setResponse, type Setup,
} from './testing/caldav-respond-helpers.js';

// Pins found by a mutation run over respondToCalendarEvent: each test below fails when one
// condition, value or message in it is changed.
describe('respondToCalendarEvent, pinned exactly', () => {
  const NOW = Date.UTC(2030, 5, 15, 12, 0, 0);
  let zone: string | undefined;
  before(() => {
    zone = getDefaultTimezone();
    setDefaultTimezone('UTC');
  });
  after(() => setDefaultTimezone(zone));

  /** Runs `fn` with Date.now fixed at NOW, so "ended" can be tested at its boundary. */
  async function atNow<T>(fn: () => Promise<T>): Promise<T> {
    const now = mock.method(Date, 'now', () => NOW);
    try {
      return await fn();
    } finally {
      now.mock.restore();
    }
  }

  const timed = (lines: string[]) => invite({ start: '', end: '', extra: lines }).replace('DTSTART:\r\n', '').replace('DTEND:\r\n', '');

  async function message(setup: Setup, ...given: [unknown?]): Promise<string> {
    const response = given.length ? given[0] : 'accepted';
    const { client, dav } = clientFor(setup);
    const err = await client.respondToCalendarEvent('inv1@example.invalid', response).then(() => undefined, (e: Error) => e);
    assert.ok(err, 'expected a refusal');
    assert.equal(dav.updateCalendarObject.mock.calls.length, 0, 'nothing is written');
    return err.message;
  }

  const UNREADABLE = "Cannot answer: this server could not read this account's calendar addresses (the CalDAV "
    + 'calendar-user-address-set), so it cannot tell which attendee is you. Nothing was changed. Retry the call.';

  it('names what it received for an answer it does not know', async () => {
    const cases: Array<[unknown, string]> = [['maybe', '"maybe"'], [3, 'number'], [null, 'null'], [undefined, 'undefined']];
    for (const [response, received] of cases) {
      assert.equal(await message({}, response),
        `response must be one of accepted, declined or tentative; received ${received}. Nothing was changed.`);
    }
  });

  it('words each refusal in full', async () => {
    assert.equal(await message(one(invite({ extra: ['RRULE:FREQ=WEEKLY;COUNT=4'] }))),
      '"Planning" is a repeating event, so the call must say which part of it is answered. Pass series: true for every occurrence; '
      + 'or occurrence for one: the recurrenceId of that occurrence\'s list_calendar_events row, or its start for the first occurrence, whose row has no recurrenceId. '
      + 'Nothing was answered. get_calendar_event still works on this id and is read-only.');
    assert.equal(await message(one(invite({ attendees: [] }))),
      'This account is not invited on this copy of "Planning": none of its attendees is one of this account\'s calendar addresses, '
      + 'so there is nothing to answer. Nothing was changed.');
    assert.equal(await message(one(invite({ attendees: [`ATTENDEE;SCHEDULE-AGENT=CLIENT;PARTSTAT=NEEDS-ACTION:mailto:${ME}`] }))),
      '"Planning" lists you with a scheduling agent of "CLIENT", which tells the calendar server to leave your replies '
      + 'to another client, so an answer written here would email nobody. Nothing was changed.');
    assert.equal(await message(one(invite({ organizer: `ORGANIZER;SCHEDULE-AGENT=CLIENT:mailto:${ORGANISER}` }))),
      '"Planning" has an organizer with a scheduling agent of "CLIENT", which tells the calendar server to leave replies '
      + 'to the organizer to another client, so an answer written here would email nobody. Nothing was changed.');
    assert.equal(await message(one(invite({ extra: ['STATUS:CANCELLED'] }))),
      '"Planning" has been cancelled by its organizer, and the calendar server sends no reply to a cancelled event, '
      + 'so an answer written here would email nobody. Nothing was changed.');
    assert.equal(await message({ collection: new Error('offline') }), UNREADABLE);
  });

  it('reports a write the server refused, naming the action', async () => {
    const { client } = clientFor({ update: { status: 412, ok: false } });
    await assert.rejects(() => client.respondToCalendarEvent('inv1@example.invalid', 'accepted'),
      { message: 'Failed to answer calendar event: server returned 412' });
  });

  it('asks the collection for the calendar-user-address-set alone', async () => {
    const { client, dav } = clientFor();
    await client.respondToCalendarEvent('inv1@example.invalid', 'accepted');
    assert.deepEqual(callArguments(dav.propfind)[0].props, { 'c:calendar-user-address-set': {} });
  });

  it('echoes a SCHEDULE-AGENT value unquoted only when it is wrapped in a pair of double quotes', async () => {
    // A parameter's quotes are balanced, since the line is split quote-aware.
    for (const agent of ['CLI"ENT"', '"CLI"ENT', '""']) {
      const stored = agent.length >= 2 && agent.startsWith('"') && agent.endsWith('"') ? agent.slice(1, -1) : agent;
      const data = invite({ attendees: [`ATTENDEE;SCHEDULE-AGENT=${agent};PARTSTAT=NEEDS-ACTION:mailto:${ME}`] });
      assert.match(await message(one(data)), new RegExp(`lists you with a scheduling agent of "${echoCallerText(stored).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}", which`), agent);
    }
  });

  it('reads property names in any case', async () => {
    const data = invite({ organizer: `organizer:mailto:${ORGANISER}`, attendees: [`attendee;partstat=needs-action:mailto:${ME}`] });
    assert.deepEqual(await answeredBy(one(data)), [ME]);
  });

  it('reads a PARTSTAT with a space before its =, and a PARTSTAT that is not the first parameter', async () => {
    for (const line of [`ATTENDEE;PARTSTAT =ACCEPTED:mailto:${ME}`, `ATTENDEE;CN=Me;PARTSTAT=ACCEPTED:mailto:${ME}`]) {
      const { client, dav } = clientFor(one(invite({ attendees: [line] })));
      assert.deepEqual(await client.respondToCalendarEvent('inv1@example.invalid', 'accepted'), { unchanged: true, brokenCollections: undefined }, line);
      assert.equal(dav.updateCalendarObject.mock.calls.length, 0);
    }
  });

  it('judges each address by its own first line, and names an address answered once', async () => {
    const data = invite({
      attendees: [
        `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${ALIAS}`,
        `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${ME}`,
        `ATTENDEE;CN=Again;PARTSTAT=NEEDS-ACTION:mailto:${ME}`,
      ],
    });
    const { client, dav } = clientFor(one(data));
    assert.deepEqual((await client.respondToCalendarEvent('inv1@example.invalid', 'accepted')).answered, [ALIAS]);
    assert.ok(callArguments(dav.updateCalendarObject)[0].calendarObject.data.includes(`ATTENDEE;CN=Again;PARTSTAT=NEEDS-ACTION:mailto:${ME}`));
    const twice = invite({ attendees: [`ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${ME}`, `ATTENDEE;CN=Again;PARTSTAT=NEEDS-ACTION:mailto:${ME}`] });
    assert.deepEqual(await answeredBy(one(twice)), [ME]);
  });

  it('refuses an ORGANIZER line with no value, and a URI that is not mailto, as no organizer', async () => {
    for (const organizer of [`ORGANIZER;CN=${ORGANISER}`, `ORGANIZER:urn:uuid:${ORGANISER}`]) {
      assert.match(await message(one(invite({ organizer }))), /^"Planning" has no organizer, so it is not an invitation/, organizer);
    }
  });

  it('reads a STATUS other than CANCELLED, a padded CANCELLED, and a STATUS line with no value', async () => {
    assert.deepEqual(await answeredBy(one(invite({ extra: ['STATUS:CONFIRMED'] }))), [ME]);
    assert.deepEqual(await answeredBy(one(invite({ extra: ['STATUS;X-A=1'] }))), [ME]);
    assert.match(await message(one(invite({ extra: ['STATUS:CANCELLED '] }))), /has been cancelled/);
  });

  it('places an event in time as the read path does', async () => {
    await atNow(async () => {
      // Ends at 13:00Z: not ended at 12:00Z, though it started at 11:00Z.
      assert.deepEqual(await answeredBy(one(timed(['DTSTART:20300615T110000Z', 'DTEND:20300615T130000Z']))), [ME]);
      // An end before the start counts as the start.
      assert.deepEqual(await answeredBy(one(timed(['DTSTART:20300615T130000Z', 'DTEND:20300615T110000Z']))), [ME]);
      // Ending exactly now is ended.
      assert.match(await message(one(timed(['DTSTART:20300615T110000Z', 'DTEND:20300615T120000Z']))), /has already ended/);
      // A timed event with no end ends at its start; an all-day one at the next midnight.
      assert.match(await message(one(timed(['DTSTART:20300615T110000Z']))), /has already ended/);
      assert.deepEqual(await answeredBy(one(timed(['DTSTART;VALUE=DATE:20300615']))), [ME]);
      // No start at all.
      assert.match(await message(one(timed(['DTEND:20300615T130000Z']))), /cannot be placed in time/);
      // An end in the start's zone is read in that zone; an end with a zone of its own in that zone.
      assert.match(await message(one(timed(['DTSTART;TZID=Pacific/Kiritimati:20300615T150000', 'DTEND;TZID=Pacific/Kiritimati:20300615T200000']))), /has already ended/);
      assert.match(await message(one(timed(['DTSTART:20300615T100000Z', 'DTEND;TZID=Pacific/Kiritimati:20300615T230000']))), /has already ended/);
    });
  });

  it('reads a start in the host\'s zone as that zone when the configured zone is another', async () => {
    const host = Intl.DateTimeFormat().resolvedOptions().timeZone;
    const offsetMs = (zone: string) => {
      const parts = Object.fromEntries(new Intl.DateTimeFormat('en-CA', {
        timeZone: zone, hourCycle: 'h23', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit',
      }).formatToParts(NOW).map(p => [p.type, p.value]));
      return Date.UTC(+parts.year, +parts.month - 1, +parts.day, +parts.hour, +parts.minute, +parts.second) - NOW;
    };
    // A configured zone at least 10 hours from the host's, so reading the event in the wrong one moves it across now.
    const configured = offsetMs(host) >= 0 ? 'Pacific/Pago_Pago' : 'Pacific/Kiritimati';
    const behind = offsetMs(configured) < offsetMs(host);
    const wall = (ms: number) => new Date(ms + offsetMs(host)).toISOString().replace(/[-:]/g, '').slice(0, 15);
    const hour = 60 * 60 * 1000;
    const end = behind ? NOW - hour : NOW + hour;
    const data = one(timed([`DTSTART;TZID=${host}:${wall(end - 2 * hour)}`, `DTEND;TZID=${host}:${wall(end)}`]));
    setDefaultTimezone(configured);
    try {
      await atNow(async () => {
        if (behind) assert.match(await message(data), /has already ended/);
        else assert.deepEqual(await answeredBy(data), [ME]);
      });
    } finally {
      setDefaultTimezone('UTC');
    }
  });

  it('falls back to the principal\'s set when the collection\'s set holds no href at all', async () => {
    assert.deepEqual(await answeredBy({ collection: collectionSet() }), [ME]);
  });

  it('refuses a collection whose answer is not ok, even when its body holds a set', async () => {
    assert.equal(await message({ collection: { ...collectionSet('mailto:team@example.com'), status: 500 } }), UNREADABLE);
  });

  it('refuses two responses for the collection, or two propstats holding its set', async () => {
    const twice = MULTISTATUS(setResponse('200 OK', ['mailto:team@example.com']) + setResponse('200 OK', ['mailto:team@example.com']));
    assert.equal(await message({ collection: { body: twice } }), UNREADABLE);
    const twoStats = MULTISTATUS('<d:response><d:href>/cal/personal/</d:href>'
      + '<d:propstat><d:prop><c:calendar-user-address-set><d:href>mailto:team@example.com</d:href></c:calendar-user-address-set></d:prop><d:status>HTTP/1.1 200 OK</d:status></d:propstat>'
      + '<d:propstat><d:prop><c:calendar-user-address-set/></d:prop><d:status>HTTP/1.1 404 Not Found</d:status></d:propstat>'
      + '</d:response>');
    assert.equal(await message({ collection: { body: twoStats } }), UNREADABLE);
  });

  it('reads the set past a propstat about another property, one with no prop, and one whose prop is text', async () => {
    const data = invite({ attendees: ['ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:team@example.com'] });
    const body = MULTISTATUS('<d:response><d:href>/cal/personal/</d:href>'
      + '<d:propstat><d:prop><d:displayname/></d:prop><d:status>HTTP/1.1 404 Not Found</d:status></d:propstat>'
      + '<d:propstat><d:status>HTTP/1.1 404 Not Found</d:status></d:propstat>'
      + '<d:propstat><d:prop>text</d:prop><d:status>HTTP/1.1 404 Not Found</d:status></d:propstat>'
      + '<d:propstat><d:prop><c:calendar-user-address-set><d:href>mailto:team@example.com</d:href></c:calendar-user-address-set></d:prop><d:status>HTTP/1.1  200 OK</d:status></d:propstat>'
      + '</d:response>');
    assert.deepEqual(await answeredBy({ ...one(data), collection: { body } }), ['team@example.com']);
  });

  it('matches the collection\'s href however it is spelled', async () => {
    const data = invite({ attendees: ['ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:team@example.com'] });
    for (const href of ['/cal/personal', '/cal/%70ersonal/', '/cal/personal//', '.']) {
      const body = MULTISTATUS(setResponse('200 OK', ['http://[unparsable'], 'http://[')
        + setResponse('200 OK', ['mailto:team@example.com'], href));
      assert.deepEqual(await answeredBy({ ...one(data), collection: { body } }), ['team@example.com'], href);
    }
  });

  it('reads past null entries tsdav could hand back, and refuses a status it cannot read', async () => {
    const data = invite({ attendees: ['ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:team@example.com'] });
    const ours = (status: string, prop: unknown = { calendarUserAddressSet: { href: 'mailto:team@example.com' } }) => ({
      href: '/cal/personal/',
      propstat: [null, { prop: null, status: 'HTTP/1.1 404 Not Found' }, { prop, status }],
    });
    const result = (response: unknown) => [{ ok: true, status: 207, raw: { multistatus: { response } } }];
    assert.deepEqual(await answeredBy({ ...one(data), collectionResult: result([null, ours('HTTP/1.1 200 OK')]) }), ['team@example.com']);
    assert.equal(await message({ ...one(data), collectionResult: result([ours(' HTTP/1.1 200 OK')]) }), UNREADABLE);
    // A set element tsdav kept as null, or one whose href is null, is no set: the principal's applies.
    assert.deepEqual(await answeredBy({ collectionResult: result([ours('HTTP/1.1 200 OK', { calendarUserAddressSet: null })]) }), [ME]);
    assert.deepEqual(await answeredBy({ collectionResult: result([ours('HTTP/1.1 200 OK', { calendarUserAddressSet: { href: null } })]) }), [ME]);
  });

  it('refuses a collection answer tsdav marks not ok, alone or beside one that is', async () => {
    const data = invite({ attendees: ['ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:team@example.com'] });
    const answer = (ok: boolean) => ({
      ok, status: ok ? 207 : 500,
      raw: { multistatus: { response: [{ href: '/cal/personal/', propstat: [{ prop: { calendarUserAddressSet: { href: 'mailto:team@example.com' } }, status: 'HTTP/1.1 200 OK' }] }] } },
    });
    assert.deepEqual(await answeredBy({ ...one(data), collectionResult: [answer(true)] }), ['team@example.com']);
    assert.equal(await message({ ...one(data), collectionResult: [answer(false)] }), UNREADABLE);
    assert.equal(await message({ ...one(data), collectionResult: [answer(true), answer(false)] }), UNREADABLE);
  });

  it('compares hrefs as written when the collection url itself cannot be parsed, and answers nothing in such a collection', async () => {
    const collectionResult = [{
      ok: true, status: 207,
      raw: { multistatus: { response: [{ href: 'http://[', propstat: [{ prop: { calendarUserAddressSet: { href: 'mailto:team@example.com' } }, status: 'HTTP/1.1 200 OK' }] }] } },
    }];
    const setup = { calendarUrl: 'http://[', collectionResult };
    // Create's guest list reads the same address set, without a lookup of an event first.
    const guest = { email: 'guest@example.com' };
    assert.deepEqual(await clientFor(setup).client.planCalendarCreate('Personal', [{ email: 'team@example.com' }, guest]), [guest]);
    await refused(setup, /with a record at an address that was not asked for or is not inside that calendar/);
  });

  it('refuses when no set is found and the client has no account to ask for the principal\'s', async () => {
    assert.equal(await message({ noAccount: true }), UNREADABLE);
  });

  it('takes only hrefs that start with mailto: from the principal\'s set', async () => {
    assert.match(await message({ addresses: [`/principals/mailto:${ME}`] }), /holds no mail address/);
  });
});
