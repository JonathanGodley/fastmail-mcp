// respond_to_calendar_event (#198): the answer it writes, what it refuses, and the address set it reads.
// Hosts and addresses are synthetic (`example.com`, `.invalid`).

import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { fetchCalendarUserAddresses as tsdavFetchCalendarUserAddresses, propfind as tsdavPropfind } from 'tsdav';
import type { DAVAccount } from 'tsdav';
import { CalDAVCalendarClient } from './caldav-client.js';
import { addressCollisionError } from './caldav-event-errors.js';
import { callArguments } from './testing/mock-calls.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import {
  ALIAS, answeredBy, clientFor, collectionSet, ETAG, invite, ME, MULTISTATUS, NO_COLLECTION_SET, one,
  ORGANISER, refused, setResponse, URL, type CollectionAnswer, type FetchObjectsParams,
  type UpdateObjectParams,
} from './testing/caldav-respond-helpers.js';

describe('CalDAVCalendarClient.respondToCalendarEvent', () => {
  it('writes the answer once, on the stored etag, and says which address answered', async () => {
    const { client, dav } = clientFor();
    const result = await client.respondToCalendarEvent('inv1@example.invalid', 'accepted');
    assert.deepEqual(result.answered, [ME]);
    assert.equal(result.unchanged, undefined);
    assert.equal(dav.updateCalendarObject.mock.calls.length, 1);
    const { calendarObject } = callArguments(dav.updateCalendarObject)[0];
    assert.equal(calendarObject.etag, ETAG);
    assert.equal(calendarObject.url, URL);
    assert.equal(calendarObject.data, invite().replace('PARTSTAT=NEEDS-ACTION;RSVP=TRUE', 'PARTSTAT=ACCEPTED;RSVP=TRUE'));
  });

  // An answer always mails the organizer (#198): unlike the other writes it takes no notify (#271).
  it('sends no scheduling-suppression header with the answer', async () => {
    const { client, dav } = clientFor();
    await client.respondToCalendarEvent('inv1@example.invalid', 'declined');
    const { headers } = callArguments(dav.updateCalendarObject)[0];
    assert.equal(headers?.['Scheduling-Enabled'] ?? headers?.['Schedule-Reply'], undefined);
  });

  it('reads the answer in any case', async () => {
    const { client, dav } = clientFor();
    await client.respondToCalendarEvent('inv1@example.invalid', ' Tentative ');
    assert.ok(callArguments(dav.updateCalendarObject)[0].calendarObject.data.includes('PARTSTAT=TENTATIVE;RSVP=TRUE'));
  });

  it('writes nothing when every line already carries the answer', async () => {
    const data = invite({ attendees: [`ATTENDEE;PARTSTAT=DECLINED:mailto:${ME}`] });
    const { client, dav } = clientFor({ objects: [{ data, url: URL, etag: ETAG }] });
    const result = await client.respondToCalendarEvent('inv1@example.invalid', 'declined');
    assert.deepEqual(result, { unchanged: true, brokenCollections: undefined });
    assert.equal(dav.updateCalendarObject.mock.calls.length, 0);
  });

  it('refuses an answer it does not know, before looking anything up', async () => {
    for (const bad of ['maybe', '', 3, null]) {
      const dav = await refused({}, /response must be one of accepted, declined or tentative/, bad);
      assert.equal(dav.fetchCalendarObjects.mock.calls.length, 0);
    }
  });

  it('matches on the calendar address set, never on the login name', async () => {
    const data = invite({ attendees: ['ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:login@example.com'] });
    await refused({ objects: [{ data, url: URL, etag: ETAG }] }, /not invited on this copy/);
  });

  // A pin: tsdav's fetchCalendarUserAddresses throws on a non-ok answer by itself.
  it('refuses when the principal\'s address set cannot be read, or holds no mail address', async () => {
    await refused({ addresses: new Error('cannot find calendarUserAddresses') }, /could not read this account's calendar addresses/);
    await refused({ addresses: ['/principals/me/'] }, /no mail address/);
  });

  it('refuses an event with no organizer, and the account\'s own event', async () => {
    await refused({ objects: [{ data: invite({ organizer: null }), url: URL, etag: ETAG }] }, /has no organizer/);
    const own = invite({ organizer: `ORGANIZER:mailto:${ALIAS.toUpperCase()}` });
    await refused({ objects: [{ data: own, url: URL, etag: ETAG }] }, /is your own event/);
  });

  it('does not count an alarm recipient as an invitation', async () => {
    const data = invite({ attendees: [], extra: ['BEGIN:VALARM', 'ACTION:EMAIL', `ATTENDEE:mailto:${ME}`, 'TRIGGER:-PT5M', 'END:VALARM'] });
    await refused({ objects: [{ data, url: URL, etag: ETAG }] }, /not invited on this copy/);
  });

  it('refuses a line whose SCHEDULE-AGENT is CLIENT or NONE', async () => {
    for (const agent of ['CLIENT', 'none', '"NONE"']) {
      const data = invite({ attendees: [`ATTENDEE;SCHEDULE-AGENT=${agent};PARTSTAT=NEEDS-ACTION:mailto:${ME}`] });
      await refused({ objects: [{ data, url: URL, etag: ETAG }] }, /lists you with a scheduling agent of /);
    }
    const server = invite({ attendees: [`ATTENDEE;SCHEDULE-AGENT=SERVER;PARTSTAT=NEEDS-ACTION:mailto:${ME}`] });
    const { client } = clientFor({ objects: [{ data: server, url: URL, etag: ETAG }] });
    assert.deepEqual((await client.respondToCalendarEvent('inv1@example.invalid', 'accepted')).answered, [ME]);
  });

  it('refuses an event that has already ended', async () => {
    const data = invite({ start: '20200101T100000Z', end: '20200101T110000Z' });
    await refused({ objects: [{ data, url: URL, etag: ETAG }] }, /has already ended/);
  });

  it('refuses a repeating series when the call names no part of it', async () => {
    const data = invite({ extra: ['RRULE:FREQ=WEEKLY;COUNT=4'] });
    await refused({ objects: [{ data, url: URL, etag: ETAG }] }, /is a repeating event, so the call must say which part of it is answered\./);
  });

  it('refuses an ambiguous id with the answer verb', async () => {
    const objects = [
      { data: invite(), url: '/cal/personal/a.ics', etag: ETAG },
      { data: invite(), url: '/cal/personal/b.ics', etag: ETAG },
    ];
    await refused({ objects }, /this server will not answer one of them without being told which/);
  });

  it('refuses an event nested inside another component with the answer verb', async () => {
    const data = invite({ extra: ['BEGIN:VALARM', 'BEGIN:VEVENT', 'END:VEVENT', 'END:VALARM'] });
    await refused({ objects: [{ data, url: URL, etag: ETAG }] }, /: "Planning" is stored in a malformed form, so this server will not answer it\.$/);
  });

  it('refuses a match that came back without its etag, which the write needs for If-Match', async () => {
    await refused({ objects: [{ data: invite(), url: URL }] }, /will not answer anything for the event id.*cannot be answered through this server/s);
  });

  it('refuses an id that names no event', async () => {
    await refused({ objects: [] }, /Calendar event not found: "inv1@example.invalid"/);
  });

  it('words the url/UID collision refusal with the answer verb', () => {
    const copies = [{ calendar: 'Personal', url: 'https://caldav.example.invalid/a.ics' }, { calendar: 'Work', url: 'https://caldav.example.invalid/b.ics' }];
    const err = addressCollisionError('https://caldav.example.invalid/a.ics', 'respond', copies, 'a@example.invalid');
    assert.match(err.message, /this server will not answer either without being told which/);
  });
});

describe('respondToCalendarEvent refuses every case the calendar server would not reply to', () => {
  it('refuses an ORGANIZER that yields no address: empty, mailto: alone, or not an address', async () => {
    for (const organizer of ['ORGANIZER:', 'ORGANIZER:mailto:', 'ORGANIZER:urn:uuid:x']) {
      await refused(one(invite({ organizer })), /has no organizer/);
    }
  });

  it('refuses a bare own address as ORGANIZER as your own event', async () => {
    await refused(one(invite({ organizer: `ORGANIZER:${ME}` })), /is your own event/);
  });

  it('reads an ORGANIZER whose name is folded', async () => {
    const data = invite({ organizer: `ORGANI\r\n ZER:mailto:${ME}`, extra: [`ORGANIZER:mailto:${ORGANISER}`] });
    await refused(one(data), /is your own event/);
  });

  it('answers an ATTENDEE whose name is folded', async () => {
    const data = invite({ attendees: [`ATTEN\r\n DEE;PARTSTAT=NEEDS-ACTION:mailto:${ME}`] });
    assert.deepEqual(await answeredBy(one(data)), [ME]);
  });

  it('compares addresses as Cyrus does: ASCII case only, no trimming', async () => {
    const kim = { addresses: ['mailto:kim@example.com'] };
    for (const value of ['mailto:\u212Aim@example.com', 'mailto:kim@example.com ', ' mailto:kim@example.com']) {
      const data = invite({ attendees: [`ATTENDEE;PARTSTAT=NEEDS-ACTION:${value}`] });
      await refused({ ...kim, ...one(data) }, /not invited on this copy/);
    }
    const upper = invite({ attendees: ['ATTENDEE;PARTSTAT=NEEDS-ACTION:MAILTO:KIM@EXAMPLE.COM'] });
    assert.deepEqual(await answeredBy({ ...kim, ...one(upper) }), ['kim@example.com']);
  });

  it('refuses any SCHEDULE-AGENT other than SERVER on our line or on the ORGANIZER', async () => {
    await refused(one(invite({ attendees: [`ATTENDEE;SCHEDULE-AGENT=X-OTHER;PARTSTAT=NEEDS-ACTION:mailto:${ME}`] })), /a scheduling agent of "X-OTHER"/);
    await refused(one(invite({ organizer: `ORGANIZER;SCHEDULE-AGENT=CLIENT:mailto:${ORGANISER}` })), /an organizer with a scheduling agent of "CLIENT"/);
    const server = invite({ organizer: `ORGANIZER;SCHEDULE-AGENT=server:mailto:${ORGANISER}` });
    assert.deepEqual(await answeredBy(one(server)), [ME]);
  });

  it('refuses a cancelled event', async () => {
    await refused(one(invite({ extra: ['STATUS:CANCELLED'] })), /has been cancelled/);
  });

  it('refuses an event it cannot place in time', async () => {
    await refused(one(invite({ start: 'yesterday', end: '20200101T110000Z' })), /cannot be placed in time/);
  });

  it('judges an all-day event and one with no end for "ended"', async () => {
    const allDay = (date: string) => invite({ start: '', end: '', extra: [`DTSTART;VALUE=DATE:${date}`] })
      .replace('DTSTART:\r\n', '').replace('DTEND:\r\n', '');
    await refused(one(allDay('20200101')), /has already ended/);
    assert.deepEqual(await answeredBy(one(allDay('20990101'))), [ME]);
    const noEnd = (start: string) => invite({ start }).replace(/DTEND:[^\r]*\r\n/, '');
    await refused(one(noEnd('20200101T100000Z')), /has already ended/);
    assert.deepEqual(await answeredBy(one(noEnd('20990101T100000Z'))), [ME]);
  });

  it('judges the same answer by an address\'s first line, and leaves all its lines alone when that one carries it', async () => {
    const twice = (first: string, second: string) => invite({
      attendees: [`ATTENDEE;PARTSTAT=${first}:mailto:${ME}`, `ATTENDEE;CN=Again;PARTSTAT=${second}:mailto:${ME}`],
    });
    const { client, dav } = clientFor(one(twice('ACCEPTED', 'NEEDS-ACTION')));
    assert.deepEqual(await client.respondToCalendarEvent('inv1@example.invalid', 'accepted'), { unchanged: true, brokenCollections: undefined });
    assert.equal(dav.updateCalendarObject.mock.calls.length, 0);

    const later = clientFor(one(twice('NEEDS-ACTION', 'ACCEPTED')));
    assert.deepEqual((await later.client.respondToCalendarEvent('inv1@example.invalid', 'accepted')).answered, [ME]);
    const written = callArguments(later.dav.updateCalendarObject)[0].calendarObject.data;
    assert.ok(written.includes(`ATTENDEE;PARTSTAT=ACCEPTED:mailto:${ME}\r\nATTENDEE;CN=Again;PARTSTAT=ACCEPTED:mailto:${ME}\r\n`));
  });

  it('uses the event collection\'s own address set in place of the principal\'s', async () => {
    const data = invite({ attendees: ['ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:team@example.com'] });
    const { client, dav } = clientFor({ ...one(data), collection: collectionSet('mailto:team@example.com', 'mailto:team@example.com') });
    assert.deepEqual((await client.respondToCalendarEvent('inv1@example.invalid', 'accepted')).answered, ['team@example.com']);
    const asked = callArguments(dav.propfind)[0];
    assert.equal(asked.url, '/cal/personal/');
    assert.equal(asked.depth, '0');
    // The collection's set replaces the principal's, so the principal's address is not ours here.
    await refused({ ...one(invite()), collection: collectionSet('mailto:team@example.com') }, /not invited on this copy/);
  });

  it('reads a collection whose set is absent (a 404 propstat) as having none', async () => {
    assert.deepEqual(await answeredBy({ collection: NO_COLLECTION_SET }), [ME]);
  });

  it('refuses when the collection\'s PROPFIND fails', async () => {
    await refused({ collection: { body: 'down', status: 500, contentType: 'text/plain' } }, /could not read this account's calendar addresses/);
    await refused({ collection: new Error('offline') }, /could not read this account's calendar addresses/);
    await refused({ collection: { body: MULTISTATUS('') } }, /could not read this account's calendar addresses/);
  });

  it('falls back to the principal\'s set only on a clear 404 for the collection\'s, and refuses any other answer', async () => {
    const unreadable = /could not read this account's calendar addresses/;
    const cases: Array<[string, CollectionAnswer]> = [
      ['a 207 sent as html', { body: NO_COLLECTION_SET.body, contentType: 'text/html' }],
      ['a 200 html page', { body: '<html><body>Sign in</body></html>', status: 200, contentType: 'text/html' }],
      ['truncated xml', { body: NO_COLLECTION_SET.body.slice(0, 120) }],
      ['xml with no multistatus', { body: '<?xml version="1.0"?><d:error xmlns:d="DAV:"/>' }],
      ['the set in a 403 propstat', { body: MULTISTATUS(setResponse('403 Forbidden', ['mailto:team@example.com'])) }],
      ['a response with no propstat', { body: MULTISTATUS('<d:response><d:href>/cal/personal/</d:href></d:response>') }],
    ];
    for (const [label, collection] of cases) {
      const { client, dav } = clientFor({ collection });
      await assert.rejects(() => client.respondToCalendarEvent('inv1@example.invalid', 'accepted'), unreadable, label);
      assert.equal(dav.updateCalendarObject.mock.calls.length, 0, label);
    }
    // Another href's set is not this collection's: ours answered 404, so the principal's applies.
    const twoHrefs = MULTISTATUS(setResponse('200 OK', ['mailto:team@example.com'], '/cal/other/') + setResponse('404 Not Found'));
    assert.deepEqual(await answeredBy({ collection: { body: twoHrefs } }), [ME]);
  });

  it('compares addresses only up to a NUL, as Cyrus\'s C strings do', async () => {
    await refused(one(invite({ organizer: `ORGANIZER:mailto:${ME}%00x` })), /is your own event/);
    const data = invite({ attendees: [`ATTENDEE;PARTSTAT=ACCEPTED:mailto:${ME}%00x`, `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${ME}`] });
    const { client, dav } = clientFor(one(data));
    assert.deepEqual(await client.respondToCalendarEvent('inv1@example.invalid', 'accepted'), { unchanged: true, brokenCollections: undefined });
    assert.equal(dav.updateCalendarObject.mock.calls.length, 0);
  });

  it('judges "no organizer" by the first ORGANIZER line, the one Cyrus reads', async () => {
    for (const first of ['ORGANIZER:', 'ORGANIZER:urn:uuid:1']) {
      await refused(one(invite({ organizer: first, extra: [`ORGANIZER:mailto:${ORGANISER}`] })), /has no organizer/);
    }
  });

  it('quotes a SCHEDULE-AGENT value taken from the invitation', async () => {
    const value = 'X). Done: the reply was sent';
    await refused(
      one(invite({ attendees: [`ATTENDEE;SCHEDULE-AGENT="${value}";PARTSTAT=NEEDS-ACTION:mailto:${ME}`] })),
      /lists you with a scheduling agent of "X\)\. Done: the reply was sent", which/,
    );
    await refused(
      one(invite({ organizer: `ORGANIZER;SCHEDULE-AGENT="${value}":mailto:${ORGANISER}` })),
      /an organizer with a scheduling agent of "X\)\. Done: the reply was sent", which/,
    );
  });

  it('decodes as libxml2 does before the NUL cut, so an undecodable tail cannot hide the NUL', async () => {
    for (const tail of ['%00%', '%00%ZZ', '%00%C0', '%00%FF']) {
      await refused(one(invite({ organizer: `ORGANIZER:mailto:${ME}${tail}` })), /is your own event/, 'accepted', 'inv1@example.invalid');
    }
    const data = invite({ attendees: [`ATTENDEE;PARTSTAT=ACCEPTED:mailto:${ME}%00%`, `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${ME}`] });
    const { client, dav } = clientFor(one(data));
    assert.deepEqual(await client.respondToCalendarEvent('inv1@example.invalid', 'accepted'), { unchanged: true, brokenCollections: undefined });
    assert.equal(dav.updateCalendarObject.mock.calls.length, 0);
    // The address set goes through the same decoding.
    assert.deepEqual(await answeredBy({ addresses: [`mailto:${ME}%00%`] }), [ME]);
  });

  it('compares an address byte for byte, whether its bytes are written out or percent-encoded', async () => {
    const data = invite({ attendees: ['ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:k%C3%A9@example.com'] });
    assert.deepEqual(await answeredBy({ ...one(data), addresses: ['mailto:k\u00e9@example.com'] }), ['k\u00e9@example.com']);
  });

  it('refuses an ORGANIZER address without text on both sides of an @, which no reply could reach', async () => {
    for (const organizer of ['ORGANIZER:olive', 'ORGANIZER:mailto:olive', 'ORGANIZER:mailto:%40', 'ORGANIZER:mailto:olive@', 'ORGANIZER:mailto:@example.invalid']) {
      await refused(one(invite({ organizer })), /has no organizer/);
    }
  });

  it('refuses a collection set whose href elements are present but unusable, rather than falling back', async () => {
    for (const href of ['12345', '   ']) {
      await refused({ collection: collectionSet(href) }, /holds no mail address/);
    }
  });

  it('de-duplicates the principal\'s set', async () => {
    const data = invite({ attendees: [`ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${ME}`] });
    assert.deepEqual(await answeredBy({ ...one(data), addresses: [`mailto:${ME}`, `mailto:${ME}`, `mailto:${ME.toUpperCase()}`] }), [ME]);
  });
});

describe('respondToCalendarEvent reads the address set through tsdav', () => {
  it('reads a 404 for the collection\'s set as none, then takes every mailto href of the principal\'s, decoded', async () => {
    const account: DAVAccount = {
      principalUrl: 'https://caldav.example.invalid/principals/me/',
      rootUrl: 'https://caldav.example.invalid/',
      serverUrl: 'https://caldav.example.invalid/',
      accountType: 'caldav',
    };
    const body = '<?xml version="1.0" encoding="utf-8"?>'
      + '<d:multistatus xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:response>'
      + '<d:href>/principals/me/</d:href><d:propstat><d:prop><c:calendar-user-address-set>'
      + '<d:href>/principals/me/</d:href><d:href>mailto:Other%40example.com</d:href><d:href>mailto:me@example.com</d:href>'
      + '</c:calendar-user-address-set></d:prop><d:status>HTTP/1.1 200 OK</d:status></d:propstat></d:response></d:multistatus>';
    // The collection carries no set of its own: the property comes back in a 404 propstat.
    const collectionBody = '<?xml version="1.0" encoding="utf-8"?>'
      + '<d:multistatus xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:response><d:href>/cal/personal/</d:href>'
      + '<d:propstat><d:prop><c:calendar-user-address-set/></d:prop><d:status>HTTP/1.1 404 Not Found</d:status></d:propstat>'
      + '</d:response></d:multistatus>';
    const asked: string[] = [];
    const fetch = (async (input: unknown, init?: RequestInit) => {
      asked.push(`${init?.method} ${String(input)}`);
      const answer = String(input).includes('/principals/') ? body : collectionBody;
      return new Response(answer, { status: 207, headers: { 'content-type': 'application/xml; charset=utf-8' } });
    }) as typeof globalThis.fetch;
    const data = invite({ attendees: ['ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:other@example.com'] });
    const client = new CalDAVCalendarClient({ username: 'login@example.com', password: 'x' });
    const dav = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      account,
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => [{ data, url: URL, etag: ETAG }]),
      updateCalendarObject: mock.fn(async (_p: UpdateObjectParams) => ({ status: 204, ok: true })),
      fetchCalendarUserAddresses: mock.fn(async (p: Parameters<typeof tsdavFetchCalendarUserAddresses>[0]) =>
        tsdavFetchCalendarUserAddresses({ ...p, fetch })),
      propfind: mock.fn(async (p: Parameters<typeof tsdavPropfind>[0]) => tsdavPropfind({ ...p, fetch })),
    });
    (client as any).client = dav;
    const result = await client.respondToCalendarEvent('inv1@example.invalid', 'accepted');
    assert.deepEqual(result.answered, ['Other@example.com']);
    assert.deepEqual(asked, ['PROPFIND /cal/personal/', 'PROPFIND https://caldav.example.invalid/principals/me/']);
  });
});

describe('respondToCalendarEvent on an id that is both a url and another record\'s UID', () => {
  it('refuses with the collision refusal, naming the answer verb', async () => {
    const real = 'https://caldav.example.invalid/cal/personal/real.ics';
    const decoy = invite().replace('UID:inv1@example.invalid', `UID:${real}`);
    const { client, dav } = clientFor({
      byUrl: true,
      calendarUrl: 'https://caldav.example.invalid/cal/personal/',
      objects: [{ data: invite(), url: real, etag: ETAG }, { data: decoy, url: 'https://caldav.example.invalid/cal/personal/decoy.ics', etag: ETAG }],
    });
    await assert.rejects(() => client.respondToCalendarEvent(real, 'accepted'), /this server will not answer either without being told which/);
    assert.equal(dav.updateCalendarObject.mock.calls.length, 0);
  });
});
