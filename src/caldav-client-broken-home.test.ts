import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import {
  FIXTURE_ETAG, type CreateObjectParams, type DeleteObjectParams, type FetchObjectsParams,
  type UpdateObjectParams,
} from './testing/caldav-client-helpers.js';
import {
  BROKEN_COLLECTION_URL, FAILED_RESPONSE_ENTRY, healthyCalendarEntry, HOME_LISTING_HOME_URL, homeListing,
  homeListingEntry, makeHomeListingDAVClient,
} from './testing/caldav-client-home-listing.js';

/** The failure form where the element succeeded and its propstat did not, so the props are gone. */
const FAILED_PROPSTAT_ENTRY = homeListingEntry(
  '/dav/calendars/user/probe/wobbly/',
  '<D:propstat><D:prop><D:resourcetype/><D:displayname/></D:prop>' +
    '<D:status>HTTP/1.1 403 Forbidden</D:status></D:propstat>',
);

// A broken entry inside the calendar home's own listing (#136). Every fixture here is RAW
// multistatus XML run through tsdav's real parser, for the reason given above
// HOME_LISTING_HOME_URL in src/testing/caldav-client-home-listing.ts:
// tsdav drops the broken entry from its calendar list.
describe('CalDAVCalendarClient broken calendar-home entries (#136)', () => {
  const EVENT_ICAL = [
    'BEGIN:VCALENDAR',
    'BEGIN:VEVENT',
    'UID:borrowed@fm',
    'DTSTART:20270305T090000Z',
    'DTEND:20270305T100000Z',
    'SUMMARY:Standup',
    'END:VEVENT',
    'END:VCALENDAR',
  ].join('\r\n');

  function clientWith(homeListingXml: string, rest: Record<string, unknown> = {}) {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const dav = makeHomeListingDAVClient(homeListingXml, {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
      ...rest,
    } as any);
    (client as any).client = dav;
    return { client, dav };
  }

  const ONE_HEALTHY_ONE_FAILED_RESPONSE = homeListing(
    healthyCalendarEntry('/dav/calendars/user/probe/personal/', 'Personal'),
    FAILED_RESPONSE_ENTRY,
  );
  const ONE_HEALTHY_ONE_FAILED_PROPSTAT = homeListing(
    healthyCalendarEntry('/dav/calendars/user/probe/personal/', 'Personal'),
    FAILED_PROPSTAT_ENTRY,
  );

  // ---- the two forms a failure takes in the parsed entries ----

  it('names a collection whose response element came back non-2xx', async () => {
    const { client } = clientWith(ONE_HEALTHY_ONE_FAILED_RESPONSE);

    const listed = await client.getCalendars();
    assert.deepEqual(listed.calendars.map(c => c.displayName), ['Personal']);
    assert.deepEqual(listed.brokenCollections, [BROKEN_COLLECTION_URL]);
  });

  it('names a collection whose propstat failed, leaving it with no resourcetype', async () => {
    // The OTHER shape, and the reason the predicate is not just a status test: this element is
    // 207/200 at the response level. tsdav's reducer takes properties from 2xx propstats only,
    // so a 403 propstat leaves the entry with its properties gone — the same information loss
    // as an outright failed response, arriving with a healthy-looking status.
    const { client } = clientWith(ONE_HEALTHY_ONE_FAILED_PROPSTAT);

    const listed = await client.getCalendars();
    assert.deepEqual(listed.calendars.map(c => c.displayName), ['Personal']);
    assert.deepEqual(listed.brokenCollections, [BROKEN_COLLECTION_URL]);
  });

  // ---- the false-positive pin ----

  it('flags nothing on a healthy listing carrying non-calendar collections and a 404 propstat', async () => {
    // Everything a real Fastmail calendar home holds beside its calendars, plus the one shape
    // most likely to be misread as a failure: a multi-propstat element where the 200 half
    // carries resourcetype and the 404 half reports a property the server does not have. If any
    // of these tripped the detection, every account would carry a note on every call.
    const healthyEverything = homeListing(
      healthyCalendarEntry('/dav/calendars/user/probe/personal/', 'Personal'),
      // A hidden task collection: a real calendar that list_calendars filters out by name.
      healthyCalendarEntry('/dav/calendars/user/probe/tasks/', 'DEFAULT_TASK_CALENDAR_NAME'),
      // Scheduling inbox/outbox: collections with a resourcetype that is not `calendar`.
      homeListingEntry(
        '/dav/calendars/user/probe/inbox/',
        '<D:propstat><D:prop><D:resourcetype><D:collection/><C:schedule-inbox/></D:resourcetype>' +
          '</D:prop><D:status>HTTP/1.1 200 OK</D:status></D:propstat>',
      ),
      homeListingEntry(
        '/dav/calendars/user/probe/outbox/',
        '<D:propstat><D:prop><D:resourcetype><D:collection/><C:schedule-outbox/></D:resourcetype>' +
          '</D:prop><D:status>HTTP/1.1 200 OK</D:status></D:propstat>',
      ),
      // An ordinary calendar whose ctag the server does not carry: 200 for the properties it
      // has, 404 for the one it does not. A per-property miss is not a failed collection.
      homeListingEntry(
        '/dav/calendars/user/probe/shared/',
        '<D:propstat><D:prop><D:resourcetype><D:collection/><C:calendar/></D:resourcetype>' +
          '<D:displayname>Shared</D:displayname></D:prop><D:status>HTTP/1.1 200 OK</D:status></D:propstat>' +
          '<D:propstat><D:prop><CS:getctag/></D:prop><D:status>HTTP/1.1 404 Not Found</D:status></D:propstat>',
      ),
    );
    const { client } = clientWith(healthyEverything);

    const listed = await client.getCalendars();
    assert.deepEqual(listed.calendars.map(c => c.displayName), ['Personal', 'Shared']);
    assert.equal(listed.brokenCollections, undefined);
  });

  // ---- caching ----

  it('does not cache a list built while a collection was broken', async () => {
    const { client, dav } = clientWith(ONE_HEALTHY_ONE_FAILED_RESPONSE);

    const first = await client.getCalendars();
    const second = await client.getCalendars();

    assert.deepEqual(first.brokenCollections, [BROKEN_COLLECTION_URL]);
    // The SECOND call still discloses it, which is the point: caching would have answered
    // from the short list with no note at all, for the life of the process.
    assert.deepEqual(second.brokenCollections, [BROKEN_COLLECTION_URL]);
    assert.equal(dav.fetchCalendars.mock.callCount(), 2);
  });

  it('still caches a healthy list', async () => {
    // The other half of the rule. Re-discovering on every call is the cost of a broken entry,
    // not the new normal.
    const { client, dav } = clientWith(
      homeListing(healthyCalendarEntry('/dav/calendars/user/probe/personal/', 'Personal')),
    );

    await client.getCalendars();
    const second = await client.getCalendars();

    assert.equal(dav.fetchCalendars.mock.callCount(), 1);
    // And the cached answer discloses nothing, because nothing was broken when it was built —
    // a cached list is by construction a list with no broken entry beside it.
    assert.equal(second.brokenCollections, undefined);
  });

  it('reads the home listing tsdav parsed rather than asking a second time', async () => {
    // The premise the whole mechanism rests on: one PROPFIND of the calendar home, whose
    // answer serves both the calendar list and the detection. A second request could disagree
    // with the first in either direction.
    const { client, dav } = clientWith(ONE_HEALTHY_ONE_FAILED_RESPONSE);

    const listed = await client.getCalendars();

    assert.deepEqual(listed.brokenCollections, [BROKEN_COLLECTION_URL]);
    assert.deepEqual(
      dav.requestedUrls.filter((u: string) => u === HOME_LISTING_HOME_URL),
      [HOME_LISTING_HOME_URL],
      'the calendar home was requested more than once, so the detection is not reading the answer the list was built from',
    );
  });

  // ---- the read tools ----

  it('lists events from the calendars that did list, carrying the broken path', async () => {
    const { client } = clientWith(ONE_HEALTHY_ONE_FAILED_RESPONSE, {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => [
        { data: EVENT_ICAL, url: '/dav/calendars/user/probe/personal/borrowed.ics', etag: FIXTURE_ETAG },
      ]),
    });

    const { events, total, brokenCollections } = await client.getCalendarEvents(
      undefined, 50, '2027-03-01T00:00:00Z', '2027-03-10T00:00:00Z',
    );

    assert.equal(total, 1);
    assert.equal(events[0].title, 'Standup');
    assert.deepEqual(brokenCollections, [BROKEN_COLLECTION_URL]);
  });

  it('returns an event found elsewhere, carrying the broken path', async () => {
    const { client } = clientWith(ONE_HEALTHY_ONE_FAILED_RESPONSE, {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => [
        { data: EVENT_ICAL, url: '/dav/calendars/user/probe/personal/borrowed.ics', etag: FIXTURE_ETAG },
      ]),
    });

    const { event, brokenCollections } = await client.getCalendarEventById('borrowed@fm');

    assert.equal(event.title, 'Standup');
    assert.deepEqual(brokenCollections, [BROKEN_COLLECTION_URL]);
  });

  // The AMBIGUITY refusal counts records across the whole account too, so it needs the clause for
  // exactly the reason the not-found error below does: an unsearched collection may hold a third
  // copy, and "names 2 records in this account" is a complete-sounding answer to a question
  // nothing could answer completely.
  it('names the broken path in an ambiguous-id refusal, so the COUNT is not read as complete', async () => {
    const twoHealthyOneFailed = homeListing(
      healthyCalendarEntry('/dav/calendars/user/probe/personal/', 'Personal'),
      healthyCalendarEntry('/dav/calendars/user/probe/work/', 'Work'),
      FAILED_RESPONSE_ENTRY,
    );
    for (const [tool, call] of [
      ['update', (c: CalDAVCalendarClient) => c.updateCalendarEvent('borrowed@fm', { title: 'X' })],
      ['delete', (c: CalDAVCalendarClient) => c.deleteCalendarEvent('borrowed@fm')],
    ] as Array<[string, (c: CalDAVCalendarClient) => Promise<unknown>]>) {
      const { client } = clientWith(twoHealthyOneFailed, {
        fetchCalendarObjects: mock.fn(async (p: FetchObjectsParams) => [{
          data: EVENT_ICAL,
          url: `${(p.calendar as { url: string }).url}borrowed.ics`,
          etag: FIXTURE_ETAG,
        }]),
      });

      await assert.rejects(call(client), (err: Error) => {
        assert.match(err.message, /names 2 records in this account/, tool);
        assert.match(err.message, /a collection in the calendar list failed to list/, tool);
        assert.ok(err.message.includes(BROKEN_COLLECTION_URL), `${tool}: ${err.message}`);
        return true;
      });
    }
  });

  it('names the broken path in a not-found error, so the id is not blamed alone', async () => {
    const { client } = clientWith(ONE_HEALTHY_ONE_FAILED_RESPONSE);

    await assert.rejects(
      () => client.getCalendarEventById('missing@fm'),
      (err: Error) => {
        assert.match(err.message, /Calendar event not found: "missing@fm"/);
        assert.match(err.message, /a collection in the calendar list failed to list/);
        assert.ok(err.message.includes(BROKEN_COLLECTION_URL), err.message);
        return true;
      },
    );
  });

  it('answers a caller who names the broken collection with the healthy names and that path', async () => {
    // The name is destroyed by the failure, so there is nothing to match on and no way to tell
    // this from a typo — which is why the not-found error has to carry both facts.
    const { client } = clientWith(ONE_HEALTHY_ONE_FAILED_RESPONSE);

    await assert.rejects(
      () => client.getCalendarEvents(BROKEN_COLLECTION_URL, 50, '2027-03-01', '2027-03-10'),
      (err: Error) => {
        assert.equal(err.name, 'InvalidInputError');
        assert.match(err.message, /Calendar not found/);
        assert.match(err.message, /Available calendars: "Personal"/);
        assert.match(err.message, /a collection in the calendar list failed to list/);
        assert.ok(err.message.includes(BROKEN_COLLECTION_URL), err.message);
        return true;
      },
    );
  });

  // ---- the write tools ----

  it('refuses a create targeting the broken path, naming it', async () => {
    const { client, dav } = clientWith(ONE_HEALTHY_ONE_FAILED_RESPONSE, {
      createCalendarObject: mock.fn(async (_p: CreateObjectParams) => ({ ok: true, status: 201 })),
    });

    await assert.rejects(
      () => client.createCalendarEvent({
        calendarId: BROKEN_COLLECTION_URL,
        title: 'Nope',
        start: '2027-03-05T09:00:00Z',
        end: '2027-03-05T10:00:00Z',
      }),
      (err: Error) => {
        assert.equal(err.name, 'InvalidInputError');
        assert.match(err.message, /a collection in the calendar list failed to list/);
        assert.ok(err.message.includes(BROKEN_COLLECTION_URL), err.message);
        return true;
      },
    );
    assert.equal((dav as any).createCalendarObject.mock.callCount(), 0, 'nothing may be written to a collection that failed to list');
  });

  it('writes to a healthy calendar and reports the broken path', async () => {
    const { client, dav } = clientWith(ONE_HEALTHY_ONE_FAILED_RESPONSE, {
      createCalendarObject: mock.fn(async (_p: CreateObjectParams) => ({ ok: true, status: 201 })),
    });

    const result = await client.createCalendarEvent({
      calendarId: 'Personal',
      title: 'Standup',
      start: '2027-03-05T09:00:00Z',
      end: '2027-03-05T10:00:00Z',
    });

    assert.ok(result.eventId);
    assert.deepEqual(result.brokenCollections, [BROKEN_COLLECTION_URL]);
    assert.equal((dav as any).createCalendarObject.mock.callCount(), 1);
  });

  it('updates the copy it found and names the collection it could not check', async () => {
    const { client, dav } = clientWith(ONE_HEALTHY_ONE_FAILED_RESPONSE, {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => [
        { data: EVENT_ICAL, url: '/dav/calendars/user/probe/personal/borrowed.ics', etag: FIXTURE_ETAG },
      ]),
      updateCalendarObject: mock.fn(async (_p: UpdateObjectParams) => ({ ok: true, status: 204 })),
    });

    const result = await client.updateCalendarEvent('borrowed@fm', { title: 'Renamed' });

    assert.equal(result.eventId, 'borrowed@fm');
    assert.equal((dav as any).updateCalendarObject.mock.callCount(), 1, 'a broken collection must not block every calendar write');
    assert.deepEqual(result.brokenCollections, [BROKEN_COLLECTION_URL]);
  });

  it('deletes the copy it found and names the collection it could not check', async () => {
    const { client, dav } = clientWith(ONE_HEALTHY_ONE_FAILED_RESPONSE, {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => [
        { data: EVENT_ICAL, url: '/dav/calendars/user/probe/personal/borrowed.ics', etag: FIXTURE_ETAG },
      ]),
      deleteCalendarObject: mock.fn(async (_p: DeleteObjectParams) => ({ ok: true, status: 204 })),
    });

    const result = await client.deleteCalendarEvent('borrowed@fm');

    assert.equal((dav as any).deleteCalendarObject.mock.callCount(), 1);
    assert.deepEqual(result.brokenCollections, [BROKEN_COLLECTION_URL]);
  });

  // ---- what is NOT this failure class ----

  it('still throws on a non-multistatus body, rather than blaming one collection', async () => {
    // #100's case: the home itself did not answer. tsdav turns a non-multistatus body into ONE
    // pseudo-entry whose href is the request URL — the home, not a child of it — so this must
    // reach the whole-discovery failure and never be reported as one broken child.
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    (client as any).client = makeHomeListingDAVClient(
      '',
      { fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []) },
      {
        homeResponse: () => new Response('<html>gateway timeout</html>', {
          status: 504,
          statusText: 'Gateway Timeout',
          headers: { 'content-type': 'text/html' },
        }),
      },
    );

    await assert.rejects(
      () => client.getCalendars(),
      /discover calendars: server returned 504/,
    );
  });

  it('still throws when the failed entry IS the calendar home', async () => {
    // A multistatus whose one failed element is the home's own href. The home is not a
    // collection inside itself, so this is a whole-discovery failure, not one broken child.
    const { client } = clientWith(
      '<?xml version="1.0" encoding="utf-8"?>' +
      '<D:multistatus xmlns:D="DAV:">' +
      '<D:response><D:href>/dav/calendars/user/probe/</D:href>' +
      '<D:status>HTTP/1.1 503 Service Unavailable</D:status></D:response>' +
      '</D:multistatus>',
    );

    await assert.rejects(
      () => client.getCalendars(),
      /discover calendars: server returned 503/,
    );
  });

  it('still throws on a response element carrying no href at all', async () => {
    // Nothing places such an entry anywhere, least of all under the calendar home, so it is not
    // attributable to one collection — and it leaves no calendars, so discovery fails whole.
    const { client } = clientWith(
      '<?xml version="1.0" encoding="utf-8"?>' +
      '<D:multistatus xmlns:D="DAV:">' +
      '<D:response><D:status>HTTP/1.1 500 Internal Server Error</D:status></D:response>' +
      '</D:multistatus>',
    );

    await assert.rejects(
      () => client.getCalendars(),
      /discover calendars: server returned 500/,
    );
  });

  it('still throws when the home listing carries only a broken collection', async () => {
    // Zero healthy calendars is not something to answer around: it goes through the existing
    // empty-list guard, because an empty result would read as "there are no events". That
    // guard's status-checked re-ask is depth 1, so what surfaces is the broken child's own
    // status rather than the generic "listed no calendar collections" sentence — which is the
    // sharper of the two, and the point is only that it throws.
    const { client } = clientWith(homeListing(FAILED_RESPONSE_ENTRY));

    await assert.rejects(
      () => client.getCalendars(),
      /discover calendars: server returned 507/,
    );
  });

  it('still fails the whole call when a calendar that LISTED then fails on read', async () => {
    // The other failure class, and it is deliberately unchanged: a collection that answered for
    // itself and then broke has no "rest of it" to answer from, so the call errors rather than
    // returning a partial listing under a note.
    const { client } = clientWith(
      homeListing(healthyCalendarEntry('/dav/calendars/user/probe/personal/', 'Personal')),
      {
        fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => {
          throw new Error('calendar-query failed: 503 Service Unavailable');
        }),
      },
    );

    await assert.rejects(
      () => client.getCalendarEvents(undefined, 50, '2027-03-01', '2027-03-10'),
      /calendar-query failed: 503 Service Unavailable/,
    );
  });
});
