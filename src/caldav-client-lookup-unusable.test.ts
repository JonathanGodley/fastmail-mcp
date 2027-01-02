import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { calendarMultiGet as tsdavCalendarMultiGet } from 'tsdav';
import type { DAVCalendarObject } from 'tsdav';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import {
  type DeleteObjectParams, type FetchObjectsParams, type UpdateObjectParams,
} from './testing/caldav-client-helpers.js';
import { davXmlResponse } from './testing/caldav-client-home-listing.js';

// ============================================================
// Targeted event lookup (#137)
// ============================================================

describe('CalDAVCalendarClient event lookup', () => {
  // ABSOLUTE collection URLs throughout this block, unlike the '/cal/personal/' shorthand the
  // older fixtures use, because the url form of an event id is resolved by MATCHING it against
  // a discovered calendar — on origin AND path segments — rather than by fetching what the
  // caller typed. Neither half of that comparison exists for a bare relative path, so a
  // shorthand fixture cannot exercise the confinement at all.
  const PERSONAL_URL = 'https://caldav.example.invalid/dav/calendars/user/probe/personal/';

  // `withheldFrom` models a server whose `calendar-data` propstat failed on one path (#239): the
  // store still matches on the stored UID, and that path's answer carries `withheldAs` (tsdav's
  // `undefined` for a failed propstat, `{}` for an empty `<c:calendar-data/>`) as its data.
  // `etagWithheldFrom` does the same for the `getetag` propstat.
  type StoredObject = {
    data?: string; url: string; etag?: string;
    withheldFrom?: 'query' | 'fetch' | 'both'; withheldAs?: unknown; etagWithheldFrom?: 'query' | 'fetch';
  };

  function eventIcal(uid: string, summary = 'Meeting'): string {
    return [
      'BEGIN:VCALENDAR',
      'VERSION:2.0',
      'BEGIN:VEVENT',
      'UID:' + uid,
      'DTSTART:20260401T100000Z',
      'DTEND:20260401T110000Z',
      'SUMMARY:' + summary,
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
  }

  /** The UID a `fetchCalendarObjects({ filters })` call is asking for, read off the filter. */
  function uidInFilter(filters: unknown): string | undefined {
    const first = Array.isArray(filters) ? (filters as any[])[0] : undefined;
    return first?.['comp-filter']?.['comp-filter']?.['prop-filter']?.['text-match']?._text;
  }

  /**
   * A `fetchCalendarObjects` stand-in that answers the way a CalDAV server does, so one fake
   * serves both halves of the lookup: a FILTERED query returns the objects in that collection
   * whose UID equals the filter's text — matched ASCII-case-INSENSITIVELY, which is what the
   * live account was measured doing under the default collation (see
   * scripts/probes/calendar-uid-query.probe.mjs) — and an ADDRESSED fetch returns whichever of
   * them sit at the urls asked for.
   *
   * A call carrying NEITHER is answered with the whole collection.
   */
  function makeObjectStore(byCalendarUrl: Record<string, StoredObject[]>) {
    return mock.fn(async (params: FetchObjectsParams) => {
      const objects = byCalendarUrl[(params.calendar as { url?: string })?.url ?? ''] ?? [];
      const answer = (path: 'query' | 'fetch') => ({ withheldFrom, withheldAs, etagWithheldFrom, ...o }: StoredObject) => ({
        ...o,
        ...(withheldFrom === path || withheldFrom === 'both' ? { data: withheldAs } : {}),
        ...(etagWithheldFrom === path ? { etag: undefined } : {}),
      }) as DAVCalendarObject;
      const objectUrls = (params as { objectUrls?: string[] }).objectUrls;
      if (objectUrls) return objects.filter(o => objectUrls.includes(o.url)).map(answer('fetch'));
      const uid = uidInFilter((params as { filters?: unknown }).filters);
      if (uid === undefined) return objects.map(answer('query'));
      return objects.filter(o => {
        const stored = /^UID:(.*)$/m.exec(o.data ?? '')?.[1]?.trim() ?? '';
        return stored.toLowerCase() === uid.toLowerCase();
      }).map(answer('query'));
    });
  }

  function makeLookupClient(
    calendars: Array<{ displayName?: unknown; url?: unknown }>,
    byCalendarUrl: Record<string, StoredObject[]>,
  ) {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const fetchCalendarObjects = makeObjectStore(byCalendarUrl);
    const mockDAVClient = makeMockDAVClient(calendars, {
      fetchCalendarObjects,
      updateCalendarObject: mock.fn(async (_p: UpdateObjectParams) => ({ status: 200 })),
      deleteCalendarObject: mock.fn(async (_p: DeleteObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient, fetchCalendarObjects };
  }

  const onePersonalEvent = (): Record<string, StoredObject[]> => ({
    [PERSONAL_URL]: [{ data: eventIcal('solo@fm'), url: PERSONAL_URL + 'solo.ics', etag: '"etag-solo"' }],
  });

  /** A call's rejection, or undefined when it resolved, so a no-write assertion can run first. */
  const outcome = (call: Promise<unknown>) => call.then(() => undefined, (err: unknown) => err as Error);

  // The refusal for a record matched to the id that did not come back whole (#239), written out
  // in full so each test pins the whole text.
  const unreadableLead = (id: string, action: string) =>
    `This server will not ${action} anything for the event id "${id}". Nothing was changed.`;
  const MISSING = 'its event data, an event with an id, or its entity tag';
  const matchedPart = (copies: string, count = 1) => count === 1
    ? ` It matched a record that came back missing its url, ${MISSING}: ${copies}.`
    : ` It matched ${count} records, each of which came back missing its url, ${MISSING}: ${copies}.`;
  const RETRY = ' Retry the call: this refusal lifts if what was missing comes back. A record stored without it cannot be updated or deleted through this server.';
  const unreadableRetryText = (id: string, action: string, copies: string, count = 1) =>
    unreadableLead(id, action) + matchedPart(copies, count) + RETRY;
  /** The record the caller's url addresses came back incomplete: no handle at all. */
  const unreadableAtUrlText = (id: string, action: string, copy: string) => unreadableLead(id, action)
    + ` The record at that url came back missing ${MISSING}: ${copy}.` + RETRY;
  /** get_calendar_event where the id matched only records it could not use (#239). */
  const unusableMatchText = (id: string, copies: string) =>
    `The event id "${id}" matched a record this server could not use as this event: ${copies}. `
    + 'A retry helps only if the server failed to send the record whole.';

  it('does not use a resource whose url does not parse as a url, matched by UID', async () => {
    const { client } = makeLookupClient([{ displayName: 'Personal', url: PERSONAL_URL }], {
      [PERSONAL_URL]: [{ data: eventIcal('odd-url@fm', 'Odd'), url: 'http://[', etag: '"e"' }],
    });
    await assert.rejects(client.getCalendarEventById('odd-url@fm'), {
      message: 'The event id "odd-url@fm" found no record this server could use as this event: the server answered the read of a calendar with a record '
        + 'at an address that was not asked for or is not inside that calendar: "Personal" (at an address not inside that calendar). '
        + 'A retry helps only if the server then answers otherwise.',
    });
  });

  // The library always gives a calendar an absolute url, so only a stubbed client can show these.
  for (const [what, url] of [['blank', ''], ['only spaces', '  ']]) {
    it(`takes nothing as inside a calendar whose url is ${what}: a record at a relative url is not the event, and is not deleted`, async () => {
      const { client, mockDAVClient } = makeLookupClient([{ displayName: 'Nowhere', url }], {
        [url]: [{ data: eventIcal('relative@fm', 'Relative'), url: 'a/b.ics', etag: '"e"' }],
      });
      const read = await client.getCalendarEventById('relative@fm').then(({ event }) => event.title, (error: Error) => error.message);
      const deleted = await client.deleteCalendarEvent('relative@fm').then(() => 'deleted', (error: Error) => error.message);
      const refusal = 'at an address that was not asked for or is not inside that calendar: "Nowhere" (at an address not inside that calendar).';
      assert.deepEqual([read.includes(refusal), deleted.includes(refusal), mockDAVClient.deleteCalendarObject.mock.callCount()], [true, true, 0], `${read} / ${deleted}`);
    });
  }

  // tsdav's delete runs its headers through `cleanupFalsy`, so an object with no etag is sent
  // with no If-Match at all and the resource is destroyed UNCONDITIONALLY — whatever it has
  // become since it was read. So the writes refuse it (#239), and the read names it.
  it('refuses to write a copy the server returned without an etag, which the read names', async () => {
    const noEtag: Record<string, StoredObject[]> = {
      [PERSONAL_URL]: [{ data: eventIcal('noetag@fm'), url: PERSONAL_URL + 'noetag.ics' }],
    };
    const { client, mockDAVClient } = makeLookupClient([{ displayName: 'Personal', url: PERSONAL_URL }], noEtag);
    const err = await outcome(client.deleteCalendarEvent('noetag@fm'));
    assert.equal(mockDAVClient.deleteCalendarObject.mock.callCount(), 0);
    assert.equal(err?.message, unreadableRetryText('noetag@fm', 'delete', `"Personal" ("${PERSONAL_URL}noetag.ics")`));
    await assert.rejects(() => client.getCalendarEventById('noetag@fm'), { message: unusableMatchText('noetag@fm', `"Personal" ("${PERSONAL_URL}noetag.ics")`) });
  });

  // The other half of the same rule: no payload means nothing could be read off the resource,
  // including whether it is a repeating series. The addressed record itself is unreadable, so
  // the writes refuse and name it rather than call it absent (#239).
  it('refuses to write a record addressed by url that the server returned without data', async () => {
    for (const shape of [undefined, '', {}]) {
      const noData: Record<string, StoredObject[]> = {
        [PERSONAL_URL]: [{ url: PERSONAL_URL + 'nodata.ics', etag: '"etag-nodata"', data: shape as string | undefined }],
      };
      const { client, mockDAVClient } = makeLookupClient([{ displayName: 'Personal', url: PERSONAL_URL }], noData);
      const err = await outcome(client.deleteCalendarEvent(PERSONAL_URL + 'nodata.ics'));
      assert.equal(mockDAVClient.deleteCalendarObject.mock.callCount(), 0, JSON.stringify(shape));
      assert.ok(err instanceof Error, `the delete went ahead for ${JSON.stringify(shape)}`);
      assert.equal(err.name, 'Error', JSON.stringify(shape));
      assert.equal(err.message, unreadableAtUrlText(PERSONAL_URL + 'nodata.ics', 'delete', `"Personal" ("${PERSONAL_URL}nodata.ics")`));
    }
  });

  // Each of these is a resource the server described but did not describe WHOLE, and each is
  // reached through the path that can actually deliver it: a blank url or a blank etag still
  // parses to a VEVENT, so the UID query hands it back; a VEVENT-less payload cannot be matched
  // by UID at all, so only the addressed url fetch reaches it. The writes refuse each (#239);
  // the read names each.
  it('refuses to write a resource the server described incompletely, which the read names', async () => {
    const cases: Array<[string, StoredObject, string, string, string]> = [
      ['a blank url', { data: eventIcal('blank@fm'), url: '   ', etag: '"e"' }, 'blank@fm', '"Personal" ("")',
        unreadableRetryText('blank@fm', 'delete', '"Personal" ("")')],
      ['a whitespace-only etag', { data: eventIcal('wsetag@fm'), url: PERSONAL_URL + 'ws.ics', etag: '   ' }, 'wsetag@fm',
        `"Personal" ("${PERSONAL_URL}ws.ics")`,
        unreadableRetryText('wsetag@fm', 'delete', `"Personal" ("${PERSONAL_URL}ws.ics")`)],
      [
        'a payload holding no VEVENT',
        { data: 'BEGIN:VCALENDAR\r\nVERSION:2.0\r\nEND:VCALENDAR', url: PERSONAL_URL + 'novevent.ics', etag: '"e"' },
        PERSONAL_URL + 'novevent.ics',
        `"Personal" ("${PERSONAL_URL}novevent.ics")`,
        unreadableAtUrlText(PERSONAL_URL + 'novevent.ics', 'delete', `"Personal" ("${PERSONAL_URL}novevent.ics")`),
      ],
      // Stored that way for good, not a passing fault: the refusal says what that means.
      [
        'a task rather than an event',
        { data: 'BEGIN:VCALENDAR\r\nVERSION:2.0\r\nBEGIN:VTODO\r\nUID:task@fm\r\nSUMMARY:T\r\nEND:VTODO\r\nEND:VCALENDAR', url: PERSONAL_URL + 'task.ics', etag: '"e"' },
        PERSONAL_URL + 'task.ics',
        `"Personal" ("${PERSONAL_URL}task.ics")`,
        unreadableAtUrlText(PERSONAL_URL + 'task.ics', 'delete', `"Personal" ("${PERSONAL_URL}task.ics")`),
      ],
    ];
    for (const [label, stored, lookupId, copy, refusal] of cases) {
      const { client, mockDAVClient } = makeLookupClient(
        [{ displayName: 'Personal', url: PERSONAL_URL }],
        { [PERSONAL_URL]: [stored] },
      );
      const err = await outcome(client.deleteCalendarEvent(lookupId));
      assert.equal(mockDAVClient.deleteCalendarObject.mock.callCount(), 0, label);
      assert.equal(err?.message, refusal, label);
      await assert.rejects(() => client.getCalendarEventById(lookupId), { message: unusableMatchText(lookupId, copy) }, label);
    }
  });

  it('names a url the read could not use only where it resolves inside its calendar', async () => {
    const path = new URL(PERSONAL_URL).pathname;
    const outside = (calendar: string) => `"${calendar}" (at an address outside that calendar)`;
    const cases: Array<[string, { displayName: string; url: unknown }, string, string]> = [
      ['a relative href', { displayName: 'Personal', url: PERSONAL_URL }, `${path}solo.ics`, `"Personal" ("${path}solo.ics")`],
      ['an href that does not parse', { displayName: 'Personal', url: PERSONAL_URL }, 'http://[', outside('Personal')],
      ['a calendar url that is not a string', { displayName: 'Numeric url', url: 12345 }, 'solo.ics', outside('Numeric url')],
      ['a calendar url that does not parse', { displayName: 'Unparseable url', url: 'http://[' }, 'solo.ics', outside('Unparseable url')],
    ];
    for (const [label, calendar, url, copy] of cases) {
      const { client } = makeLookupClient([calendar], { [String(calendar.url)]: [{ data: eventIcal('solo@fm'), url }] });
      await assert.rejects(() => client.getCalendarEventById('solo@fm'), { message: unusableMatchText('solo@fm', copy) }, label);
    }
  });

  it('counts the records it could not use and lists them to the cap', async () => {
    const copies = (n: number) => Array.from({ length: n }, (_, i) => ({ data: eventIcal('solo@fm'), url: `${PERSONAL_URL}c${i}.ics` }));
    const listed = (n: number) => Array.from({ length: n }, (_, i) => `"Personal" ("${PERSONAL_URL}c${i}.ics")`).join(', ');
    const text = (count: number, list: string) => `The event id "solo@fm" matched ${count} records this server could not use `
      + `as this event: ${list}. A retry helps only if the server failed to send the record whole.`;
    for (const [n, list] of [[2, listed(2)], [12, listed(12)], [13, `${listed(12)}, …and 1 more`]] as const) {
      const { client } = makeLookupClient([{ displayName: 'Personal', url: PERSONAL_URL }], { [PERSONAL_URL]: copies(n) });
      await assert.rejects(() => client.getCalendarEventById('solo@fm'), { message: text(n, list) }, String(n));
    }
  });

  // A collection can only contain a url if it HAS one that parses. Each entry below is a calendar
  // the confinement test has to skip rather than trip over — and skipping it must not turn into
  // matching everything, which is what a container with no path of its own would do.
  it('never treats a calendar with an unusable url as a container', async () => {
    const odd = [
      { displayName: 'No url at all', url: '' },
      // tsdav types displayName loosely and a url can arrive typed away from string too.
      { displayName: 'Numeric url', url: 12345 },
      { displayName: 'Unparseable url', url: 'http://[' },
      { displayName: 'Personal', url: PERSONAL_URL },
    ];
    const { client, fetchCalendarObjects } = makeLookupClient(odd, onePersonalEvent());

    // A url on the base that relative values resolve against: the one string an empty-url
    // calendar would swallow if it were allowed to act as a container.
    await assert.rejects(
      () => client.getCalendarEventById('https://caldav.invalid/dav/anything.ics'),
      /Calendar event not found/,
    );
    for (const [params] of fetchCalendarObjects.mock.calls.map(c => c.arguments)) {
      assert.equal((params as { objectUrls?: string[] }).objectUrls, undefined);
    }

    // And the healthy calendar in the same list still resolves its own resource.
    const { event } = await client.getCalendarEventById(PERSONAL_URL + 'solo.ics');
    assert.equal(event.id, 'solo@fm');
  });

  // ---- the addressed fetch's failures are not all the same failure ----

  // The premise, pinned against real tsdav rather than described: every failure of an addressed
  // multiget arrives as a throw, and the ONLY thing separating "that resource is not there" from
  // "this collection is broken" is the status in the message. A narrowing that reads the message
  // is therefore reading the one signal there is, and this test is what would notice a tsdav
  // upgrade rewording it.
  it('tsdav reports a per-resource 404 and a collection 500 through the same throw, differing only in status', async () => {
    const multiget = (respond: () => Response) => tsdavCalendarMultiGet({
      url: PERSONAL_URL,
      // The props fetchCalendarObjects asks for on this same call, so the request this drives
      // is the one production makes rather than a reduced stand-in.
      props: { 'd:getetag': {}, 'c:calendar-data': {} },
      objectUrls: [PERSONAL_URL + 'gone.ics'],
      depth: '1',
      fetch: (async () => respond()) as typeof globalThis.fetch,
    });

    await assert.rejects(
      () => multiget(() => davXmlResponse(
        '<?xml version="1.0" encoding="utf-8"?>'
        + '<D:multistatus xmlns:D="DAV:"><D:response>'
        + '<D:href>/dav/calendars/user/probe/personal/gone.ics</D:href>'
        + '<D:status>HTTP/1.1 404 Not Found</D:status>'
        + '</D:response></D:multistatus>',
      )),
      /^Error: Collection query failed: 404 /,
    );
    await assert.rejects(
      () => multiget(() => new Response('exploded', { status: 500, statusText: 'Internal Server Error' })),
      /^Error: Collection query failed: 500 /,
    );
  });

  // A resource that is not there is the ordinary case — a caller pasting the url of an event
  // since deleted — and it is the ONE failure that means "no copy at that address".
  it('reads a 404 or a 410 on the addressed fetch as no copy there', async () => {
    // BOTH statuses, because both are in the swallowed class and only one of them is the case
    // anyone thinks of. A 410 is what a server says about a resource it knows was deleted, which
    // is exactly the "url of an event since removed" this swallow exists for.
    for (const status of ['404 Not Found', '410 Gone']) {
      const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
      const fetchCalendarObjects = mock.fn(async (params: FetchObjectsParams) => {
        if ((params as { objectUrls?: string[] }).objectUrls) {
          throw new Error(`Collection query failed: ${status}. Raw response: [object Object]`);
        }
        return [];
      });
      (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: PERSONAL_URL }], {
        fetchCalendarObjects,
      });
      await assert.rejects(
        () => client.getCalendarEventById(PERSONAL_URL + 'gone.ics'),
        /Calendar event not found/,
        status,
      );
    }
  });

  // Every other failure is a statement about the COLLECTION, and swallowing it would let a
  // transient outage change which record a destructive call acts on: the copy in the collection
  // that failed would silently stop counting. It reaches the caller instead.
  it('lets any other addressed-fetch failure reach the caller', async () => {
    for (const thrown of [
      new Error('Collection query failed: 500 Internal Server Error. Raw response: exploded'),
      new Error('Collection query failed: 401 Unauthorized. Raw response: nope'),
      new TypeError('fetch failed'),
      // tsdav's message QUOTED inside a wider one. Only the failure tsdav itself raised says
      // "that resource is not there"; an outer error that happens to carry those words is some
      // other layer's report, and reading it as a not-found would swallow it.
      new Error('Calendar sync aborted. Collection query failed: 404 Not Found'),
    ]) {
      const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
      (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: PERSONAL_URL }], {
        fetchCalendarObjects: mock.fn(async (params: FetchObjectsParams) => {
          if ((params as { objectUrls?: string[] }).objectUrls) throw thrown;
          return [];
        }),
        deleteCalendarObject: mock.fn(async (_p: DeleteObjectParams) => ({ status: 200 })),
      });
      await assert.rejects(
        () => client.deleteCalendarEvent(PERSONAL_URL + 'x.ics'),
        (err: Error) => {
          assert.equal(err.message, `CalDAV request failed: "${thrown.message}"`);
          return true;
        },
        thrown.message,
      );
    }
  });

  // A throw that is not an Error at all. Nothing promises tsdav or a fetch polyfill rejects
  // with one, and the reader that classifies these failures has to have a message to read —
  // so the no-message case must fall on the RETHROW side, never be swallowed as "not there".
  it('rethrows an addressed-fetch failure that is not an Error and carries no message', async () => {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: PERSONAL_URL }], {
      fetchCalendarObjects: mock.fn(async (params: FetchObjectsParams) => {
        if ((params as { objectUrls?: string[] }).objectUrls) throw 'Collection query failed: 404 Not Found';
        return [];
      }),
    });
    // The string SPELLS the swallowed class, so only reading the message off a real Error can
    // tell the two apart: a reader that stringified whatever it was handed would swallow this
    // and answer not-found. It is rendered only after it is classified (#235), so it arrives
    // as an Error carrying its text, never as "Calendar event not found".
    await assert.rejects(
      () => client.getCalendarEventById(PERSONAL_URL + 'x.ics'),
      (err: unknown) => {
        assert.ok(err instanceof Error, `expected an Error, got ${typeof err}`);
        assert.equal(err.message, 'CalDAV request failed: "Collection query failed: 404 Not Found"');
        return true;
      },
    );
  });
});
