import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { fetchCalendarObjects as tsdavFetchCalendarObjects } from 'tsdav';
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
  const WORK_URL = 'https://caldav.example.invalid/dav/calendars/user/probe/work/';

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
  /** The addressed record was read whole and its own UID reaches it alone. */
  const unreadableUidText = (id: string, action: string, copies: string, addressed: string, uid: string) =>
    unreadableLead(id, action) + matchedPart(copies)
    + ` To act on the record at that url, ${addressed}, pass its own id "${uid}" as eventId; it reaches that record alone.`;

  const twoCalendars = [
    { displayName: 'Personal', url: PERSONAL_URL },
    { displayName: 'Work', url: WORK_URL },
  ];

  // ---- an exact ADDRESS beats a UID that merely spells it (#101) ----

  // A UID is attacker-authored, so anyone who can send this account an invitation can mint a
  // record whose UID is the literal resource url of an event they want to freeze. Both lookups
  // run, so that decoy lands in the union alongside the record the caller actually addressed —
  // and with UID matches collected first it arrived AHEAD of it. That made the url, which every
  // one of these tools offers as the way out of an ambiguity, itself ambiguous: get answered
  // with the decoy, and the writes refused with a remedy the caller had already followed.
  //
  // The rule: a match whose OWN url is the href resolved from the caller's string was ADDRESSED
  // by name, and addressing is not something a UID can imitate. That match leads, and the reads
  // answer with it. The writes still refuse while another record's UID is the caller's string
  // itself, since the listing shows that record's id as that string.
  const decoyCarryingAnAddress = (realUrl: string): Record<string, StoredObject[]> => ({
    // Discovered FIRST, so the decoy is collected first under a plain union.
    [WORK_URL]: [{ data: eventIcal(realUrl, 'Decoy'), url: WORK_URL + 'decoy.ics', etag: '"e-decoy"' }],
    [PERSONAL_URL]: [{ data: eventIcal('real@fm', 'Real'), url: realUrl, etag: '"e-real"' }],
  });
  const decoyCalendars = [
    { displayName: 'Work', url: WORK_URL },
    { displayName: 'Personal', url: PERSONAL_URL },
  ];

  // A record whose UID is its own url, and a copy elsewhere carrying the same UID: both rows list
  // the id `.../self.ics`, so a caller acting on the Copy row's id must not reach self.ics.
  const SELF_URL = PERSONAL_URL + 'self.ics';

  // No id reaches the addressed record alone: its UID is this url, or is shared.
  const assertUnreachableCollision = (tool: string) => (err: Error) => {
    assert.equal(err.name, 'InvalidInputError', tool);
    assert.match(err.message, /is the url of one record and the id of another/, tool);
    assert.match(err.message, /no event id reaches that record alone through this server\. Other records it names: /, tool);
    assert.doesNotMatch(err.message, /pass its own id/, tool);
    assert.doesNotMatch(err.message, /web interface|Fastmail client/i, tool);
    return true;
  };
  const writeCalls = (id: string) => [
    ['update', (c: CalDAVCalendarClient) => c.updateCalendarEvent(id, { title: 'X' })],
    ['delete', (c: CalDAVCalendarClient) => c.deleteCalendarEvent(id)],
  ] as Array<['update' | 'delete', (c: CalDAVCalendarClient) => Promise<unknown>]>;

  // Every shape a hit can arrive in that is not whole, as a path's answer replaces the stored one.
  const notWhole = (path: 'query' | 'fetch'): Array<[string, Partial<StoredObject>]> => [
    ['a failed calendar-data propstat', { withheldFrom: path }],
    ['an empty calendar-data element', { withheldFrom: path, withheldAs: {} }],
    ['a truncated payload', { withheldFrom: path, withheldAs: 'BEGIN:VCALENDAR\r\nVERSION:2.0\r\nBEGIN:VEVENT\r\nUID:solo@fm\r\nSUMMARY:Work c' }],
    ['an empty VCALENDAR', { withheldFrom: path, withheldAs: 'BEGIN:VCALENDAR\r\nVERSION:2.0\r\nEND:VCALENDAR' }],
    ['plain text', { withheldFrom: path, withheldAs: 'internal error' }],
    ['a VEVENT with no UID line', { withheldFrom: path, withheldAs: eventIcal('solo@fm').replace('UID:solo@fm\r\n', '') }],
    ['a VEVENT with a blank UID', { withheldFrom: path, withheldAs: eventIcal('solo@fm').replace('UID:solo@fm', 'UID: ') }],
    ['a failed getetag propstat', { etagWithheldFrom: path }],
  ];

  // The record at the caller's url did not come back whole, and another record carries that url
  // as its UID: no other record is a way to the one the url addresses, so none is offered.
  it('refuses a url whose record did not come back whole, offering nothing', async () => {
    const realUrl = PERSONAL_URL + 'real.ics';
    for (const [label, real] of notWhole('fetch')) {
      for (const [tool, call] of writeCalls(realUrl)) {
        const stored = decoyCarryingAnAddress(realUrl);
        Object.assign(stored[PERSONAL_URL][0], real);
        const { client, mockDAVClient } = makeLookupClient(decoyCalendars, stored);
        const err = await outcome(call(client));
        assert.equal(mockDAVClient.updateCalendarObject.mock.callCount(), 0, `${tool}, ${label}`);
        assert.equal(mockDAVClient.deleteCalendarObject.mock.callCount(), 0, `${tool}, ${label}`);
        assert.ok(err instanceof Error, `${tool} went ahead on ${label}`);
        assert.equal(err.name, 'Error', `${tool}, ${label}`);
        assert.equal(err.message, unreadableAtUrlText(realUrl, tool, `"Personal" ("${realUrl}")`), `${tool}, ${label}`);
      }
    }
  });

  // On the url path the UID query asks for the url string itself, so an unreadable hit there is
  // a record whose UID may be that url. The addressed record was read whole, so its own UID is
  // a way to it where that UID reaches it alone.
  it('offers the addressed record\'s own UID when only a record matched to its url as a UID did not come back whole', async () => {
    const realUrl = PERSONAL_URL + 'real.ics';
    const DECOY = `"Work" ("${WORK_URL}decoy.ics")`;
    for (const [label, decoy] of [['no data', { withheldFrom: 'query' }], ['no etag', { etagWithheldFrom: 'query' }]] as Array<[string, Partial<StoredObject>]>) {
      for (const [tool, call] of writeCalls(realUrl)) {
        const stored = decoyCarryingAnAddress(realUrl);
        Object.assign(stored[WORK_URL][0], decoy);
        const { client, mockDAVClient } = makeLookupClient(decoyCalendars, stored);
        const err = await outcome(call(client));
        assert.equal(mockDAVClient.updateCalendarObject.mock.callCount(), 0, `${tool}, ${label}`);
        assert.equal(mockDAVClient.deleteCalendarObject.mock.callCount(), 0, `${tool}, ${label}`);
        assert.ok(err instanceof Error, `${tool} went ahead on ${label}`);
        assert.equal(err.name, 'InvalidInputError', `${tool}, ${label}`);
        assert.equal(err.message, unreadableUidText(realUrl, tool, DECOY, `"Personal" ("${realUrl}")`, 'real@fm'), `${tool}, ${label}`);
      }
      // The advice works.
      const stored = decoyCarryingAnAddress(realUrl);
      Object.assign(stored[WORK_URL][0], decoy);
      const { client, mockDAVClient } = makeLookupClient(decoyCalendars, stored);
      assert.equal(await outcome(client.deleteCalendarEvent('real@fm')), undefined, label);
      assert.deepEqual(mockDAVClient.deleteCalendarObject.mock.calls.map(c => c.arguments[0].calendarObject.url), [realUrl], label);
    }
  });

  // Only the addressed record is named beside its UID, not every record the id matched.
  it('names only the addressed record beside the UID it offers', async () => {
    const realUrl = PERSONAL_URL + 'real.ics';
    const stored = decoyCarryingAnAddress(realUrl);
    stored[WORK_URL].push({ data: eventIcal(realUrl, 'Hidden'), url: WORK_URL + 'hidden.ics', etag: '"e-h"', withheldFrom: 'query' });
    const { client } = makeLookupClient(decoyCalendars, stored);
    const err = await outcome(client.deleteCalendarEvent(realUrl));
    assert.equal(err?.message, unreadableUidText(realUrl, 'delete', `"Work" ("${WORK_URL}hidden.ics")`, `"Personal" ("${realUrl}")`, 'real@fm'));
  });

  it('offers no UID where the addressed record\'s own UID would not reach it alone', async () => {
    const realUrl = PERSONAL_URL + 'real.ics';
    const DECOY = `"Work" ("${WORK_URL}decoy.ics")`;
    const cases: Array<[string, (stored: Record<string, StoredObject[]>) => void]> = [
      ['another record holds that UID', s => s[WORK_URL].push({ data: eventIcal('real@fm', 'Duplicate'), url: WORK_URL + 'dup.ics', etag: '"e-dup"' })],
      // Its own UID's query could not read it, so following the advice would meet this refusal again.
      ['its own UID cannot read it', s => Object.assign(s[PERSONAL_URL][0], { withheldFrom: 'query' })],
    ];
    for (const [label, arrange] of cases) {
      const stored = decoyCarryingAnAddress(realUrl);
      Object.assign(stored[WORK_URL][0], { withheldFrom: 'query' });
      arrange(stored);
      const { client } = makeLookupClient(decoyCalendars, stored);
      const err = await outcome(client.deleteCalendarEvent(realUrl));
      assert.equal(err?.name, 'Error', label);
      assert.equal(err?.message, unreadableRetryText(realUrl, 'delete', DECOY), label);
    }
  });

  // Neither path read it whole: one record, named once, as the record at that url.
  it('names a record neither path read whole once, as the record at the url', async () => {
    for (const [label, self] of [
      ['no data on either', { withheldFrom: 'both' }],
      ['no etag on the query, no data on the fetch', { etagWithheldFrom: 'query', withheldFrom: 'fetch' }],
    ] as Array<[string, Partial<StoredObject>]>) {
      const { client } = makeLookupClient(twoCalendars, {
        [PERSONAL_URL]: [{ data: eventIcal(SELF_URL, 'Self'), url: SELF_URL, etag: '"e"', ...self }],
      });
      const err = await outcome(client.deleteCalendarEvent(SELF_URL));
      assert.equal(err?.message, unreadableAtUrlText(SELF_URL, 'delete', `"Personal" ("${SELF_URL}")`), label);
    }
  });

  it('keeps server-authored names and urls on one line in the unreadable refusal', async () => {
    const { client } = makeLookupClient(
      [{ displayName: 'Personal', url: PERSONAL_URL }, { displayName: 'Work\r\nInjected', url: WORK_URL }],
      {
        [WORK_URL]: [
          { data: eventIcal('solo@fm'), url: WORK_URL + 'a\nb.ics', etag: '"e1"', withheldFrom: 'query' },
          { data: eventIcal('solo@fm'), url: WORK_URL + 'c' + String.fromCharCode(0x2028) + 'd.ics', etag: '"e2"', withheldFrom: 'query' },
        ],
      },
    );
    await assert.rejects(() => client.deleteCalendarEvent('solo@fm'), (err: Error) => {
      assert.ok(err.message.startsWith(`${unreadableLead('solo@fm', 'delete')} It matched 2 records`), err.message);
      assert.ok(!/[\r\n\u2028\u2029]/.test(err.message), err.message);
      return true;
    });
  });

  it('does not offer the addressed record\'s UID when a copy without an etag holds it too', async () => {
    const realUrl = PERSONAL_URL + 'real.ics';
    const stored = decoyCarryingAnAddress(realUrl);
    stored[WORK_URL].push({ data: eventIcal('real@fm', 'Duplicate'), url: WORK_URL + 'dup.ics' });
    const { client } = makeLookupClient(decoyCalendars, stored);
    await assert.rejects(() => client.deleteCalendarEvent(realUrl), assertUnreachableCollision('delete'));
  });

  // The UID query missed the etag of the record the url fetch read whole: the same record, so
  // no collision with itself.
  it('does not count the addressed record as its own etag-less copy', async () => {
    const { client, mockDAVClient } = makeLookupClient(twoCalendars, {
      [PERSONAL_URL]: [{ data: eventIcal(SELF_URL, 'Self'), url: SELF_URL, etag: '"e"', etagWithheldFrom: 'query' }],
    });
    await client.deleteCalendarEvent(SELF_URL);
    assert.equal(mockDAVClient.deleteCalendarObject.mock.callCount(), 1);
  });

  // The premise the stub's shape rests on, pinned against tsdav itself: a multistatus whose
  // `calendar-data` propstat failed yields an object with url and etag and no data, and a 207
  // that does not parse as XML yields one object at the collection's own url with neither.
  it('tsdav hands back a matching object without data when its calendar-data propstat failed or the answer did not parse', async () => {
    const queryAnswer = '<?xml version="1.0" encoding="utf-8"?>'
      + '<D:multistatus xmlns:D="DAV:"><D:response><D:href>/dav/calendars/user/probe/personal/x.ics</D:href>'
      + '<D:propstat><D:prop><D:getetag>"e1"</D:getetag></D:prop><D:status>HTTP/1.1 200 OK</D:status></D:propstat>'
      + '</D:response></D:multistatus>';
    const failedPropstat = '<?xml version="1.0" encoding="utf-8"?>'
      + '<D:multistatus xmlns:D="DAV:" xmlns:C="urn:ietf:params:xml:ns:caldav"><D:response>'
      + '<D:href>/dav/calendars/user/probe/personal/x.ics</D:href>'
      + '<D:propstat><D:prop><D:getetag>"e1"</D:getetag></D:prop><D:status>HTTP/1.1 200 OK</D:status></D:propstat>'
      + '<D:propstat><D:prop><C:calendar-data/></D:prop><D:status>HTTP/1.1 500 Internal Server Error</D:status></D:propstat>'
      + '</D:response></D:multistatus>';
    const run = (multigetAnswer: string) => tsdavFetchCalendarObjects({
      calendar: { url: PERSONAL_URL },
      filters: [{ 'comp-filter': { _attributes: { name: 'VCALENDAR' } } }] as unknown as FetchObjectsParams['filters'],
      urlFilter: (url: string) => Boolean(url) && url !== PERSONAL_URL,
      fetch: (async (_url: unknown, init?: { body?: unknown }) => {
        const response = davXmlResponse(String(init?.body).includes('calendar-multiget') ? multigetAnswer : queryAnswer);
        Object.defineProperty(response, 'url', { value: PERSONAL_URL });
        return response;
      }) as typeof globalThis.fetch,
    });
    assert.deepEqual(await run(failedPropstat), [{ url: PERSONAL_URL + 'x.ics', etag: '"e1"', data: undefined }]);
    assert.deepEqual(await run('this is not xml'), [{ url: PERSONAL_URL, etag: undefined, data: undefined }]);
  });
});
