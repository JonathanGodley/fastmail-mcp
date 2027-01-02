import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import type { DAVCalendarObject } from 'tsdav';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import {
  type DeleteObjectParams, type FetchObjectsParams, type UpdateObjectParams,
} from './testing/caldav-client-helpers.js';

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
  const RETRY = ' Retry the call: this refusal lifts if what was missing comes back. A record stored without it cannot be updated or deleted through this server.';
  /** The record the caller's url addresses came back incomplete: no handle at all. */
  const unreadableAtUrlText = (id: string, action: string, copy: string) => unreadableLead(id, action)
    + ` The record at that url came back missing ${MISSING}: ${copy}.` + RETRY;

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

  it('answers an exact address with the addressed record, not a decoy that spells it as a UID', async () => {
    const realUrl = PERSONAL_URL + 'real.ics';
    const { client } = makeLookupClient(decoyCalendars, decoyCarryingAnAddress(realUrl));
    const { event, otherCopies } = await client.getCalendarEventById(realUrl);

    assert.equal(event.title, 'Real');
    assert.equal(event.url, realUrl);
    // The decoy is still disclosed — it exists, and a caller reading this response should know
    // a record in another calendar answers to the same string — but it is not what was asked for.
    assert.deepEqual(otherCopies, [{ calendar: 'Work', url: WORK_URL + 'decoy.ics' }]);
  });

  it('tells the read whether the writes would refuse the addressed id, and whether its UID reaches it', async () => {
    const realUrl = PERSONAL_URL + 'real.ics';
    const decoy = makeLookupClient(decoyCalendars, decoyCarryingAnAddress(realUrl));
    assert.deepEqual((await decoy.client.getCalendarEventById(realUrl)).addressCollision, { addressedUid: 'real@fm' });
    const self = makeLookupClient(decoyCalendars, selfUrlDuplicated());
    const read = await self.client.getCalendarEventById(SELF_URL);
    assert.equal(read.addressedByUrl, true);
    assert.deepEqual(read.addressCollision, { addressedUid: undefined });
  });

  it('does not offer an addressed record\'s UID when that UID is another record\'s url', async () => {
    const realUrl = PERSONAL_URL + 'real.ics';
    const otherUrl = WORK_URL + 'other.ics';
    const { client } = makeLookupClient(decoyCalendars, {
      [WORK_URL]: [
        { data: eventIcal(realUrl, 'Decoy'), url: WORK_URL + 'decoy.ics', etag: '"e-decoy"' },
        { data: eventIcal('other@fm', 'Other'), url: otherUrl, etag: '"e-other"' },
      ],
      [PERSONAL_URL]: [{ data: eventIcal(otherUrl, 'Real'), url: realUrl, etag: '"e-real"' }],
    });
    const read = await client.getCalendarEventById(realUrl);
    assert.equal(read.event.title, 'Real');
    assert.deepEqual(read.addressCollision, { addressedUid: undefined });
  });

  it('offers an addressed record\'s UID that spells its own url another way', async () => {
    // A fragment is dropped when an address is compared, so this UID reaches only real.ics.
    const realUrl = PERSONAL_URL + 'real.ics';
    const { client } = makeLookupClient(decoyCalendars, {
      [WORK_URL]: [{ data: eventIcal(realUrl, 'Decoy'), url: WORK_URL + 'decoy.ics', etag: '"e-decoy"' }],
      [PERSONAL_URL]: [{ data: eventIcal(realUrl + '#x', 'Real'), url: realUrl, etag: '"e-real"' }],
    });
    const read = await client.getCalendarEventById(realUrl);
    assert.equal(read.event.title, 'Real');
    assert.deepEqual(read.addressCollision, { addressedUid: realUrl + '#x' });
  });

  // The UID's own query must read the addressed record whole, or following the advice would meet
  // the refusal for a record that did not come back whole (#239).
  it('does not offer the addressed record\'s UID when that UID\'s own query cannot read it', async () => {
    const realUrl = PERSONAL_URL + 'real.ics';
    const stored = decoyCarryingAnAddress(realUrl);
    Object.assign(stored[PERSONAL_URL][0], { withheldFrom: 'query' });
    const { client } = makeLookupClient(decoyCalendars, stored);
    await assert.rejects(() => client.deleteCalendarEvent(realUrl), assertUnreachableCollision('delete'));
    assert.deepEqual((await client.getCalendarEventById(realUrl)).addressCollision, { addressedUid: undefined });
  });

  // A record whose UID is its own url, and a copy elsewhere carrying the same UID: both rows list
  // the id `.../self.ics`, so a caller acting on the Copy row's id must not reach self.ics.
  const SELF_URL = PERSONAL_URL + 'self.ics';
  const selfUrlDuplicated = (): Record<string, StoredObject[]> => ({
    [WORK_URL]: [{ data: eventIcal(SELF_URL, 'Copy'), url: WORK_URL + 'copy.ics', etag: '"e-copy"' }],
    [PERSONAL_URL]: [{ data: eventIcal(SELF_URL, 'Self'), url: SELF_URL, etag: '"e-self"' }],
  });

  // No id reaches the addressed record alone: its UID is this url, or is shared.
  const assertUnreachableCollision = (tool: string) => (err: Error) => {
    assert.equal(err.name, 'InvalidInputError', tool);
    assert.match(err.message, /is the url of one record and the id of another/, tool);
    assert.match(err.message, /no event id reaches that record alone through this server\. Other records it names: /, tool);
    assert.doesNotMatch(err.message, /pass its own id/, tool);
    assert.doesNotMatch(err.message, /web interface|Fastmail client/i, tool);
    return true;
  };

  it('refuses a url that is its own record\'s UID when another record carries that UID too', async () => {
    for (const [tool, call] of [
      ['update', (c: CalDAVCalendarClient) => c.updateCalendarEvent(SELF_URL, { title: 'X' })],
      ['delete', (c: CalDAVCalendarClient) => c.deleteCalendarEvent(SELF_URL)],
    ] as Array<[string, (c: CalDAVCalendarClient) => Promise<unknown>]>) {
      const { client, mockDAVClient } = makeLookupClient(decoyCalendars, selfUrlDuplicated());
      await assert.rejects(() => call(client), assertUnreachableCollision(tool));
      assert.equal(mockDAVClient.updateCalendarObject.mock.callCount(), 0, tool);
      assert.equal(mockDAVClient.deleteCalendarObject.mock.callCount(), 0, tool);
    }
  });

  it('does not offer the addressed record\'s UID when another record carries that UID too', async () => {
    const realUrl = PERSONAL_URL + 'real.ics';
    const stored = decoyCarryingAnAddress(realUrl);
    stored[WORK_URL].push({ data: eventIcal('real@fm', 'Duplicate'), url: WORK_URL + 'dup.ics', etag: '"e-dup"' });
    const { client } = makeLookupClient(decoyCalendars, stored);
    await assert.rejects(() => client.deleteCalendarEvent(realUrl), assertUnreachableCollision('delete'));
  });

  // A record with no UID is not whole to the writes (#239), so they refuse it before the
  // collision; the read still answers with it and reports the collision with no UID.
  it('does not offer a UID the addressed record does not have', async () => {
    const realUrl = PERSONAL_URL + 'real.ics';
    for (const [label, data] of [
      ['no UID line', eventIcal('real@fm', 'Real').replace('UID:real@fm\r\n', '')],
      ['a blank UID', eventIcal('real@fm', 'Real').replace('UID:real@fm', 'UID: ')],
    ]) {
      const stored = decoyCarryingAnAddress(realUrl);
      stored[PERSONAL_URL] = [{ data, url: realUrl, etag: '"e-real"' }];
      const { client, mockDAVClient, fetchCalendarObjects } = makeLookupClient(decoyCalendars, stored);
      const err = await outcome(client.deleteCalendarEvent(realUrl));
      assert.equal(mockDAVClient.deleteCalendarObject.mock.callCount(), 0, label);
      assert.equal(err?.message, unreadableAtUrlText(realUrl, 'delete', `"Personal" ("${realUrl}")`), label);
      const read = await client.getCalendarEventById(realUrl);
      assert.equal(read.event.title, 'Real', label);
      assert.deepEqual(read.addressCollision, { addressedUid: undefined }, label);
      // No query is sent for a UID the record does not have.
      for (const call of fetchCalendarObjects.mock.calls) {
        const filters = (call.arguments[0] as { filters?: unknown }).filters;
        if (filters !== undefined) assert.ok(uidInFilter(filters), `${label}: a query asked for UID ${JSON.stringify(uidInFilter(filters))}`);
      }
    }
  });

  it('names the addressed record by its calendar and url in the collision refusal', async () => {
    const realUrl = PERSONAL_URL + 'real.ics';
    const { client } = makeLookupClient(decoyCalendars, decoyCarryingAnAddress(realUrl));
    await assert.rejects(() => client.deleteCalendarEvent(realUrl), (err: Error) => {
      assert.ok(err.message.includes(`The record at that url is "Personal" ("${realUrl}");`), err.message);
      return true;
    });
  });

  it('reports no url collision on a plain duplicate UID', async () => {
    const { client } = makeLookupClient(decoyCalendars, {
      [WORK_URL]: [{ data: eventIcal('dup@fm', 'A'), url: WORK_URL + 'a.ics', etag: '"ea"' }],
      [PERSONAL_URL]: [{ data: eventIcal('dup@fm', 'B'), url: PERSONAL_URL + 'b.ics', etag: '"eb"' }],
    });
    assert.equal((await client.getCalendarEventById('dup@fm')).addressCollision, undefined);
  });

  it('reports the url of the resource a delete removed, beside its UID', async () => {
    const realUrl = PERSONAL_URL + 'real.ics';
    const { client } = makeLookupClient(decoyCalendars, decoyCarryingAnAddress(realUrl));
    const deleted = await client.deleteCalendarEvent(WORK_URL + 'decoy.ics');
    assert.equal(deleted.eventId, realUrl);
    assert.equal(deleted.url, WORK_URL + 'decoy.ics');
  });

  // The listing shows the decoy's id AS the addressed url, so a caller who passes it back may
  // mean the decoy. A write that went to the addressed record would patch or destroy an event the
  // caller never saw under that id, so the writes refuse and name the handle that reaches each.
  const assertAddressCollision = (realUrl: string, tool: string) => (err: Error) => {
    assert.equal(err.name, 'InvalidInputError', tool);
    assert.match(err.message, /is the url of one record and the id of another/, tool);
    assert.match(err.message, new RegExp(`will not ${tool} either`), tool);
    for (const span of [realUrl, WORK_URL + 'decoy.ics', '"real@fm"']) {
      assert.ok(err.message.includes(span), `${tool} refusal omitted ${span}`);
    }
    return true;
  };

  it('refuses to update or delete when the url addresses one record and is the UID of another', async () => {
    const realUrl = PERSONAL_URL + 'real.ics';
    for (const [tool, call] of [
      ['update', (c: CalDAVCalendarClient) => c.updateCalendarEvent(realUrl, { title: 'Renamed' })],
      ['delete', (c: CalDAVCalendarClient) => c.deleteCalendarEvent(realUrl)],
    ] as Array<[string, (c: CalDAVCalendarClient) => Promise<unknown>]>) {
      const { client, mockDAVClient } = makeLookupClient(decoyCalendars, decoyCarryingAnAddress(realUrl));
      await assert.rejects(() => call(client), assertAddressCollision(realUrl, tool));
      assert.equal(mockDAVClient.updateCalendarObject.mock.callCount(), 0, tool);
      assert.equal(mockDAVClient.deleteCalendarObject.mock.callCount(), 0, tool);
    }
  });

  it('returns the deleted record\'s own UID when it was addressed by url', async () => {
    const realUrl = PERSONAL_URL + 'real.ics';
    const { client } = makeLookupClient(decoyCalendars, {
      [PERSONAL_URL]: [{ data: eventIcal('real@fm', 'Real'), url: realUrl, etag: '"e-real"' }],
    });
    const deleted = await client.deleteCalendarEvent(realUrl);
    assert.equal(deleted.eventId, 'real@fm');
  });

  it('reaches the addressed record by its own UID and the other by its url', async () => {
    const realUrl = PERSONAL_URL + 'real.ics';
    for (const [id, target] of [['real@fm', realUrl], [WORK_URL + 'decoy.ics', WORK_URL + 'decoy.ics']]) {
      const { client, mockDAVClient } = makeLookupClient(decoyCalendars, decoyCarryingAnAddress(realUrl));
      await client.deleteCalendarEvent(id);
      const delCalls = mockDAVClient.deleteCalendarObject.mock.calls.map(c => c.arguments);
      assert.equal(delCalls.length, 1, id);
      assert.equal((delCalls[0][0].calendarObject as { url: string }).url, target, id);
    }
  });

  // The store below models tsdav and the server (see addressComparisonKey), so the url that comes back carries
  // neither a fragment nor a query; an address is still an address when spelled with either.
  for (const suffix of ['#frag', '?q=1']) {
    it(`counts a url spelled with "${suffix}" as addressing that record`, async () => {
      const realUrl = PERSONAL_URL + 'real.ics';
      const spelled = realUrl + suffix;
      // A decoy whose UID is the caller's exact string: only an addressed record draws the
      // collision refusal rather than the plain "names 2 records" one.
      const stored: Record<string, StoredObject[]> = {
        [WORK_URL]: [{ data: eventIcal(spelled, 'Decoy'), url: WORK_URL + 'decoy.ics', etag: '"e-decoy"' }],
        [PERSONAL_URL]: [{ data: eventIcal('real@fm', 'Real'), url: realUrl, etag: '"e-real"' }],
      };
      const { client, mockDAVClient } = makeLookupClient(decoyCalendars, stored);
      const store = makeObjectStore(stored);
      mockDAVClient.fetchCalendarObjects = mock.fn(async (params: FetchObjectsParams) => {
        const objectUrls = (params as { objectUrls?: string[] }).objectUrls;
        if (!objectUrls) return store(params);
        return store({ ...params, objectUrls: objectUrls.map(u => u.replace(/[?#].*$/, '')) } as FetchObjectsParams);
      });

      await assert.rejects(() => client.deleteCalendarEvent(spelled), (err: Error) => {
        assert.doesNotMatch(err.message, /names 2 records/);
        return assertAddressCollision(realUrl, 'delete')(err);
      });
      assert.equal(mockDAVClient.deleteCalendarObject.mock.callCount(), 0);
    });
  }

  // The other side of the rule, so it is not read as "a url-shaped id always wins". Where the
  // string is url-shaped but names no resource in this account, nothing was addressed and the
  // UID matches are all there is — including the ambiguity refusal if there are two of them.
  it('still refuses a url-shaped id that addresses nothing and names two records by UID', async () => {
    const phantom = PERSONAL_URL + 'never-existed.ics';
    const { client } = makeLookupClient(decoyCalendars, {
      [WORK_URL]: [{ data: eventIcal(phantom, 'Decoy A'), url: WORK_URL + 'a.ics', etag: '"ea"' }],
      [PERSONAL_URL]: [{ data: eventIcal(phantom, 'Decoy B'), url: PERSONAL_URL + 'b.ics', etag: '"eb"' }],
    });
    await assert.rejects(() => client.deleteCalendarEvent(phantom), /names 2 records/);
  });
});
