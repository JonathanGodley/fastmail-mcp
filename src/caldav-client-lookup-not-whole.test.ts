import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { AMBIGUOUS_COPY_LIST_CAP } from './caldav-limits.js';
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
  const matchedPart = (copies: string, count = 1) => count === 1
    ? ` It matched a record that came back missing its url, ${MISSING}: ${copies}.`
    : ` It matched ${count} records, each of which came back missing its url, ${MISSING}: ${copies}.`;
  const RETRY = ' Retry the call: this refusal lifts if what was missing comes back. A record stored without it cannot be updated or deleted through this server.';
  const unreadableRetryText = (id: string, action: string, copies: string, count = 1) =>
    unreadableLead(id, action) + matchedPart(copies, count) + RETRY;
  const unreadableUrlText = (id: string, action: string, copies: string, readable: string, count = 1) =>
    unreadableLead(id, action) + matchedPart(copies, count)
    + ` To act on a copy this server could read, pass its url as eventId, unless another record's id is that same url: ${readable}.`;
  /** The record the caller's url addresses came back incomplete: no handle at all. */
  const unreadableAtUrlText = (id: string, action: string, copy: string) => unreadableLead(id, action)
    + ` The record at that url came back missing ${MISSING}: ${copy}.` + RETRY;
  /** get_calendar_event where the id matched only records it could not use (#239). */
  const unusableMatchText = (id: string, copies: string) =>
    `The event id "${id}" matched a record this server could not use as this event: ${copies}. `
    + 'A retry helps only if the server failed to send the record whole.';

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

  // ---- a record matched to the id that did not come back whole (#239) ----

  // The writes need every hit for the id read whole: its data as a string, a VEVENT in it with a
  // UID, its url and its etag.
  const PERSONAL_SOLO = `"Personal" ("${PERSONAL_URL}solo.ics")`;
  const WORK_SOLO = `"Work" ("${WORK_URL}solo.ics")`;
  const readableAndUnreadable = (work: Partial<StoredObject>): Record<string, StoredObject[]> => ({
    [PERSONAL_URL]: [{ data: eventIcal('solo@fm', 'Personal copy'), url: PERSONAL_URL + 'solo.ics', etag: '"e1"' }],
    [WORK_URL]: [{ data: eventIcal('solo@fm', 'Work copy'), url: WORK_URL + 'solo.ics', etag: '"e2"', ...work }],
  });
  const onlyUnreadable = (): Record<string, StoredObject[]> => ({
    [WORK_URL]: [{ data: eventIcal('solo@fm', 'Work copy'), url: WORK_URL + 'solo.ics', etag: '"e2"', withheldFrom: 'query' }],
  });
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

  it('refuses to update or delete a bare UID when another matching copy did not come back whole', async () => {
    for (const [label, work] of notWhole('query')) {
      for (const [tool, call] of writeCalls('solo@fm')) {
        const { client, mockDAVClient } = makeLookupClient(twoCalendars, readableAndUnreadable(work));
        const err = await outcome(call(client));
        assert.equal(mockDAVClient.updateCalendarObject.mock.callCount(), 0, `${tool}, ${label}`);
        assert.equal(mockDAVClient.deleteCalendarObject.mock.callCount(), 0, `${tool}, ${label}`);
        assert.ok(err instanceof Error, `${tool} went ahead on ${label}`);
        // The way out is a url, which only the caller can supply, so it is an argument error.
        assert.equal(err.name, 'InvalidInputError', `${tool}, ${label}`);
        assert.equal(err.message, unreadableUrlText('solo@fm', tool, WORK_SOLO, PERSONAL_SOLO), `${tool}, ${label}`);
      }
    }
  });

  it('acts on the readable copy when its offered url is passed back', async () => {
    for (const [label, work] of notWhole('query')) {
      const { client, mockDAVClient } = makeLookupClient(twoCalendars, readableAndUnreadable(work));
      assert.equal(await outcome(client.deleteCalendarEvent(PERSONAL_URL + 'solo.ics')), undefined, label);
      assert.deepEqual(
        mockDAVClient.deleteCalendarObject.mock.calls.map(c => c.arguments[0].calendarObject.url),
        [PERSONAL_URL + 'solo.ics'],
        label,
      );
    }
  });

  // LOAD-BEARING exactness: the server matches UIDs case-insensitively, and a whole hit whose UID
  // differs is not a copy. One that is not whole is refused like any other.
  it('ignores a whole hit whose UID differs only in case, and refuses one that is not whole', async () => {
    const otherCase = (extra: Partial<StoredObject>) => readableAndUnreadable({ data: eventIcal('SOLO@FM', 'Work copy'), ...extra });
    const whole = makeLookupClient(twoCalendars, otherCase({}));
    assert.equal(await outcome(whole.client.updateCalendarEvent('solo@fm', { title: 'X' })), undefined);
    assert.equal(whole.mockDAVClient.updateCalendarObject.mock.calls[0].arguments[0].calendarObject.url, PERSONAL_URL + 'solo.ics');
    const etagless = makeLookupClient(twoCalendars, otherCase({ etagWithheldFrom: 'query' }));
    const err = await outcome(etagless.client.updateCalendarEvent('solo@fm', { title: 'X' }));
    assert.equal(etagless.mockDAVClient.updateCalendarObject.mock.callCount(), 0);
    assert.equal(err?.message, unreadableUrlText('solo@fm', 'update', WORK_SOLO, PERSONAL_SOLO));
  });

  it('refuses to update or delete a bare UID whose only match did not come back whole', async () => {
    for (const [tool, call] of writeCalls('solo@fm')) {
      const { client, mockDAVClient } = makeLookupClient(twoCalendars, onlyUnreadable());
      const err = await outcome(call(client));
      assert.equal(mockDAVClient.updateCalendarObject.mock.callCount(), 0, tool);
      assert.equal(mockDAVClient.deleteCalendarObject.mock.callCount(), 0, tool);
      assert.ok(err instanceof Error, `${tool} went ahead`);
      // No argument can fix it, so not an argument error.
      assert.equal(err.name, 'Error', tool);
      assert.equal(err.message, unreadableRetryText('solo@fm', tool, WORK_SOLO), tool);
    }
    const two = onlyUnreadable();
    two[PERSONAL_URL] = [{ data: eventIcal('solo@fm'), url: PERSONAL_URL + 'solo.ics', etag: '"e1"', withheldFrom: 'query' }];
    const { client } = makeLookupClient(twoCalendars, two);
    await assert.rejects(() => client.deleteCalendarEvent('solo@fm'), (err: Error) => {
      assert.equal(err.message, unreadableRetryText('solo@fm', 'delete', `${PERSONAL_SOLO}, ${WORK_SOLO}`, 2));
      return true;
    });
  });

  // A blank url names no resource, so two such hits are two records, not one.
  it('counts each hit with a blank url on its own', async () => {
    for (const url of ['', '  ', undefined as unknown as string]) {
      const { client } = makeLookupClient(twoCalendars, {
        [PERSONAL_URL]: [{ data: eventIcal('solo@fm'), url, withheldFrom: 'query' }],
        [WORK_URL]: [{ data: eventIcal('solo@fm'), url, withheldFrom: 'query' }],
      });
      const err = await outcome(client.deleteCalendarEvent('solo@fm'));
      assert.equal(err?.message, unreadableRetryText('solo@fm', 'delete', '"Personal" (""), "Work" ("")', 2), `"${url}"`);
    }
  });

  it('states each kind of hit that did not come back whole, one sentence each', async () => {
    const { client } = makeLookupClient(twoCalendars, {
      [PERSONAL_URL]: [{ data: eventIcal('solo@fm', 'Personal copy'), url: PERSONAL_URL + 'solo.ics', etag: '"e1"' }],
      [WORK_URL]: [
        { data: eventIcal('solo@fm'), url: WORK_URL + 'solo.ics', etag: '"e2"', withheldFrom: 'query' },
        { data: eventIcal('solo@fm'), url: WORK_URL, withheldFrom: 'query', etagWithheldFrom: 'query' },
      ],
    });
    const err = await outcome(client.deleteCalendarEvent('solo@fm'));
    assert.equal(err?.message, unreadableLead('solo@fm', 'delete') + matchedPart(WORK_SOLO)
      + ' The answer from the calendar "Work" to the search for it could not be read.'
      + ` To act on a copy this server could read, pass its url as eventId, unless another record's id is that same url: ${PERSONAL_SOLO}.`);
  });

  it('names every calendar whose answer could not be read, up to the cap', async () => {
    const calendars = Array.from({ length: AMBIGUOUS_COPY_LIST_CAP + 1 }, (_, i) => ({
      displayName: `Cal ${i}`, url: `https://caldav.example.invalid/dav/calendars/user/probe/c${i}/`,
    }));
    const { client } = makeLookupClient(calendars, Object.fromEntries(calendars.map(c => [c.url, [
      { data: eventIcal('solo@fm'), url: c.url, withheldFrom: 'query', etagWithheldFrom: 'query' } as StoredObject,
    ]])));
    const err = await outcome(client.deleteCalendarEvent('solo@fm'));
    const named = calendars.slice(0, AMBIGUOUS_COPY_LIST_CAP).map(c => `"${c.displayName}"`).join(', ');
    assert.equal(err?.message, unreadableLead('solo@fm', 'delete')
      + ` The answer from the calendars ${named}, …and 1 more to the search for it could not be read.` + RETRY);
  });

  // tsdav answers a 207 it cannot parse with one object at the request's own url: the calendar's.
  it('names the calendar whose answer could not be read, not a record', async () => {
    const { client, mockDAVClient } = makeLookupClient(twoCalendars, {
      [PERSONAL_URL]: [{ data: eventIcal('solo@fm', 'Personal copy'), url: PERSONAL_URL + 'solo.ics', etag: '"e1"' }],
      [WORK_URL]: [{ data: eventIcal('solo@fm'), url: WORK_URL, withheldFrom: 'query', etagWithheldFrom: 'query' }],
    });
    const err = await outcome(client.deleteCalendarEvent('solo@fm'));
    assert.equal(err?.name, 'InvalidInputError');
    assert.equal(err?.message, unreadableLead('solo@fm', 'delete')
      + ' The answer from the calendar "Work" to the search for it could not be read.'
      + ` To act on a copy this server could read, pass its url as eventId, unless another record's id is that same url: ${PERSONAL_SOLO}.`);
    // The advice works.
    assert.equal(await outcome(client.deleteCalendarEvent(PERSONAL_URL + 'solo.ics')), undefined);
    assert.deepEqual(mockDAVClient.deleteCalendarObject.mock.calls.map(c => c.arguments[0].calendarObject.url), [PERSONAL_URL + 'solo.ics']);
  });

  it('names the calendar whose answer for the url could not be read', async () => {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const mockDAVClient = makeMockDAVClient(twoCalendars, {
      // The url fetch's answer did not parse; the UID query found nothing.
      fetchCalendarObjects: mock.fn(async (params: FetchObjectsParams) => (params as { objectUrls?: string[] }).objectUrls
        ? [{ url: PERSONAL_URL, etag: undefined, data: undefined } as unknown as DAVCalendarObject]
        : []),
      deleteCalendarObject: mock.fn(async (_p: DeleteObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    const err = await outcome(client.deleteCalendarEvent(PERSONAL_URL + 'x.ics'));
    assert.equal(mockDAVClient.deleteCalendarObject.mock.callCount(), 0);
    assert.equal(err?.name, 'Error');
    assert.equal(err?.message, unreadableLead(PERSONAL_URL + 'x.ics', 'delete')
      + ' The answer from the calendar "Personal" for that url could not be read.' + RETRY);
  });

  // The library resolves every url against the calendar's, so only a stubbed client can show these.
  it('does not call a record from the read by url misdirected where it came back with no url', async () => {
    for (const url of ['', '  ', undefined as unknown as string]) {
      const { client, mockDAVClient } = makeLookupClient(twoCalendars, {});
      mockDAVClient.fetchCalendarObjects = mock.fn(async (params: FetchObjectsParams) => (params as { objectUrls?: string[] }).objectUrls
        ? [{ url, etag: '"e1"', data: eventIcal('other@fm') } as DAVCalendarObject]
        : []);
      const err = await outcome(client.deleteCalendarEvent(PERSONAL_URL + 'x.ics'));
      assert.equal(mockDAVClient.deleteCalendarObject.mock.callCount(), 0, `"${url}"`);
      assert.equal(err?.message, unreadableAtUrlText(PERSONAL_URL + 'x.ics', 'delete', '"Personal" ("")'), `"${url}"`);
    }
  });

  // The read answers and discloses where it can (#101), and names what it matched where it cannot.
  it('get_calendar_event names a matching copy that came back without data', async () => {
    const both = makeLookupClient(twoCalendars, readableAndUnreadable({ withheldFrom: 'query' }));
    const read = await both.client.getCalendarEventById('solo@fm');
    assert.equal(read.event.title, 'Personal copy');
    assert.equal(read.otherCopies, undefined);
    assert.deepEqual(read.unreadableCopies, [{ calendar: 'Work', url: WORK_URL + 'solo.ics' }]);
    const only = makeLookupClient(twoCalendars, onlyUnreadable());
    await assert.rejects(() => only.client.getCalendarEventById('solo@fm'), (err: Error) => {
      assert.equal(err.message, unusableMatchText('solo@fm', `"Work" ("${WORK_URL}solo.ics")`));
      return true;
    });
  });

  // The re-query that decides whether the addressed record's own UID reaches it alone: an
  // unreadable holder of that UID elsewhere might be a second copy, so the UID is not offered.
  // The refusal stays the collision one, since the caller's id met no unreadable record.
  it('does not offer the addressed record\'s UID when another holder of it came back without data', async () => {
    const realUrl = PERSONAL_URL + 'real.ics';
    const stored = decoyCarryingAnAddress(realUrl);
    stored[WORK_URL].push({ data: eventIcal('real@fm', 'Hidden'), url: WORK_URL + 'hidden.ics', etag: '"e-h"', withheldFrom: 'query' });
    const { client } = makeLookupClient(decoyCalendars, stored);
    await assert.rejects(() => client.deleteCalendarEvent(realUrl), assertUnreachableCollision('delete'));
  });

  // The same resource unreadable to the UID query but read whole by the url fetch was read, and
  // is the addressed record, not a second copy.
  it('does not refuse a record the url fetch read whole that the UID query could not', async () => {
    const { client, mockDAVClient } = makeLookupClient(twoCalendars, {
      [PERSONAL_URL]: [{ data: eventIcal(SELF_URL, 'Self'), url: SELF_URL, etag: '"e"', withheldFrom: 'query' }],
    });
    await client.deleteCalendarEvent(SELF_URL);
    assert.equal(mockDAVClient.deleteCalendarObject.mock.callCount(), 1);
  });
});
