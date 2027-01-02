import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { calendarQuery as tsdavCalendarQuery } from 'tsdav';
import type { DAVCalendarObject } from 'tsdav';
import { callArguments } from './testing/mock-calls.js';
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
  const TASKS_URL = 'https://caldav.example.invalid/dav/calendars/user/probe/tasks/';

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

  // Not "Calendar event not found": that answers about the account, for a call that never named
  // an event.
  it('rejects an eventId that is only whitespace, before any query is built', async () => {
    for (const call of [
      (c: CalDAVCalendarClient) => c.getCalendarEventById('   '),
      (c: CalDAVCalendarClient) => c.updateCalendarEvent('   ', { title: 'X' }),
      (c: CalDAVCalendarClient) => c.deleteCalendarEvent('   '),
    ]) {
      const { client, fetchCalendarObjects } = makeLookupClient(
        [{ displayName: 'Personal', url: PERSONAL_URL }],
        onePersonalEvent(),
      );
      await assert.rejects(
        () => call(client),
        (err: Error) => {
          assert.equal(err.name, 'InvalidInputError');
          // The hint is asserted with the subject: a rejection that says only "cannot be empty"
          // leaves a caller no better off than the not-found answer this replaced.
          assert.match(err.message, /eventId cannot be empty; pass an event id or url from list_calendar_events/);
          return true;
        },
      );
      assert.equal(fetchCalendarObjects.mock.callCount(), 0);
    }
  });

  // A lenient client can send `123` for `"123"`. Refused naming the type, as a non-string id in
  // `coerceStringArrayStrict` is: a large number's String() is not the digits the caller meant.
  it('rejects a non-string eventId by its type, before any query is built', async () => {
    const numeric = 123 as unknown as string;
    for (const call of [
      (c: CalDAVCalendarClient) => c.getCalendarEventById(numeric),
      (c: CalDAVCalendarClient) => c.updateCalendarEvent(numeric, { title: 'X' }),
      (c: CalDAVCalendarClient) => c.deleteCalendarEvent(numeric),
    ]) {
      const { client, fetchCalendarObjects } = makeLookupClient(
        [{ displayName: 'Personal', url: PERSONAL_URL }],
        onePersonalEvent(),
      );
      await assert.rejects(
        () => call(client),
        (err: Error) => {
          assert.equal(err.name, 'InvalidInputError');
          assert.match(err.message, /eventId must be a string; received number\. Pass an event id or url from list_calendar_events/);
          return true;
        },
      );
      assert.equal(fetchCalendarObjects.mock.callCount(), 0);
    }
  });

  it('names an array eventId as an array, and still calls a null one empty', async () => {
    const { client } = makeLookupClient([{ displayName: 'Personal', url: PERSONAL_URL }], onePersonalEvent());
    await assert.rejects(
      () => client.getCalendarEventById([] as unknown as string),
      /eventId must be a string; received array\./,
    );
    for (const absent of [null, undefined]) {
      await assert.rejects(
        () => client.getCalendarEventById(absent as unknown as string),
        /eventId cannot be empty; pass an event id or url from list_calendar_events/,
      );
    }
  });

  // ---- the targeted query itself ----

  it('asks each selectable calendar for the UID rather than downloading the collection', async () => {
    const byCalendar: Record<string, StoredObject[]> = {
      [PERSONAL_URL]: [{ data: eventIcal('wanted@fm', 'Found'), url: PERSONAL_URL + 'wanted.ics', etag: '"e1"' }],
      [WORK_URL]: [{ data: eventIcal('other@fm'), url: WORK_URL + 'other.ics', etag: '"e2"' }],
    };
    const { client, fetchCalendarObjects } = makeLookupClient(
      [
        { displayName: 'Personal', url: PERSONAL_URL },
        { displayName: 'Work', url: WORK_URL },
        // Filtered out before any query is built, the same set the read path searches.
        { displayName: 'DEFAULT_TASK_CALENDAR_NAME', url: TASKS_URL },
      ],
      byCalendar,
    );

    const { event } = await client.getCalendarEventById('wanted@fm');
    assert.equal(event.title, 'Found');

    // One query per SELECTABLE calendar, and no unfiltered fetch anywhere: the hidden task
    // collection is never asked, and neither call went out without a filter.
    const calls = fetchCalendarObjects.mock.calls.map(c => c.arguments);
    assert.equal(calls.length, 2);
    assert.deepEqual(calls.map(c => (c[0].calendar as { url: string }).url), [PERSONAL_URL, WORK_URL]);
    for (const [params] of calls) {
      assert.ok(params.filters, 'every lookup query carries a UID filter');
      assert.equal((params as { objectUrls?: string[] }).objectUrls, undefined);
    }
  });

  // The filter shape is the one MEASURED against the live account, not one read off a spec:
  // `match-type` is a CardDAV attribute that Cyrus honours on CalDAV, and the absence of a
  // `collation` attribute is what leaves RFC 4791's default in force. Both facts are load-bearing
  // (see uidEqualsFilter and scripts/probes/calendar-uid-query.probe.mjs), so both are pinned.
  it('sends a UID prop-filter with match-type="equals" and no collation', async () => {
    const { client, fetchCalendarObjects } = makeLookupClient(
      [{ displayName: 'Personal', url: PERSONAL_URL }],
      onePersonalEvent(),
    );
    await client.getCalendarEventById('solo@fm');

    const filters = callArguments(fetchCalendarObjects)[0].filters as any;
    const vcalendar = filters[0]['comp-filter'];
    assert.equal(vcalendar._attributes.name, 'VCALENDAR');
    const vevent = vcalendar['comp-filter'];
    assert.equal(vevent._attributes.name, 'VEVENT');
    const propFilter = vevent['prop-filter'];
    assert.equal(propFilter._attributes.name, 'UID');
    assert.deepEqual(propFilter['text-match']._attributes, { 'match-type': 'equals' });
    assert.equal(propFilter['text-match']._text, 'solo@fm');
  });

  // A server that answers a `match-type="equals"` query with everything whose UID merely CONTAINS
  // the value would hand back records the caller never named — and, since two destructive tools
  // count the copies an id resolves to, would invent an ambiguity the account does not have. The
  // exact-equality check on the parsed UID is what stops that, so it is pinned against a fake
  // that deliberately matches loosely.
  it('does not accept a copy whose UID merely contains the id asked for', async () => {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const stored = { data: eventIcal('abc-123-longer@fm'), url: PERSONAL_URL + 'loose.ics', etag: '"e"' };
    (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: PERSONAL_URL }], {
      // A LOOSE server: it ignores match-type and answers with everything containing the value.
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => [stored]),
      deleteCalendarObject: mock.fn(async (_p: DeleteObjectParams) => ({ status: 200 })),
    });
    await assert.rejects(
      () => client.getCalendarEventById('abc-123'),
      /Calendar event not found: "abc-123"/,
    );
  });

  // ---- no fallback when the server refuses the query ----

  // The premise the no-fallback design rests on, pinned against tsdav itself rather than
  // described: a non-2xx entry anywhere in the multistatus makes the query THROW, so a server
  // that refuses the UID filter can never read as "this calendar holds no such event". A tsdav
  // upgrade that softened this would take the refusal with it, silently.
  it('tsdav throws on a calendar-query the server refused, rather than returning no rows', async () => {
    const refusal =
      '<?xml version="1.0" encoding="utf-8"?>' +
      '<D:multistatus xmlns:D="DAV:"><D:response>' +
      '<D:href>/dav/calendars/user/probe/personal/</D:href>' +
      '<D:status>HTTP/1.1 403 Forbidden</D:status>' +
      '</D:response></D:multistatus>';
    await assert.rejects(
      () => tsdavCalendarQuery({
        url: PERSONAL_URL,
        props: { 'd:getetag': {} },
        depth: '1',
        fetch: (async () => davXmlResponse(refusal)) as typeof globalThis.fetch,
      }),
      /Collection query failed: 403/,
    );
  });

  // And the consequence for this client: the refusal reaches the caller. There is deliberately no
  // second, unfiltered pass — a lookup that quietly fell back would answer from a different set of
  // records than the one it says it searched.
  it('lets a refused query reach the caller instead of falling back to a full scan', async () => {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const fetchCalendarObjects = mock.fn(async (_p: FetchObjectsParams) => {
      throw new Error('Collection query failed: 403 Forbidden. ');
    });
    (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: PERSONAL_URL }], {
      fetchCalendarObjects,
    });
    await assert.rejects(() => client.getCalendarEventById('solo@fm'), /Collection query failed: 403/);
    assert.equal(fetchCalendarObjects.mock.callCount(), 1);
  });

  // ---- the url form is resolved by matching, never by fetching what the caller typed ----

  it('fetches a url that sits inside a discovered calendar, addressed to that collection', async () => {
    const { client, fetchCalendarObjects } = makeLookupClient(
      [{ displayName: 'Personal', url: PERSONAL_URL }],
      onePersonalEvent(),
    );
    const { event } = await client.getCalendarEventById(PERSONAL_URL + 'solo.ics');
    assert.equal(event.id, 'solo@fm');

    // Two calls: the UID query (which matches nothing, since no UID equals that url) and the
    // addressed fetch against the collection the url was matched to.
    const calls = fetchCalendarObjects.mock.calls.map(c => c.arguments);
    assert.equal(calls.length, 2);
    assert.deepEqual((calls[1][0] as { objectUrls?: string[] }).objectUrls, [PERSONAL_URL + 'solo.ics']);
    assert.equal((calls[1][0].calendar as { url: string }).url, PERSONAL_URL);
  });

  // This client sends the CalDAV app password on every request it makes, and nothing else
  // confines where those requests point — so a url-shaped id that does not sit under a discovered
  // collection is REFUSED rather than fetched. Each case below is a string that a prefix test, or
  // a decode-then-rejoin, would have let through.
  it('never fetches a url outside the discovered calendars', async () => {
    for (const outside of [
      // Another host entirely.
      'https://attacker.example/dav/calendars/user/probe/personal/solo.ics',
      // A sibling collection whose name merely STARTS with a discovered one's.
      'https://caldav.example.invalid/dav/calendars/user/probe/personal-archive/solo.ics',
      // One level up: the collection itself is not a resource inside it.
      PERSONAL_URL,
      // %2F, which decodes to a separator that was never a separator. Compared as decoded
      // SEGMENTS this is one segment called "personal/solo.ics" sitting beside the calendars,
      // not a child of "personal" (#136 met the same trap on the calendar home).
      'https://caldav.example.invalid/dav/calendars/user/probe/personal%2Fsolo.ics',
      // A bare relative reference, which has no origin and no path to sit under.
      'solo.ics',
      // A string that is not a URL at all: it resolves to nothing and matches nothing, rather
      // than throwing out of the lookup.
      'http://[',
    ]) {
      const { client, fetchCalendarObjects } = makeLookupClient(
        [{ displayName: 'Personal', url: PERSONAL_URL }],
        onePersonalEvent(),
      );
      await assert.rejects(() => client.getCalendarEventById(outside), /Calendar event not found/);
      // Exactly one call — the UID query. No addressed fetch was made at all, so the app
      // password never went anywhere the caller's string chose.
      const calls = fetchCalendarObjects.mock.calls.map(c => c.arguments);
      assert.equal(calls.length, 1, `an addressed fetch was made for ${outside}`);
      assert.equal((calls[0][0] as { objectUrls?: string[] }).objectUrls, undefined);
    }
  });

  // A UID is attacker-authored — anyone who can send this account an invitation writes one — so a
  // UID can be url-shaped. Both forms are tried and the results unioned, never branched between on
  // the shape of the string, or an event with a url-shaped UID would be unfindable by its own id.
  it('finds an event whose UID is itself url-shaped', async () => {
    const urlShapedUid = 'https://calendar.example.com/import/9f3.ics';
    const byCalendar: Record<string, StoredObject[]> = {
      [PERSONAL_URL]: [{ data: eventIcal(urlShapedUid, 'Imported'), url: PERSONAL_URL + 'imported.ics', etag: '"e"' }],
    };
    const { client } = makeLookupClient([{ displayName: 'Personal', url: PERSONAL_URL }], byCalendar);
    const { event } = await client.getCalendarEventById(urlShapedUid);
    assert.equal(event.title, 'Imported');
  });

  // ---- a value the REPORT body cannot carry ----

  // xml-js escapes `<` and `&` in a text node (MEASURED — see uidEqualsFilter), so an
  // attacker-authored UID cannot inject markup into the query. What it does NOT escape is
  // everything XML 1.0's `Char` production excludes: the C0 characters other than tab, CR and
  // LF, and the two BMP noncharacters U+FFFE and U+FFFF. Those travel RAW, the document is
  // ill-formed, the server answers 400 — and that reached the caller as an InternalError telling
  // them to retry a call that can never work. Rejected here instead, before anything is sent.
  it('rejects an eventId carrying a character XML cannot carry, before any query is built', async () => {
    for (const hostile of [
      'a\u0000b', 'a\u0007b', 'a\u001Fb', 'a\u000Bb',
      // The noncharacters. Not control characters at all, which is why a C0-only guard let them
      // through — and they encode to real UTF-8 bytes, so unlike a lone surrogate nothing on the
      // way to the wire turns them into something legal.
      'a\uFFFEb', 'a\uFFFFb',
    ]) {
      const { client, fetchCalendarObjects } = makeLookupClient(
        [{ displayName: 'Personal', url: PERSONAL_URL }],
        onePersonalEvent(),
      );
      await assert.rejects(
        () => client.getCalendarEventById(hostile),
        (err: Error) => {
          assert.equal(err.name, 'InvalidInputError');
          assert.match(err.message, /eventId contains a character/);
          // The remedy too, not just the diagnosis: a message that names the fault and stops
          // leaves the caller with nowhere to go, and this is the one id that no retry fixes.
          assert.match(err.message, /Pass an event id or url from list_calendar_events\.$/);
          return true;
        },
        JSON.stringify(hostile),
      );
      // The value never reached the wire.
      assert.equal(fetchCalendarObjects.mock.callCount(), 0, JSON.stringify(hostile));
    }
  });

  // Tab, CR and LF are legal XML characters, so a value carrying one is a request the server
  // ANSWERS — with nothing, because no UID contains them. That stays a not-found, which is what
  // a wrong-but-sendable id has always been: the rejection above is scoped to what the request
  // cannot carry, not to every value that will not match.
  it('sends an eventId carrying a tab, and reports the ordinary not-found', async () => {
    const { client, fetchCalendarObjects } = makeLookupClient(
      [{ displayName: 'Personal', url: PERSONAL_URL }],
      onePersonalEvent(),
    );
    await assert.rejects(() => client.getCalendarEventById('a\tb'), /Calendar event not found/);
    assert.equal(fetchCalendarObjects.mock.callCount(), 1);
  });

  // The characters NEXT to the rejected ones, so the class is pinned on both sides. A guard
  // written to "everything that looks unusual" would take these too, and each is a value the
  // request can carry perfectly well:
  //   U+FFFD  the replacement character — inside `Char`, and the very thing a lone surrogate
  //           BECOMES, so rejecting it would refuse the sanitised form of a legal input;
  //   U+FDD0  a noncharacter that XML 1.0 nonetheless admits, unlike U+FFFE;
  //   U+D800  a lone surrogate. MEASURED: `TextEncoder` emits EF BF BD for it, so what reaches
  //           the wire is U+FFFD and the body stays well-formed — the encoder fixes this one,
  //           and a reject here would refuse an id the server would have answered;
  //   U+1F600 a valid surrogate PAIR, whose two code units are both in the surrogate range and
  //           must not be taken for something rejected. The guard holds no surrogate at all, so
  //           this is a property of the class rather than of how the pattern reads the string.
  it('sends the characters either side of the rejected class, rather than refusing them', async () => {
    for (const sendable of ['a\uFFFDb', 'a\uFDD0b', 'a\uD800b', 'a\u{1F600}b']) {
      const { client, fetchCalendarObjects } = makeLookupClient(
        [{ displayName: 'Personal', url: PERSONAL_URL }],
        onePersonalEvent(),
      );
      await assert.rejects(
        () => client.getCalendarEventById(sendable),
        /Calendar event not found/,
        JSON.stringify(sendable),
      );
      assert.equal(fetchCalendarObjects.mock.callCount(), 1, JSON.stringify(sendable));
    }
  });
});
