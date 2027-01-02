import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { CALENDAR_URL_ECHO_LIMIT, AMBIGUOUS_COPY_URL_ECHO_LIMIT } from './caldav-limits.js';
import type { DAVCalendarObject } from 'tsdav';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { setDefaultTimezone } from './email-formatter.js';
import {
  withEtags, type DeleteObjectParams, type FetchObjectsParams, type UpdateObjectParams,
} from './testing/caldav-client-helpers.js';

describe('CalDAVCalendarClient.getCalendarEventById', () => {
  function createMockedClientWithObjects(calendarObjects: Array<{ data: string; url: string; etag?: string }>) {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => withEtags(calendarObjects)),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  it('returns the parsed event when the UID exists', async () => {
    const ical = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:get1@fm',
      'DTSTART:20260401T100000Z',
      'SUMMARY:Findable',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const { client } = createMockedClientWithObjects([{ data: ical, url: '/cal/personal/get1.ics', etag: '"etag1"' }]);

    const { event } = await client.getCalendarEventById('get1@fm');
    assert.equal(event.id, 'get1@fm');
    assert.equal(event.title, 'Findable');
  });

  // #102: parseICalValue does not trim, so a stored UID with padding around it must be
  // trimmed at ITS OWN call sites (the same exact-match category as the TZID substring
  // check) or a caller can no longer find the event by its real, unpadded id.
  it('finds an event by its unpadded id when the stored UID line carries padding', async () => {
    const ical = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID: padded-uid ',
      'DTSTART:20260401T100000Z',
      'SUMMARY:Padded UID',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const { client } = createMockedClientWithObjects([{ data: ical, url: '/cal/personal/padded.ics' }]);

    const { event } = await client.getCalendarEventById('padded-uid');
    assert.equal(event.id, 'padded-uid');
  });

  it('returns the STORED start and its zone exactly as written, unexpanded', async () => {
    // This is the call that reads a resource rather than a window over one, so it is the only
    // one that can give the stored property back. `list_calendar_events` rows are expansion
    // output (#142), which the server normalises to UTC instants and strips the RRULE from.
    setDefaultTimezone('America/New_York');
    try {
      const ical = [
        'BEGIN:VCALENDAR',
        'BEGIN:VEVENT',
        'UID:stored@fm',
        'DTSTART;TZID=Pacific/Auckland:20260320T083000',
        'DTEND;TZID=Pacific/Auckland:20260320T093000',
        'RRULE:FREQ=WEEKLY',
        'SUMMARY:Weekly sync',
        'END:VEVENT',
        'END:VCALENDAR',
      ].join('\r\n');
      const { client } = createMockedClientWithObjects([{ data: ical, url: '/cal/personal/stored.ics' }]);

      const { event } = await client.getCalendarEventById('stored@fm');
      // On the configured clock, with the stored clock and its zone beside it because that zone
      // differs: 08:30 in Auckland (+13) is 15:30 the day before in New York (-4).
      assert.equal(event.start, '2026-03-19T15:30:00');
      assert.deepEqual(event.native, { timeZone: 'Pacific/Auckland', start: '2026-03-20T08:30:00', end: '2026-03-20T09:30:00' });
      // And the series master, at its own DTSTART, with the rule intact: the unexpanded form
      // a listing row cannot show.
      assert.deepEqual(event.recurrenceRule, { frequency: 'weekly' });
      assert.equal(event.recurrenceId, undefined);
    } finally {
      setDefaultTimezone(undefined);
    }
  });

  it('shows a start and end stored as UTC on the configured zone\'s clock (#257)', async () => {
    setDefaultTimezone('America/New_York');
    try {
      const ical = [
        'BEGIN:VCALENDAR', 'BEGIN:VEVENT', 'UID:utc-stored@fm',
        'DTSTART:20270310T030000Z', 'DTEND:20270310T043000Z', 'SUMMARY:Call',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const { client } = createMockedClientWithObjects([{ data: ical, url: '/cal/personal/utc-stored.ics' }]);
      const { event } = await client.getCalendarEventById('utc-stored@fm');
      assert.equal(event.start, '2027-03-09T22:00:00');
      assert.equal(event.end, '2027-03-09T23:30:00');
      assert.equal('native' in event, false);
    } finally {
      setDefaultTimezone(undefined);
    }
  });

  it('keeps the UTC start of a series master, whose rule repeats that UTC time', async () => {
    setDefaultTimezone('America/New_York');
    try {
      const ical = [
        'BEGIN:VCALENDAR', 'BEGIN:VEVENT', 'UID:utc-series@fm',
        'DTSTART:20270310T030000Z', 'DTEND:20270310T043000Z', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Call',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const { client } = createMockedClientWithObjects([{ data: ical, url: '/cal/personal/utc-series.ics' }]);
      const { event } = await client.getCalendarEventById('utc-series@fm');
      assert.equal(event.start, '2027-03-10T03:00:00Z');
      assert.equal(event.end, '2027-03-10T04:30:00Z');
    } finally {
      setDefaultTimezone(undefined);
    }
  });

  it('keeps the UTC start of a master that lists its dates as RDATEs', async () => {
    setDefaultTimezone('America/New_York');
    try {
      const ical = [
        'BEGIN:VCALENDAR', 'BEGIN:VEVENT', 'UID:utc-rdate@fm',
        'DTSTART:20270310T030000Z', 'RDATE:20270317T030000Z', 'SUMMARY:Call',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const { client } = createMockedClientWithObjects([{ data: ical, url: '/cal/personal/utc-rdate.ics' }]);
      const { event } = await client.getCalendarEventById('utc-rdate@fm');
      assert.equal(event.start, '2027-03-10T03:00:00Z');
    } finally {
      setDefaultTimezone(undefined);
    }
  });

  it('keeps a UTC value whose local clock would fall in year 0000', async () => {
    setDefaultTimezone('America/New_York');
    try {
      const ical = [
        'BEGIN:VCALENDAR', 'BEGIN:VEVENT', 'UID:year-one@fm',
        'DTSTART:00010101T020000Z', 'SUMMARY:Call', 'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const { client } = createMockedClientWithObjects([{ data: ical, url: '/cal/personal/year-one.ics' }]);
      const { event } = await client.getCalendarEventById('year-one@fm');
      assert.equal(event.start, '0001-01-01T02:00:00Z');
    } finally {
      setDefaultTimezone(undefined);
    }
  });

  it('throws instead of returning null when the event does not exist', async () => {
    const { client } = createMockedClientWithObjects([]);
    await assert.rejects(
      () => client.getCalendarEventById('nonexistent@fm'),
      /Calendar event not found: "nonexistent@fm"/
    );
  });

  it('throws InvalidInputError for a not-found id so the boundary maps it to InvalidParams', async () => {
    // Pins the class, which the message assertion above cannot: a wrong event id is
    // caller-fixable.
    const { client } = createMockedClientWithObjects([]);
    await assert.rejects(
      () => client.getCalendarEventById('nonexistent@fm'),
      (err: Error) => {
        assert.equal(err.name, 'InvalidInputError');
        return true;
      },
    );
  });
});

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

  // ---- an id that names more than one record (#101) ----

  // A UID is unique per COLLECTION, not per account, and anyone who can send this account an
  // invitation chooses the UID it arrives under — so two calendars holding one id is a state a
  // stranger can create. These fixtures are that account.
  const duplicateInTwoCalendars = (
    personal: Partial<StoredObject> = {},
  ): Record<string, StoredObject[]> => ({
    [PERSONAL_URL]: [{ data: eventIcal('dup@fm', 'Personal copy'), url: PERSONAL_URL + 'dup.ics', etag: '"e1"', ...personal }],
    [WORK_URL]: [{ data: eventIcal('dup@fm', 'Work copy'), url: WORK_URL + 'dup.ics', etag: '"e2"' }],
  });

  const twoCalendars = [
    { displayName: 'Personal', url: PERSONAL_URL },
    { displayName: 'Work', url: WORK_URL },
  ];

  // The whole point of counting every copy instead of stopping at the first: a write that picks
  // one silently patches or destroys a record the caller never chose, and says nothing about the
  // one it left alone. Both copies are NAMED, because the caller cannot pick between them
  // without knowing what there is to pick from.
  it('refuses to update or delete an id that names more than one record, naming each copy', async () => {
    for (const [tool, call] of [
      ['update', (c: CalDAVCalendarClient) => c.updateCalendarEvent('dup@fm', { title: 'X' })],
      ['delete', (c: CalDAVCalendarClient) => c.deleteCalendarEvent('dup@fm')],
    ] as Array<[string, (c: CalDAVCalendarClient) => Promise<unknown>]>) {
      const { client, mockDAVClient } = makeLookupClient(twoCalendars, duplicateInTwoCalendars());
      await assert.rejects(
        () => call(client),
        (err: Error) => {
          assert.equal(err.name, 'InvalidInputError', tool);
          assert.match(err.message, /names 2 records/, tool);
          // The message says which call was refused, in the caller's own verb — "will not
          // one of them" is what a dropped action word leaves behind, and it reads as a
          // sentence the server did not finish writing.
          assert.match(err.message, new RegExp(`will not ${tool} one of them`), tool);
          // And it names the way through. A refusal that stops at "no" sends an LLM caller
          // hunting for an override flag, the same failure the repeating refusal met.
          assert.match(
            err.message,
            /Pass the `url` of the copy you mean as eventId instead — a resource url addresses exactly one record, and this tool accepts it wherever it accepts an id, unless another record's id is that same url\./,
            tool,
          );
          assert.match(err.message, /get_calendar_event still works on this id/, tool);
          // Each copy by the calendar a caller would recognise AND by the url that is the
          // only handle telling the two apart.
          for (const span of ['"Personal"', PERSONAL_URL + 'dup.ics', '"Work"', WORK_URL + 'dup.ics']) {
            assert.ok(err.message.includes(span), `${tool} refusal omitted ${span}`);
          }
          return true;
        },
      );
      // Nothing was written or destroyed on the way to the refusal.
      assert.equal(mockDAVClient.updateCalendarObject.mock.callCount(), 0, tool);
      assert.equal(mockDAVClient.deleteCalendarObject.mock.callCount(), 0, tool);
    }
  });

  // The caller's OWN id is echoed at CALENDAR_URL_ECHO_LIMIT — the bound eventNotFoundError uses
  // for the same value — and not at the ambiguity's copy bound, whose stated reason is about one
  // COPY's calendar and url. Every other fixture here uses an id too short to reach either bound.
  it('bounds the caller id it echoes at the calendar url bound, not the wider copy bound', async () => {
    const longId = `dup@fm${'p'.repeat(400)}`;
    const { client } = makeLookupClient(twoCalendars, {
      [PERSONAL_URL]: [{ data: eventIcal(longId, 'Personal copy'), url: PERSONAL_URL + 'dup.ics', etag: '"e1"' }],
      [WORK_URL]: [{ data: eventIcal(longId, 'Work copy'), url: WORK_URL + 'dup.ics', etag: '"e2"' }],
    });
    await assert.rejects(
      () => client.deleteCalendarEvent(longId),
      (err: Error) => {
        assert.match(err.message, /names 2 records/);
        // Cut at the narrower bound...
        assert.ok(err.message.includes(`dup@fm${'p'.repeat(CALENDAR_URL_ECHO_LIMIT - 6)}…`), err.message);
        // ...which is the whole point: at the copy bound it would still be carrying these.
        assert.ok(!err.message.includes('p'.repeat(AMBIGUOUS_COPY_URL_ECHO_LIMIT - 6)), err.message);
        return true;
      },
    );
  });

  // A calendar with no display name still has to be nameable, or the refusal lists a copy the
  // caller cannot tell from the others. The url is the fallback because it is the one thing a
  // collection always has. It is PADDED here because a url is server-authored text arriving in
  // a multistatus href, and an untrimmed one would put the padding inside the quoted span the
  // message renders it in.
  it('names a copy by its collection url, trimmed, when the calendar has no display name', async () => {
    const padded = `  ${PERSONAL_URL}  `;
    const { client } = makeLookupClient(
      [{ displayName: 'Work', url: WORK_URL }, { url: padded }],
      {
        [WORK_URL]: [{ data: eventIcal('dup@fm', 'Work copy'), url: WORK_URL + 'dup.ics', etag: '"e2"' }],
        [padded]: [{ data: eventIcal('dup@fm', 'Personal copy'), url: PERSONAL_URL + 'dup.ics', etag: '"e1"' }],
      },
    );
    await assert.rejects(
      () => client.deleteCalendarEvent('dup@fm'),
      (err: Error) => {
        // The COLLECTION url as the calendar's name, whole and unpadded — not blank, and not
        // the resource url standing in for it.
        assert.ok(err.message.includes(`"${PERSONAL_URL}" ("${PERSONAL_URL}dup.ics")`), err.message);
        return true;
      },
    );

    // And the read discloses it the same way, so the two surfaces name one account alike.
    const { otherCopies } = await client.getCalendarEventById('dup@fm');
    assert.deepEqual(otherCopies, [{ calendar: PERSONAL_URL, url: PERSONAL_URL + 'dup.ics' }]);
  });

  // get is read-only, so it answers rather than refusing — but it must not answer as though the
  // id named one record. The copy it returns is the FIRST in the lookup's stated order, which is
  // what makes "which one did I get" a testable question rather than an accident of discovery.
  it('answers a duplicated id with the first copy and discloses the others', async () => {
    const { client } = makeLookupClient(twoCalendars, duplicateInTwoCalendars());
    const { event, otherCopies } = await client.getCalendarEventById('dup@fm');

    assert.equal(event.title, 'Personal copy');
    assert.equal(event.url, PERSONAL_URL + 'dup.ics');
    assert.deepEqual(otherCopies, [{ calendar: 'Work', url: WORK_URL + 'dup.ics' }]);
  });

  // Silence on the ordinary single-copy read: a caller who is told nothing has to be able to
  // read that as "this id names one record", or the disclosure means nothing when it appears.
  it('says nothing about other copies when the id names one record', async () => {
    const { client } = makeLookupClient(twoCalendars, {
      [PERSONAL_URL]: [{ data: eventIcal('solo@fm'), url: PERSONAL_URL + 'solo.ics', etag: '"e"' }],
    });
    const result = await client.getCalendarEventById('solo@fm');
    assert.equal(result.otherCopies, undefined);
  });

  // ORDER MATTERS between the two refusals. A caller told "this is a repeating event" fixes that
  // by going to the web interface and never learns there is a second record; a caller told the id
  // is ambiguous can pass a url and get the repeating refusal next, which is the true answer for
  // the copy they meant. The ambiguity is also the more surprising of the two, and it is the one
  // a stranger can cause.
  it('raises the ambiguity refusal before the repeating-event refusal', async () => {
    // The FIRST copy repeats; the second does not. Under a first-match-wins lookup this id
    // reaches the repeating refusal, which is the wrong answer to give.
    const recurringIcal = eventIcal('dup@fm', 'Personal copy').replace(
      'SUMMARY:Personal copy',
      'RRULE:FREQ=WEEKLY\r\nSUMMARY:Personal copy',
    );
    for (const call of [
      (c: CalDAVCalendarClient) => c.updateCalendarEvent('dup@fm', { title: 'X' }),
      (c: CalDAVCalendarClient) => c.deleteCalendarEvent('dup@fm'),
    ]) {
      const { client } = makeLookupClient(twoCalendars, duplicateInTwoCalendars({ data: recurringIcal }));
      await assert.rejects(
        () => call(client),
        (err: Error) => {
          assert.match(err.message, /names 2 records/);
          assert.doesNotMatch(err.message, /is a repeating event/);
          return true;
        },
      );
    }
  });

  // And the refusal is about the RECORDS, not about how the id was spelled. A url resolves the
  // same resource the UID query already found, and the two paths are UNIONED — so an id that is
  // both is still one copy, and still writable. Without the dedupe every url-form write in the
  // account would refuse itself as ambiguous.
  it('counts a resource reached by both resolution paths once', async () => {
    // A UID that is ALSO the resource's own url: both loops resolve it, to the same record.
    const selfUrl = PERSONAL_URL + 'self.ics';
    const { client, mockDAVClient } = makeLookupClient(twoCalendars, {
      [PERSONAL_URL]: [{ data: eventIcal(selfUrl, 'Self'), url: selfUrl, etag: '"e"' }],
    });
    const { event, otherCopies } = await client.getCalendarEventById(selfUrl);
    assert.equal(event.title, 'Self');
    assert.equal(otherCopies, undefined);
    // ...and the write tools act on it rather than refusing.
    await client.deleteCalendarEvent(selfUrl);
    assert.equal(mockDAVClient.deleteCalendarObject.mock.callCount(), 1);
  });
});
