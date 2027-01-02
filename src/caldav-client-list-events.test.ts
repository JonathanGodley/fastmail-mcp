import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { sortEventsByStart } from './caldav-comparison.js';
import type { CalendarEvent } from './caldav-types.js';
import { callArguments } from './testing/mock-calls.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { setDefaultTimezone } from './email-formatter.js';
import { InvalidInputError } from './coerce.js';
import { formatCalendarEventList } from './response-formatters.js';
import { withEtags, type FetchObjectsParams } from './testing/caldav-client-helpers.js';

describe('CalDAVCalendarClient.getCalendarEvents', () => {
  function makeIcal(uid: string, summary: string, dtstart: string): string {
    return [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      `UID:${uid}`,
      `DTSTART:${dtstart}`,
      `SUMMARY:${summary}`,
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
  }

  function createMockedClient(calendarObjects: Array<{ data: string; url: string }>) {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => withEtags(calendarObjects)),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  it('sorts events by start date ascending', async () => {
    const objects = [
      { data: makeIcal('c@fm', 'Evening', '20260325T200000Z'), url: '/c.ics' },
      { data: makeIcal('a@fm', 'Morning', '20260325T080000Z'), url: '/a.ics' },
      { data: makeIcal('b@fm', 'Afternoon', '20260325T140000Z'), url: '/b.ics' },
    ];
    const { client } = createMockedClient(objects);
    // The window is named, and named as INSTANTS, so this test is about ordering and nothing
    // else. Left bounds-free it would get the default window (today plus a month, #142) and
    // silently become a test that March 2026 is in the past; written as dates it would depend
    // on whatever zone the host happens to be in.
    const { events, total } = await client.getCalendarEvents(
      undefined, 50, '2026-03-25T00:00:00Z', '2026-03-26T00:00:00Z',
    );

    assert.equal(events.length, 3);
    assert.equal(total, 3);
    assert.equal(events[0].title, 'Morning');
    assert.equal(events[1].title, 'Afternoon');
    assert.equal(events[2].title, 'Evening');
  });

  it('passes timeRange to fetchCalendarObjects when startDate/endDate provided', async () => {
    const objects = [
      { data: makeIcal('a@fm', 'Event', '20260325T100000Z'), url: '/a.ics' },
    ];
    const { client, mockDAVClient } = createMockedClient(objects);
    await client.getCalendarEvents(undefined, 50, '2026-03-25T00:00:00Z', '2026-03-26T00:00:00Z');

    const callArgs = callArguments(mockDAVClient.fetchCalendarObjects)[0];
    // WIDENED BY FOURTEEN HOURS AT EACH EDGE (#162). The range the caller asked for is
    // 25 March 00:00Z .. 26 March 00:00Z; the range SENT runs from the 24th at 10:00Z to the
    // 26th at 14:00Z, because the server withholds all-day and floating events from a window
    // that only touches their UTC day. What comes back is then filtered exactly against the
    // caller's own window.
    assert.deepEqual(callArgs.timeRange, {
      start: '2026-03-24T10:00:00Z',
      end: '2026-03-26T14:00:00Z',
    });
    // Expansion rides with the time range: without it a recurring series comes back as its
    // master, dated wherever the series began, and no in-window occurrence exists to report.
    assert.equal(callArgs.expand, true);
  });

  it('sends a 31-day window from local today, expanded, when no dates are provided (#142)', async () => {
    // The clock is INJECTED and the zone PINNED, because a default window computed from the
    // real clock could only be asserted against a value this test recomputed the same way.
    setDefaultTimezone('Australia/Sydney');
    try {
      const client = new CalDAVCalendarClient({
        username: 'test',
        password: 'test',
        // Noon on 24 August in Sydney (+10). The local day is the 24th, whose midnight is
        // 2026-08-23T14:00:00Z — a different UTC day, which is the point of the pin.
        now: () => Date.parse('2026-08-24T02:00:00Z'),
      });
      const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
        fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
      });
      (client as any).client = mockDAVClient;

      const { windowClamp } = await client.getCalendarEvents(undefined, 50);

      const callArgs = callArguments(mockDAVClient.fetchCalendarObjects)[0];
      // Local midnight today .. 31 fixed days later, widened by fourteen hours at each edge
      // like any other window.
      assert.deepEqual(callArgs.timeRange, {
        start: '2026-08-23T00:00:00Z',
        end: '2026-09-24T04:00:00Z',
      });
      // Expansion rides with the range here exactly as it does for a caller-named window: a
      // default window that reported series masters would answer the wrong question.
      assert.equal(callArgs.expand, true);
      // And it is disclosed, for the same reason every other narrowing is: a caller who is
      // not told reads "nothing" as an empty calendar rather than as "not the days I meant".
      assert.ok(windowClamp, 'an invented window must be disclosed');
      assert.equal(windowClamp!.invented, 'both');
      assert.equal(windowClamp!.start, '2026-08-24T00:00:00');
      assert.equal(windowClamp!.end, '2026-09-24T00:00:00');
    } finally {
      setDefaultTimezone(undefined);
    }
  });

  it('resolves relative bounds against the injected clock and carries what they became (#269)', async () => {
    setDefaultTimezone('Australia/Sydney');
    try {
      const client = new CalDAVCalendarClient({
        username: 'test',
        password: 'test',
        // Noon on 24 August in Sydney (+10); the UTC date is the same, the local midnight is not.
        now: () => Date.parse('2026-08-24T02:00:00Z'),
      });
      const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
        fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
      });
      (client as any).client = mockDAVClient;

      const result = await client.getCalendarEvents(undefined, 50, 'yesterday', '+1w');

      // Widened by fourteen hours at each edge, like any other window.
      assert.deepEqual(callArguments(mockDAVClient.fetchCalendarObjects)[0].timeRange, {
        start: '2026-08-22T00:00:00Z',
        end: '2026-09-01T04:00:00Z',
      });
      assert.deepEqual(result.relativeDates, [
        { param: 'startDate', form: 'yesterday', date: '2026-08-23', resolved: '2026-08-22T14:00:00Z' },
        { param: 'endDate', form: '+1w', date: '2026-08-31', resolved: '2026-08-31T14:00:00Z', end: 'whole-day' },
      ]);
    } finally {
      setDefaultTimezone(undefined);
    }
  });

  it('carries the saturated instant for a relative bound past the last expressible date (#269)', async () => {
    setDefaultTimezone('America/New_York');
    try {
      const client = new CalDAVCalendarClient({
        username: 'test',
        password: 'test',
        // 07:00 on 31 December in New York (-5): the end of 9999-12-31 there is past year 9999 in UTC.
        now: () => Date.parse('2026-12-31T12:00:00Z'),
      });
      const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
        fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
      });
      (client as any).client = mockDAVClient;

      const result = await client.getCalendarEvents(undefined, 50, 'today', '+7973y');

      assert.deepEqual(result.relativeDates?.[1],
        { param: 'endDate', form: '+7973y', date: '9999-12-31', resolved: '9999-12-31T23:59:59Z', end: 'saturated' });
    } finally {
      setDefaultTimezone(undefined);
    }
  });

  it('names endDate when it refuses an endDate (#269)', async () => {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test', now: () => Date.parse('2026-08-24T02:00:00Z') });
    (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
    });
    for (const endDate of ['soon', '+9999y']) {
      await assert.rejects(() => client.getCalendarEvents(undefined, 50, '2026-08-01', endDate),
        (e: any) => e instanceof InvalidInputError && /^endDate (is not a valid date|"\+9999y" resolves)/.test(e.message), endDate);
    }
  });
});

// `limit` slices this list, so the ORDER decides which events a caller never sees.
describe('sortEventsByStart orders by the instant, not the spelling', () => {
  it('places a TZID-stripped wall clock against a UTC value correctly', () => {
    // The two spellings a real calendar mixes: Fastmail stores a user-created event against a
    // named zone (whose TZID this read drops, leaving bare digits) and an external invitation
    // usually arrives in UTC. On an account well ahead of UTC the bare 08:30 is hours EARLIER
    // than the 08:00Z beside it; compared as strings it sorted after it.
    const events = [
      { id: 'utc', title: 'UTC', start: '2026-03-25T08:00:00Z' },
      { id: 'local', title: 'Local', start: '2026-03-25T08:30:00' },
    ] as any[];
    sortEventsByStart(events, 'Australia/Sydney');
    assert.deepEqual(events.map(e => e.id), ['local', 'utc']);
    // And the other way in a zone behind UTC, so this cannot pass on a sign error.
    sortEventsByStart(events, 'America/New_York');
    assert.deepEqual(events.map(e => e.id), ['utc', 'local']);
  });

  it('places an all-day date at local midnight, on the same scale as the rest', () => {
    const events = [
      { id: 'timed', title: 'Timed', start: '2026-03-25T00:30:00Z' },
      { id: 'allday', title: 'All day', start: '2026-03-25' },
    ] as any[];
    // Sydney midnight on the 25th is 2026-03-24T13:00Z, before the 00:30Z value.
    sortEventsByStart(events, 'Australia/Sydney');
    assert.deepEqual(events.map(e => e.id), ['allday', 'timed']);
  });

  it('keeps an unreadable start where the limit cannot cut it off', () => {
    // It cannot be placed; placing it last would put it exactly where the slice truncates,
    // turning "cannot order this" into "dropped this".
    const events = [
      { id: 'good', title: 'Good', start: '2026-03-25T08:00:00Z' },
      { id: 'bad', title: 'Bad' },
    ] as any[];
    sortEventsByStart(events, 'Australia/Sydney');
    assert.deepEqual(events.map(e => e.id), ['bad', 'good']);
  });

  it('orders by an event\'s OWN named zone (#139), not the configured zone passed in', () => {
    // Both starts read as the same bare wall-clock digits, but one event carries its own
    // timeZone naming a zone hours behind the one passed as the fallback. Sorting on the
    // fallback alone would treat them as simultaneous; sorting on each event's own zone
    // does not.
    const events = [
      { id: 'auckland', title: 'NZ', start: '2026-03-25T08:00:00', timeZone: 'Pacific/Auckland' },
      { id: 'sydney', title: 'AU', start: '2026-03-25T08:00:00' },
    ] as any[];
    sortEventsByStart(events, 'Australia/Sydney');
    // Auckland is ahead of Sydney, so the same wall-clock digits there are an EARLIER instant.
    assert.deepEqual(events.map(e => e.id), ['auckland', 'sydney']);
  });

  it('falls back to the configured zone for an event whose own timeZone cannot be resolved', () => {
    // zoneOffsetMsAt throws on an unusable name, so sorting a Windows TZID straight through it
    // would fail the listing. The isUsableTimezone guard is what keeps this event pinned to the
    // configured (Sydney) fallback instead.
    const events = [
      { id: 'windows', title: 'Third-party', start: '2026-03-25T08:00:00', timeZone: 'AUS Eastern Standard Time' },
      { id: 'sydney', title: 'AU', start: '2026-03-25T08:00:00' },
    ] as any[];
    sortEventsByStart(events, 'Australia/Sydney');
    // Read in the same (Sydney) fallback zone, identical wall-clock digits are simultaneous,
    // so the tiebreak orders them: neither has a url, and 'sydney' sorts before 'windows'.
    assert.deepEqual(events.map(e => e.id), ['sydney', 'windows']);
  });

  it('reads a leading-slash TZID the same way the window filter does (#162)', () => {
    // The sort and the filter share one zone rule (`zoneForValue`) rather than each stating
    // its own, because a read that ordered an event in one zone and filtered it in another
    // would put it at the wrong place in a list `limit` then truncates. This is the case that
    // separated them: the RFC 5545 global form of a TZID, which ICU rejects until the leading
    // slash is stripped.
    const events = [
      { id: 'newyork', title: 'US', start: '2026-03-25T08:00:00', timeZone: '/America/New_York' },
      { id: 'sydney', title: 'AU', start: '2026-03-25T08:00:00' },
    ] as any[];
    sortEventsByStart(events, 'Australia/Sydney');
    // New York is behind Sydney, so the same wall-clock digits there are a LATER instant.
    // Falling back to Sydney would make the two simultaneous, and the tiebreak would then put
    // 'newyork' first.
    assert.deepEqual(events.map(e => e.id), ['sydney', 'newyork']);
  });

  // Each page is a fresh read sliced at `position` (#169), so rows that share an instant must
  // land in the same order on every read, or one repeats across a page boundary and another
  // is never shown.
  it('orders rows sharing an instant the same way whatever order they arrive in', () => {
    const rows = [
      // One UID held in two calendars.
      { id: 'dup@fm', url: '/cal/work/dup.ics', title: 'Dup', start: '2027-03-02T09:00:00Z' },
      { id: 'dup@fm', url: '/cal/personal/dup.ics', title: 'Dup', start: '2027-03-02T09:00:00Z' },
      // A series' first occurrence and an override moved onto the same instant: same id, url
      // and start, told apart only by the override's recurrenceId.
      { id: 's@fm', url: '/cal/work/s.ics', title: 'S', start: '2027-03-02T09:00:00Z', isRecurring: true },
      { id: 's@fm', url: '/cal/work/s.ics', title: 'S', start: '2027-03-02T09:00:00Z', isRecurring: true, recurrenceId: '2027-03-05T09:00:00Z' },
      // The same instant spelled as a Sydney wall clock (AEDT, UTC+11).
      { id: 'solo@fm', url: '/cal/work/solo.ics', title: 'Solo', start: '2027-03-02T20:00:00' },
      // The unreadable group ties too.
      { id: 'bad-b@fm', url: '/cal/work/bad-b.ics', title: 'Untitled' },
      { id: 'bad-a@fm', url: '/cal/personal/bad-a.ics', title: 'Untitled', start: 'not a date' },
      // One record's two blocks, told apart only by their raw start.
      { id: 'bad-c@fm', url: '/cal/work/bad-c.ics', title: 'Untitled', start: 'garbage 2' },
      { id: 'bad-c@fm', url: '/cal/work/bad-c.ics', title: 'Untitled', start: 'garbage 1' },
      // Equal on every named key, different elsewhere: one record's duplicated block.
      { id: 'twin@fm', url: '/cal/work/twin.ics', title: 'Twin B', start: '2027-03-02T09:00:00Z' },
      { id: 'twin@fm', url: '/cal/work/twin.ics', title: 'Twin A', start: '2027-03-02T09:00:00Z' },
    ];
    const keyOf = (e: any) => `${e.url}|${e.id}|${e.recurrenceId ?? ''}|${e.start ?? ''}|${e.title}`;
    const orders: any[][] = [];
    for (let shift = 0; shift < rows.length; shift++) {
      const rotated = [...rows.slice(shift), ...rows.slice(0, shift)];
      orders.push(rotated, [...rotated].reverse());
    }
    const seen = orders.map((order) => {
      const events = order.map(e => ({ ...e })) as any[];
      sortEventsByStart(events, 'Australia/Sydney');
      return events.map(keyOf);
    });
    for (const order of seen) assert.deepEqual(order, seen[0]);
    // Unreadable first.
    assert.deepEqual(seen[0].slice(0, 4).map(k => k.split('|')[1]).sort(), ['bad-a@fm', 'bad-b@fm', 'bad-c@fm', 'bad-c@fm']);
    // The occurrence the server sent without a recurrenceId comes before the override.
    assert.ok(
      seen[0].indexOf('/cal/work/s.ics|s@fm||2027-03-02T09:00:00Z|S') < seen[0].indexOf('/cal/work/s.ics|s@fm|2027-03-05T09:00:00Z|2027-03-02T09:00:00Z|S'),
      seen[0].join('\n'),
    );
  });
});

// The page is a slice of the fully sorted, window-filtered set (#169).
describe('CalDAVCalendarClient.getCalendarEvents paging', () => {
  before(() => setDefaultTimezone('Australia/Sydney'));
  after(() => setDefaultTimezone(undefined));

  const vevent = (uid: string, start: string, extra: string[] = []) => [
    'BEGIN:VEVENT', `UID:${uid}`, `SUMMARY:${uid}`, `DTSTART:${start}`, ...extra, 'END:VEVENT',
  ];
  const ics = (...blocks: string[][]) =>
    ['BEGIN:VCALENDAR', ...blocks.flat(), 'END:VCALENDAR'].join('\r\n');

  // Five rows at 09:00Z on the 2nd: one UID in both calendars, a series' first occurrence
  // with an override moved onto the same instant, and a one-off. One row either side.
  const WORK = [
    { url: '/cal/work/early.ics', data: ics(vevent('early@fm', '20270301T080000Z')) },
    { url: '/cal/work/dup.ics', data: ics(vevent('dup@fm', '20270302T090000Z')) },
    {
      url: '/cal/work/s.ics',
      data: ics(
        vevent('s@fm', '20270302T090000Z'),
        vevent('s@fm', '20270302T090000Z', ['RECURRENCE-ID:20270305T090000Z']),
      ),
    },
    { url: '/cal/work/solo.ics', data: ics(vevent('solo@fm', '20270302T090000Z')) },
  ];
  const PERSONAL = [
    { url: '/cal/personal/dup.ics', data: ics(vevent('dup@fm', '20270302T090000Z')) },
    { url: '/cal/personal/late.ics', data: ics(vevent('late@fm', '20270303T090000Z')) },
  ];

  function pagingClient(reversed = false) {
    const calendars = [
      { displayName: 'Work', url: '/cal/work/' },
      { displayName: 'Personal', url: '/cal/personal/' },
    ];
    const byCalendar: Record<string, typeof WORK> = { '/cal/work/': WORK, '/cal/personal/': PERSONAL };
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const mockDAVClient = makeMockDAVClient(reversed ? [...calendars].reverse() : calendars, {
      fetchCalendarObjects: mock.fn(async (p: FetchObjectsParams) => {
        const objects = byCalendar[p.calendar.url];
        return reversed ? [...objects].reverse() : objects;
      }),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  const WINDOW = ['2027-03-01', '2027-03-10'] as const;
  const keyOf = (e: CalendarEvent) => `${e.url}|${e.id}|${e.recurrenceId ?? ''}`;

  it('covers the whole sorted set once, with no row on two pages, at every page size', async () => {
    const { client } = pagingClient();
    const whole = await client.getCalendarEvents(undefined, 100, ...WINDOW);
    assert.equal(whole.total, 7);
    const wholeKeys = whole.events.map(keyOf);
    assert.equal(new Set(wholeKeys).size, 7, wholeKeys.join('\n'));

    for (const limit of [1, 2, 3]) {
      const paged: string[] = [];
      for (let position = 0; position < whole.total; position += limit) {
        // A fresh client per page, its server answering in the opposite order, so the page
        // boundary cannot lean on one read's arrival order.
        const { client: fresh } = pagingClient(position % 2 === 1);
        const page = await fresh.getCalendarEvents(undefined, limit, ...WINDOW, position);
        assert.equal(page.total, 7);
        assert.equal(page.position, position);
        paged.push(...page.events.map(keyOf));
      }
      assert.deepEqual(paged, wholeKeys, `limit ${limit}`);
    }
  });

  it('returns the same order whatever order the server answers in', async () => {
    const forward = await pagingClient(false).client.getCalendarEvents(undefined, 100, ...WINDOW);
    const backward = await pagingClient(true).client.getCalendarEvents(undefined, 100, ...WINDOW);
    assert.deepEqual(backward.events.map(keyOf), forward.events.map(keyOf));
  });

  it('answers a position past the end with an empty page and the real total', async () => {
    const { client } = pagingClient();
    const page = await client.getCalendarEvents(undefined, 50, ...WINDOW, 99);
    assert.deepEqual(page.events, []);
    assert.equal(page.total, 7);
    assert.equal(page.position, 99);
  });

  it('offers nextPosition exactly while rows remain', async () => {
    const { client } = pagingClient();
    const summary = async (limit: number, position?: number) =>
      formatCalendarEventList(await client.getCalendarEvents(undefined, limit, ...WINDOW, position)).split('\n')[0];
    assert.equal(await summary(3), 'Showing 3 of 7 results. nextPosition: 3 (pass position:3 for the next page).');
    assert.equal(await summary(3, 3), 'Showing 3 of 7 results from position 3. nextPosition: 6 (pass position:6 for the next page).');
    // A short last page and an exact last page both end the listing.
    assert.equal(await summary(3, 6), 'Showing 1 of 7 results from position 6.');
    assert.equal(await summary(4, 3), 'Showing 4 of 7 results from position 3.');
  });
});
