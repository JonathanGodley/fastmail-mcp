import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { callArguments } from './testing/mock-calls.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
// The calendar window's local-day resolution reads the deployment's configured zone from
// the single place it is stored, so a test that asserts on a window has to pin that zone.
import { setDefaultTimezone } from './email-formatter.js';
import { type FetchObjectsParams } from './testing/caldav-client-helpers.js';

describe('CalDAVCalendarClient.getCalendarEvents across several calendars', () => {
  // A date-only window is resolved as a LOCAL day (#138), so every assertion about the
  // `timeRange` this client sends depends on which zone is configured. Pinning it to UTC
  // keeps the cases below about what they are about; the zone behaviour itself is asserted
  // separately, in zones the host is not in. Leaving it to the machine is what let a
  // wrong-day window sit under a green suite.
  before(() => setDefaultTimezone('UTC'));
  after(() => setDefaultTimezone(undefined));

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

  it('queries every calendar before slicing, so limit is a genuine earliest-N', async () => {
    // The first calendar alone satisfies the limit. An early break would never read the later
    // calendars, so an earlier event in one of them could not appear and nothing would say so.
    const byCalendar: Record<string, Array<{ data: string; url: string }>> = {
      '/cal/a/': [
        { data: makeIcal('a1@fm', 'A late', '20260325T200000Z'), url: '/a1.ics' },
        { data: makeIcal('a2@fm', 'A later', '20260325T210000Z'), url: '/a2.ics' },
      ],
      '/cal/b/': [
        { data: makeIcal('b1@fm', 'B earliest', '20260325T060000Z'), url: '/b1.ics' },
      ],
    };
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const mockDAVClient = makeMockDAVClient(
      [
        { displayName: 'A', url: '/cal/a/' },
        { displayName: 'B', url: '/cal/b/' },
      ],
      {
        fetchCalendarObjects: mock.fn(async (params: FetchObjectsParams) =>
          byCalendar[(params as any).calendar.url] ?? []),
      },
    );
    (client as any).client = mockDAVClient;

    // The window is named so the subject stays "earliest N across every calendar": a
    // bounds-free call now gets today plus a month (#142), which these 2026 fixtures sit
    // outside of.
    const { events, total } = await client.getCalendarEvents(
      undefined, 2, '2026-03-25T00:00:00Z', '2026-03-26T00:00:00Z',
    );

    assert.equal(mockDAVClient.fetchCalendarObjects.mock.callCount(), 2);
    assert.equal(events.length, 2);
    assert.equal(events[0].title, 'B earliest');
    // The total reports what matched before the limit trimmed it, so a caller can see that
    // something was cut rather than reading the page as the whole answer.
    assert.equal(total, 3);
  });

  it('rejects a backwards window as caller-fixable input', async () => {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    (client as any).client = makeMockDAVClient([{ displayName: 'A', url: '/cal/a/' }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
    });

    await assert.rejects(
      () => client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-01'),
      (err: Error) => {
        // InvalidInputError, not a plain Error: tsdav would throw one that reaches the tool
        // boundary as InternalError, telling the model a bare retry might work.
        assert.equal(err.name, 'InvalidInputError');
        return true;
      },
    );
  });

  it('ends a date-only endDate at the end of that day, so a single-day window is not empty', async () => {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'A', url: '/cal/a/' }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
    });
    (client as any).client = mockDAVClient;

    await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-10');

    const callArgs = callArguments(mockDAVClient.fetchCalendarObjects)[0];
    // The caller's window is the 10th, 00:00Z .. 11th 00:00Z; the request carries the #162
    // margin of fourteen hours at each edge on top of it.
    assert.deepEqual(callArgs.timeRange, {
      start: '2027-03-09T10:00:00Z',
      end: '2027-03-11T14:00:00Z',
    });
  });

  it('rejects an impossible calendar date instead of rolling it into the next month', async () => {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    (client as any).client = makeMockDAVClient([{ displayName: 'A', url: '/cal/a/' }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
    });

    await assert.rejects(
      () => client.getCalendarEvents(undefined, 50, '2027-02-30', '2027-03-10'),
      /startDate is not a real calendar date/,
    );
  });

  it('reports every occurrence of a series whose first instance is inside the window', async () => {
    // End-to-end over the client: the server expanded a yearly series whose original DTSTART
    // falls in the window, so the first block carries no RECURRENCE-ID. Collapsing that blob
    // to its "master" answered a five-year question with one event and no sign anything was
    // missing — the total is computed after the drop, so nothing disclosed it.
    const occurrence = (date: string, withRecurrenceId: boolean) => [
      'BEGIN:VEVENT',
      'UID:birthday@fm',
      `DTSTART;VALUE=DATE:${date}`,
      ...(withRecurrenceId ? [`RECURRENCE-ID;VALUE=DATE:${date}`] : []),
      'SUMMARY:Birthday',
      'END:VEVENT',
    ].join('\r\n');
    const data = [
      'BEGIN:VCALENDAR',
      occurrence('19940612', false),
      occurrence('19950612', true),
      occurrence('19960612', true),
      occurrence('19970612', true),
      occurrence('19980612', true),
      'END:VCALENDAR',
    ].join('\r\n');

    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    (client as any).client = makeMockDAVClient([{ displayName: 'A', url: '/cal/a/' }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => [{ data, url: '/b.ics' }]),
    });

    const { events, total } = await client.getCalendarEvents(undefined, 50, '1994-01-01', '1998-12-31');

    assert.equal(events.length, 5);
    assert.equal(total, 5);
    assert.deepEqual(events.map(e => e.start), [
      '1994-06-12', '1995-06-12', '1996-06-12', '1997-06-12', '1998-06-12',
    ]);
    assert.ok(events.every(e => e.isRecurring === true));
  });

  it('bounds a window given only a startDate, and says so', async () => {
    // With `expand` on, the missing half is the range the SERVER materialises occurrences
    // over — a 2099 default asked Fastmail to generate every occurrence of every repeating
    // event for 73 years, and `limit` bounds none of that work. The invented half is one
    // month: 2027-03-01 plus 31 fixed days is 2027-04-01, and the request range is that
    // window widened by fourteen hours at each edge.
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'A', url: '/cal/a/' }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
    });
    (client as any).client = mockDAVClient;

    const { windowClamp } = await client.getCalendarEvents(undefined, 50, '2027-03-01');

    const callArgs = callArguments(mockDAVClient.fetchCalendarObjects)[0];
    assert.deepEqual(callArgs.timeRange, {
      start: '2027-02-28T10:00:00Z',
      end: '2027-04-01T14:00:00Z',
    });
    // Never silently narrowed: a caller handed a shorter window than it asked for has to be
    // told, or "nothing after that date" reads as an empty calendar.
    //
    // AND THE CLAMP REPORTS THE CALLER'S WINDOW, not the widened request range (#162). The
    // margin is a fact about what is asked of the server; describing the caller's window as
    // fourteen hours wider than they asked for would be a false disclosure.
    assert.ok(windowClamp, 'a clamped window must be disclosed');
    assert.equal(windowClamp!.invented, 'endDate');
    assert.equal(windowClamp!.start, '2027-03-01T00:00:00');
    assert.equal(windowClamp!.end, '2027-04-01T00:00:00');
    assert.equal(windowClamp!.saturated, undefined);
  });

  it('bounds a window given only an endDate, backwards from that bound', async () => {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'A', url: '/cal/a/' }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
    });
    (client as any).client = mockDAVClient;

    const { windowClamp } = await client.getCalendarEvents(undefined, 50, undefined, '2027-03-10');

    const callArgs = callArguments(mockDAVClient.fetchCalendarObjects)[0];
    // A date-only endDate still covers the whole of the 10th, so the exclusive end is the
    // following midnight and the clamp counts back a month from there: 2027-03-11 less 31
    // fixed days is 2027-02-08.
    assert.deepEqual(callArgs.timeRange, {
      start: '2027-02-07T10:00:00Z',
      end: '2027-03-11T14:00:00Z',
    });
    assert.ok(windowClamp, 'a clamped window must be disclosed');
    assert.equal(windowClamp!.invented, 'startDate');
    assert.equal(windowClamp!.start, '2027-02-08T00:00:00');
    assert.equal(windowClamp!.end, '2027-03-11T00:00:00');
  });

  it('leaves a fully specified window alone and discloses nothing', async () => {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'A', url: '/cal/a/' }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
    });
    (client as any).client = mockDAVClient;

    // Deliberately far longer than the clamp: a span the caller named is the caller's own
    // decision, and the bound applies only to a half the caller did not give.
    const { windowClamp } = await client.getCalendarEvents(undefined, 50, '2020-01-01', '2029-12-31');

    const callArgs = callArguments(mockDAVClient.fetchCalendarObjects)[0];
    assert.deepEqual(callArgs.timeRange, {
      start: '2019-12-31T10:00:00Z',
      end: '2030-01-01T14:00:00Z',
    });
    // The request margin is not a clamp: the caller's own window was honoured exactly, so
    // there is nothing to disclose.
    assert.equal(windowClamp, undefined);
  });

  it('asks the server for the caller\'s LOCAL day, not the UTC day (#138)', async () => {
    // The reported failure, end to end. On a +10:00 account, `2026-08-12` used to be sent
    // as 12 Aug 00:00Z .. 13 Aug 00:00Z — which is 12 Aug 10:00 to 13 Aug 10:00 where the
    // user lives, so an 08:00 appointment on the 12th was outside the window. Two of that
    // day's three appointments were missing and the day read as a quiet one.
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'A', url: '/cal/a/' }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
    });
    (client as any).client = mockDAVClient;

    setDefaultTimezone('Australia/Sydney');
    try {
      await client.getCalendarEvents(undefined, 50, '2026-08-12', '2026-08-12');
    } finally {
      setDefaultTimezone('UTC');
    }

    const callArgs = callArguments(mockDAVClient.fetchCalendarObjects)[0];
    // The local day is 11 Aug 14:00Z .. 12 Aug 14:00Z, and the #162 margin puts fourteen
    // hours either side of it on the wire.
    assert.deepEqual(callArgs.timeRange, {
      start: '2026-08-11T00:00:00Z',
      end: '2026-08-13T04:00:00Z',
    });
  });

  it('resolves the local day the other way for a zone behind UTC (#138)', async () => {
    // The mirror case, so a sign error cannot pass both.
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'A', url: '/cal/a/' }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
    });
    (client as any).client = mockDAVClient;

    setDefaultTimezone('America/New_York');
    try {
      await client.getCalendarEvents(undefined, 50, '2026-08-12', '2026-08-12');
    } finally {
      setDefaultTimezone('UTC');
    }

    const callArgs = callArguments(mockDAVClient.fetchCalendarObjects)[0];
    assert.deepEqual(callArgs.timeRange, {
      start: '2026-08-11T14:00:00Z',
      end: '2026-08-13T18:00:00Z',
    });
  });

  it('leaves a zone-designated window untouched whatever the configured zone is (#138)', async () => {
    // A caller that named an instant named an instant. This is the escape hatch from the
    // local-day rule, so it has to hold in a zone that is not UTC.
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'A', url: '/cal/a/' }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
    });
    (client as any).client = mockDAVClient;

    setDefaultTimezone('Australia/Sydney');
    try {
      await client.getCalendarEvents(undefined, 50, '2026-08-11T14:00:00Z', '2026-08-12T14:00:00Z');
    } finally {
      setDefaultTimezone('UTC');
    }

    const callArgs = callArguments(mockDAVClient.fetchCalendarObjects)[0];
    // The instants the caller named are taken exactly as written and the #162 margin is added
    // to the REQUEST around them — the margin is about what the server will withhold, not
    // about how the caller's bounds are read, so it applies to a Z-designated window too.
    assert.deepEqual(callArgs.timeRange, {
      start: '2026-08-11T00:00:00Z',
      end: '2026-08-13T04:00:00Z',
    });
  });

  it('names the zone when rejecting a backwards window, so the resolved range reads right', async () => {
    // Without the zone stated, a caller who passed two plain dates and got back two UTC
    // instants offset from midnight cannot tell a correct local-day reading from a bug.
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    (client as any).client = makeMockDAVClient([{ displayName: 'A', url: '/cal/a/' }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
    });

    setDefaultTimezone('Australia/Sydney');
    try {
      await assert.rejects(
        () => client.getCalendarEvents(undefined, 50, '2026-08-12', '2026-08-10'),
        /Dates are read as whole days in Australia\/Sydney, and a date-only endDate covers the whole of that day — so a single-day window is startDate and endDate on the same date, written as dates rather than as the same instant twice\./,
      );
    } finally {
      setDefaultTimezone('UTC');
    }
  });

  it('rejects a calendarId that matches nothing instead of answering "you are free"', async () => {
    // An unresolvable calendarId used to leave the target list empty, so the fetch loop never
    // ran and the tool returned "Showing 0 of 0 results." — a typo answered as an empty
    // calendar. The write path always threw here; both now raise the same error.
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const mockDAVClient = makeMockDAVClient(
      [
        { displayName: 'Work', url: '/cal/work/' },
        { displayName: 'Personal', url: '/cal/personal/' },
      ],
      { fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []) },
    );
    (client as any).client = mockDAVClient;

    await assert.rejects(
      () => client.getCalendarEvents('work', 50, '2027-03-01', '2027-03-10'),
      (err: Error) => {
        assert.equal(err.name, 'InvalidInputError');
        assert.match(err.message, /Calendar not found: "work"/);
        // The available names are listed so a case or spacing miss is fixable in one retry
        // rather than needing a separate list_calendars call.
        assert.match(err.message, /"Work"/);
        assert.match(err.message, /"Personal"/);
        return true;
      },
    );
    assert.equal(mockDAVClient.fetchCalendarObjects.mock.callCount(), 0);
  });

  it('echoes the caller\'s own values when rejecting a backwards window', async () => {
    // Reporting the post-coercion bound quoted "endDate 2026-08-11T00:00:00Z" at someone who
    // passed 2026-08-10, so the sentence explaining the whole-day rule cited a value they
    // could not find in their own call.
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    (client as any).client = makeMockDAVClient([{ displayName: 'A', url: '/cal/a/' }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
    });

    await assert.rejects(
      () => client.getCalendarEvents(undefined, 50, '2026-08-12', '2026-08-10'),
      (err: Error) => {
        assert.match(err.message, /startDate "2026-08-12"/);
        assert.match(err.message, /endDate "2026-08-10"/);
        // The resolved range is still shown, so the whole-day rule stays explained.
        assert.match(err.message, /2026-08-11T00:00:00(?![+Z])/);
        return true;
      },
    );
  });

  it('drops an out-of-window event the server returned anyway', async () => {
    // A resource the server matched on an occurrence but returned whole. Nothing in the
    // payload places it in the window, so it must not be listed as though it were.
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    (client as any).client = makeMockDAVClient([{ displayName: 'A', url: '/cal/a/' }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => [
        { data: makeIcal('old@fm', 'Old event', '20190612T000000Z'), url: '/old.ics' },
        { data: makeIcal('now@fm', 'In window', '20270305T090000Z'), url: '/now.ics' },
      ]),
    });

    const { events, total } = await client.getCalendarEvents(undefined, 50, '2027-03-01', '2027-03-10');

    assert.equal(events.length, 1);
    assert.equal(events[0].title, 'In window');
    assert.equal(total, 1);
  });
});

describe('CalDAVCalendarClient calendar discovery failures', () => {
  function clientWithEmptyDiscovery(propfindResponses: unknown) {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const mockDAVClient = makeMockDAVClient(
      // tsdav filters a non-2xx PROPFIND out on resourcetype and returns [] without throwing.
      [],
      {
        account: { homeUrl: 'https://caldav.example.com/dav/calendars/user/' },
        propfind: mock.fn(async (_p: unknown) => propfindResponses),
        fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
      },
    );
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  it('throws instead of reporting an empty list when the discovery PROPFIND failed', async () => {
    const { client } = clientWithEmptyDiscovery([{ status: 503, statusText: 'Service Unavailable' }]);
    await assert.rejects(
      () => client.getCalendarEvents(undefined, 50),
      /discover calendars: server returned 503/,
    );
  });

  // #102: an empty response array confirmed nothing either — the status-check loop simply
  // never ran, and the PROPFIND was reported as having succeeded.
  it('throws on an empty PROPFIND response array instead of treating it as success', async () => {
    const { client } = clientWithEmptyDiscovery([]);
    await assert.rejects(
      () => client.getCalendarEvents(undefined, 50),
      /discover calendars: server returned no status/,
    );
  });

  it('throws when discovery succeeds but lists no calendars', async () => {
    // An empty-but-successful discovery is still an error: answering an availability
    // question with nothing reads as free time.
    const { client } = clientWithEmptyDiscovery([{ status: 207 }]);
    await assert.rejects(
      () => client.getCalendarEvents(undefined, 50),
      /Calendar discovery returned no calendars/,
    );
  });

  it('does not cache an empty discovery result', async () => {
    // `[]` is truthy, so the previous `if (!this.calendars)` guard cached a failed discovery
    // on this long-lived client and repeated it until the process restarted.
    const { client, mockDAVClient } = clientWithEmptyDiscovery([{ status: 207 }]);
    await assert.rejects(() => client.getCalendarEvents(undefined, 50));
    await assert.rejects(() => client.getCalendarEvents(undefined, 50));
    assert.equal(mockDAVClient.fetchCalendars.mock.callCount(), 2);
  });

  it('does not blame the caller event id when discovery failed', async () => {
    // The old path returned null from the lookup and raised InvalidInputError, telling the
    // model to fix an id that was never the problem.
    const { client } = clientWithEmptyDiscovery([{ status: 503, statusText: 'Service Unavailable' }]);
    await assert.rejects(
      () => client.getCalendarEventById('real-id@fm'),
      (err: Error) => {
        assert.notEqual(err.name, 'InvalidInputError');
        assert.match(err.message, /discover calendars/);
        return true;
      },
    );
  });
});
