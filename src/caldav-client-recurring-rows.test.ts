import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { parseCalendarObject } from './caldav-event-parse.js';
import { DAVClient } from 'tsdav';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { withEtags, type FetchObjectsParams } from './testing/caldav-client-helpers.js';

// ---- a lone first occurrence is settled, not left ambiguous (#155) ----
//
// Cyrus strips the RRULE from an expanded series' FIRST instance and gives it no
// RECURRENCE-ID, so a window holding that instance and no sibling produces a block
// indistinguishable from a one-off. `isRecurring` used to be left off there, which made its
// absence mean two different things. The listing now re-reads exactly those resources
// UNEXPANDED, in one multiget per calendar, and asks the stored master.
describe('list_calendar_events settles isRecurring for an ambiguous expanded row (#155)', () => {
  const CAL = '/cal/personal/';

  function expandedBlocks(uid: string, ...blocks: string[]): string {
    return ['BEGIN:VCALENDAR', ...blocks.map(b => b.replace('${UID}', uid)), 'END:VCALENDAR'].join('\r\n');
  }

  /** One expanded occurrence as Cyrus emits a series' FIRST instance: no RRULE, no RECURRENCE-ID. */
  function markerlessBlock(uid: string, dtstart: string): string {
    return [
      'BEGIN:VEVENT', `UID:${uid}`, `DTSTART:${dtstart}`, 'SUMMARY:Weekly standup', 'END:VEVENT',
    ].join('\r\n');
  }

  /** The stored master the unexpanded re-read returns. */
  function master(uid: string, dtstart: string, ...extra: string[]): string {
    return [
      'BEGIN:VCALENDAR', 'BEGIN:VEVENT', `UID:${uid}`, `DTSTART:${dtstart}`,
      ...extra, 'SUMMARY:Weekly standup', 'END:VEVENT', 'END:VCALENDAR',
    ].join('\r\n');
  }

  function multiGetResponse(href: string, data: string) {
    return { href, status: 200, ok: true, props: { getetag: '"e1"', calendarData: { _cdata: data } } };
  }

  type MultiGetParams = Parameters<DAVClient['calendarMultiGet']>[0];

  function listingClient(
    objects: Array<{ data: string; url: string }>,
    multiGet: (params: MultiGetParams) => Promise<any[]>,
  ) {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const calendarMultiGet = mock.fn(multiGet);
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: CAL }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => withEtags(objects)),
      calendarMultiGet,
    });
    (client as any).client = mockDAVClient;
    return { client, calendarMultiGet };
  }

  const WINDOW: [undefined, number, string, string] = [undefined, 50, '2026-03-24', '2026-03-27'];

  it('reports isRecurring for a lone first occurrence whose stored master carries an RRULE', async () => {
    const url = CAL + 'series.ics';
    const { client, calendarMultiGet } = listingClient(
      [{ url, data: expandedBlocks('s1@fm', markerlessBlock('${UID}', '20260325T090000Z')) }],
      async () => [multiGetResponse(url, master('s1@fm', '20260325T090000Z', 'RRULE:FREQ=WEEKLY'))],
    );
    const { events } = await client.getCalendarEvents(...WINDOW);
    assert.equal(events.length, 1);
    assert.equal(events[0].isRecurring, true);
    assert.equal(calendarMultiGet.mock.calls.length, 1);
  });

  it('leaves the field absent when the stored master states no recurrence at all', async () => {
    const url = CAL + 'oneoff.ics';
    const { client } = listingClient(
      [{ url, data: expandedBlocks('o1@fm', markerlessBlock('${UID}', '20260325T090000Z')) }],
      async () => [multiGetResponse(url, master('o1@fm', '20260325T090000Z'))],
    );
    const { events } = await client.getCalendarEvents(...WINDOW);
    assert.equal(events.length, 1);
    assert.equal(events[0].isRecurring, undefined);
  });

  it('reads a recurrence marker inside a VALARM as the alarm\'s, agreeing with get_calendar_event', async () => {
    const alarm = ['BEGIN:VALARM', 'ACTION:DISPLAY', 'TRIGGER:-PT15M', 'RRULE:FREQ=WEEKLY',
      'RDATE:20260401T090000Z', 'RECURRENCE-ID:20260325T090000Z', 'END:VALARM'];
    const stored = master('a1@fm', '20260325T090000Z', ...alarm);
    const url = CAL + 'alarm.ics';
    const { client } = listingClient(
      [{ url, data: expandedBlocks('a1@fm', ['BEGIN:VEVENT', 'UID:${UID}', 'DTSTART:20260325T090000Z',
        'SUMMARY:Weekly standup', ...alarm, 'END:VEVENT'].join('\r\n')) }],
      async () => [multiGetResponse(url, stored)],
    );
    const { events } = await client.getCalendarEvents(...WINDOW);
    assert.equal(events[0].isRecurring, undefined, 'list_calendar_events');
    assert.equal(parseCalendarObject({ data: stored, url }, { configuredZone: 'UTC' }).isRecurring, undefined,
      'get_calendar_event');
  });

  it('reports isRecurring for a master that lists its occurrences as RDATEs instead of stating a rule', async () => {
    const url = CAL + 'rdate.ics';
    const { client } = listingClient(
      [{ url, data: expandedBlocks('r1@fm', markerlessBlock('${UID}', '20260325T090000Z')) }],
      async () => [multiGetResponse(url, master('r1@fm', '20260325T090000Z', 'RDATE:20260401T090000Z'))],
    );
    const { events } = await client.getCalendarEvents(...WINDOW);
    assert.equal(events[0].isRecurring, true);
  });

  it('reads a stored RRULE whose name is folded across two continuation lines', async () => {
    const url = CAL + 'folded.ics';
    const { client } = listingClient(
      [{ url, data: expandedBlocks('f1@fm', markerlessBlock('${UID}', '20260325T090000Z')) }],
      async () => [multiGetResponse(url, master('f1@fm', '20260325T090000Z', 'RR', ' UL', ' E:FREQ=WEEKLY'))],
    );
    const { events } = await client.getCalendarEvents(...WINDOW);
    assert.equal(events[0].isRecurring, true);
  });

  it('reports isRecurring when the stored resource is a lone override of a series', async () => {
    // An invitation to one instance of someone else's series stores only that override.
    const url = CAL + 'lone-override.ics';
    const { client } = listingClient(
      [{ url, data: expandedBlocks('lo@fm', markerlessBlock('${UID}', '20260325T090000Z')) }],
      async () => [multiGetResponse(url, master('lo@fm', '20260325T090000Z', 'RECURRENCE-ID:20260325T090000Z'))],
    );
    const { events } = await client.getCalendarEvents(...WINDOW);
    assert.equal(events[0].isRecurring, true);
  });

  it('asks for the calendar data itself, one level deep', async () => {
    // The request has to name `calendar-data`: an etag-only multiget answers every href and
    // settles nothing, which reads here as a complete answer carrying no evidence.
    const url = CAL + 'series.ics';
    const { client, calendarMultiGet } = listingClient(
      [{ url, data: expandedBlocks('s1@fm', markerlessBlock('${UID}', '20260325T090000Z')) }],
      async () => [multiGetResponse(url, master('s1@fm', '20260325T090000Z', 'RRULE:FREQ=WEEKLY'))],
    );
    await client.getCalendarEvents(...WINDOW);
    const sent = calendarMultiGet.mock.calls[0].arguments[0] as { props?: Record<string, unknown>; depth?: string };
    assert.deepEqual(Object.keys(sent.props ?? {}).sort(), ['c:calendar-data', 'd:getetag']);
    assert.equal(sent.depth, '1');
  });

  it('asks about a series the block count already proves, for the zones the expansion stripped (#257)', async () => {
    // Two in-window occurrences prove the series, but every timed value came back as a UTC
    // instant with no TZID, so only the stored record says which clock it is on.
    const url = CAL + 'proven.ics';
    const { client, calendarMultiGet } = listingClient(
      [{
        url,
        data: expandedBlocks(
          'p1@fm',
          markerlessBlock('${UID}', '20260325T090000Z'),
          ['BEGIN:VEVENT', 'UID:p1@fm', 'RECURRENCE-ID:20260326T090000Z', 'DTSTART:20260326T090000Z', 'SUMMARY:Weekly standup', 'END:VEVENT'].join('\r\n'),
        ),
      }],
      async () => [multiGetResponse(url, master('p1@fm', '20260325T090000Z', 'RRULE:FREQ=DAILY'))],
    );
    const { events } = await client.getCalendarEvents(...WINDOW);
    assert.equal(events.length, 2);
    assert.ok(events.every(e => e.isRecurring === true));
    assert.equal(calendarMultiGet.mock.calls.length, 1);
  });

  it('asks about a lone block that carries its own RECURRENCE-ID, for its zone (#257)', async () => {
    // The lone override already proves the series; the read is for the frame it was stored in.
    const url = CAL + 'override.ics';
    const override = ['BEGIN:VEVENT', 'UID:ov@fm', 'RECURRENCE-ID:20260325T090000Z',
      'DTSTART:20260325T090000Z', 'SUMMARY:Weekly standup', 'END:VEVENT'].join('\r\n');
    const { client, calendarMultiGet } = listingClient(
      [{ url, data: expandedBlocks('ov@fm', override) }],
      async () => [multiGetResponse(url, expandedBlocks('ov@fm', override))],
    );
    const { events } = await client.getCalendarEvents(...WINDOW);
    assert.equal(events[0].isRecurring, true);
    assert.equal(calendarMultiGet.mock.calls.length, 1);
  });

  it('asks about a resource whose only row the window then drops, since the read runs before the filter (#257)', async () => {
    // The filter needs the stored frame: a floating time judged as the UTC instant the
    // expansion made of it can land on the wrong day, so the read cannot wait for the filter.
    const url = CAL + 'elsewhere.ics';
    const { client, calendarMultiGet } = listingClient(
      [{ url, data: expandedBlocks('e1@fm', markerlessBlock('${UID}', '20260401T090000Z')) }],
      async () => [multiGetResponse(url, master('e1@fm', '20260401T090000Z'))],
    );
    const { events } = await client.getCalendarEvents(...WINDOW);
    assert.equal(events.length, 0);
    assert.deepEqual(calendarMultiGet.mock.calls[0].arguments[0].objectUrls, [url]);
  });

  it('asks nothing about a resource holding no VEVENT at all', async () => {
    // Such a resource yields the placeholder row, which has no dates and so survives the window
    // filter. It is not an ambiguous occurrence — there is no occurrence — and the stored copy
    // holds nothing that would settle anything.
    const url = CAL + 'task.ics';
    const { client, calendarMultiGet } = listingClient(
      [{ url, data: ['BEGIN:VCALENDAR', 'BEGIN:VTODO', 'UID:t1@fm', 'SUMMARY:Buy milk', 'END:VTODO', 'END:VCALENDAR'].join('\r\n') }],
      async () => assert.fail('no multiget should have been issued'),
    );
    const { events } = await client.getCalendarEvents(...WINDOW);
    assert.equal(events.length, 1);
    assert.equal(events[0].isRecurring, undefined);
    assert.equal(calendarMultiGet.mock.calls.length, 0);
  });

  it('asks for every ambiguous resource in one request per calendar', async () => {
    const a = CAL + 'a.ics';
    const b = CAL + 'b.ics';
    const { client, calendarMultiGet } = listingClient(
      [
        { url: a, data: expandedBlocks('a@fm', markerlessBlock('${UID}', '20260325T090000Z')) },
        { url: b, data: expandedBlocks('b@fm', markerlessBlock('${UID}', '20260325T100000Z')) },
      ],
      async () => [
        multiGetResponse(a, master('a@fm', '20260325T090000Z', 'RRULE:FREQ=WEEKLY')),
        multiGetResponse(b, master('b@fm', '20260325T100000Z')),
      ],
    );
    const { events } = await client.getCalendarEvents(...WINDOW);
    assert.equal(calendarMultiGet.mock.calls.length, 1, 'one request per calendar, never one per row');
    const asked = (calendarMultiGet.mock.calls[0].arguments[0] as { objectUrls?: string[] }).objectUrls;
    assert.deepEqual([...(asked ?? [])].sort(), [a, b]);
    assert.equal(events.find(e => e.id === 'a@fm')!.isRecurring, true);
    assert.equal(events.find(e => e.id === 'b@fm')!.isRecurring, undefined);
  });

  it('asks with a path, not the absolute url the row carries', async () => {
    // tsdav resolves every listing href to an absolute url before handing it back, so a row url
    // is always absolute against a real server. Every `<D:href>` tsdav itself writes into a
    // request body is path-and-query, and this multiget is built by hand — sending the absolute
    // form would make it the one request in this client that does not look like the others.
    const calendarUrl = 'https://caldav.example.invalid/dav/calendars/user/probe/personal/';
    const rowUrl = calendarUrl + 'series.ics';
    const calendarMultiGet = mock.fn(async (_p: MultiGetParams) => [
      multiGetResponse(rowUrl, master('s1@fm', '20260325T090000Z', 'RRULE:FREQ=WEEKLY')),
    ]);
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: calendarUrl }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) =>
        withEtags([{ url: rowUrl, data: expandedBlocks('s1@fm', markerlessBlock('${UID}', '20260325T090000Z')) }])),
      calendarMultiGet,
    });

    await client.getCalendarEvents(...WINDOW);

    const asked = (calendarMultiGet.mock.calls[0].arguments[0] as { objectUrls?: string[] }).objectUrls;
    assert.deepEqual(asked, ['/dav/calendars/user/probe/personal/series.ics']);
  });

  it('matches a response whose href is a path against a row whose url is absolute', async () => {
    // tsdav resolves a listing href against the calendar url, so a row's url is absolute while
    // a DAV server is free to answer the multiget with a bare path. Matching the raw strings
    // would find nothing, and finding nothing is a failed call now, not a quiet omission.
    const calendarUrl = 'https://caldav.example.invalid/dav/calendars/user/probe/personal/';
    const rowUrl = calendarUrl + 'series.ics';
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: calendarUrl }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) =>
        withEtags([{ url: rowUrl, data: expandedBlocks('s1@fm', markerlessBlock('${UID}', '20260325T090000Z')) }])),
      calendarMultiGet: mock.fn(async () => [
        multiGetResponse('/dav/calendars/user/probe/personal/series.ics', master('s1@fm', '20260325T090000Z', 'RRULE:FREQ=WEEKLY')),
      ]),
    });
    const { events } = await client.getCalendarEvents(...WINDOW);
    assert.equal(events[0].isRecurring, true);
  });

  it('reads a calendar-data prop the server sent as bare text rather than CDATA', async () => {
    // tsdav hands the property back either way depending on how the XML was written, and the
    // answer is the same iCalendar in both.
    const url = CAL + 'series.ics';
    const { client } = listingClient(
      [{ url, data: expandedBlocks('s1@fm', markerlessBlock('${UID}', '20260325T090000Z')) }],
      async () => [{
        href: url, status: 200, ok: true,
        props: { getetag: '"e1"', calendarData: master('s1@fm', '20260325T090000Z', 'RRULE:FREQ=WEEKLY') },
      }],
    );
    const { events } = await client.getCalendarEvents(...WINDOW);
    assert.equal(events[0].isRecurring, true);
  });

  it('ignores a response that matches no row it asked about', async () => {
    const url = CAL + 'series.ics';
    const { client } = listingClient(
      [{ url, data: expandedBlocks('s1@fm', markerlessBlock('${UID}', '20260325T090000Z')) }],
      async () => [
        multiGetResponse(CAL + 'someone-elses.ics', master('x@fm', '20260325T090000Z', 'RRULE:FREQ=DAILY')),
        multiGetResponse(url, master('s1@fm', '20260325T090000Z')),
      ],
    );
    const { events } = await client.getCalendarEvents(...WINDOW);
    assert.equal(events.length, 1);
    assert.equal(events[0].isRecurring, undefined, 'a stranger\'s RRULE must not settle this row');
  });

  // A FAILED FOLLOW-UP FAILS THE WHOLE LISTING. The alternative - answer with the field left
  // off - would report a repeating event as a one-off on no evidence, in a response that looks
  // complete, and an availability question is exactly where that reads as a free slot.
  it('fails the whole call when the follow-up read fails', async () => {
    const url = CAL + 'series.ics';
    const { client } = listingClient(
      [{ url, data: expandedBlocks('s1@fm', markerlessBlock('${UID}', '20260325T090000Z')) }],
      async () => { throw new Error('Collection query failed: 500 Internal Server Error'); },
    );
    await assert.rejects(() => client.getCalendarEvents(...WINDOW), /Collection query failed: 500/);
  });

  it('fails the whole call when the follow-up read answers for only some of the rows', async () => {
    const a = CAL + 'a.ics';
    const b = CAL + 'b.ics';
    const { client } = listingClient(
      [
        { url: a, data: expandedBlocks('a@fm', markerlessBlock('${UID}', '20260325T090000Z')) },
        { url: b, data: expandedBlocks('b@fm', markerlessBlock('${UID}', '20260325T100000Z')) },
      ],
      async () => [multiGetResponse(a, master('a@fm', '20260325T090000Z', 'RRULE:FREQ=WEEKLY'))],
    );
    await assert.rejects(() => client.getCalendarEvents(...WINDOW), (err: Error) => {
      assert.equal(
        err.message,
        'Calendar "Personal": the follow-up read of the stored events, which settles whether an event '
        + 'repeats and what zone its times are in, did not answer for 1 of the 2 resources it asked about, '
        + 'so this listing cannot say which of its rows repeat or which clock their times are on. It fails '
        + 'rather than report those rows on no evidence. Retry the call; a failure that persists is the '
        + 'calendar server not answering a multiget it accepted.',
      );
      return true;
    });
  });

  // WHAT COUNTS AS AN ANSWER. Each of these is a response the server sent for a resource that
  // was asked about, carrying nothing that settles it. None may be read as "does not repeat" -
  // which is the reading the caller gets from a row whose `isRecurring` is absent.
  const unanswerable: Array<[string, (url: string) => Record<string, unknown>]> = [
    ['names no resource', () => ({ status: 200, ok: true, props: { getetag: '"e1"', calendarData: { _cdata: master('s1@fm', '20260325T090000Z', 'RRULE:FREQ=WEEKLY') } } })],
    ['carries no props at all', url => ({ href: url, status: 200, ok: true })],
    ['carries no calendar-data prop', url => ({ href: url, status: 200, ok: true, props: { getetag: '"e1"' } })],
    ['carries a calendar-data prop that is not text', url => ({ href: url, status: 200, ok: true, props: { getetag: '"e1"', calendarData: { _cdata: { nested: 'markup' } } } })],
    ['carries an empty calendar-data payload', url => ({ href: url, status: 200, ok: true, props: { getetag: '"e1"', calendarData: { _cdata: '' } } })],
    ['carries a payload with no VEVENT in it', url => ({ href: url, status: 200, ok: true, props: { getetag: '"e1"', calendarData: { _cdata: 'BEGIN:VCALENDAR\r\nVERSION:2.0\r\nEND:VCALENDAR' } } })],
  ];

  it('settles a follow-up payload whose keywords are lower-cased (RFC 5545 §3.1)', async () => {
    const url = CAL + 'series.ics';
    const { client } = listingClient(
      [{ url, data: expandedBlocks('s1@fm', markerlessBlock('${UID}', '20260325T090000Z')) }],
      async () => [{ href: url, status: 200, ok: true, props: { getetag: '"e1"', calendarData: { _cdata: master('s1@fm', '20260325T090000Z', 'RRULE:FREQ=WEEKLY').toLowerCase() } } } as any],
    );
    const { events } = await client.getCalendarEvents(...WINDOW);
    assert.equal(events[0].isRecurring, true);
  });

  for (const [shape, response] of unanswerable) {
    it(`fails the whole call for a follow-up response that ${shape}`, async () => {
      const url = CAL + 'series.ics';
      const { client } = listingClient(
        [{ url, data: expandedBlocks('s1@fm', markerlessBlock('${UID}', '20260325T090000Z')) }],
        async () => [response(url) as any],
      );
      await assert.rejects(() => client.getCalendarEvents(...WINDOW), (err: Error) => {
        assert.match(err.message, /did not answer for 1 of the 1 resources it asked about/);
        return true;
      });
    });
  }
});
