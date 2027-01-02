import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { eventIntersectsWindow } from './caldav-window.js';
import { DAVClient } from 'tsdav';
import { makeMockDAVClient } from './testing/caldav-mock.js';
// The calendar window's local-day resolution reads the deployment's configured zone from
// the single place it is stored, so a test that asserts on a window has to pin that zone.
import { setDefaultTimezone } from './email-formatter.js';
import { resolveCalendarInstantMs } from './coerce.js';
import { withEtags, type FetchObjectsParams } from './testing/caldav-client-helpers.js';

describe('eventIntersectsWindow', () => {
  const WINDOW_START = Date.parse('2027-03-01T00:00:00Z');
  const WINDOW_END = Date.parse('2027-03-10T00:00:00Z');

  // The zone is passed explicitly on every call, never left to the host: it is a required
  // parameter precisely so that a zone-less value cannot be placed in whatever zone the
  // machine running the tests happens to be in. 'UTC' keeps the cases below about what they
  // are about; the zone behaviour itself is asserted separately, in zones that are not UTC.
  it('excludes a series master dated years before the window', () => {
    // The failure #64 reported: a ten-day window in March 2027 answered with a date years
    // before it.
    assert.equal(
      eventIntersectsWindow({ start: '2019-06-12', end: '2019-06-13' }, WINDOW_START, WINDOW_END, 'UTC'),
      false,
    );
  });

  it('includes an occurrence inside the window', () => {
    assert.equal(
      eventIntersectsWindow({ start: '2027-03-05', end: '2027-03-06' }, WINDOW_START, WINDOW_END, 'UTC'),
      true,
    );
  });

  it('includes an all-day event on the last day the window covers', () => {
    // The window end is exclusive, so an all-day event on 9 March runs [09, 10) and must
    // survive; getting this wrong silently loses the last day of every query.
    assert.equal(
      eventIntersectsWindow({ start: '2027-03-09', end: '2027-03-10' }, WINDOW_START, WINDOW_END, 'UTC'),
      true,
    );
  });

  it('excludes an event that starts after the window ends', () => {
    assert.equal(
      eventIntersectsWindow({ start: '2027-04-05T09:00:00Z', end: '2027-04-05T10:00:00Z' }, WINDOW_START, WINDOW_END, 'UTC'),
      false,
    );
  });

  it('DROPS a zone-free value just outside the window, which the old margin kept (#162)', () => {
    // The fourteen-hour margin widens the range REQUESTED of the server, where it does work a
    // filter cannot do; slack in the filter would show the caller a row outside the days they
    // asked about. What comes back is judged exactly: resolved in the configured zone, 10 March
    // 08:00 is past a window that ends at midnight on the 10th.
    assert.equal(
      eventIntersectsWindow({ start: '2027-03-10T08:00:00', end: '2027-03-10T09:00:00' }, WINDOW_START, WINDOW_END, 'UTC'),
      false,
    );
  });

  it('keeps an event with no readable dates rather than dropping it silently', () => {
    assert.equal(eventIntersectsWindow({}, WINDOW_START, WINDOW_END, 'UTC'), true);
  });

  it('keeps a multi-day date span queried on its MIDDLE day (#162)', () => {
    // A date-only DTEND is ALREADY exclusive in iCalendar, so a three-day all-day event is
    // stored as 05 .. 08 and covers the 5th, 6th and 7th. Adding a further day to the end (or
    // collapsing the span to its start) is what would make a query on the 6th miss it.
    const midDay = Date.parse('2027-03-06T00:00:00Z');
    const nextDay = Date.parse('2027-03-07T00:00:00Z');
    assert.equal(
      eventIntersectsWindow({ start: '2027-03-05', end: '2027-03-08' }, midDay, nextDay, 'UTC'),
      true,
    );
  });

  it('keeps an all-day event with no end when the window starts mid-morning (#162)', () => {
    // A missing end used to collapse the event to a zero-width instant at local midnight, so
    // any window that started later that morning contained no part of it and the whole day's
    // entry vanished. An all-day value covers its whole LOCAL day.
    const midMorning = Date.parse('2027-03-05T09:00:00Z');
    const midday = Date.parse('2027-03-05T12:00:00Z');
    assert.equal(
      eventIntersectsWindow({ start: '2027-03-05' }, midMorning, midday, 'UTC'),
      true,
    );
  });

  it('resolves a naive datetime in the CONFIGURED zone, not as UTC (#162)', () => {
    // The floating-evening bug from the other end. 20:00 with no designator is 20:00 where the
    // account lives, so on a +10 account it falls inside that evening's window and on a -05
    // one it does not. Read as UTC — which is what the old fixed frame did — the same value
    // answered both the same way, and the +10 account's evening came back empty.
    const eveningStart = Date.parse('2027-03-05T09:00:00Z'); // 20:00 in Sydney, 04:00 in New York
    const eveningEnd = Date.parse('2027-03-05T12:00:00Z');
    const floating = { start: '2027-03-05T20:00:00', end: '2027-03-05T21:00:00' };
    assert.equal(eventIntersectsWindow(floating, eveningStart, eveningEnd, 'Australia/Sydney'), true);
    assert.equal(eventIntersectsWindow(floating, eveningStart, eveningEnd, 'America/New_York'), false);
  });

  it('resolves a wall clock carrying its own resolvable TZID in ITS zone (#162)', () => {
    // The configured zone is the FALLBACK, not an override. With no slack left, reading a
    // New York wall clock as though it were Sydney time is fifteen hours out — far enough to
    // drop a real event, which is the failure this whole issue is about.
    const window = { start: Date.parse('2027-03-05T14:00:00Z'), end: Date.parse('2027-03-05T16:00:00Z') };
    const newYorkEvent = {
      start: '2027-03-05T09:30:00',
      end: '2027-03-05T10:30:00',
      timeZone: 'America/New_York',
    };
    // 09:30 in New York is 14:30Z, inside the window.
    assert.equal(eventIntersectsWindow(newYorkEvent, window.start, window.end, 'Australia/Sydney'), true);
    // The control: the same wall clock with no TZID falls back to the configured zone, where
    // 09:30 Sydney time is 22:30Z the previous day and nowhere near the window.
    assert.equal(
      eventIntersectsWindow({ start: newYorkEvent.start, end: newYorkEvent.end }, window.start, window.end, 'Australia/Sydney'),
      false,
    );
  });

  it('resolves a TZID written in the RFC 5545 global (leading-slash) form (#162)', () => {
    // The stored spelling is emitted verbatim, leading '/' and all, so it reaches the filter
    // as '/America/New_York' — which ICU rejects outright. Testing the raw string sent a real
    // New York event to the configured zone and DROPPED it: a missing event, arriving only for
    // calendars whose TZID happens to be written this way. The name is normalised first.
    const windowStart = Date.parse('2027-03-05T14:00:00Z');
    const windowEnd = Date.parse('2027-03-05T16:00:00Z');
    assert.equal(
      eventIntersectsWindow(
        { start: '2027-03-05T09:30:00', end: '2027-03-05T10:30:00', timeZone: '/America/New_York' },
        windowStart,
        windowEnd,
        'Australia/Sydney',
      ),
      true,
    );
    // The control, and the boundary of the normalisation: a vendor-prefixed TZID names a zone
    // out of somebody else's registry, so it still does not resolve and still falls back to
    // the configured zone, where 09:30 Sydney time is nowhere near this window.
    assert.equal(
      eventIntersectsWindow(
        {
          start: '2027-03-05T09:30:00',
          end: '2027-03-05T10:30:00',
          timeZone: '/vendor.example/20050126_1/America/New_York',
        },
        windowStart,
        windowEnd,
        'Australia/Sydney',
      ),
      false,
    );
  });

  it('inherits START\'s zone for an end carrying no endTimeZone of its own', () => {
    // `endTimeZone` is emitted ONLY when it differs from start's, so undefined means "same as
    // start" and must NOT fall back to the configured zone. Reading this end as Sydney time
    // puts it before its own start; Math.max then collapses the event to a zero-width instant
    // at 14:30Z, which a window covering only its TAIL does not contain.
    const windowStart = Date.parse('2027-03-05T15:00:00Z');
    const windowEnd = Date.parse('2027-03-05T16:00:00Z');
    assert.equal(
      eventIntersectsWindow(
        // 09:30-10:30 New York on 5 March 2027 is 14:30Z-15:30Z (EST; DST starts on the 14th).
        { start: '2027-03-05T09:30:00', end: '2027-03-05T10:30:00', timeZone: 'America/New_York' },
        windowStart,
        windowEnd,
        'Australia/Sydney',
      ),
      true,
    );
  });

  it('places an unresolvable zone name in the CONFIGURED zone, never the host\'s', () => {
    // A Windows zone id is passed through verbatim rather than rejected, and `zoneOffsetMsAt`
    // throws on a name it cannot resolve — so dropping the usability guard would fail the
    // read. Asserted from two different configured zones so that neither answer can be the
    // host's by coincidence: whichever machine runs this, at most one of them is the host.
    const event = {
      start: '2027-03-05T09:30:00',
      end: '2027-03-05T10:30:00',
      timeZone: 'AUS Eastern Standard Time',
    };
    // 09:30-10:30 New York on 5 March 2027 (EST, -05:00).
    const newYorkWindow = [Date.parse('2027-03-05T14:00:00Z'), Date.parse('2027-03-05T16:00:00Z')] as const;
    // 09:30-10:30 Sydney on the same date (AEDT, +11:00) is the evening of the 4th in UTC.
    const sydneyWindow = [Date.parse('2027-03-04T22:00:00Z'), Date.parse('2027-03-05T00:00:00Z')] as const;
    assert.equal(eventIntersectsWindow(event, newYorkWindow[0], newYorkWindow[1], 'America/New_York'), true);
    assert.equal(eventIntersectsWindow(event, sydneyWindow[0], sydneyWindow[1], 'Australia/Sydney'), true);
    // And the cross pairs are false, so neither assertion above can pass on a window wide
    // enough to contain both readings.
    assert.equal(eventIntersectsWindow(event, newYorkWindow[0], newYorkWindow[1], 'Australia/Sydney'), false);
    assert.equal(eventIntersectsWindow(event, sydneyWindow[0], sydneyWindow[1], 'America/New_York'), false);
  });

  it('rolls a two-digit-year all-day date over to the RIGHT next day', () => {
    // `Date.UTC(26, 7, 13)` is 1926, not the year 26, so the day after an all-day event in
    // year 0026 has to be reached by stepping over a whole Gregorian cycle and back. Get that
    // wrong and the event's end lands nineteen centuries away, making it overlap windows it
    // has nothing to do with. The window bounds resolve through the same machinery the real
    // caller's do, so both sides stay on one scale.
    const dayOf = resolveCalendarInstantMs('0026-08-12', 'UTC');
    const dayAfter = resolveCalendarInstantMs('0026-08-13', 'UTC');
    const twoDaysAfter = resolveCalendarInstantMs('0026-08-14', 'UTC');
    assert.equal(eventIntersectsWindow({ start: '0026-08-12' }, dayOf, dayAfter, 'UTC'), true);
    assert.equal(eventIntersectsWindow({ start: '0026-08-12' }, dayAfter, twoDaysAfter, 'UTC'), false);
  });

  it('still covers a whole day for an all-day event on the last representable date (#162)', () => {
    // The day after '9999-12-31' is '10000-01-01', which is not a four-digit-year date and so
    // does not resolve. That NaN used to collapse the event to local midnight, so a window
    // later that morning answered "nothing on" for an event that covers the whole day.
    assert.equal(
      eventIntersectsWindow(
        { start: '9999-12-31' },
        Date.parse('9999-12-31T09:00:00Z'),
        Date.parse('9999-12-31T12:00:00Z'),
        'UTC',
      ),
      true,
    );
  });
});

describe('list_calendar_events shows timed rows in the configured zone, never as UTC', () => {
  const CAL = '/cal/personal/';
  before(() => setDefaultTimezone('Australia/Sydney'));
  after(() => setDefaultTimezone(undefined));

  function listingClient(objects: Array<{ data: string; url: string }>, stored: Record<string, string>) {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: CAL }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => withEtags(objects)),
      calendarMultiGet: mock.fn(async (p: Parameters<DAVClient['calendarMultiGet']>[0]) =>
        (p.objectUrls ?? []).map(href => ({
          href, status: 200, ok: true, props: { getetag: '"e1"', calendarData: { _cdata: stored[href] } },
        }))),
    });
    (client as any).client = mockDAVClient;
    return client;
  }

  const vcal = (...lines: string[]) => ['BEGIN:VCALENDAR', ...lines, 'END:VCALENDAR'].join('\r\n');

  it('turns an expanded one-off stored in the configured zone back into its wall clock', async () => {
    const url = CAL + 'review.ics';
    const client = listingClient(
      [{ url, data: vcal('BEGIN:VEVENT', 'UID:review-1', 'DTSTART:20270310T030000Z', 'DTEND:20270310T043000Z',
        'SUMMARY:Design review', 'END:VEVENT') }],
      { [url]: vcal('BEGIN:VEVENT', 'UID:review-1', 'DTSTART;TZID=Australia/Sydney:20270310T140000',
        'DTEND;TZID=Australia/Sydney:20270310T153000', 'SUMMARY:Design review', 'END:VEVENT') },
    );
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-10');
    assert.equal(events.length, 1);
    assert.equal(events[0].start, '2027-03-10T14:00:00');
    assert.equal(events[0].end, '2027-03-10T15:30:00');
    assert.equal('native' in events[0], false);
  });

  it('turns each expanded occurrence of a series into its wall clock on the local day', async () => {
    const url = CAL + 'site.ics';
    const client = listingClient(
      [{ url, data: vcal(
        'BEGIN:VEVENT', 'UID:site-1', 'DTSTART:20270307T200000Z', 'DTEND:20270308T050000Z', 'SUMMARY:Site visit', 'END:VEVENT',
        'BEGIN:VEVENT', 'UID:site-1', 'RECURRENCE-ID:20270321T200000Z', 'DTSTART:20270321T200000Z',
        'DTEND:20270322T050000Z', 'SUMMARY:Site visit', 'END:VEVENT') }],
      { [url]: vcal('BEGIN:VEVENT', 'UID:site-1', 'DTSTART;TZID=Australia/Sydney:20270308T070000',
        'DTEND;TZID=Australia/Sydney:20270308T160000', 'RRULE:FREQ=WEEKLY;INTERVAL=2', 'SUMMARY:Site visit', 'END:VEVENT') },
    );
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-08', '2027-03-22');
    assert.deepEqual(events.map(e => [e.start, e.end]), [
      ['2027-03-08T07:00:00', '2027-03-08T16:00:00'],
      ['2027-03-22T07:00:00', '2027-03-22T16:00:00'],
    ]);
    assert.equal(events[1].recurrenceId, '2027-03-22T07:00:00');
  });

  it('reads the configured zone, not the host\'s', async () => {
    setDefaultTimezone('America/New_York');
    try {
      const url = CAL + 'call.ics';
      const client = listingClient(
        [{ url, data: vcal('BEGIN:VEVENT', 'UID:call-1', 'DTSTART:20270310T030000Z', 'DTEND:20270310T043000Z',
          'SUMMARY:Call', 'END:VEVENT') }],
        { [url]: vcal('BEGIN:VEVENT', 'UID:call-1', 'DTSTART:20270310T030000Z', 'DTEND:20270310T043000Z',
          'SUMMARY:Call', 'END:VEVENT') },
      );
      const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-09', '2027-03-09');
      assert.deepEqual(events.map(e => [e.start, e.end]), [['2027-03-09T22:00:00', '2027-03-09T23:30:00']]);
    } finally {
      setDefaultTimezone('Australia/Sydney');
    }
  });

  it('keeps the UTC start of a master row the server did not expand', async () => {
    const url = CAL + 'master.ics';
    const ics = vcal('BEGIN:VEVENT', 'UID:master-1', 'DTSTART:20270310T030000Z', 'DTEND:20270310T043000Z',
      'RRULE:FREQ=WEEKLY', 'SUMMARY:Call', 'END:VEVENT');
    const client = listingClient([{ url, data: ics }], { [url]: ics });
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-10');
    assert.deepEqual([events[0].start, events[0].end], ['2027-03-10T03:00:00Z', '2027-03-10T04:30:00Z']);
  });

  it('gives a time in the second pass of the hour daylight saving repeats its offset', async () => {
    // 02:30 happens twice in Sydney on 2027-04-04; a bare 02:30 reads as the first (15:30Z).
    const url = CAL + 'night.ics';
    const ics = vcal('BEGIN:VEVENT', 'UID:night-1', 'DTSTART:20270403T163000Z', 'DTEND:20270403T173000Z',
      'SUMMARY:Night job', 'END:VEVENT');
    const client = listingClient([{ url, data: ics }], { [url]: ics });
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-04-04', '2027-04-04');
    assert.equal(events[0].start, '2027-04-04T02:30:00+10:00');
    assert.equal(events[0].end, '2027-04-04T03:30:00');
  });
});
