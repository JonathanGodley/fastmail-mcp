import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { callArguments } from './testing/mock-calls.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
// The calendar window's local-day resolution reads the deployment's configured zone from
// the single place it is stored, so a test that asserts on a window has to pin that zone.
import { setDefaultTimezone } from './email-formatter.js';
import { type CreateObjectParams, type FetchObjectsParams } from './testing/caldav-client-helpers.js';

describe('CalDAVCalendarClient.getCalendarEvents argument and bound edges', () => {
  before(() => setDefaultTimezone('Australia/Sydney'));
  after(() => setDefaultTimezone(undefined));

  function mockedClient(objects: Array<{ data: string; url: string }> = []) {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const mockDAVClient = makeMockDAVClient(
      [
        { displayName: 'Work', url: '/cal/work/' },
        { displayName: 'Personal', url: '/cal/personal/' },
      ],
      { fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => objects) },
    );
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  it('rejects an empty calendarId rather than widening the query to every calendar', async () => {
    // `calendarId` narrows what the call touches, so it fails CLOSED. Under a truthiness test
    // an empty string skipped the filter and silently read the whole account, while a
    // whitespace-only one was rejected — the same mistake answered from two different
    // calendars.
    const { client, mockDAVClient } = mockedClient();
    for (const value of ['', '   ']) {
      await assert.rejects(
        () => client.getCalendarEvents(value, 50, '2027-03-01', '2027-03-10'),
        (err: Error) => {
          assert.equal(err.name, 'InvalidInputError');
          assert.match(err.message, /Calendar not found/);
          return true;
        },
        `expected rejection for ${JSON.stringify(value)}`,
      );
    }
    assert.equal(mockDAVClient.fetchCalendarObjects.mock.callCount(), 0);
  });

  it('matches a calendarId with surrounding whitespace trimmed', async () => {
    const { client, mockDAVClient } = mockedClient();
    await client.getCalendarEvents('  Work  ', 50, '2027-03-01', '2027-03-10');
    assert.equal(mockDAVClient.fetchCalendarObjects.mock.callCount(), 1);
    assert.equal(callArguments(mockDAVClient.fetchCalendarObjects)[0].calendar.url, '/cal/work/');
  });

  it('says a same-instant window is zero-length instead of printing one range twice', async () => {
    const { client } = mockedClient();
    await assert.rejects(
      () => client.getCalendarEvents(undefined, 50, '2026-08-12T09:00:00Z', '2026-08-12T09:00:00Z'),
      (err: Error) => {
        assert.match(err.message, /both resolve to the same instant, 2026-08-12T19:00:00,/);
        assert.match(err.message, /zero-length window/);
        return true;
      },
    );
  });

  it('prints the range a backwards window resolved to in the configured zone, not UTC', async () => {
    const { client } = mockedClient();
    await assert.rejects(
      () => client.getCalendarEvents(undefined, 50, '2026-08-14', '2026-08-12'),
      (err: Error) => {
        assert.match(err.message, /range 2026-08-14T00:00:00 \.\. 2026-08-13T00:00:00(?![+Z])/);
        return true;
      },
    );
  });

  it('saturates the invented half of the window at the end of the representable range', async () => {
    // Shifting a year past 9999 produces the expanded ISO form (+010000-…), which tsdav
    // rejects with a plain Error — an InternalError raised over a caller-fixable argument.
    const { client, mockDAVClient } = mockedClient();
    await client.getCalendarEvents(undefined, 50, '9999-12-30');
    const range = callArguments(mockDAVClient.fetchCalendarObjects)[0].timeRange!;
    assert.equal(range.end, '9999-12-31T23:59:59Z');
    assert.ok(!range.end.startsWith('+'), range.end);
  });

  it('saturates a CALLER-NAMED bound too, and says that it did', async () => {
    // Saturation covers a caller bound as well as the invented half: a caller bound resolves
    // through a zone, so an offset alone pushes `9999-12-31` over the end of the four-digit-year
    // range and tsdav would answer a caller-fixable argument with a plain Error.
    setDefaultTimezone('America/New_York');
    try {
      const { client, mockDAVClient } = mockedClient();
      const { windowClamp } = await client.getCalendarEvents(undefined, 50, '2026-08-12', '9999-12-31');
      const range = callArguments(mockDAVClient.fetchCalendarObjects)[0].timeRange!;
      assert.equal(range.end, '9999-12-31T23:59:59Z');
      assert.ok(!range.end.startsWith('+'), range.end);
      // Named, not silent: unlike the invented half this is a bound the caller DID choose.
      assert.ok(windowClamp, 'a saturated caller bound must be disclosed');
      assert.deepEqual(windowClamp!.saturated, [{ bound: 'endDate', edge: 'latest' }]);
      assert.equal(windowClamp!.invented, undefined);
    } finally {
      setDefaultTimezone('Australia/Sydney');
    }
  });

  // A zone AHEAD of UTC pushes an early date off the bottom the same way a zone behind it
  // pushes a late one off the top. The clamp carries the EDGE because the disclosure is an
  // opposite statement at each end — knowing only the top one, the note told this caller their
  // startDate had "resolved past the LAST date this server can express".
  it('saturates a caller-named bound at the EARLIEST edge, and says which edge that was', async () => {
    const { client, mockDAVClient } = mockedClient();
    const { windowClamp } = await client.getCalendarEvents(undefined, 50, '0000-01-01', '0001-01-01');
    const range = callArguments(mockDAVClient.fetchCalendarObjects)[0].timeRange!;
    assert.equal(range.start, '0000-01-01T00:00:00Z');
    assert.ok(!range.start.startsWith('-'), range.start);
    assert.ok(windowClamp, 'a saturated caller bound must be disclosed');
    assert.deepEqual(windowClamp!.saturated, [{ bound: 'startDate', edge: 'earliest' }]);
    assert.equal(windowClamp!.invented, undefined);
  });

  it('rejects a one-sided window that saturation collapses to zero length', async () => {
    // A one-sided window can invert too, so the inversion check is not an alternative to the
    // clamp: a startDate on the last representable instant leaves the invented month nowhere to
    // go, and tsdav would answer with a plain Error (InternalError) over a caller-fixable bound.
    const { client, mockDAVClient } = mockedClient();
    await assert.rejects(
      () => client.getCalendarEvents(undefined, 50, '9999-12-31T23:59:59Z'),
      (err: Error) => {
        assert.equal(err.name, 'InvalidInputError');
        assert.match(err.message, /zero-length window/);
        // The one-sided arm gets its own advice: "put startDate before endDate" is
        // unfollowable when only one was passed.
        assert.match(err.message, /Pass both startDate and endDate/);
        // And the omitted bound is named as omitted, not quoted as "undefined".
        assert.match(err.message, /endDate \(omitted\)/);
        return true;
      },
    );
    assert.equal(mockDAVClient.fetchCalendarObjects.mock.callCount(), 0);
  });

  it('keeps an unexpanded series master the window filter would otherwise drop', async () => {
    // The windowed path runs the residue filter over blocks the server was asked to EXPAND.
    // If a server ever declines to expand one, the master arrives carrying its RRULE and its
    // ORIGINAL DTSTART — years before the window for a long-running weekly event — and judging
    // that date deleted the row. The filter's whole rule is "drop only what provably cannot
    // intersect"; a recurrence rule is proof that DTSTART is not the only date the event has.
    const master = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:weekly@fm',
      'SUMMARY:Standup',
      'RRULE:FREQ=WEEKLY;BYDAY=MO',
      'DTSTART:20200106T090000Z',
      'DTEND:20200106T093000Z',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const { client } = mockedClient([{ data: master, url: '/cal/weekly.ics' }]);
    const { events, total } = await client.getCalendarEvents(undefined, 50, '2027-03-01', '2027-03-10');
    // Two target calendars in the mock, both returning the same object.
    assert.equal(total, 2, JSON.stringify(events));
    assert.equal(events[0].id, 'weekly@fm');
    assert.deepEqual(events[0].recurrenceRule, { frequency: 'weekly', byDay: ['monday'] });

    // The control: strip the RRULE and the same out-of-window row IS dropped, so this is the
    // recurrence guard doing the work rather than the filter having been switched off.
    const oneOff = master.replace('RRULE:FREQ=WEEKLY;BYDAY=MO\r\n', '');
    const { client: c2 } = mockedClient([{ data: oneOff, url: '/cal/oneoff.ics' }]);
    const { total: t2 } = await c2.getCalendarEvents(undefined, 50, '2027-03-01', '2027-03-10');
    assert.equal(t2, 0);
  });

  it('keeps an unexpanded series master whose rule it cannot read (#257)', async () => {
    const master = [
      'BEGIN:VCALENDAR', 'BEGIN:VEVENT', 'UID:odd@fm', 'SUMMARY:Standup', 'RRULE:FREQ=WEEKLY;X-EXAMPLE=1',
      'DTSTART:20200106T090000Z', 'DTEND:20200106T093000Z', 'END:VEVENT', 'END:VCALENDAR',
    ].join('\r\n');
    const { client } = mockedClient([{ data: master, url: '/cal/odd.ics' }]);
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-01', '2027-03-10');
    assert.equal(events[0]?.id, 'odd@fm', JSON.stringify(events));
    assert.equal(events[0].recurrenceRule, undefined);
    assert.equal(events[0].unparsedRecurrenceRule, 'FREQ=WEEKLY;X-EXAMPLE=1');
  });

  it('keeps an unexpanded master that recurs by RDATE alone, which carries no rule (#162)', async () => {
    // A series may list its occurrences individually instead of stating a rule. Such a master
    // has no RRULE at all, so an RRULE-only guard read it as an ordinary one-off, judged it on
    // its original DTSTART years before the window, and deleted the row — the missing-event
    // direction the guard exists to prevent.
    const master = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:listed@fm',
      'SUMMARY:Board meeting',
      'DTSTART:20200106T090000Z',
      'DTEND:20200106T103000Z',
      'RDATE:20270302T090000Z,20270309T090000Z',
      'RDATE:20270316T090000Z',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    // The values are shown on the configured clock (#257), so the zone is pinned.
    setDefaultTimezone('UTC');
    try {
      const { client } = mockedClient([{ data: master, url: '/cal/listed.ics' }]);
      const { events, total } = await client.getCalendarEvents(undefined, 50, '2027-03-01', '2027-03-10');

      // Two target calendars in the mock, both returning the same object.
      assert.equal(total, 2, JSON.stringify(events));
      assert.equal(events[0].id, 'listed@fm');
      // EVERY RDATE line, not the first: the property may repeat, and a first-match read would
      // report two of the three dates this event has.
      assert.equal(events[0].recurrenceDates, '2027-03-02T09:00:00,2027-03-09T09:00:00,2027-03-16T09:00:00');
      assert.equal(events[0].isRecurring, true);
      assert.equal(events[0].recurrenceRule, undefined);

      // The control: strip the RDATEs and the same out-of-window row IS dropped, so this is the
      // recurrence guard doing the work rather than the filter having been switched off.
      const oneOff = master
        .replace('RDATE:20270302T090000Z,20270309T090000Z\r\n', '')
        .replace('RDATE:20270316T090000Z\r\n', '');
      const { client: c2 } = mockedClient([{ data: oneOff, url: '/cal/oneoff.ics' }]);
      const { total: t2 } = await c2.getCalendarEvents(undefined, 50, '2027-03-01', '2027-03-10');
      assert.equal(t2, 0);
    } finally {
      setDefaultTimezone('Australia/Sydney');
    }
  });

  it('widens the REQUEST so the server cannot withhold an all-day event from a sub-day window (#162)', async () => {
    // The measured bug. Cyrus matches a date-only value on its UTC day and <C:expand> emits
    // nothing for a window that merely touches that day, so "the morning of the 12th" on a
    // +10 account came back with no occurrence of the 12th's all-day event at all. No filter
    // can keep what the server never sent, which is why the margin is on the request.
    const allDay = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:allday@fm',
      'SUMMARY:Public holiday',
      'DTSTART;VALUE=DATE:20260812',
      'DTEND;VALUE=DATE:20260813',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const { client, mockDAVClient } = mockedClient([{ data: allDay, url: '/cal/allday.ics' }]);
    // 09:00 to 12:00 on the 12th, local: 11 Aug 23:00Z .. 12 Aug 02:00Z.
    const { events } = await client.getCalendarEvents(undefined, 50, '2026-08-12T09:00:00', '2026-08-12T12:00:00');

    const range = callArguments(mockDAVClient.fetchCalendarObjects)[0].timeRange!;
    assert.deepEqual(range, { start: '2026-08-11T09:00:00Z', end: '2026-08-12T16:00:00Z' });

    // And the RE-FILTER still uses the caller's own window, not the widened one: the all-day
    // event runs 11 Aug 14:00Z .. 12 Aug 14:00Z locally, which genuinely covers that morning.
    assert.equal(events.length, 2, JSON.stringify(events));
    assert.equal(events[0].id, 'allday@fm');
  });

  it('drops the neighbouring-day all-day row the old margin left behind (#162)', async () => {
    // The residue, measured: a Sydney account asking about the 12th was shown the all-day
    // event on the 11th, because the server matched it on its UTC day and fourteen hours of
    // client-side slack then reached back far enough to keep it. The exact filter resolves it
    // as the LOCAL day it is — 11 Aug 14:00Z .. 12 Aug 14:00Z — which ends exactly where the
    // caller's window begins, and a half-open interval does not overlap there.
    const dayBefore = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:neighbour@fm',
      'SUMMARY:Yesterday all day',
      'DTSTART;VALUE=DATE:20260811',
      'DTEND;VALUE=DATE:20260812',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const { client } = mockedClient([{ data: dayBefore, url: '/cal/neighbour.ics' }]);
    const { events, total } = await client.getCalendarEvents(undefined, 50, '2026-08-12', '2026-08-12');
    assert.equal(total, 0, JSON.stringify(events));

    // The control: the same event on the day the caller DID ask about is kept, so this is the
    // window edge being read correctly rather than all-day events being dropped wholesale.
    const sameDay = dayBefore
      .replace('DTSTART;VALUE=DATE:20260811', 'DTSTART;VALUE=DATE:20260812')
      .replace('DTEND;VALUE=DATE:20260812', 'DTEND;VALUE=DATE:20260813');
    const { client: c2 } = mockedClient([{ data: sameDay, url: '/cal/today.ics' }]);
    const { total: t2 } = await c2.getCalendarEvents(undefined, 50, '2026-08-12', '2026-08-12');
    assert.equal(t2, 2);
  });

  it('saturates the WIDENED bounds without disclosing them as a clamp (#162)', async () => {
    // Fourteen hours past 9999-12-31 runs off the four-digit year, `toISOString` answers with
    // the expanded +010000-… form and tsdav throws a plain Error over it — an InternalError
    // raised for a caller-fixable argument. Both bounds here sit INSIDE the representable
    // range and only the margin added to them runs off the end, so this is the widening's own
    // saturation and nothing else's.
    const { client, mockDAVClient } = mockedClient();
    const { windowClamp } = await client.getCalendarEvents(
      undefined, 50, '0000-01-01T05:00:00Z', '9999-12-31T20:00:00Z',
    );

    const range = callArguments(mockDAVClient.fetchCalendarObjects)[0].timeRange!;
    assert.equal(range.start, '0000-01-01T00:00:00Z');
    assert.equal(range.end, '9999-12-31T23:59:59Z');
    assert.ok(!range.start.startsWith('-'), range.start);
    assert.ok(!range.end.startsWith('+'), range.end);

    // AND NOTHING IS DISCLOSED. The clamp array reports what happened to bounds the CALLER
    // named, and both of theirs were honoured exactly; the shortfall is in the margin, which
    // only ever reaches rows the exact filter drops anyway. Reporting it would tell the caller
    // their own window had been moved when it had not.
    assert.equal(windowClamp, undefined);
  });

  // End-to-end wiring check for #139: the configured zone must reach the parser as an injected
  // parameter and drive the omit-when-same rule for real, not just when `configuredZone` is
  // passed directly to `parseCalendarObject`. This test overrides the describe block's
  // `Australia/Sydney` pin to `America/New_York`, because Sydney is also the dev host's own
  // zone, where a regression to the host-zone fallback would leave this green.
  it('wires the pinned configured zone through to timeZone omit-when-same and emit-when-different', async () => {
    setDefaultTimezone('America/New_York');
    try {
      const sameZone = [
        'BEGIN:VCALENDAR',
        'BEGIN:VEVENT',
        'UID:same@fm',
        'DTSTART;TZID=America/New_York:20260320T083000',
        'DTEND;TZID=America/New_York:20260320T093000',
        'SUMMARY:Standup',
        'END:VEVENT',
        'END:VCALENDAR',
      ].join('\r\n');
      const differentZone = [
        'BEGIN:VCALENDAR',
        'BEGIN:VEVENT',
        'UID:different@fm',
        'DTSTART;TZID=Pacific/Auckland:20260320T083000',
        'DTEND;TZID=Pacific/Auckland:20260320T093000',
        'SUMMARY:Standup NZ',
        'END:VEVENT',
        'END:VCALENDAR',
      ].join('\r\n');
      const { client } = mockedClient([
        { data: sameZone, url: '/cal/same.ics' },
        { data: differentZone, url: '/cal/different.ics' },
      ]);
      // The window is named as instants and wide enough to hold both fixtures whichever zone
      // each is written in, because the default window (#142) would put these 2026 fixtures out
      // of range; the subject is which ZONE the parser was handed, not which days were searched.
      const { events } = await client.getCalendarEvents(
        undefined, 50, '2026-03-19T00:00:00Z', '2026-03-22T00:00:00Z',
      );
      const same = events.find(e => e.id === 'same@fm')!;
      const different = events.find(e => e.id === 'different@fm')!;
      assert.equal('native' in same, false);
      assert.equal(different.native?.timeZone, 'Pacific/Auckland');
    } finally {
      // Restore the describe block's own pin — later tests in this block rely on it.
      setDefaultTimezone('Australia/Sydney');
    }
  });

  it('will not write into, or delete from, a calendar the read path refuses to read', async () => {
    // The read path selected from `selectableCalendars` and the write path from the raw list,
    // so an event could be created in — and later destroyed from — the hidden task collection
    // that `list_calendars` never shows and `list_calendar_events` answers "not found" for.
    const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient(
      [
        { displayName: 'Personal', url: '/cal/personal/' },
        { displayName: 'DEFAULT_TASK_CALENDAR_NAME', url: '/cal/tasks/' },
      ],
      {
        fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
        createCalendarObject: mock.fn(async (_params: CreateObjectParams) => ({ status: 200 })),
      },
    );
    (client as any).client = mockDAVClient;

    await assert.rejects(
      () => client.createCalendarEvent({
        calendarId: 'DEFAULT_TASK_CALENDAR_NAME',
        title: 'T',
        start: '2026-04-07T14:00:00Z',
        end: '2026-04-07T15:00:00Z',
      }),
      (err: Error) => {
        assert.equal(err.name, 'InvalidInputError');
        assert.match(err.message, /Calendar not found/);
        return true;
      },
    );
    assert.equal(mockDAVClient.createCalendarObject.mock.calls.length, 0);
    // And the lookup behind get/update/delete never reads that collection either.
    await assert.rejects(() => client.getCalendarEventById('anything@fm'), /Calendar event not found/);
    assert.equal(mockDAVClient.fetchCalendarObjects.mock.callCount(), 1, 'only the selectable calendar is read');
    assert.equal(callArguments(mockDAVClient.fetchCalendarObjects)[0].calendar.url, '/cal/personal/');
  });

  it('trims a calendarId on the write path, as the read path already did', async () => {
    const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Work', url: '/cal/work/' }], {
      createCalendarObject: mock.fn(async (_params: CreateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    await client.createCalendarEvent({
      calendarId: '  Work  ',
      title: 'T',
      start: '2026-04-07T14:00:00Z',
      end: '2026-04-07T15:00:00Z',
    });
    assert.equal(mockDAVClient.createCalendarObject.mock.calls.length, 1);
  });
});
