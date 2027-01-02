import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { deleteCalendarEventContent } from './caldav-write-text.js';
import { callArguments } from './testing/mock-calls.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { setDefaultTimezone } from './email-formatter.js';
import {
  type DeleteObjectParams, type FetchObjectsParams, type UpdateObjectParams,
} from './testing/caldav-client-helpers.js';

describe('delete_calendar_event occurrence: one occurrence of a repeating event (#146)', () => {
  const CAL_URL = 'https://caldav.example.invalid/dav/calendars/user/probe/personal/';
  const OTHER_CAL_URL = 'https://caldav.example.invalid/dav/calendars/user/probe/work/';
  const EVENT_URL = CAL_URL + 'weekly.ics';
  const UID = 'weekly-146@example.com';
  const isInvalidInput = (err: unknown) => err instanceof Error && err.name === 'InvalidInputError';
  // A plain occurrence and the excluded value are read on the configured clock (#257).
  before(() => setDefaultTimezone('Australia/Sydney'));
  after(() => setDefaultTimezone(undefined));

  // The client's measured weekly series (docs/fastmail-action-availability.md), carrying every
  // part the write must leave alone: a VTIMEZONE, a VALARM, an override of ANOTHER occurrence,
  // an existing EXDATE and an unknown X- property. The VTIMEZONE's own RRULE and RDATE are its
  // daylight rules, not the event's, so they must not trip the series gates.
  const GOLDEN = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//Example//Fixture//EN',
    'BEGIN:VTIMEZONE',
    'TZID:Australia/Sydney',
    'BEGIN:STANDARD',
    'DTSTART:19700405T030000',
    'RRULE:FREQ=YEARLY;BYMONTH=4;BYDAY=1SU',
    'RDATE:19700405T030000',
    'TZOFFSETFROM:+1100',
    'TZOFFSETTO:+1000',
    'END:STANDARD',
    'END:VTIMEZONE',
    'BEGIN:VEVENT',
    `UID:${UID}`,
    'DTSTAMP:20260822T000000Z',
    'LAST-MODIFIED:20260822T000000Z',
    'DTSTART;TZID=Australia/Sydney:20260822T090000',
    'DURATION:PT1H',
    'RRULE:FREQ=WEEKLY;COUNT=4',
    'EXDATE;TZID=Australia/Sydney:20260912T090000',
    'X-EXAMPLE-NOTE:kept exactly as stored',
    'SUMMARY:Planning sync',
    'SEQUENCE:1',
    'BEGIN:VALARM',
    'ACTION:DISPLAY',
    'DESCRIPTION:Reminder',
    'TRIGGER:-PT15M',
    'END:VALARM',
    'END:VEVENT',
    'BEGIN:VEVENT',
    `UID:${UID}`,
    'RECURRENCE-ID;TZID=Australia/Sydney:20260829T090000',
    'DTSTAMP:20260822T000000Z',
    'DTSTART;TZID=Australia/Sydney:20260829T093000',
    'DURATION:PT1H',
    'SUMMARY:Planning sync',
    'SEQUENCE:1',
    'END:VEVENT',
    'END:VCALENDAR',
  ].join('\r\n');

  /** One instance the fake server's expansion can return, and the EXDATE line that removes it. */
  interface Instance { ms: number; lines: string[]; exdate?: string }
  const at = (iso: string) => Date.parse(iso);

  // What Fastmail's expansion returns for GOLDEN, in the measured form: every line Z-stamped,
  // the first instance with no RECURRENCE-ID, an override keeping its original RECURRENCE-ID.
  const GOLDEN_INSTANCES: Instance[] = [
    { ms: at('2026-08-21T23:00:00Z'), lines: ['DTSTART:20260821T230000Z'] },
    { ms: at('2026-08-28T23:00:00Z'), lines: ['RECURRENCE-ID:20260828T230000Z', 'DTSTART:20260828T233000Z'] },
    {
      ms: at('2026-09-04T23:00:00Z'),
      lines: ['RECURRENCE-ID:20260904T230000Z', 'DTSTART:20260904T230000Z'],
      exdate: 'EXDATE;TZID=Australia/Sydney:20260905T090000',
    },
  ];

  function expandedBlob(instances: Instance[], extra: string[] = []): string {
    const blocks = instances.map(i => ['BEGIN:VEVENT', `UID:${UID}`, ...i.lines, 'SUMMARY:Planning sync', ...extra, 'END:VEVENT'].join('\r\n'));
    return ['BEGIN:VCALENDAR', 'VERSION:2.0', ...blocks, 'END:VCALENDAR'].join('\r\n');
  }

  /**
   * A fake server: a read of the record answers with `stored`, or what the last PUT wrote; an expand query answers with the
   * instances inside its time range, minus any whose EXDATE the last PUT wrote, unless
   * `expand` overrides the answer.
   */
  function makeClient(stored: string, instances: Instance[], options: {
    expand?: (params: FetchObjectsParams, written: string | undefined) => DAVCalendarObjectLike[] | Promise<DAVCalendarObjectLike[]>;
    calendars?: Array<{ displayName: string; url: string }>;
    storedFor?: (calendarUrl: string) => DAVCalendarObjectLike[];
  } = {}) {
    let written: string | undefined;
    const client = new CalDAVCalendarClient({ username: 'test@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient(options.calendars ?? [{ displayName: 'Personal', url: CAL_URL }], {
      fetchCalendarObjects: mock.fn(async (params: FetchObjectsParams) => {
        if (!params.expand) {
          return options.storedFor
            ? options.storedFor(String(params.calendar.url))
            : [{ data: written ?? stored, url: EVENT_URL, etag: '"stored-etag"' }];
        }
        if (options.expand) return options.expand(params, written);
        const from = Date.parse(params.timeRange!.start);
        const to = Date.parse(params.timeRange!.end);
        const live = instances.filter(i => i.ms >= from && i.ms < to && !(i.exdate && written?.includes(i.exdate)));
        return live.length === 0 ? [] : [{ data: expandedBlob(live), url: EVENT_URL, etag: '"stored-etag"' }];
      }),
      updateCalendarObject: mock.fn(async (params: UpdateObjectParams) => {
        written = params.calendarObject.data;
        return { status: 204 };
      }),
      deleteCalendarObject: mock.fn(async (_params: DeleteObjectParams) => ({ status: 204 })),
      // The follow-up read list_calendar_events makes of each listed resource's stored record.
      calendarMultiGet: mock.fn(async (params: { objectUrls?: string[] }) => (params.objectUrls ?? []).map(href => ({
        href, status: 200, ok: true, props: { getetag: '"stored-etag"', calendarData: { _cdata: stored } },
      }))),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }
  // `data` is absent when the server answers its calendar-data propstat with an error: tsdav
  // drops a non-2xx propstat's properties.
  type DAVCalendarObjectLike = { data?: string; url: string; etag: string };

  const assertNothingWritten = (mockDAVClient: ReturnType<typeof makeClient>['mockDAVClient']) => {
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0, 'updateCalendarObject was called');
    assert.equal(mockDAVClient.deleteCalendarObject.mock.calls.length, 0, 'deleteCalendarObject was called');
  };

  async function refuses(stored: string, occurrence: unknown, pattern: RegExp, instances = GOLDEN_INSTANCES) {
    const { client, mockDAVClient } = makeClient(stored, instances);
    await assert.rejects(() => client.deleteCalendarEvent(UID, occurrence), (err: unknown) => {
      assert.ok(isInvalidInput(err), `expected InvalidInputError, got ${err}`);
      assert.match((err as Error).message, pattern);
      assert.doesNotMatch((err as Error).message, /web interface|Fastmail client/i);
      assert.ok(!/[\r\n\u2028\u2029]/.test((err as Error).message), 'a line break reached the message');
      return true;
    });
    assertNothingWritten(mockDAVClient);
  }

  const writtenBody = (mockDAVClient: ReturnType<typeof makeClient>['mockDAVClient']) =>
    callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data as string;

  const WITH_EXCLUSION = GOLDEN.replace('SEQUENCE:1\r\nBEGIN:VALARM', 'SEQUENCE:1\r\nEXDATE;TZID=Australia/Sydney:20260905T090000\r\nBEGIN:VALARM');

  it('writes exactly one EXDATE in the client\'s form and changes nothing else', async () => {
    const { client, mockDAVClient } = makeClient(GOLDEN, GOLDEN_INSTANCES);
    const result = await client.deleteCalendarEvent(UID, '2026-09-04T23:00:00Z');

    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 1);
    assert.equal(mockDAVClient.deleteCalendarObject.mock.calls.length, 0);
    const put = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject;
    assert.equal(put.etag, '"stored-etag"', 'the PUT is conditioned on the etag the lookup read');
    assert.equal(put.url, EVENT_URL);
    // One occurrence of GOLDEN was deleted before and one edited, so no number or stamp moves.
    assert.equal(writtenBody(mockDAVClient), WITH_EXCLUSION);

    assert.deepEqual(result.occurrence, {
      excluded: '2026-09-05T09:00:00',
      written: { kind: 'zoned', zone: 'Australia/Sydney' },
      previousICalendar: `${GOLDEN}\r\n`,
    });
    assert.equal(result.eventId, UID);
    assert.equal(result.url, EVENT_URL);
  });

  // #271: notify is accepted beside occurrence and changes nothing on this path.
  it('accepts notify with occurrence, and asks for no mail and for the default reminders to be kept either way', async () => {
    for (const notify of [undefined, true, false]) {
      const { client, mockDAVClient } = makeClient(GOLDEN, GOLDEN_INSTANCES);
      const result = await client.deleteCalendarEvent(UID, '2026-09-04T23:00:00Z', notify);
      assert.deepEqual(callArguments(mockDAVClient.updateCalendarObject)[0].headers, { 'Scheduling-Enabled': 'F', 'X-Cyrus-rewrite-usedefaultalerts': 'F' });
      assert.equal(result.scheduling, undefined);
      assert.ok(result.occurrence);
    }
  });

  // #239: the occurrence path reaches the same refusal before it reads the series. The series
  // and its expansion are answered, so without the refusal this call writes an EXDATE.
  it('refuses to delete an occurrence when another matching copy came back without data', async () => {
    const { client, mockDAVClient } = makeClient(UNBOUNDED_UTC, UNBOUNDED_INSTANCES, {
      calendars: [{ displayName: 'Personal', url: CAL_URL }, { displayName: 'Work', url: OTHER_CAL_URL }],
      storedFor: url => url === CAL_URL
        ? [{ data: UNBOUNDED_UTC, url: EVENT_URL, etag: '"stored-etag"' }]
        : [{ url: OTHER_CAL_URL + 'weekly.ics', etag: '"other-etag"' }],
    });
    const err = await client.deleteCalendarEvent(UID, '2026-04-13T10:00:00Z').then(() => undefined, (e: unknown) => e as Error);
    assertNothingWritten(mockDAVClient);
    assert.ok(err instanceof Error, 'the occurrence delete went ahead');
    assert.equal(err.name, 'InvalidInputError');
    assert.equal(
      err.message,
      `This server will not delete anything for the event id "${UID}". Nothing was changed. It matched a record that came back `
      + `missing its url, its event data, an event with an id, or its entity tag: "Work" ("${OTHER_CAL_URL}weekly.ics"). `
      + `To act on a copy this server could read, pass its url as eventId, unless another record's id is that same url: "Personal" ("${EVENT_URL}").`,
    );
  });

  it('reads a designator-less occurrence on the configured clock, and an offset one as its instant', async () => {
    for (const occurrence of ['2026-09-05T09:00:00', '2026-09-05T09:00:00+10:00']) {
      const { client, mockDAVClient } = makeClient(GOLDEN, GOLDEN_INSTANCES);
      await client.deleteCalendarEvent(UID, occurrence);
      assert.match(writtenBody(mockDAVClient), /\r\nEXDATE;TZID=Australia\/Sydney:20260905T090000\r\n/, occurrence);
    }
  });

  it('matches a RECURRENCE-ID by parsed value, whether the server writes it with a TZID or with Z', async () => {
    for (const rid of ['RECURRENCE-ID;TZID=Australia/Sydney:20260905T090000', 'RECURRENCE-ID:20260904T230000Z']) {
      const instances = GOLDEN_INSTANCES.map(i => i.exdate ? { ...i, lines: [rid, 'DTSTART:20260904T230000Z'] } : i);
      const { client, mockDAVClient } = makeClient(GOLDEN, instances);
      await client.deleteCalendarEvent(UID, '2026-09-04T23:00:00Z');
      assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 1, rid);
    }
  });

  const ALL_DAY = [
    'BEGIN:VCALENDAR', 'VERSION:2.0',
    'BEGIN:VEVENT',
    `UID:${UID}`,
    'DTSTAMP:20260822T000000Z',
    'DTSTART;VALUE=DATE:20260822',
    'DURATION:P1D',
    'RRULE:FREQ=YEARLY;COUNT=3',
    'SUMMARY:Anniversary',
    'END:VEVENT',
    'END:VCALENDAR',
  ].join('\r\n');
  const ALL_DAY_INSTANCES: Instance[] = [
    { ms: at('2026-08-22T00:00:00Z'), lines: ['DTSTART;VALUE=DATE:20260822'] },
    { ms: at('2027-08-22T00:00:00Z'), lines: ['RECURRENCE-ID;VALUE=DATE:20270822', 'DTSTART;VALUE=DATE:20270822'], exdate: 'EXDATE;VALUE=DATE:20270822' },
    { ms: at('2028-08-22T00:00:00Z'), lines: ['RECURRENCE-ID;VALUE=DATE:20280822', 'DTSTART;VALUE=DATE:20280822'] },
  ];

  it('excludes an all-day occurrence with a VALUE=DATE EXDATE', async () => {
    const { client, mockDAVClient } = makeClient(ALL_DAY, ALL_DAY_INSTANCES);
    const result = await client.deleteCalendarEvent(UID, '2027-08-22');
    assert.match(writtenBody(mockDAVClient), /\r\nEXDATE;VALUE=DATE:20270822\r\n/);
    assert.deepEqual(result.occurrence?.written, { kind: 'allday' });
    assert.equal(result.occurrence?.excluded, '2027-08-22');
    assert.equal(result.occurrence?.failure, undefined);
  });

  const UNBOUNDED_UTC = [
    'BEGIN:VCALENDAR', 'VERSION:2.0',
    'BEGIN:VEVENT',
    `UID:${UID}`,
    'DTSTAMP:20260401T000000Z',
    'DTSTART:20260406T100000Z',
    'DTEND:20260406T110000Z',
    'RRULE:FREQ=WEEKLY',
    'SUMMARY:Standup',
    'END:VEVENT',
    'END:VCALENDAR',
  ].join('\r\n');
  const UNBOUNDED_INSTANCES: Instance[] = [
    { ms: at('2026-04-06T10:00:00Z'), lines: ['DTSTART:20260406T100000Z'] },
    { ms: at('2026-04-13T10:00:00Z'), lines: ['RECURRENCE-ID:20260413T100000Z', 'DTSTART:20260413T100000Z'], exdate: 'EXDATE:20260413T100000Z' },
  ];

  it('excludes an occurrence of a UTC series with a Z EXDATE', async () => {
    const { client, mockDAVClient } = makeClient(UNBOUNDED_UTC, UNBOUNDED_INSTANCES);
    const result = await client.deleteCalendarEvent(UID, '2026-04-13T10:00:00Z');
    assert.match(writtenBody(mockDAVClient), /\r\nEXDATE:20260413T100000Z\r\n/);
    assert.deepEqual(result.occurrence?.written, { kind: 'utc' });
    assert.equal(result.occurrence?.failure, undefined);
  });

  it('saturates the verification window at the last representable instant on 31 December 9999', async () => {
    // The window around that day runs 14 hours into year 10000, which has no four-digit form.
    const lastDay = makeClient(ALL_DAY.replace('DTSTART;VALUE=DATE:20260822', 'DTSTART;VALUE=DATE:99991201').replace('RRULE:FREQ=YEARLY;COUNT=3', 'RRULE:FREQ=DAILY'), [
      { ms: at('9999-12-01T00:00:00Z'), lines: ['DTSTART;VALUE=DATE:99991201'] },
      { ms: at('9999-12-31T00:00:00Z'), lines: ['RECURRENCE-ID;VALUE=DATE:99991231', 'DTSTART;VALUE=DATE:99991231'], exdate: 'EXDATE;VALUE=DATE:99991231' },
    ]);
    await lastDay.client.deleteCalendarEvent(UID, '9999-12-31');
    const sent = lastDay.mockDAVClient.fetchCalendarObjects.mock.calls
      .map(c => (c.arguments[0] as FetchObjectsParams).timeRange?.end)
      .filter((end): end is string => end !== undefined);
    assert.ok(sent.length > 0, 'the premise: expand queries were sent');
    assert.ok(sent.includes('9999-12-31T23:59:59Z'), `the window around 31 December 9999 saturates: ${sent.join(', ')}`);
    assert.ok(sent.every(end => /^\d{4}-/.test(end)), `every bound keeps a four-digit year: ${sent.join(', ')}`);
  });

  it('keeps the blocks in their stored order when an override comes before the master', async () => {
    const blocks = GOLDEN.split('\r\nBEGIN:VEVENT\r\n');
    const overrideFirst = [blocks[0], blocks[2].replace('\r\nEND:VCALENDAR', ''), blocks[1] + '\r\nEND:VCALENDAR'].join('\r\nBEGIN:VEVENT\r\n');
    assert.ok(overrideFirst.indexOf('RECURRENCE-ID') < overrideFirst.indexOf('RRULE:FREQ=WEEKLY'), 'the premise: the override comes first');
    const { client, mockDAVClient } = makeClient(overrideFirst, GOLDEN_INSTANCES);
    await client.deleteCalendarEvent(UID, '2026-09-04T23:00:00Z');
    const excluded = 'SEQUENCE:1\r\nEXDATE;TZID=Australia/Sydney:20260905T090000\r\nBEGIN:VALARM';
    assert.equal(writtenBody(mockDAVClient), overrideFirst.replace('SEQUENCE:1\r\nBEGIN:VALARM', excluded));
  });

  describe('the recurrenceId a listing shows, passed back, names the same occurrence (#257)', () => {
    /** A weekly series stored with `start`, and its expansion as the calendar server returns it: every value `Z`. */
    function weekly(start: string, utcStarts: string[], exdate: string, target: number) {
      const stored = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20270101T000000Z',
        start, 'DURATION:PT1H', `RRULE:FREQ=WEEKLY;COUNT=${utcStarts.length}`, 'SUMMARY:Planning sync', 'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const instances: Instance[] = utcStarts.map((iso, i) => {
        const value = iso.replace(/[-:]/g, '');
        return {
          ms: at(iso),
          lines: i === 0 ? [`DTSTART:${value}`] : [`RECURRENCE-ID:${value}`, `DTSTART:${value}`],
          ...(i === target && { exdate }),
        };
      });
      return { stored, instances };
    }

    async function roundTrip(
      fixture: { stored: string; instances: Instance[] },
      window: [string, string],
      target: number,
      shown: string,
    ) {
      const { client, mockDAVClient } = makeClient(fixture.stored, fixture.instances);
      const { events } = await client.getCalendarEvents(undefined, 50, ...window);
      assert.equal(events.length, fixture.instances.length, 'the premise: every occurrence is listed');
      // A `Z` occurrence is still accepted, so the listed form is pinned before it is passed back.
      assert.equal(events[target].recurrenceId, shown);
      const result = await client.deleteCalendarEvent(UID, events[target].recurrenceId);
      assert.ok(writtenBody(mockDAVClient).includes(`\r\n${fixture.instances[target].exdate}\r\n`), writtenBody(mockDAVClient));
      assert.equal(result.occurrence?.failure, undefined);
      return result;
    }

    it('a series in the configured zone: a plain time', async () => {
      const fixture = weekly('DTSTART;TZID=Australia/Sydney:20270310T090000',
        ['2027-03-09T22:00:00Z', '2027-03-16T22:00:00Z', '2027-03-23T22:00:00Z'], 'EXDATE;TZID=Australia/Sydney:20270317T090000', 1);
      const result = await roundTrip(fixture, ['2027-03-09', '2027-03-24'], 1, '2027-03-17T09:00:00');
      assert.deepEqual(result.occurrence, {
        excluded: '2027-03-17T09:00:00',
        written: { kind: 'zoned', zone: 'Australia/Sydney' },
        previousICalendar: `${fixture.stored}\r\n`,
      });
    });

    it('a series in another zone: a plain time on the configured clock, written on the series\' own', async () => {
      // 09:00 in Auckland (+13) is 07:00 in Sydney (+11) in March 2027.
      const fixture = weekly('DTSTART;TZID=Pacific/Auckland:20270310T090000',
        ['2027-03-09T20:00:00Z', '2027-03-16T20:00:00Z', '2027-03-23T20:00:00Z'], 'EXDATE;TZID=Pacific/Auckland:20270317T090000', 1);
      const result = await roundTrip(fixture, ['2027-03-09', '2027-03-24'], 1, '2027-03-17T07:00:00');
      assert.deepEqual(result.occurrence, {
        excluded: '2027-03-17T07:00:00',
        written: { kind: 'zoned', zone: 'Pacific/Auckland' },
        writtenAs: '2027-03-17T09:00:00',
        previousICalendar: `${fixture.stored}\r\n`,
      });
      const [text] = deleteCalendarEventContent({ eventId: UID, url: EVENT_URL, occurrence: result.occurrence }, '');
      assert.ok(text.text.endsWith('Excluded occurrence: 2027-03-17T07:00:00 (written in zone "Pacific/Auckland" as 2027-03-17T09:00:00).'), text.text);
    });

    it('a series in another zone on the same clock still says what was written there', async () => {
      // In June 2027 Brisbane and Sydney are both +10.
      const fixture = weekly('DTSTART;TZID=Australia/Brisbane:20270602T090000',
        ['2027-06-01T23:00:00Z', '2027-06-08T23:00:00Z', '2027-06-15T23:00:00Z'], 'EXDATE;TZID=Australia/Brisbane:20270609T090000', 1);
      const result = await roundTrip(fixture, ['2027-06-02', '2027-06-16'], 1, '2027-06-09T09:00:00');
      const [text] = deleteCalendarEventContent({ eventId: UID, url: EVENT_URL, occurrence: result.occurrence }, '');
      assert.ok(text.text.endsWith('Excluded occurrence: 2027-06-09T09:00:00 (written in zone "Australia/Brisbane" as 2027-06-09T09:00:00).'), text.text);
    });

    it('a UTC series: a plain time on the configured clock, written as its UTC instant', async () => {
      const fixture = weekly('DTSTART:20270310T020000Z',
        ['2027-03-10T02:00:00Z', '2027-03-17T02:00:00Z', '2027-03-24T02:00:00Z'], 'EXDATE:20270317T020000Z', 1);
      const result = await roundTrip(fixture, ['2027-03-10', '2027-03-25'], 1, '2027-03-17T13:00:00');
      assert.equal(result.occurrence?.excluded, '2027-03-17T13:00:00');
      assert.equal(result.occurrence?.writtenAs, '2027-03-17T02:00:00Z');
      const [text] = deleteCalendarEventContent({ eventId: UID, url: EVENT_URL, occurrence: result.occurrence }, '');
      assert.ok(text.text.endsWith('Excluded occurrence: 2027-03-17T13:00:00 (written in UTC as 2027-03-17T02:00:00Z).'), text.text);
    });

    it('a UTC series whose occurrence falls in the configured zone\'s repeated hour: the second pass carries its offset', async () => {
      // Sydney repeats 02:00-03:00 on 4 April 2027; 16:30Z the day before is the second 02:30.
      const fixture = weekly('DTSTART:20270320T163000Z',
        ['2027-03-20T16:30:00Z', '2027-03-27T16:30:00Z', '2027-04-03T16:30:00Z'], 'EXDATE:20270403T163000Z', 2);
      const result = await roundTrip(fixture, ['2027-03-21', '2027-04-05'], 2, '2027-04-04T02:30:00+10:00');
      assert.equal(result.occurrence?.excluded, '2027-04-04T02:30:00+10:00');
    });

    it('an all-day series: a date', async () => {
      const result = await roundTrip({ stored: ALL_DAY, instances: ALL_DAY_INSTANCES }, ['2026-08-22', '2028-08-23'], 1, '2027-08-22');
      assert.equal(result.occurrence?.excluded, '2027-08-22');
      assert.equal('writtenAs' in result.occurrence!, false);
      const [text] = deleteCalendarEventContent({ eventId: UID, url: EVENT_URL, occurrence: result.occurrence }, '');
      assert.ok(text.text.endsWith('Excluded occurrence: 2027-08-22 (all-day, no time component).'), text.text);
    });

    it('a floating series: its own clock, written with no zone', async () => {
      // The calendar server stamps a floating clock `Z` without shifting it.
      const fixture = weekly('DTSTART:20270310T090000',
        ['2027-03-10T09:00:00Z', '2027-03-17T09:00:00Z', '2027-03-24T09:00:00Z'], 'EXDATE:20270317T090000', 1);
      const result = await roundTrip(fixture, ['2027-03-10', '2027-03-25'], 1, '2027-03-17T09:00:00');
      const [text] = deleteCalendarEventContent({ eventId: UID, url: EVENT_URL, occurrence: result.occurrence }, '');
      assert.ok(text.text.endsWith('Excluded occurrence: 2027-03-17T09:00:00 (floating, no time zone).'), text.text);
    });

    it('a floating series\' edited occurrence: its RECURRENCE-ID\'s own clock, even one the configured zone skips', async () => {
      // Sydney skips 02:00-03:00 on 3 October 2027, so read on the configured clock 02:30 would move.
      const stored = [
        'BEGIN:VCALENDAR', 'VERSION:2.0',
        'BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20270101T000000Z', 'DTSTART:20270926T023000', 'DURATION:PT1H',
        'RRULE:FREQ=WEEKLY;COUNT=3', 'SUMMARY:Planning sync', 'END:VEVENT',
        'BEGIN:VEVENT', `UID:${UID}`, 'RECURRENCE-ID:20271003T023000', 'DTSTAMP:20270101T000000Z', 'DTSTART:20271003T040000',
        'DURATION:PT1H', 'SUMMARY:Planning sync', 'END:VEVENT',
        'END:VCALENDAR',
      ].join('\r\n');
      const instances: Instance[] = [
        { ms: at('2027-09-26T02:30:00Z'), lines: ['DTSTART:20270926T023000Z'] },
        { ms: at('2027-10-03T04:00:00Z'), lines: ['RECURRENCE-ID:20271003T023000Z', 'DTSTART:20271003T040000Z'] },
        { ms: at('2027-10-10T02:30:00Z'), lines: ['RECURRENCE-ID:20271010T023000Z', 'DTSTART:20271010T023000Z'] },
      ];
      const { client } = makeClient(stored, instances);
      const { events } = await client.getCalendarEvents(undefined, 50, '2027-09-26', '2027-10-10');
      assert.deepEqual(events.map(e => e.recurrenceId), [undefined, '2027-10-03T02:30:00', '2027-10-10T02:30:00']);
    });

    it('a plain time is the first pass through a repeated hour; the second pass, with its offset, is still refused', async () => {
      // A weekly 02:30 in Sydney on 4 April 2027: the calendar server expands it at the first pass, 15:30Z.
      const series = weekly('DTSTART;TZID=Australia/Sydney:20270328T023000',
        ['2027-03-27T15:30:00Z', '2027-04-03T15:30:00Z'], 'EXDATE;TZID=Australia/Sydney:20270404T023000', 1);
      await roundTrip(series, ['2027-03-28', '2027-04-05'], 1, '2027-04-04T02:30:00');
      await refuses(series.stored, '2027-04-04T02:30:00+10:00',
        /^occurrence "2027-04-04T02:30:00\+10:00" of "Planning sync" falls in the second pass through an hour the clocks repeat/, series.instances);
    });
  });
});
