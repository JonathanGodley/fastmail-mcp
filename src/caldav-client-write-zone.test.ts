import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { presentCalendarEvent } from './caldav-event-display.js';
import { parseCalendarObject } from './caldav-event-parse.js';
import { describeCreateCalendarEventResult, describeUpdateCalendarEventResult } from './caldav-write-text.js';
import { callArguments } from './testing/mock-calls.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { setDefaultTimezone } from './email-formatter.js';
import { InvalidInputError } from './coerce.js';
import {
  FIXTURE_ETAG, type CreateObjectParams, type FetchObjectsParams, type UpdateObjectParams,
} from './testing/caldav-client-helpers.js';

// Writes read a plain time on the configured zone's clock and store it in the event's own frame
// (#257). Sydney is the configured zone: +11 in March 2027, +10 from 2027-04-04, when 02:00-03:00
// repeats; 2027-10-03 skips 02:00-03:00. Auckland is +13 in March.
describe('calendar writes take a plain time on the configured zone\'s clock (#257)', () => {
  const ZONE = 'Australia/Sydney';
  const UID = 'w257@example.com';
  before(() => setDefaultTimezone(ZONE));
  after(() => setDefaultTimezone(undefined));

  function createClient() {
    const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      createCalendarObject: mock.fn(async (_params: CreateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  async function create(fields: { start: string; end: string; timeZone?: string }) {
    const { client, mockDAVClient } = createClient();
    const result = await client.createCalendarEvent({ calendarId: 'Personal', title: 'Call', ...fields });
    return { result, ical: callArguments(mockDAVClient.createCalendarObject)[0].iCalString as string };
  }

  function stored(...lines: string[]): string {
    return [
      'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20270301T000000Z',
      ...lines, 'SUMMARY:Stored', 'END:VEVENT', 'END:VCALENDAR',
    ].join('\r\n');
  }

  async function update(icalData: string, fields: { start?: string; end?: string; timeZone?: string }) {
    const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => [{ data: icalData, url: '/cal/personal/e.ics', etag: FIXTURE_ETAG }]),
      updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    const result = await client.updateCalendarEvent(UID, fields);
    return { result, ical: callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data as string };
  }

  const AUCKLAND = stored('DTSTART;TZID=Pacific/Auckland:20270317T090000', 'DTEND;TZID=Pacific/Auckland:20270317T100000');

  describe('create', () => {
    it('writes a Z or offset time as the configured zone\'s clock', async () => {
      const { ical } = await create({ start: '2027-03-16T22:00:00Z', end: '2027-03-17T12:00:00+13:00' });
      assert.ok(ical.includes('\r\nDTSTART;TZID=Australia/Sydney:20270317T090000\r\n'), ical);
      assert.ok(ical.includes('\r\nDTEND;TZID=Australia/Sydney:20270317T100000\r\n'), ical);
    });

    it('says when a clock the zone skips was moved forward, and names the zone a time was read as in', async () => {
      // New York skips 02:00-03:00 on 14 March 2027, so 02:00 reads as 03:00 and the pair has no length.
      await assert.rejects(
        () => create({ start: '2027-03-14T02:00:00', end: '2027-03-14T03:00:00', timeZone: 'America/New_York' }),
        (err: Error) => err.message.includes('start "2027-03-14T02:00:00" (no such clock in time zone "America/New_York", which skips it '
          + 'when daylight saving starts, so it was moved forward to 2027-03-14T03:00:00 there; read as 2027-03-14T18:00:00 in time zone '
          + '"Australia/Sydney") is not before end "2027-03-14T03:00:00" (read as 2027-03-14T18:00:00 in time zone "Australia/Sydney")')
          || assert.fail(err.message),
      );
    });

    it('takes a plain time beside a Z time, since both land in one zone', async () => {
      const { ical } = await create({ start: '2027-03-17T09:00:00', end: '2027-03-16T23:00:00Z' });
      assert.ok(ical.includes('\r\nDTSTART;TZID=Australia/Sydney:20270317T090000\r\n'), ical);
      assert.ok(ical.includes('\r\nDTEND;TZID=Australia/Sydney:20270317T100000\r\n'), ical);
    });

    it('writes a clock skipped when daylight saving starts as the clock it resolves to', async () => {
      const { ical } = await create({ start: '2027-10-03T02:30:00', end: '2027-10-03T04:00:00' });
      assert.ok(ical.includes('\r\nDTSTART;TZID=Australia/Sydney:20271003T033000\r\n'), ical);
      const named = await create({ start: '2027-10-03T02:30:00', end: '2027-10-03T04:00:00', timeZone: 'Australia/Melbourne' });
      assert.ok(named.ical.includes('\r\nDTSTART;TZID=Australia/Melbourne:20271003T033000\r\n'), named.ical);
    });

    it('reads a plain time in the repeated hour as its first pass', async () => {
      const { ical } = await create({ start: '2027-04-04T02:30:00', end: '2027-04-04T04:00:00' });
      assert.ok(ical.includes('\r\nDTSTART;TZID=Australia/Sydney:20270404T023000\r\n'), ical);
    });

    it('writes a Z pair in UTC when a side falls in the repeated hour\'s second pass', async () => {
      const { ical } = await create({ start: '2027-04-03T16:30:00Z', end: '2027-04-03T17:30:00Z' });
      assert.ok(ical.includes('\r\nDTSTART:20270403T163000Z\r\n'), ical);
      assert.ok(ical.includes('\r\nDTEND:20270403T173000Z\r\n'), ical);
    });

    it('refuses a second-pass Z time beside a plain one, which no clock pairs with', async () => {
      await assert.rejects(
        create({ start: '2027-04-03T16:30:00Z', end: '2027-04-04T04:00:00' }),
        (err: Error) => err instanceof InvalidInputError
          && err.message.includes('start "2027-04-03T16:30:00Z", read as 2027-04-04T02:30:00+10:00 in time zone "Australia/Sydney", falls in the second pass')
          && err.message.includes('zone "Australia/Sydney"')
          && err.message.endsWith('Pass start and end with no Z or offset and with a timeZone whose clock does (e.g. "UTC"), '
            + 'or both with Z or a UTC offset, which are then written in UTC.'),
      );
      // The timeZone escape taken; the Z-pair one is the test above.
      const zoned = await create({ start: '2027-04-03T16:30:00', end: '2027-04-03T18:00:00', timeZone: 'UTC' });
      assert.ok(zoned.ical.includes('\r\nDTSTART;TZID=UTC:20270403T163000\r\n'), zoned.ical);
    });

    it('refuses a time whose year leaves 0001-9999 on the clock it is written in', async () => {
      await assert.rejects(
        create({ start: '9999-12-31T13:30:00Z', end: '9999-12-31T13:45:00Z' }),
        /start falls outside years 0001-9999 on the clock of zone "Australia\/Sydney" it is written in; the year must be 0001-9999 \(got: "9999-12-31T13:30:00Z"\)$/,
      );
    });

    it('reports each time as a read shows it, and the clock written where the zone differs', async () => {
      const { result } = await create({ start: '2027-03-17T09:00:00', end: '2027-03-17T10:00:00', timeZone: 'Pacific/Auckland' });
      assert.equal(
        describeCreateCalendarEventResult(result),
        ' Start 2027-03-17T07:00:00 (written in zone "Pacific/Auckland" as 2027-03-17T09:00:00); '
          + 'end 2027-03-17T08:00:00 (written in zone "Pacific/Auckland" as 2027-03-17T10:00:00).',
      );
      const local = await create({ start: '2027-03-17T09:00:00', end: '2027-03-17T10:00:00' });
      assert.equal(
        describeCreateCalendarEventResult(local.result),
        ' Start 2027-03-17T09:00:00 (written in zone "Australia/Sydney"); end 2027-03-17T10:00:00 (written in zone "Australia/Sydney").',
      );
    });
  });

  describe('update', () => {
    it('stores a plain time in the event\'s own zone, read on the configured clock', async () => {
      const { ical } = await update(AUCKLAND, { start: '2027-03-17T06:00:00' });
      assert.ok(ical.includes('\r\nDTSTART;TZID=Pacific/Auckland:20270317T080000\r\n'), ical);
    });

    it('reads a plain time in timeZone when one side is passed, and stores it in the event\'s zone', async () => {
      const own = await update(AUCKLAND, { start: '2027-03-17T06:00:00', timeZone: 'Pacific/Auckland' });
      assert.ok(own.ical.includes('\r\nDTSTART;TZID=Pacific/Auckland:20270317T060000\r\n'), own.ical);
      const other = await update(AUCKLAND, { start: '2027-03-17T06:00:00', timeZone: 'Australia/Sydney' });
      assert.ok(other.ical.includes('\r\nDTSTART;TZID=Pacific/Auckland:20270317T080000\r\n'), other.ical);
      assert.ok(other.ical.includes('\r\nDTEND;TZID=Pacific/Auckland:20270317T100000\r\n'), other.ical);
    });

    it('moves the event to timeZone when both sides are passed with it', async () => {
      const { ical } = await update(AUCKLAND, { start: '2027-03-17T06:00:00', end: '2027-03-17T07:00:00', timeZone: 'Australia/Perth' });
      assert.ok(ical.includes('\r\nDTSTART;TZID=Australia/Perth:20270317T060000\r\n'), ical);
      assert.ok(ical.includes('\r\nDTEND;TZID=Australia/Perth:20270317T070000\r\n'), ical);
    });

    it('stores a Z time as the event\'s own zone\'s clock', async () => {
      const { ical } = await update(AUCKLAND, { start: '2027-03-16T19:00:00Z' });
      assert.ok(ical.includes('\r\nDTSTART;TZID=Pacific/Auckland:20270317T080000\r\n'), ical);
    });

    it('moves a UTC event to the configured zone, the side left alone rewritten as the same instant', async () => {
      const { ical, result } = await update(
        stored('DTSTART:20270316T220000Z', 'DTEND:20270317T000000Z'),
        { start: '2027-03-17T10:00:00' },
      );
      assert.ok(ical.includes('\r\nDTSTART;TZID=Australia/Sydney:20270317T100000\r\n'), ical);
      assert.ok(ical.includes('\r\nDTEND;TZID=Australia/Sydney:20270317T110000\r\n'), ical);
      assert.equal(result.end?.time, '2027-03-17T11:00:00');
    });

    it('keeps a UTC event in UTC when the side left alone has no clock in the configured zone', async () => {
      const { ical } = await update(
        stored('DTSTART:20270403T140000Z', 'DTEND:20270403T163000Z'),
        { start: '2027-04-04T00:30:00' },
      );
      assert.ok(ical.includes('\r\nDTSTART:20270403T133000Z\r\n'), ical);
      assert.ok(ical.includes('\r\nDTEND:20270403T163000Z\r\n'), ical);
    });

    it('keeps a floating event floating, writing a timeZone time as the configured clock', async () => {
      const floating = stored('DTSTART:20270317T090000', 'DTEND:20270317T100000');
      const plain = await update(floating, { start: '2027-03-17T08:00:00' });
      assert.ok(plain.ical.includes('\r\nDTSTART:20270317T080000\r\n'), plain.ical);
      const named = await update(floating, { start: '2027-03-17T09:00:00', timeZone: 'Pacific/Auckland' });
      assert.ok(named.ical.includes('\r\nDTSTART:20270317T070000\r\n'), named.ical);
    });

    it('refuses a time it cannot convert into a stored zone this server cannot resolve', async () => {
      const vendor = stored('DTSTART;TZID=AUS Eastern Standard Time:20270317T090000', 'DTEND;TZID=AUS Eastern Standard Time:20270317T100000');
      await assert.rejects(
        update(vendor, { start: '2027-03-17T08:00:00' }),
        (err: Error) => err instanceof InvalidInputError
          && err.message.startsWith('The stored start is in time zone "AUS Eastern Standard Time", which this server cannot resolve')
          && err.message.includes('Pass both start and end with no Z or offset and with timeZone'),
      );
      const { ical } = await update(vendor, { start: '2027-03-17T08:00:00', end: '2027-03-17T09:00:00', timeZone: 'Australia/Sydney' });
      assert.ok(ical.includes('\r\nDTSTART;TZID=Australia/Sydney:20270317T080000\r\n'), ical);
    });

    it('writes a clock skipped when daylight saving starts as the clock it resolves to', async () => {
      const { ical } = await update(
        stored('DTSTART;TZID=Australia/Sydney:20271003T010000', 'DTEND;TZID=Australia/Sydney:20271003T050000'),
        { start: '2027-10-03T02:30:00' },
      );
      assert.ok(ical.includes('\r\nDTSTART;TZID=Australia/Sydney:20271003T033000\r\n'), ical);
    });

    it('refuses a time with no clock in the event\'s zone beside a stored zoned side', async () => {
      await assert.rejects(
        update(
          stored('DTSTART;TZID=Australia/Sydney:20270404T010000', 'DTEND;TZID=Australia/Sydney:20270404T050000'),
          { start: '2027-04-03T16:30:00', timeZone: 'UTC' },
        ),
        (err: Error) => err instanceof InvalidInputError && /falls in the second pass/.test(err.message),
      );
    });

    it('reports the time as a read shows it, with the clock written in the event\'s zone', async () => {
      const { result, ical } = await update(AUCKLAND, { start: '2027-03-17T06:00:00' });
      assert.equal(
        describeUpdateCalendarEventResult(result),
        '. Start 2027-03-17T06:00:00 (written in zone "Pacific/Auckland" as 2027-03-17T08:00:00).',
      );
      // What a read of the written record shows.
      const read = presentCalendarEvent(parseCalendarObject({ data: ical, url: '' }, { configuredZone: ZONE }), ZONE);
      assert.equal(read.start, result.start?.time);
      assert.equal(read.native?.start, result.start?.native);
    });

    it('shows a refused order as the caller passed it and as it was read', async () => {
      await assert.rejects(
        update(AUCKLAND, { end: '2027-03-17T06:00:00' }),
        (err: Error) => err.message.includes('the stored start "2027-03-17T07:00:00" (stored as 2027-03-17T09:00:00 in time zone '
          + '"Pacific/Auckland") is not before end "2027-03-17T06:00:00" (read as 2027-03-17T06:00:00 in time zone "Australia/Sydney")') || assert.fail(err.message),
      );
    });

    it('rewrites a stored UTC side into the zone the passed side was written in, not a third one', async () => {
      // 06:00 Sydney (+11) is 08:00 Auckland (+13); 00:00Z on the 15th is 13:00 Auckland.
      const startMoved = await update(stored('DTSTART;TZID=Pacific/Auckland:20270115T090000', 'DTEND:20270115T000000Z'),
        { start: '2027-01-15T06:00:00' });
      assert.ok(startMoved.ical.includes('\r\nDTSTART;TZID=Pacific/Auckland:20270115T080000\r\n'), startMoved.ical);
      assert.ok(startMoved.ical.includes('\r\nDTEND;TZID=Pacific/Auckland:20270115T130000\r\n'), startMoved.ical);
      // The mirror: 20:00Z on the 14th is 09:00 Auckland.
      const endMoved = await update(stored('DTSTART:20270114T200000Z', 'DTEND;TZID=Pacific/Auckland:20270115T100000'),
        { end: '2027-01-15T09:00:00' });
      assert.ok(endMoved.ical.includes('\r\nDTSTART;TZID=Pacific/Auckland:20270115T090000\r\n'), endMoved.ical);
      assert.ok(endMoved.ical.includes('\r\nDTEND;TZID=Pacific/Auckland:20270115T110000\r\n'), endMoved.ical);
    });

    it('refuses a passed UTC side beside a side left alone in a zone this server cannot resolve', async () => {
      await assert.rejects(
        () => update(stored('DTSTART:20270114T200000Z', 'DTEND;TZID=Custom/Nowhere:20270115T100000'), { start: '2027-01-15T06:00:00' }),
        (err: Error) => /The stored end is in time zone "Custom\/Nowhere", which this server cannot resolve.*Pass both start and end with no Z or offset and with timeZone/
          .test(err.message) || assert.fail(err.message),
      );
    });

    it('writes a passed UTC side into the zone the side left alone is stored in', async () => {
      // 07:00 Sydney (+11) is 09:00 Auckland (+13).
      const { ical } = await update(stored('DTSTART:20270114T200000Z', 'DTEND;TZID=Pacific/Auckland:20270115T100000'),
        { start: '2027-01-15T07:00:00' });
      assert.ok(ical.includes('\r\nDTSTART;TZID=Pacific/Auckland:20270115T090000\r\n'), ical);
      assert.ok(ical.includes('\r\nDTEND;TZID=Pacific/Auckland:20270115T100000\r\n'), ical);
    });

    for (const [why, bad] of [
      ['a misplaced quote', 'DTSTART;TZID="Pacific/Auckland:20270610T090000'],
      ['a control character in its TZID', `DTSTART;TZID=Pacific/Auck${String.fromCharCode(1)}land:20270610T090000`],
      ['whitespace beside a parameter name', 'DTSTART;TZID =Pacific/Auckland:20270610T090000'],
    ]) {
      it(`refuses an end alone beside a stored start with ${why}, rather than writing past an order check that stood down`, async () => {
        await assert.rejects(
          () => update(stored(bad, 'DTEND;TZID=Pacific/Auckland:20270610T100000'), { end: '2027-06-10T05:00:00' }),
          (err: Error) => {
            assert.match(err.message, /^The stored start is malformed: .*Pass both start and end with no Z or offset and with timeZone, or both as date-only values\.$/);
            assert.ok(!err.message.includes('no time zone'), err.message);
            return true;
          },
        );
      });
    }

    it('shows a stored side in a refusal on the configured clock, with the clock it is stored at beside it', async () => {
      // 10:00 in Auckland (+13) on 15 January is 08:00 in Sydney (+11).
      await assert.rejects(
        () => update(stored('DTSTART;TZID=Pacific/Auckland:20270115T090000', 'DTEND;TZID=Pacific/Auckland:20270115T100000'),
          { start: '2027-01-15' }),
        (err: Error) => err.message.includes('the stored end "2027-01-15T08:00:00" (stored as 2027-01-15T10:00:00 in time zone '
          + '"Pacific/Auckland") is a date-time in time zone "Pacific/Auckland"') || assert.fail(err.message),
      );
      await assert.rejects(
        () => update(stored('DTSTART:20270115T000000Z', 'DTEND:20270115T010000Z'), { end: '2027-01-16' }),
        (err: Error) => err.message.includes('the stored start "2027-01-15T11:00:00" (stored as 2027-01-15T00:00:00Z) is a UTC date-time')
          || assert.fail(err.message),
      );
    });

    it('never says the configured zone was applied because the caller named none, when they passed timeZone', async () => {
      // One side with timeZone on a UTC event: read in that zone, written in the configured one,
      // then refused beside the stored date-only end.
      const event = stored('DTSTART:20270317T090000Z', 'DTEND;VALUE=DATE:20270318');
      await assert.rejects(
        () => update(event, { start: '2027-03-17T10:00:00', timeZone: 'America/New_York' }),
        (err: Error) => {
          assert.ok(!err.message.includes('named none'), err.message);
          assert.ok(err.message.includes(
            'is written as a date-time in the account\'s configured time zone (Australia/Sydney), where this event is written',
          ), err.message);
          return true;
        },
      );
    });

    it('writes a timeZone time on a floating event as the configured zone\'s clock, not the host\'s', async () => {
      // The host zone is pinned to one that is neither the configured zone nor UTC. 06:00 in
      // Auckland (+13) is 17:00Z on the 9th, 12:00 in New York (-5).
      const hostZone = Intl.DateTimeFormat().resolvedOptions().timeZone;
      const hostTz = process.env.TZ;
      process.env.TZ = 'Asia/Kolkata';
      setDefaultTimezone('America/New_York');
      try {
        const { ical } = await update(stored('DTSTART:20270310T090000', 'DTEND:20270310T100000'),
          { start: '2027-03-10T06:00:00', timeZone: 'Pacific/Auckland' });
        assert.ok(ical.includes('\r\nDTSTART:20270309T120000\r\n'), ical);
      } finally {
        setDefaultTimezone(ZONE);
        process.env.TZ = hostZone;
        if (hostTz === undefined) delete process.env.TZ; else process.env.TZ = hostTz;
      }
    });

    it('writes each passed side in its own stored frame when both are passed without timeZone', async () => {
      // 09:00 Sydney (+11) is 11:00 Auckland (+13).
      const { ical } = await update(stored('DTSTART:20270309T200000Z', 'DTEND;TZID=Pacific/Auckland:20270310T100000'),
        { start: '2027-03-10T08:00:00', end: '2027-03-10T09:00:00' });
      assert.ok(ical.includes('\r\nDTSTART;TZID=Australia/Sydney:20270310T080000\r\n'), ical);
      assert.ok(ical.includes('\r\nDTEND;TZID=Pacific/Auckland:20270310T110000\r\n'), ical);
    });

    it('writes a Z start on a floating event in the configured zone, not the zone of the end left alone', async () => {
      const { ical } = await update(stored('DTSTART:20270310T090000', 'DTEND;TZID=Pacific/Auckland:20270310T130000'),
        { start: '2027-03-09T21:00:00Z' });
      assert.ok(ical.includes('\r\nDTSTART;TZID=Australia/Sydney:20270310T080000\r\n'), ical);
    });

    it('writes an end passed alone into the start\'s zone when the end is stored in UTC', async () => {
      // 09:30 Sydney (+11) is 11:30 Auckland (+13).
      const { ical } = await update(stored('DTSTART;TZID=Pacific/Auckland:20270310T090000', 'DTEND:20270309T210000Z'),
        { end: '2027-03-10T09:30:00' });
      assert.ok(ical.includes('\r\nDTEND;TZID=Pacific/Auckland:20270310T113000\r\n'), ical);
    });

    it('writes a start over a UTC one whose parameters cannot be read, since a UTC value takes no zone from them', async () => {
      const { ical } = await update(stored('DTSTART;X-A =b:20270310T000000Z', 'DTEND:20270310T010000Z'), { start: '2027-03-10T06:00:00' });
      assert.ok(ical.includes('\r\nDTSTART;TZID=Australia/Sydney:20270310T060000\r\n'), ical);
      assert.ok(ical.includes('\r\nDTEND;TZID=Australia/Sydney:20270310T120000\r\n'), ical);
    });

    it('refuses a timed start beside an all-day pair whose lines also carry a TZID', async () => {
      await assert.rejects(
        () => update(stored('DTSTART;TZID=Pacific/Auckland;VALUE=DATE:20270310', 'DTEND;TZID=Pacific/Auckland;VALUE=DATE:20270311'),
          { start: '2027-03-10T06:00:00' }),
        (err: Error) => (err instanceof InvalidInputError && /same date\/time form/.test(err.message)) || assert.fail(err.message),
      );
    });

    it('writes one all-day side beside an all-day side left alone whose parameters cannot be read', async () => {
      const end = await update(stored('DTSTART;VALUE=DATE;X-A =b:20270310', 'DTEND;VALUE=DATE:20270311'), { end: '2027-03-12' });
      assert.ok(end.ical.includes('\r\nDTEND;VALUE=DATE:20270312\r\n'), end.ical);
      const start = await update(stored('DTSTART;VALUE=DATE:20270310', 'DTEND;VALUE=DATE;X-A =b:20270311'), { start: '2027-03-09' });
      assert.ok(start.ical.includes('\r\nDTSTART;VALUE=DATE:20270309\r\n'), start.ical);
    });

    it('writes a second-pass Z start in UTC beside a stored end whose UTC value cannot be read', async () => {
      const { ical } = await update(stored('DTSTART;TZID=Australia/Sydney:20270403T090000', 'DTEND:x20270403T170000Z'),
        { start: '2027-04-03T16:30:00Z' });
      assert.ok(ical.includes('\r\nDTSTART:20270403T163000Z\r\n'), ical);
    });

    it('reports a floating clock the configured zone skips as the clock written', async () => {
      // Sydney skips 02:00-03:00 on 4 October 2026; a floating event keeps 02:30 as given.
      const { ical, result } = await update(stored('DTSTART:20261004T010000', 'DTEND:20261004T050000'), { start: '2026-10-04T02:30:00' });
      assert.ok(ical.includes('\r\nDTSTART:20261004T023000\r\n'), ical);
      assert.equal(result.start?.time, '2026-10-04T02:30:00');
    });

    it('writes an end on an event with neither DTSTART nor DTEND in the configured zone', async () => {
      const { ical } = await update(stored('DURATION:PT1H'), { end: '2027-03-10T10:00:00' });
      assert.ok(ical.includes('\r\nDTEND;TZID=Australia/Sydney:20270310T100000\r\n'), ical);
    });

    it('writes a start on an event with no DTSTART in the configured zone', async () => {
      const { ical } = await update(stored('DTEND;TZID=Pacific/Auckland:20270310T100000'), { start: '2027-03-10T06:00:00' });
      assert.ok(ical.includes('\r\nDTSTART;TZID=Australia/Sydney:20270310T060000\r\n'), ical);
    });

    it('words an order refusal on an ordinary clock with no clause about a skipped clock', async () => {
      await assert.rejects(
        () => update(AUCKLAND, { end: '2027-03-17T06:00:00' }),
        (err: Error) => {
          assert.equal(err.message, 'end must be later than start — the stored start "2027-03-17T07:00:00" '
            + '(stored as 2027-03-17T09:00:00 in time zone "Pacific/Auckland") is not before end "2027-03-17T06:00:00" '
            + '(read as 2027-03-17T06:00:00 in time zone "Australia/Sydney"). Pass an end later than the start.');
          return true;
        },
      );
    });

    it('names the event\'s own zone in a second-pass refusal, not the configured one', async () => {
      // Sydney 01:30 (+11) on 4 April 2027 is 14:30Z on the 3rd: Auckland's second 02:30.
      await assert.rejects(
        () => update(stored('DTSTART;TZID=Pacific/Auckland:20270404T010000', 'DTEND;TZID=Pacific/Auckland:20270404T040000'),
          { start: '2027-04-04T01:30:00' }),
        (err: Error) => {
          assert.equal(err.message, 'start "2027-04-04T01:30:00", read as 2027-04-04T01:30:00 in time zone "Australia/Sydney", '
            + 'falls in the second pass through the hour repeated when daylight saving ends in zone "Pacific/Auckland", '
            + 'so no clock in that zone names it. Pass start and end with no Z or offset and with a timeZone whose clock does '
            + '(e.g. "UTC"), or both with Z or a UTC offset, which are then written in UTC.');
          return true;
        },
      );
    });

    it('names the configured zone in a second-pass refusal on a floating event', async () => {
      // 16:30 UTC on 3 April 2027 is Sydney's second 02:30.
      await assert.rejects(
        () => update(stored('DTSTART:20270310T090000', 'DTEND:20270310T100000'), { start: '2027-04-03T16:30:00', timeZone: 'UTC' }),
        (err: Error) => {
          assert.equal(err.message, 'start "2027-04-03T16:30:00", read as 2027-04-04T02:30:00+10:00 in time zone "Australia/Sydney", '
            + 'falls in the second pass through the hour repeated when daylight saving ends in zone "Australia/Sydney", '
            + 'so no clock in that zone names it. Pass start and end with no Z or offset and with a timeZone whose clock does '
            + '(e.g. "UTC"), or both with Z or a UTC offset, which are then written in UTC.');
          return true;
        },
      );
    });

    it('shows a stored floating clock the configured zone skips as stored, in an order refusal', async () => {
      await assert.rejects(
        () => update(stored('DTSTART:20261004T023000', 'DTEND:20261004T040000'), { end: '2026-10-04T01:00:00' }),
        (err: Error) => {
          assert.equal(err.message, 'end must be later than start — the stored start "2026-10-04T02:30:00" '
            + 'is not before end "2026-10-04T01:00:00". Pass an end later than the start.');
          return true;
        },
      );
    });
  });
});
