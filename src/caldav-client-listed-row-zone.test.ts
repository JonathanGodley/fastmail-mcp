import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { DAVClient } from 'tsdav';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { setDefaultTimezone } from './email-formatter.js';
import { withEtags, type FetchObjectsParams } from './testing/caldav-client-helpers.js';

describe('a listed row takes its zone from the stored record the expansion stripped it from (#257)', () => {
  // Every `expanded` fixture is Z-only with no TZID, as Cyrus's expansion sends it; `stored` is
  // the record the follow-up multiget returns.
  const CAL = '/cal/personal/';
  before(() => setDefaultTimezone('Australia/Sydney'));
  after(() => setDefaultTimezone(undefined));

  const vcal = (...blocks: string[][]) =>
    ['BEGIN:VCALENDAR', ...blocks.flatMap(b => ['BEGIN:VEVENT', ...b, 'SUMMARY:Planning', 'END:VEVENT']), 'END:VCALENDAR'].join('\r\n');

  // A resource with no `name` has no url. `answer` replaces the multiget's reply, as href and data.
  function listing(
    resources: Array<{ name?: string; expanded: string; stored?: string }>,
    answer?: (hrefs: string[]) => Array<[string, string]>,
  ) {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const stored = Object.fromEntries(resources.map(r => [CAL + r.name, r.stored]));
    const calendarMultiGet = mock.fn(async (p: Parameters<DAVClient['calendarMultiGet']>[0]) => {
      const hrefs = p.objectUrls ?? [];
      return (answer ? answer(hrefs) : hrefs.map(href => [href, stored[href]] as const)).map(([href, data]) => ({
        href, status: 200, ok: true, props: { getetag: '"e1"', calendarData: { _cdata: data } },
      }));
    });
    (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: CAL }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) =>
        withEtags(resources.map(r => ({ url: r.name === undefined ? undefined as unknown as string : CAL + r.name, data: r.expanded })))),
      calendarMultiGet,
    });
    const asked = () => calendarMultiGet.mock.calls.flatMap(c => c.arguments[0].objectUrls ?? []);
    return { client, calendarMultiGet, asked };
  }

  it('shows a one-off stored in another zone with its own clock as `native`', async () => {
    const { client } = listing([{
      name: 'akl.ics',
      expanded: vcal(['UID:akl', 'DTSTART:20270309T200000Z', 'DTEND:20270309T210000Z']),
      stored: vcal(['UID:akl', 'DTSTART;TZID=Pacific/Auckland:20270310T090000', 'DTEND;TZID=Pacific/Auckland:20270310T100000']),
    }]);
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-10');
    assert.equal(events.length, 1);
    assert.equal(events[0].start, '2027-03-10T07:00:00');
    assert.equal(events[0].end, '2027-03-10T08:00:00');
    assert.deepEqual(events[0].native, { timeZone: 'Pacific/Auckland', start: '2027-03-10T09:00:00', end: '2027-03-10T10:00:00' });
  });

  it('names the end\'s own zone for a flight, with the end on that zone\'s clock', async () => {
    // Departs Auckland 09:00 (20:00Z the day before), lands Tokyo 13:00 (04:00Z).
    const { client } = listing([{
      name: 'flight.ics',
      expanded: vcal(['UID:flight', 'DTSTART:20270309T200000Z', 'DTEND:20270310T040000Z']),
      stored: vcal(['UID:flight', 'DTSTART;TZID=Pacific/Auckland:20270310T090000', 'DTEND;TZID=Asia/Tokyo:20270310T130000']),
    }]);
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-10');
    assert.deepEqual(events[0].native, {
      timeZone: 'Pacific/Auckland', start: '2027-03-10T09:00:00', end: '2027-03-10T13:00:00', endTimeZone: 'Asia/Tokyo',
    });
    assert.equal(events[0].end, '2027-03-10T15:00:00');
  });

  it('puts the end of a zoned start beside a floating DTEND on the start\'s zone, with no `endFloating`', async () => {
    const { client } = listing([{
      name: 'mixed.ics',
      expanded: vcal(['UID:mixed', 'DTSTART:20270309T200000Z', 'DTEND:20270309T210000Z']),
      stored: vcal(['UID:mixed', 'DTSTART;TZID=Pacific/Auckland:20270310T090000', 'DTEND:20270310T100000']),
    }]);
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-10');
    assert.equal(events[0].end, '2027-03-10T08:00:00');
    assert.equal('endFloating' in events[0], false);
    assert.deepEqual(events[0].native, { timeZone: 'Pacific/Auckland', start: '2027-03-10T09:00:00', end: '2027-03-10T10:00:00' });
  });

  it('shows a floating one-off at the clock it was written with, marked floating', async () => {
    const { client } = listing([{
      name: 'float.ics',
      expanded: vcal(['UID:float', 'DTSTART:20270310T090000Z', 'DTEND:20270310T100000Z']),
      stored: vcal(['UID:float', 'DTSTART:20270310T090000', 'DTEND:20270310T100000']),
    }]);
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-10');
    assert.equal(events[0].start, '2027-03-10T09:00:00');
    assert.equal(events[0].end, '2027-03-10T10:00:00');
    assert.equal(events[0].floating, true);
    assert.equal('native' in events[0], false);
  });

  it('judges a floating event on its own clock in the configured zone, not as a UTC instant', async () => {
    // 23:30 floating on the 10th. Read as 23:30Z it is 10:30 on the 11th in Sydney, outside the
    // window; on its clock it is inside.
    const { client } = listing([{
      name: 'late.ics',
      expanded: vcal(['UID:late', 'DTSTART:20270310T233000Z', 'DTEND:20270310T234500Z']),
      stored: vcal(['UID:late', 'DTSTART:20270310T233000', 'DTEND:20270310T234500']),
    }]);
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-10');
    assert.equal(events.length, 1);
    assert.equal(events[0].start, '2027-03-10T23:30:00');
  });

  it('takes each occurrence\'s frame from the override that names it, else the master', async () => {
    const { client } = listing([{
      name: 'series.ics',
      expanded: vcal(
        ['UID:series', 'DTSTART:20270302T200000Z', 'DTEND:20270302T210000Z'],
        ['UID:series', 'RECURRENCE-ID:20270309T200000Z', 'DTSTART:20270310T030000Z', 'DTEND:20270310T040000Z'],
      ),
      stored: vcal(
        ['UID:series', 'DTSTART;TZID=Pacific/Auckland:20270303T090000', 'DTEND;TZID=Pacific/Auckland:20270303T100000', 'RRULE:FREQ=WEEKLY'],
        ['UID:series', 'RECURRENCE-ID;TZID=Pacific/Auckland:20270310T090000',
          'DTSTART;TZID=Asia/Tokyo:20270310T120000', 'DTEND;TZID=Asia/Tokyo:20270310T130000'],
      ),
    }]);
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-03', '2027-03-10');
    assert.equal(events.length, 2);
    assert.deepEqual(events[0].native, { timeZone: 'Pacific/Auckland', start: '2027-03-03T09:00:00', end: '2027-03-03T10:00:00' });
    assert.equal(events[1].start, '2027-03-10T14:00:00');
    assert.deepEqual(events[1].native, { timeZone: 'Asia/Tokyo', start: '2027-03-10T12:00:00', end: '2027-03-10T13:00:00' });
  });

  it('matches the override of a floating series by its floating clock', async () => {
    const { client } = listing([{
      name: 'float-series.ics',
      expanded: vcal(
        ['UID:fs', 'DTSTART:20270303T090000Z', 'DTEND:20270303T100000Z'],
        ['UID:fs', 'RECURRENCE-ID:20270310T090000Z', 'DTSTART:20270309T220000Z', 'DTEND:20270309T230000Z'],
      ),
      stored: vcal(
        ['UID:fs', 'DTSTART:20270303T090000', 'DTEND:20270303T100000', 'RRULE:FREQ=WEEKLY'],
        ['UID:fs', 'RECURRENCE-ID:20270310T090000', 'DTSTART;TZID=Pacific/Auckland:20270310T110000',
          'DTEND;TZID=Pacific/Auckland:20270310T120000'],
      ),
    }]);
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-03', '2027-03-10');
    assert.equal(events[0].start, '2027-03-03T09:00:00');
    assert.equal(events[0].floating, true);
    assert.equal(events[1].start, '2027-03-10T09:00:00');
    assert.equal('floating' in events[1], false);
    assert.deepEqual(events[1].native, { timeZone: 'Pacific/Auckland', start: '2027-03-10T11:00:00', end: '2027-03-10T12:00:00' });
  });

  it('keeps a zoned end of an override with a floating start as the instant the server sent', async () => {
    // The expansion keeps an override's zoned DTEND as a true instant: Sydney 10:00 on the 11th
    // is 23:00Z on the 10th. Only the floating start is a clock relabelled as Z.
    const { client } = listing([{
      name: 'float-end.ics',
      expanded: vcal(
        ['UID:fe', 'DTSTART:20270304T090000Z', 'DTEND:20270304T093000Z'],
        ['UID:fe', 'RECURRENCE-ID:20270311T090000Z', 'DTSTART:20270311T090000Z', 'DTEND:20270310T230000Z'],
      ),
      stored: vcal(
        ['UID:fe', 'DTSTART:20270304T090000', 'DTEND:20270304T093000', 'RRULE:FREQ=WEEKLY'],
        ['UID:fe', 'RECURRENCE-ID:20270311T090000', 'DTSTART:20270311T090000',
          'DTEND;TZID=Australia/Sydney:20270311T100000'],
      ),
    }]);
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-04', '2027-03-11');
    assert.equal(events.length, 2);
    assert.equal(events[1].start, '2027-03-11T09:00:00');
    assert.equal(events[1].floating, true);
    assert.equal(events[1].end, '2027-03-11T10:00:00');
  });

  it('keeps a UTC end of an override with a floating start as the instant the server sent', async () => {
    const { client } = listing([{
      name: 'float-utc-end.ics',
      expanded: vcal(
        ['UID:fu', 'DTSTART:20270304T090000Z', 'DTEND:20270304T093000Z'],
        ['UID:fu', 'RECURRENCE-ID:20270311T090000Z', 'DTSTART:20270311T090000Z', 'DTEND:20270310T230000Z'],
      ),
      stored: vcal(
        ['UID:fu', 'DTSTART:20270304T090000', 'DTEND:20270304T093000', 'RRULE:FREQ=WEEKLY'],
        ['UID:fu', 'RECURRENCE-ID:20270311T090000', 'DTSTART:20270311T090000', 'DTEND:20270310T230000Z'],
      ),
    }]);
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-04', '2027-03-11');
    assert.equal(events[1].start, '2027-03-11T09:00:00');
    assert.equal(events[1].end, '2027-03-11T10:00:00');
  });

  it('gives an occurrence an RDATE produced the frame of that RDATE value', async () => {
    const { client } = listing([{
      name: 'rdate.ics',
      expanded: vcal(
        ['UID:rd', 'DTSTART:20270302T220000Z'],
        ['UID:rd', 'RECURRENCE-ID:20270309T200000Z', 'DTSTART:20270309T200000Z'],
      ),
      stored: vcal(['UID:rd', 'DTSTART;TZID=Australia/Sydney:20270303T090000', 'RDATE;TZID=Pacific/Auckland:20270310T090000']),
    }]);
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-03', '2027-03-10');
    assert.equal(events[0].start, '2027-03-03T09:00:00');
    assert.equal('native' in events[0], false);
    assert.equal(events[1].start, '2027-03-10T07:00:00');
    assert.deepEqual(events[1].native, { timeZone: 'Pacific/Auckland', start: '2027-03-10T09:00:00' });
  });

  it('names a stored zone this server cannot resolve without a clock, the time being the server\'s instant', async () => {
    const { client } = listing([{
      name: 'vendor.ics',
      expanded: vcal(['UID:vendor', 'DTSTART:20270309T230000Z', 'DTEND:20270310T000000Z']),
      stored: vcal(['UID:vendor', 'DTSTART;TZID=Example Standard Time:20270310T090000',
        'DTEND;TZID=Example Standard Time:20270310T100000']),
    }]);
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-10');
    assert.equal(events[0].start, '2027-03-10T10:00:00');
    assert.equal(events[0].end, '2027-03-10T11:00:00');
    assert.deepEqual(events[0].native, { timeZone: 'Example Standard Time' });
    assert.equal('unresolvedTimeZone' in events[0], false);
  });

  it('marks every row of a series whose stored record is malformed, even where the block count proves it', async () => {
    const { client } = listing([{
      name: 'broken.ics',
      expanded: vcal(
        ['UID:broken', 'DTSTART:20270302T220000Z'],
        ['UID:broken', 'RECURRENCE-ID:20270309T220000Z', 'DTSTART:20270309T220000Z'],
      ),
      stored: ['BEGIN:VCALENDAR', 'BEGIN:VEVENT', 'UID:broken', 'DTSTART;TZID=Australia/Sydney:20270303T090000',
        'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'BEGIN:VALARM', 'END:VEVENT', 'END:VCALENDAR'].join('\r\n'),
    }]);
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-03', '2027-03-10');
    assert.equal(events.length, 2);
    assert.ok(events.every(e => e.malformedStructure === true));
  });

  it('names an unresolvable end zone beside a zoned start', async () => {
    const { client } = listing([{
      name: 'nowhere.ics',
      expanded: vcal(['UID:nw', 'DTSTART:20270309T200000Z', 'DTEND:20270309T230000Z']),
      stored: vcal(['UID:nw', 'DTSTART;TZID=Pacific/Auckland:20270310T090000', 'DTEND;TZID=Example/Nowhere:20270310T100000']),
    }]);
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-10');
    assert.equal(events[0].end, '2027-03-10T10:00:00');
    assert.deepEqual(events[0].native, { timeZone: 'Pacific/Auckland', start: '2027-03-10T09:00:00', endTimeZone: 'Example/Nowhere' });
  });

  describe('the follow-up read of the stored records', () => {
    const floatOne = vcal(['UID:fl', 'DTSTART:20270310T090000']);
    const aklOne = vcal(['UID:ak', 'DTSTART;TZID=Pacific/Auckland:20270310T090000']);
    const both = [
      { name: 'fl.ics', expanded: vcal(['UID:fl', 'DTSTART:20270310T090000Z']), stored: floatOne },
      { name: 'ak.ics', expanded: vcal(['UID:ak', 'DTSTART:20270309T200000Z']), stored: aklOne },
    ];

    it('fails as unanswered when the server answers for a resource it was not asked about instead', async () => {
      const { client } = listing(both, () => [[CAL + 'fl.ics', floatOne], [CAL + 'other.ics', aklOne]]);
      await assert.rejects(client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-10'),
        /did not answer for 1 of the 2 resources it asked about/);
    });

    it('takes the first of two answers for one resource', async () => {
      const { client } = listing(both, () => [[CAL + 'fl.ics', floatOne], [CAL + 'fl.ics', aklOne], [CAL + 'ak.ics', aklOne]]);
      const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-10');
      const fl = events.find(e => e.id === 'fl')!;
      assert.equal(fl.start, '2027-03-10T09:00:00');
      assert.equal(fl.floating, true);
    });

    it('asks about every resource but one with no url, which keeps what the expansion said', async () => {
      const dateSeries = vcal(['UID:ds', 'DTSTART;VALUE=DATE:20270310', 'DTEND;VALUE=DATE:20270311', 'RECURRENCE-ID;VALUE=DATE:20270310'],
        ['UID:ds', 'DTSTART;VALUE=DATE:20270311', 'DTEND;VALUE=DATE:20270312', 'RECURRENCE-ID;VALUE=DATE:20270311']);
      const { client, asked } = listing([
        { name: 'date-series.ics', expanded: dateSeries, stored: vcal(['UID:ds', 'DTSTART;VALUE=DATE:20270310', 'RRULE:FREQ=DAILY;COUNT=2']) },
        { name: 'date-one.ics', expanded: vcal(['UID:d1', 'DTSTART;VALUE=DATE:20270312']), stored: vcal(['UID:d1', 'DTSTART;VALUE=DATE:20270312']) },
        {
          name: 'mixed.ics',
          expanded: vcal(['UID:mx', 'RECURRENCE-ID;VALUE=DATE:20270310', 'DTSTART;VALUE=DATE:20270310'],
            ['UID:mx', 'RECURRENCE-ID;VALUE=DATE:20270311', 'DTSTART:20270311T090000Z', 'DTEND:20270311T100000Z']),
          stored: vcal(['UID:mx', 'DTSTART;VALUE=DATE:20270310', 'RRULE:FREQ=DAILY;COUNT=2'],
            ['UID:mx', 'RECURRENCE-ID;VALUE=DATE:20270311', 'DTSTART:20270311T090000', 'DTEND:20270311T100000']),
        },
        { expanded: vcal(['UID:nourl', 'DTSTART:20270309T200000Z', 'DTEND:20270309T210000Z']) },
        {
          name: 'timed-series.ics',
          expanded: vcal(['UID:ts', 'RECURRENCE-ID:20270309T200000Z', 'DTSTART:20270309T200000Z'],
            ['UID:ts', 'RECURRENCE-ID:20270310T200000Z', 'DTSTART:20270310T200000Z']),
          stored: vcal(['UID:ts', 'DTSTART;TZID=Pacific/Auckland:20270310T090000', 'RRULE:FREQ=DAILY;COUNT=2']),
        },
      ]);
      const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-12');
      assert.deepEqual(asked().sort(), [CAL + 'date-one.ics', CAL + 'date-series.ics', CAL + 'mixed.ics', CAL + 'timed-series.ics']);
      assert.equal(events.filter(e => e.id === 'ds').length, 2);
      assert.equal(events.find(e => e.id === 'nourl')?.start, '2027-03-10T07:00:00');
      const mixedTimed = events.find(e => e.id === 'mx' && e.start?.includes('T'))!;
      assert.equal(mixedTimed.start, '2027-03-11T09:00:00');
      assert.equal(mixedTimed.floating, true);
    });
  });
});
