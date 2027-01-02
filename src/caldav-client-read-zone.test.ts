import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { parseCalendarObject } from './caldav-event-parse.js';
import type { CalendarEvent, ParsedCalendarEvent } from './caldav-types.js';
import { DAVClient } from 'tsdav';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { setDefaultTimezone } from './email-formatter.js';
import { toolJson } from './coerce.js';
import { withEtags, type FetchObjectsParams } from './testing/caldav-client-helpers.js';

describe('calendar reads show every time on the configured zone\'s clock, the event\'s own zone beside it (#257)', () => {
  const CAL = '/cal/personal/';
  before(() => setDefaultTimezone('Australia/Sydney'));
  after(() => setDefaultTimezone(undefined));

  const vcal = (...lines: string[]) => ['BEGIN:VCALENDAR', ...lines, 'END:VCALENDAR'].join('\r\n');
  const vevent = (uid: string, ...lines: string[]) =>
    vcal('BEGIN:VEVENT', `UID:${uid}`, ...lines, 'SUMMARY:Planning', 'END:VEVENT');

  function readClient(objects: Array<{ data: string; url: string }>) {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const stored = Object.fromEntries(objects.map(o => [o.url, o.data]));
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

  async function getOne(uid: string, ...lines: string[]): Promise<CalendarEvent> {
    const { event } = await readClient([{ url: `${CAL}${uid}.ics`, data: vevent(uid, ...lines) }]).getCalendarEventById(uid);
    return event;
  }

  it('passes a stored value that names no real clock through as stored, rather than rolling it forward (#257)', async () => {
    const zoned = await getOne('feb30-1',
      'DTSTART;TZID=Pacific/Auckland:20270230T090000', 'DTEND;TZID=Pacific/Auckland:20270310T100000');
    assert.equal(zoned.start, '2027-02-30T09:00:00');
    const listed = await getOne('feb30-2',
      'DTSTART:20270301T090000Z', 'RDATE:20270230T090000Z,20270310T240000Z', 'DTEND:20270301T100000Z');
    assert.equal(listed.recurrenceDates, '2027-02-30T09:00:00Z,2027-03-10T24:00:00Z');
  });

  it('shows an event stored in another zone on the configured clock, with its own clock as `native`', async () => {
    // 09:00 in Auckland (+13) on 10 March 2027 is 07:00 in Sydney (+11).
    const event = await getOne('akl-1',
      'DTSTART;TZID=Pacific/Auckland:20270310T090000', 'DTEND;TZID=Pacific/Auckland:20270310T100000');
    assert.equal(event.start, '2027-03-10T07:00:00');
    assert.equal(event.end, '2027-03-10T08:00:00');
    assert.deepEqual(event.native, { timeZone: 'Pacific/Auckland', start: '2027-03-10T09:00:00', end: '2027-03-10T10:00:00' });
    assert.equal('timeZone' in event, false);
    assert.equal('endTimeZone' in event, false);
  });

  it('names the end\'s zone in `native` only when it differs from the start\'s', async () => {
    // Departs Auckland 09:00 (20:00Z the day before), lands Tokyo (+9) 13:00 (04:00Z).
    const event = await getOne('flight-1',
      'DTSTART;TZID=Pacific/Auckland:20270310T090000', 'DTEND;TZID=Asia/Tokyo:20270310T130000');
    assert.equal(event.start, '2027-03-10T07:00:00');
    assert.equal(event.end, '2027-03-10T15:00:00');
    assert.deepEqual(event.native, {
      timeZone: 'Pacific/Auckland', start: '2027-03-10T09:00:00', end: '2027-03-10T13:00:00', endTimeZone: 'Asia/Tokyo',
    });
  });

  it('carries only the side stored in another zone, naming that side\'s zone', async () => {
    const event = await getOne('half-1',
      'DTSTART;TZID=Australia/Sydney:20270310T060000', 'DTEND;TZID=Pacific/Auckland:20270310T100000');
    assert.equal(event.start, '2027-03-10T06:00:00');
    assert.equal(event.end, '2027-03-10T08:00:00');
    assert.deepEqual(event.native, { timeZone: 'Pacific/Auckland', end: '2027-03-10T10:00:00' });
  });

  it('adds nothing to an event stored in the configured zone', async () => {
    const event = await getOne('syd-1',
      'DTSTART;TZID=Australia/Sydney:20270310T090000', 'DTEND;TZID=Australia/Sydney:20270310T100000');
    assert.equal(event.start, '2027-03-10T09:00:00');
    assert.equal(event.end, '2027-03-10T10:00:00');
    for (const key of ['native', 'floating', 'endFloating', 'unresolvedTimeZone', 'unresolvedEndTimeZone', 'timeZone', 'endTimeZone']) {
      assert.equal(key in event, false, key);
    }
  });

  it('gives a time in the second pass of the repeated hour its offset, and only that time', async () => {
    // 02:30 happens twice in Sydney on 2027-04-04: 15:30Z (+11) then 16:30Z (+10).
    const event = await getOne('night-1', 'DTSTART:20270403T163000Z', 'DTEND:20270403T173000Z');
    assert.equal(event.start, '2027-04-04T02:30:00+10:00');
    assert.equal(event.end, '2027-04-04T03:30:00');
  });

  it('puts a DURATION end in the second pass of the event\'s own repeated hour on that zone\'s clock', async () => {
    // Auckland repeats 02:00-03:00 on 2027-04-04; 01:30 (+13) plus 90 minutes is the second
    // 02:00 (+12), 14:00Z, which is 01:00 in Sydney (+11).
    const event = await getOne('dur-akl', 'DTSTART;TZID=Pacific/Auckland:20270404T013000', 'DURATION:PT1H30M');
    assert.equal(event.start, '2027-04-03T23:30:00');
    assert.equal(event.end, '2027-04-04T01:00:00');
    assert.deepEqual(event.native, { timeZone: 'Pacific/Auckland', start: '2027-04-04T01:30:00', end: '2027-04-04T02:00:00+12:00' });
  });

  it('returns none of the keys a parsed row carries only for the filter and the sort, on a get row or a listed row', async () => {
    // Every key a parsed row has and a returned one does not, by type: a new one does not compile
    // until it is listed here.
    const INTERNAL: Record<Exclude<keyof ParsedCalendarEvent, keyof CalendarEvent>, true> = {
      timeZone: true, endTimeZone: true, startOnZone: true, endOnZone: true, recurrenceIdZone: true, recurrenceDateLines: true,
    };
    const absent = (row: object, where: string) => {
      for (const key of Object.keys(INTERNAL)) assert.equal(key in row, false, `${key} on ${where}: ${JSON.stringify(row)}`);
    };
    const fixtures = {
      // A DURATION end in the second pass, and a zoned RDATE.
      'keys-1': ['DTSTART;TZID=Pacific/Auckland:20270404T013000', 'DURATION:PT1H30M', 'RDATE;TZID=Pacific/Auckland:20270410T013000'],
      // An override alone: a zoned RECURRENCE-ID, and an end in another zone.
      'keys-2': ['RECURRENCE-ID;TZID=Pacific/Auckland:20270310T090000', 'DTSTART;TZID=Pacific/Auckland:20270310T090000',
        'DTEND;TZID=Asia/Tokyo:20270310T130000'],
    };
    const parsedKeys = new Set<string>();
    for (const [uid, lines] of Object.entries(fixtures)) {
      const parsed = parseCalendarObject({ data: vevent(uid, ...lines), url: '' }, { configuredZone: 'Australia/Sydney' });
      for (const key of Object.keys(parsed)) parsedKeys.add(key);
      absent(await getOne(uid, ...lines), `the get row ${uid}`);
    }
    // The floor: the get fixtures do carry these, so their absence above means something.
    for (const key of ['timeZone', 'endTimeZone', 'endOnZone', 'recurrenceIdZone', 'recurrenceDateLines']) {
      assert.ok(parsedKeys.has(key), `no get fixture carries ${key}`);
    }

    // A listed flight: the stored record gives the expanded row both zones and both on-zone marks.
    const url = `${CAL}keys-3.ics`;
    const client = readClient([{
      url, data: vcal('BEGIN:VEVENT', 'UID:keys-3', 'DTSTART:20270309T200000Z', 'DTEND:20270310T040000Z', 'SUMMARY:F', 'END:VEVENT'),
    }]);
    (client as any).client.calendarMultiGet = mock.fn(async (p: Parameters<DAVClient['calendarMultiGet']>[0]) =>
      (p.objectUrls ?? []).map(href => ({
        href, status: 200, ok: true, props: { getetag: '"e1"', calendarData: { _cdata: vevent('keys-3',
          'DTSTART;TZID=Pacific/Auckland:20270310T090000', 'DTEND;TZID=Asia/Tokyo:20270310T130000') } },
      })));
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-10');
    assert.equal(events[0].native?.endTimeZone, 'Asia/Tokyo', JSON.stringify(events[0]));
    absent(events[0], 'the listed row');
  });

  it('gives a second-pass time west of UTC its negative, half-hour offset', async () => {
    // St John's repeats 01:00-02:00 on 2027-11-07: 01:30 is 04:00Z (-02:30) then 05:00Z (-03:30).
    setDefaultTimezone('America/St_Johns');
    try {
      const event = await getOne('stj-1', 'DTSTART:20271107T050000Z', 'DTEND:20271107T060000Z');
      assert.equal(event.start, '2027-11-07T01:30:00-03:30');
      assert.equal(event.end, '2027-11-07T02:30:00');
    } finally {
      setDefaultTimezone('Australia/Sydney');
    }
  });

  it('shows a configured-zone clock the spring-forward gap skips as the instant it resolves to', async () => {
    // Sydney skips 02:00-03:00 on 2027-10-03; a stored 02:30 resolves forward by the gap.
    const event = await getOne('gap-1',
      'DTSTART;TZID=Australia/Sydney:20271003T023000', 'DTEND;TZID=Australia/Sydney:20271003T040000');
    assert.equal(event.start, '2027-10-03T03:30:00');
    assert.equal(event.end, '2027-10-03T04:00:00');
  });

  it('shows the first pass through the repeated hour as a plain clock', async () => {
    const event = await getOne('night-2', 'DTSTART:20270403T153000Z', 'DTEND:20270403T163000Z');
    assert.equal(event.start, '2027-04-04T02:30:00');
    assert.equal(event.end, '2027-04-04T02:30:00+10:00');
  });

  it('marks a floating start and leaves its clock as written', async () => {
    const event = await getOne('float-1', 'DTSTART:20270310T090000', 'DTEND:20270310T100000');
    assert.equal(event.start, '2027-03-10T09:00:00');
    assert.equal(event.end, '2027-03-10T10:00:00');
    assert.equal(event.floating, true);
    assert.equal('endFloating' in event, false);
    assert.equal('timeZone' in event, false);
  });

  it('marks a floating end beside a zoned start as `endFloating`', async () => {
    const event = await getOne('float-2', 'DTSTART;TZID=Pacific/Auckland:20270310T090000', 'DTEND:20270310T100000');
    assert.equal(event.start, '2027-03-10T07:00:00');
    assert.equal(event.end, '2027-03-10T10:00:00');
    assert.equal(event.endFloating, true);
    assert.equal('floating' in event, false);
    assert.deepEqual(event.native, { timeZone: 'Pacific/Auckland', start: '2027-03-10T09:00:00' });
  });

  it('shows a UTC end on the configured clock beside a start in another zone or floating', async () => {
    const zoned = await getOne('mixed-1', 'DTSTART;TZID=Pacific/Auckland:20270310T090000', 'DTEND:20270309T223000Z');
    assert.equal(zoned.end, '2027-03-10T09:30:00');
    const floating = await getOne('mixed-2', 'DTSTART:20270310T090000', 'DTEND:20270309T233000Z');
    assert.equal(floating.end, '2027-03-10T10:30:00');
  });

  it('leaves a time in a zone this server cannot resolve on that zone\'s clock and names the zone', async () => {
    const event = await getOne('vendor-1',
      'DTSTART;TZID=Example Standard Time:20270310T090000', 'DTEND;TZID=Example Standard Time:20270310T100000');
    assert.equal(event.start, '2027-03-10T09:00:00');
    assert.equal(event.end, '2027-03-10T10:00:00');
    assert.equal(event.unresolvedTimeZone, 'Example Standard Time');
    assert.equal('unresolvedEndTimeZone' in event, false);
    assert.equal('native' in event, false);
  });

  it('names both unresolvable zones when start and end are stored in different ones', async () => {
    const event = await getOne('vendor-3',
      'DTSTART;TZID=Example Standard Time:20270310T090000', 'DTEND;TZID=Example Daylight Time:20270310T100000');
    assert.equal(event.unresolvedTimeZone, 'Example Standard Time');
    assert.equal(event.unresolvedEndTimeZone, 'Example Daylight Time');
  });

  it('names an end\'s unresolvable zone separately when the start\'s zone resolves', async () => {
    const event = await getOne('vendor-2',
      'DTSTART;TZID=Pacific/Auckland:20270310T090000', 'DTEND;TZID=Example Standard Time:20270310T100000');
    assert.equal(event.start, '2027-03-10T07:00:00');
    assert.equal(event.end, '2027-03-10T10:00:00');
    assert.equal(event.unresolvedEndTimeZone, 'Example Standard Time');
    assert.equal('unresolvedTimeZone' in event, false);
    assert.deepEqual(event.native, { timeZone: 'Pacific/Auckland', start: '2027-03-10T09:00:00' });
  });

  it('serialises no zone field but the ones it shows', async () => {
    const event = await getOne('float-3', 'DTSTART:20270310T090000', 'DTEND:20270310T100000');
    const body = JSON.parse(toolJson(event));
    assert.equal(body.floating, true);
    assert.equal('timeZone' in body, false);
  });

  it('shows a zoned end beside a UTC series start on the configured clock, with its own clock as `native`', async () => {
    // 09:00 in Auckland (+12) on 4 April 2027 is 21:00Z on the 3rd, 07:00 in Sydney (+10).
    const event = await getOne('utc-master-1',
      'DTSTART:20270403T163000Z', 'DTEND;TZID=Pacific/Auckland:20270404T090000', 'RRULE:FREQ=DAILY');
    assert.equal(event.start, '2027-04-03T16:30:00Z');
    assert.equal(event.end, '2027-04-04T07:00:00');
    assert.deepEqual(event.native, { timeZone: 'Pacific/Auckland', end: '2027-04-04T09:00:00' });
  });

  it('names an unresolvable end zone beside a start in any other frame, or none', async () => {
    for (const start of ['DTSTART;TZID=Australia/Sydney:20270310T090000', 'DTSTART:20270309T220000Z', 'DTSTART:20270310T090000', undefined]) {
      const lines = [start, 'DTEND;TZID=Example/Nowhere:20270310T100000', 'RRULE:FREQ=DAILY'].filter((l): l is string => l !== undefined);
      const event = await getOne('vendor-end', ...lines);
      assert.equal(event.unresolvedEndTimeZone, 'Example/Nowhere', String(start));
      assert.equal(event.end, '2027-03-10T10:00:00', String(start));
    }
  });

  it('shows the zoned end of a block with no start on the configured clock, with its own clock as `native`', async () => {
    const event = await getOne('end-only', 'DTEND;TZID=Pacific/Auckland:20270310T090000', 'RRULE:FREQ=DAILY');
    assert.equal(event.end, '2027-03-10T07:00:00');
    assert.deepEqual(event.native, { timeZone: 'Pacific/Auckland', end: '2027-03-10T09:00:00' });
  });

  it('gives a zoned side that names no real clock no `native`', async () => {
    const start = await getOne('feb30-3', 'DTSTART;TZID=Pacific/Auckland:20270230T090000');
    assert.equal(start.start, '2027-02-30T09:00:00');
    assert.equal('native' in start, false, JSON.stringify(start));
    const end = await getOne('feb30-4', 'DTSTART;TZID=Australia/Sydney:20270227T090000', 'DTEND;TZID=Pacific/Auckland:20270230T090000');
    assert.equal(end.end, '2027-02-30T09:00:00');
    assert.equal('native' in end, false, JSON.stringify(end));
  });

  it('puts the zone fields straight after the end they qualify', async () => {
    const zoned = await getOne('order-1', 'DTSTART;TZID=Pacific/Auckland:20270310T090000', 'DTEND;TZID=Pacific/Auckland:20270310T100000');
    const keys = Object.keys(zoned);
    assert.equal(keys.indexOf('native'), keys.indexOf('end') + 1, keys.join());
    const floating = await getOne('order-2', 'DTSTART:20270310T090000', 'DTEND:20270310T100000');
    const floatingKeys = Object.keys(floating);
    assert.equal(floatingKeys.indexOf('floating'), floatingKeys.indexOf('end') + 1, floatingKeys.join());
  });

  it('shows a second-pass time with a zero offset as +00:00', async () => {
    // London repeats 01:00-02:00 on 31 October 2027: 01:30Z is the second 01:30, at +00:00.
    setDefaultTimezone('Europe/London');
    try {
      assert.equal((await getOne('ldn-1', 'DTSTART:20271031T013000Z')).start, '2027-10-31T01:30:00+00:00');
    } finally {
      setDefaultTimezone('Australia/Sydney');
    }
  });

  it('gives a second-pass time in UTC when its offset is not a whole minute', async () => {
    // Algiers moved from local mean time (+00:12:12) to Paris Mean Time (+00:09:21) at 23:47:48Z on
    // 15 March 1891, repeating 2 min 51 s; 23:48:48Z is in the second pass, off a whole minute.
    setDefaultTimezone('Africa/Algiers');
    try {
      assert.equal((await getOne('alg-1', 'DTSTART:18910315T234848Z')).start, '1891-03-15T23:48:48Z');
    } finally {
      setDefaultTimezone('Australia/Sydney');
    }
  });

  it('reads a stored ISO value with an offset as the instant it names', async () => {
    // 09:00 at +05:00 is 04:00Z, 15:00 in Sydney (+11).
    assert.equal((await getOne('iso-1', 'DTSTART:2027-03-10T09:00:00+05:00')).start, '2027-03-10T15:00:00');
  });

  it('shows a stored ISO value on a day its month lacks, or at hour 24, as stored, whatever follows its clock', async () => {
    for (const value of ['2027-02-30T09:00:00+05:00', '2027-02-30T09:00:00.000+05:00', '2027-02-30T09:00:00.000Z',
      '2027-02-30T09:00', '2027-03-10T24:00:00+05:00', '2027-03-10T24:00', '2027-03-10T09:00:60', '2027-03-10T09:00:60Z']) {
      assert.equal((await getOne('iso-2', `DTSTART:${value}`)).start, value);
    }
    // A zoned value is the one read through a clock that would roll second 60 into the next minute.
    assert.equal((await getOne('iso-3', 'DTSTART;TZID=Pacific/Auckland:20270310T090060')).start, '2027-03-10T09:00:60');
  });
});
