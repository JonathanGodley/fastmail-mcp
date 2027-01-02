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

  describe('matching an expanded occurrence to the stored block it came from', () => {
    it('matches an all-day RECURRENCE-ID only to an all-day one, never to UTC midnight', async () => {
      const { client } = listing([{
        name: 'date-rid.ics',
        expanded: vcal(['UID:dr', 'RECURRENCE-ID:20270310T000000Z', 'DTSTART:20270310T000000Z'],
          ['UID:dr', 'RECURRENCE-ID:20270311T000000Z', 'DTSTART:20270311T000000Z']),
        stored: vcal(['UID:dr', 'DTSTART:20270310T000000Z', 'RRULE:FREQ=DAILY;COUNT=2'],
          ['UID:dr', 'RECURRENCE-ID;VALUE=DATE:20270311', 'DTSTART:20270311T090000']),
      }]);
      const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-11');
      assert.deepEqual(events.map(e => [e.start, e.floating]), [['2027-03-10T11:00:00', undefined], ['2027-03-11T11:00:00', undefined]]);
    });

    it('matches each all-day RECURRENCE-ID to the override for that date', async () => {
      const { client } = listing([{
        name: 'date-overrides.ics',
        expanded: vcal(['UID:do', 'RECURRENCE-ID;VALUE=DATE:20270310', 'DTSTART;VALUE=DATE:20270310'],
          ['UID:do', 'RECURRENCE-ID;VALUE=DATE:20270311', 'DTSTART:20270311T090000Z', 'DTEND:20270311T100000Z'],
          ['UID:do', 'RECURRENCE-ID;VALUE=DATE:20270312', 'DTSTART:20270311T200000Z', 'DTEND:20270311T210000Z']),
        stored: vcal(['UID:do', 'DTSTART;VALUE=DATE:20270310', 'RRULE:FREQ=DAILY;COUNT=3'],
          ['UID:do', 'RECURRENCE-ID;VALUE=DATE:20270311', 'DTSTART:20270311T090000', 'DTEND:20270311T100000'],
          ['UID:do', 'RECURRENCE-ID;VALUE=DATE:20270312', 'DTSTART;TZID=Pacific/Auckland:20270312T090000',
            'DTEND;TZID=Pacific/Auckland:20270312T100000']),
      }]);
      const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-12');
      assert.equal(events[1].floating, true);
      assert.equal(events[2].start, '2027-03-12T07:00:00');
      assert.equal('floating' in events[2], false);
      assert.deepEqual(events[2].native, { timeZone: 'Pacific/Auckland', start: '2027-03-12T09:00:00', end: '2027-03-12T10:00:00' });
    });

    it('matches nothing on an empty all-day RECURRENCE-ID', async () => {
      const { client } = listing([{
        name: 'empty-rid.ics',
        expanded: vcal(['UID:er', 'RECURRENCE-ID;VALUE=DATE:', 'DTSTART:20270309T200000Z'],
          ['UID:er', 'RECURRENCE-ID:20270310T200000Z', 'DTSTART:20270310T200000Z']),
        stored: vcal(['UID:er', 'DTSTART;TZID=Pacific/Auckland:20270310T090000', 'RRULE:FREQ=DAILY;COUNT=2'],
          ['UID:er', 'RECURRENCE-ID;VALUE=DATE:', 'DTSTART;TZID=Australia/Perth:20270311T090000']),
      }]);
      const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-11');
      assert.deepEqual(events[0].native, { timeZone: 'Pacific/Auckland', start: '2027-03-10T09:00:00' });
    });

    it('matches nothing on an override whose RECURRENCE-ID zone cannot be resolved, keeping the master\'s frame', async () => {
      const { client } = listing([{
        name: 'rid-nowhere.ics',
        expanded: vcal(['UID:rn', 'RECURRENCE-ID:20270309T200000Z', 'DTSTART:20270309T200000Z'],
          ['UID:rn', 'RECURRENCE-ID:20270310T200000Z', 'DTSTART:20270310T200000Z']),
        stored: vcal(['UID:rn', 'DTSTART;TZID=Pacific/Auckland:20270310T090000', 'RRULE:FREQ=DAILY;COUNT=2'],
          ['UID:rn', 'RECURRENCE-ID;TZID=Example/Nowhere:20270311T090000', 'DTSTART:20270311T090000']),
      }]);
      const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-11');
      assert.deepEqual(events.map(e => e.native), [
        { timeZone: 'Pacific/Auckland', start: '2027-03-10T09:00:00' },
        { timeZone: 'Pacific/Auckland', start: '2027-03-11T09:00:00' },
      ]);
    });

    it('keeps the master\'s frame for expanded blocks with no RECURRENCE-ID', async () => {
      const { client } = listing([{
        name: 'no-rid.ics',
        expanded: vcal(['UID:nr', 'DTSTART:20270309T200000Z'], ['UID:nr', 'DTSTART:20270310T200000Z']),
        stored: vcal(['UID:nr', 'DTSTART;TZID=Pacific/Auckland:20270310T090000', 'RRULE:FREQ=DAILY;COUNT=2'],
          ['UID:nr', 'RECURRENCE-ID;TZID=Example/Nowhere:20270311T090000', 'DTSTART:20270311T090000']),
      }]);
      const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-11');
      assert.deepEqual(events.map(e => [e.native, e.floating]), [
        [{ timeZone: 'Pacific/Auckland', start: '2027-03-10T09:00:00' }, undefined],
        [{ timeZone: 'Pacific/Auckland', start: '2027-03-11T09:00:00' }, undefined],
      ]);
    });

    it('gives the override only the occurrence it names, and the master every other', async () => {
      const { client } = listing([{
        name: 'one-override.ics',
        expanded: vcal(['UID:oo', 'RECURRENCE-ID:20270309T200000Z', 'DTSTART:20270309T200000Z', 'DTEND:20270309T210000Z'],
          ['UID:oo', 'RECURRENCE-ID:20270310T200000Z', 'DTSTART:20270310T220000Z', 'DTEND:20270310T230000Z'],
          ['UID:oo', 'RECURRENCE-ID:20270311T200000Z', 'DTSTART:20270311T200000Z', 'DTEND:20270311T210000Z']),
        stored: vcal(['UID:oo', 'DTSTART;TZID=Pacific/Auckland:20270310T090000', 'DTEND;TZID=Pacific/Auckland:20270310T100000',
          'RRULE:FREQ=DAILY;COUNT=3'],
        ['UID:oo', 'RECURRENCE-ID;TZID=Pacific/Auckland:20270311T090000', 'DTSTART;TZID=Australia/Sydney:20270311T090000',
          'DTEND:20270310T230000Z']),
      }]);
      const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-12');
      assert.deepEqual(events.map(e => [e.start, e.end, e.native]), [
        ['2027-03-10T07:00:00', '2027-03-10T08:00:00', { timeZone: 'Pacific/Auckland', start: '2027-03-10T09:00:00', end: '2027-03-10T10:00:00' }],
        ['2027-03-11T09:00:00', '2027-03-11T10:00:00', undefined],
        ['2027-03-12T07:00:00', '2027-03-12T08:00:00', { timeZone: 'Pacific/Auckland', start: '2027-03-12T09:00:00', end: '2027-03-12T10:00:00' }],
      ]);
    });

    it('gives an occurrence two RDATE values name the frame of the first', async () => {
      // Auckland 22:00 and Tokyo 18:00 on 15 March are both 09:00Z.
      const { client } = listing([{
        name: 'rdate-dup.ics',
        expanded: vcal(['UID:rdd', 'RECURRENCE-ID:20270309T220000Z', 'DTSTART:20270309T220000Z'],
          ['UID:rdd', 'RECURRENCE-ID:20270315T090000Z', 'DTSTART:20270315T090000Z']),
        stored: vcal(['UID:rdd', 'DTSTART;TZID=Australia/Sydney:20270310T090000',
          'RDATE;TZID=Pacific/Auckland:20270315T220000', 'RDATE;TZID=Asia/Tokyo:20270315T180000']),
      }]);
      const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-15');
      assert.deepEqual(events[1].native, { timeZone: 'Pacific/Auckland', start: '2027-03-15T22:00:00' });
    });
  });

  describe('the end of a row with a floating start', () => {
    it('keeps an all-day expanded end as the date it names', async () => {
      const { client } = listing([{
        name: 'fdate.ics',
        expanded: vcal(['UID:fd', 'DTSTART:20270310T090000Z', 'DTEND;VALUE=DATE:20270311']),
        stored: vcal(['UID:fd', 'DTSTART:20270310T090000', 'DTEND:20270311T090000']),
      }]);
      const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-10');
      assert.equal(events[0].end, '2027-03-11');
    });

    it('relabels a one-off\'s end onto the floating clock, whatever frame its stored DTEND is in', async () => {
      const { client } = listing([
        {
          name: 'futc.ics',
          expanded: vcal(['UID:fu', 'DTSTART:20270310T090000Z', 'DTEND:20270310T100000Z']),
          stored: vcal(['UID:fu', 'DTSTART:20270310T090000', 'DTEND:20270310T020000Z']),
        },
        {
          name: 'fakl.ics',
          expanded: vcal(['UID:fa', 'DTSTART:20270310T090000Z', 'DTEND:20270310T100000Z']),
          stored: vcal(['UID:fa', 'DTSTART:20270310T090000', 'DTEND;TZID=Pacific/Auckland:20270310T120000']),
        },
      ]);
      const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-10');
      for (const id of ['fu', 'fa']) {
        const row = events.find(e => e.id === id)!;
        assert.equal(row.end, '2027-03-10T10:00:00', id);
        assert.equal('native' in row, false, id);
      }
    });

    it('shows an override\'s zoned end on the configured clock with its own as `native`, the zone trimmed', async () => {
      const { client } = listing([{
        name: 'fover.ics',
        expanded: vcal(['UID:fo', 'RECURRENCE-ID:20270310T090000Z', 'DTSTART:20270310T090000Z', 'DTEND:20270310T100000Z'],
          ['UID:fo', 'RECURRENCE-ID:20270311T090000Z', 'DTSTART:20270311T090000Z', 'DTEND:20270311T000000Z'],
          ['UID:fo', 'RECURRENCE-ID:20270312T090000Z', 'DTSTART:20270312T090000Z', 'DTEND:20270312T000000Z']),
        stored: vcal(['UID:fo', 'DTSTART:20270310T090000', 'DTEND:20270310T100000', 'RRULE:FREQ=DAILY;COUNT=3'],
          ['UID:fo', 'RECURRENCE-ID:20270311T090000', 'DTSTART:20270311T090000', 'DTEND;TZID=Pacific/Auckland:20270311T130000'],
          ['UID:fo', 'RECURRENCE-ID:20270312T090000', 'DTSTART:20270312T090000', 'DTEND;TZID=Pacific/Auckland :20270312T130000']),
      }]);
      const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-12');
      for (const [i, day] of [[1, '11'], [2, '12']] as const) {
        assert.equal(events[i].end, `2027-03-${day}T11:00:00`);
        assert.equal(events[i].floating, true);
        assert.deepEqual(events[i].native, { timeZone: 'Pacific/Auckland', end: `2027-03-${day}T13:00:00` });
      }
    });

    it('takes the end of an override with a DURATION and no DTEND from the expansion', async () => {
      const { client } = listing([{
        name: 'fdur.ics',
        expanded: vcal(['UID:fdu', 'RECURRENCE-ID:20270310T090000Z', 'DTSTART:20270310T090000Z', 'DTEND:20270310T100000Z'],
          ['UID:fdu', 'RECURRENCE-ID:20270311T090000Z', 'DTSTART:20270311T100000Z', 'DTEND:20270311T120000Z']),
        stored: vcal(['UID:fdu', 'DTSTART:20270310T090000', 'DURATION:PT1H', 'RRULE:FREQ=DAILY;COUNT=2'],
          ['UID:fdu', 'RECURRENCE-ID:20270311T090000', 'DTSTART:20270311T100000', 'DURATION:PT2H']),
      }]);
      const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-11');
      assert.deepEqual(events.map(e => [e.start, e.end, e.floating]), [
        ['2027-03-10T09:00:00', '2027-03-10T10:00:00', true],
        ['2027-03-11T10:00:00', '2027-03-11T12:00:00', true],
      ]);
    });
  });

  describe('the end of a row with a start in a zone or in UTC', () => {
    it('trims a zone name written with a trailing space', async () => {
      const { client } = listing([
        {
          name: 'sp-start.ics',
          expanded: vcal(['UID:ss', 'DTSTART:20270309T200000Z', 'DTEND:20270309T210000Z']),
          stored: vcal(['UID:ss', 'DTSTART;TZID=Pacific/Auckland :20270310T090000', 'DTEND;TZID=Pacific/Auckland :20270310T100000']),
        },
        {
          name: 'sp-end.ics',
          expanded: vcal(['UID:se', 'DTSTART:20270309T220000Z', 'DTEND:20270310T000000Z']),
          stored: vcal(['UID:se', 'DTSTART;TZID=Australia/Sydney:20270310T090000', 'DTEND;TZID=Pacific/Auckland :20270310T130000']),
        },
      ]);
      const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-10');
      assert.deepEqual(events.find(e => e.id === 'ss')!.native,
        { timeZone: 'Pacific/Auckland', start: '2027-03-10T09:00:00', end: '2027-03-10T10:00:00' });
      assert.deepEqual(events.find(e => e.id === 'se')!.native, { timeZone: 'Pacific/Auckland', end: '2027-03-10T13:00:00' });
    });

    it('shows a zoned end beside a UTC start, or beside the configured zone\'s start, with its own clock as `native`', async () => {
      const { client } = listing([
        {
          name: 'utc-akl.ics',
          expanded: vcal(['UID:ua', 'DTSTART:20270309T200000Z', 'DTEND:20270309T210000Z']),
          stored: vcal(['UID:ua', 'DTSTART:20270309T200000Z', 'DTEND;TZID=Pacific/Auckland:20270310T100000']),
        },
        {
          name: 'syd-akl.ics',
          expanded: vcal(['UID:sa', 'DTSTART:20270309T220000Z', 'DTEND:20270310T000000Z']),
          stored: vcal(['UID:sa', 'DTSTART;TZID=Australia/Sydney:20270310T090000', 'DTEND;TZID=Pacific/Auckland:20270310T130000']),
        },
      ]);
      const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-10');
      const ua = events.find(e => e.id === 'ua')!;
      assert.equal(ua.end, '2027-03-10T08:00:00');
      assert.deepEqual(ua.native, { timeZone: 'Pacific/Auckland', end: '2027-03-10T10:00:00' });
      const sa = events.find(e => e.id === 'sa')!;
      assert.equal(sa.end, '2027-03-10T11:00:00');
      assert.deepEqual(sa.native, { timeZone: 'Pacific/Auckland', end: '2027-03-10T13:00:00' });
    });

    it('gives no clock of its own to an end in the configured zone beside a start in another zone', async () => {
      const { client } = listing([{
        name: 'akl-syd.ics',
        expanded: vcal(['UID:as', 'DTSTART:20270309T200000Z', 'DTEND:20270309T220000Z']),
        stored: vcal(['UID:as', 'DTSTART;TZID=Pacific/Auckland:20270310T090000', 'DTEND;TZID=Australia/Sydney:20270310T090000']),
      }]);
      const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-10');
      assert.equal(events[0].end, '2027-03-10T09:00:00');
      assert.deepEqual(events[0].native, { timeZone: 'Pacific/Auckland', start: '2027-03-10T09:00:00' });
    });

    it('leaves an expanded end with no Z as the expansion wrote it', async () => {
      // The stored end names Auckland; the expansion's floating end wins.
      const { client } = listing([{
        name: 'float-end.ics',
        expanded: vcal(['UID:fe2', 'DTSTART:20270309T220000Z', 'DTEND:20270310T130000']),
        stored: vcal(['UID:fe2', 'DTSTART;TZID=Australia/Sydney:20270310T090000', 'DTEND;TZID=Pacific/Auckland:20270310T130000']),
      }]);
      const { events } = await client.getCalendarEvents(undefined, 50, '2027-03-10', '2027-03-10');
      assert.equal(events[0].end, '2027-03-10T13:00:00');
      assert.equal('native' in events[0], false);
    });
  });
});
