// The CalDAV client against tsdav's real request and parse code, behind a fake server answering
// raw multistatus XML (src/testing/caldav-fake-server.ts). The caldav-client-*.test.ts files stub what
// tsdav returns; these tests cover what tsdav makes of the bytes a server sends.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { setDefaultTimezone } from './email-formatter.js';
import { formatCalendarEventList } from './response-formatters.js';
import {
  dataProp, etagProp, makeFakeCalDAVServer, makeFakeServerDAVClient, multistatus, resp,
} from './testing/caldav-fake-server.js';
import { CALENDARS, ical, listWindow, ORIGIN, PERSONAL, setup, XML } from './testing/caldav-wire-helpers.js';

const UNREADABLE_NOTE = '\n\nNote: an event marked `unreadable` is a record the calendar server reported in or near '
  + 'this window whose event data this server could not read, so only its `url` is known; its title, times, '
  + 'free/busy and whether it repeats are not. A retry helps only if the server failed to send the data.';

describe('a listed record that came back unreadable is listed with a warning (#239)', () => {
  const failedData = '<d:propstat><d:prop><c:calendar-data/></d:prop><d:status>HTTP/1.1 500 Internal Server Error</d:status></d:propstat>';
  const rows: Array<[string, string, string]> = [
    ['a calendar-data propstat that failed', etagProp('"e"'), failedData],
    ['an empty calendar-data element', etagProp('"e"') + '<c:calendar-data/>', ''],
    ['calendar-data that tsdav reads as a number', etagProp('"e"') + '<c:calendar-data>12345</c:calendar-data>', ''],
    // Three layouts that read the same on every retry (docs/reference/calendar.md).
    ['calendar-data split across two CDATA sections', etagProp('"e"')
      + `<c:calendar-data><![CDATA[${ical('split@fm').slice(0, 40)}]]><![CDATA[${ical('split@fm').slice(40)}]]></c:calendar-data>`, ''],
    ['calendar-data mixing text with a CDATA section', etagProp('"e"')
      + `<c:calendar-data>BEGIN:VCALENDAR<![CDATA[${ical('mixed@fm').slice('BEGIN:VCALENDAR'.length)}]]></c:calendar-data>`, ''],
    ['its only BEGIN:VEVENT line legally folded', etagProp('"e"') + dataProp(ical('folded@fm').replace('BEGIN:VEVENT', 'BEGIN:VEV\r\n ENT')), ''],
  ];
  for (const [label, props, extraPropstat] of rows) {
    it(`marks a listed record with ${label} unreadable, with one note`, async () => {
      const path = '/dav/calendars/user/probe/personal/';
      const body = multistatus(
        resp(`${path}broken-1.ics`, props, '200 OK', extraPropstat)
        + resp(`${path}fine.ics`, etagProp('"ef"') + dataProp(ical('fine@fm', 'Fine')))
        + resp(`${path}broken-2.ics`, props, '200 OK', extraPropstat),
      );
      const { client } = setup(
        { [PERSONAL]: [{ href: `${PERSONAL}fine.ics`, data: ical('fine@fm', 'Fine'), etag: '"ef"' }] },
        (request) => (request.url === PERSONAL && request.kind === 'query' ? { body, contentType: XML } : undefined),
      );
      const result = await listWindow(client);
      for (const name of ['broken-1.ics', 'broken-2.ics']) {
        const url = `${PERSONAL}${name}`;
        assert.deepEqual(result.events.find(e => e.url === url), { id: url, url, title: 'Untitled', unreadable: true });
      }
      const text = formatCalendarEventList(result);
      assert.equal(text.split(UNREADABLE_NOTE).length - 1, 1, text);
    });
  }

  it('a readable row carries no unreadable key and no note', async () => {
    const { client } = setup({ [PERSONAL]: [{ href: `${PERSONAL}fine.ics`, data: ical('fine@fm', 'Fine'), etag: '"ef"' }] });
    const result = await listWindow(client);
    assert.equal(result.events.length, 1);
    assert.equal('unreadable' in result.events[0], false);
    assert.equal(formatCalendarEventList(result).includes('unreadable'), false);
  });
});

describe('a listed row learns its zone from the stored record, through tsdav (#257)', () => {
  // `expandedData` is what Cyrus's expansion sends: every value a `Z` instant, no TZID, and a
  // floating clock relabelled as UTC without being shifted (calendar-window-frames.probe.mjs).
  before(() => setDefaultTimezone('Australia/Sydney'));
  after(() => setDefaultTimezone(undefined));

  const vevent = (...lines: string[]) => ['BEGIN:VEVENT', ...lines, 'SUMMARY:Planning', 'END:VEVENT'];
  const vcal = (...blocks: string[][]) => ['BEGIN:VCALENDAR', 'VERSION:2.0', ...blocks.flat(), 'END:VCALENDAR'].join('\r\n');

  it('shows a floating series at its own clock and an event in another zone with its own clock beside', async () => {
    const { client } = setup({
      [PERSONAL]: [
        {
          href: `${PERSONAL}float.ics`,
          data: vcal(vevent('UID:float@fm', 'DTSTART:20260401T090000', 'DTEND:20260401T100000', 'RRULE:FREQ=DAILY;COUNT=2')),
          expandedData: vcal(
            vevent('UID:float@fm', 'DTSTART:20260401T090000Z', 'DTEND:20260401T100000Z'),
            vevent('UID:float@fm', 'RECURRENCE-ID:20260402T090000Z', 'DTSTART:20260402T090000Z', 'DTEND:20260402T100000Z'),
          ),
          etag: '"ef"',
        },
        {
          href: `${PERSONAL}akl.ics`,
          data: vcal(vevent('UID:akl@fm', 'DTSTART;TZID=Pacific/Auckland:20260401T090000', 'DTEND;TZID=Pacific/Auckland:20260401T100000')),
          expandedData: vcal(vevent('UID:akl@fm', 'DTSTART:20260331T200000Z', 'DTEND:20260331T210000Z')),
          etag: '"ea"',
        },
      ],
    });
    const { events } = await listWindow(client);
    const float = events.filter(e => e.id === 'float@fm');
    assert.deepEqual(float.map(e => [e.start, e.floating]), [['2026-04-01T09:00:00', true], ['2026-04-02T09:00:00', true]]);
    const akl = events.find(e => e.id === 'akl@fm')!;
    assert.equal(akl.start, '2026-04-01T07:00:00');
    assert.deepEqual(akl.native, { timeZone: 'Pacific/Auckland', start: '2026-04-01T09:00:00', end: '2026-04-01T10:00:00' });
  });

  it('shows an occurrence on floating time in a zoned series once, at its own clock (#337)', async () => {
    const stored = (clock: string) => vcal(
      vevent('UID:dose@fm', 'DTSTART;TZID=Australia/Sydney:20121003T130000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=3'),
      vevent('UID:dose@fm', 'RECURRENCE-ID;TZID=Australia/Sydney:20121010T130000', `DTSTART:20121010T${clock}`, 'DURATION:PT1H'),
    );
    const shown = (...times: string[]) => vcal(...times.map(time =>
      vevent('UID:dose@fm', 'RECURRENCE-ID:20121010T020000Z', `DTSTART:20121010T${time}0000Z`, `DTEND:20121010T${String(+time + 1).padStart(2, '0')}0000Z`)));
    // The same clock as the series' comes back beside the series' own, which another clock takes the place of.
    for (const [clock, expandedData, start] of [['130000', shown('02', '13'), '2012-10-10T13:00:00'], ['150000', shown('15'), '2012-10-10T15:00:00']]) {
      const { client } = setup({ [PERSONAL]: [{ href: `${PERSONAL}dose.ics`, data: stored(clock), expandedData, etag: '"e1"' }] });
      const { events } = await client.getCalendarEvents(undefined, 50, '2012-10-10', '2012-10-10');
      assert.deepEqual(events.map(e => [e.recurrenceId, e.start, e.floating]), [['2012-10-10T13:00:00', start, true]]);
    }
  });

  describe('an occurrence in a time zone, at the clock of a series on floating time (#343)', () => {
    // As Fastmail was measured to store and expand one: 9:00 there on 10 June 2027, listed where the range asked for holds it.
    const answer = (zone: string, start: string) => {
      const blocks = [start, '20270610T09'].sort().map(hour =>
        ({ hour, lines: vevent('UID:round@fm', 'RECURRENCE-ID:20270610T090000Z', `DTSTART:${hour}0000Z`, 'DURATION:PT1H') }));
      const digits = (ms: number) => new Date(ms).toISOString().replace(/[-:]/g, '').slice(0, 11);
      const round = {
        href: `${PERSONAL}round.ics`,
        etag: '"e1"',
        data: vcal(
          vevent('UID:round@fm', 'DTSTART:20270607T090000', 'DURATION:PT1H', 'RRULE:FREQ=DAILY'),
          vevent('UID:round@fm', 'RECURRENCE-ID:20270610T090000', `DTSTART;TZID=${zone}:20270610T090000`, 'DURATION:PT1H'),
        ),
      };
      return setup({ [PERSONAL]: [round] }, ({ expand, range }) => {
        if (!expand) return undefined;
        const held = blocks.filter(({ hour }) => hour >= digits(range![0]) && hour < digits(range![1])).map(({ lines }) => lines);
        return { body: multistatus(held.length === 0 ? '' : resp(new URL(round.href).pathname, etagProp(round.etag) + dataProp(vcal(...held)))) };
      }, CALENDARS.slice(0, 1)).client;
    };

    for (const [side, zone, start, shown] of [
      ['east', 'Australia/Sydney', '20270609T23', '2027-06-10T09:00:00'],
      ['west', 'America/New_York', '20270610T13', '2027-06-10T23:00:00'],
    ]) {
      it(`is listed once, at its real moment, ${side} of UTC`, async () => {
        const { events } = await answer(zone, start).getCalendarEvents(undefined, 50, '2027-06-10', '2027-06-10');
        assert.deepEqual(events.map(e => [e.recurrenceId, e.start, e.floating]), [['2027-06-10T09:00:00', shown, undefined]]);
      });

      it(`is read there by its recurrenceId, ${side} of UTC`, async () => {
        const { event } = await answer(zone, start).getCalendarEventById('round@fm', '2027-06-10T09:00:00')
          .catch((err: Error) => assert.fail(`refused: ${err.message}`));
        assert.deepEqual([event.start, event.floating], [shown, undefined]);
      });
    }

    for (const [side, zone, start, configured, from, to] of [
      ['before', 'Australia/Sydney', '20270609T23', 'America/Los_Angeles', '2027-06-10T07:00:00', '2027-06-10T10:00:00'],
      ['after', 'America/New_York', '20270610T13', 'Pacific/Auckland', '2027-06-10T08:30:00', '2027-06-10T10:00:00'],
    ]) {
      it(`has no row at the series' clock where the edited one is ${side} the range the server is asked for`, async () => {
        setDefaultTimezone(configured);
        try {
          const { events } = await answer(zone, start).getCalendarEvents(undefined, 50, from, to);
          assert.deepEqual(events.map(e => e.start), []);
        } finally { setDefaultTimezone('Australia/Sydney'); }
      });
    }
  });
});

describe('the calendar home as the library lists it (#197)', () => {
  it('gives list_calendars the event calendar and not the collection that declares tasks only', async () => {
    const TASKS = `${ORIGIN}/dav/calendars/user/probe/reminders/`;
    const server = makeFakeCalDAVServer({}, undefined, {
      href: `${ORIGIN}/dav/calendars/user/probe/`,
      collections: [
        { href: PERSONAL, displayName: 'Personal', components: ['VEVENT'] },
        { href: TASKS, displayName: 'Reminders', components: ['VTODO'] },
      ],
    });
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    (client as any).client = makeFakeServerDAVClient([], server, {});
    const { calendars } = await client.getCalendars();
    // The library asks each collection it keeps for its reports, so it kept the task list.
    assert.ok(server.requests.some(r => r.url === TASKS), 'the library kept the task list');
    assert.deepEqual(calendars.map(c => [c.displayName, c.url]), [['Personal', PERSONAL]]);
  });
});
