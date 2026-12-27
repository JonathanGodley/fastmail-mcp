// What a change from one occurrence of a repeating event on leaves and says at the edges: the
// record of the new series, what the occurrence it starts at keeps, and the dates both series are on (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import type { UpdateEventFields } from './caldav-client.js';
import { eventBlocks, expand } from './testing/caldav-expansion.js';
import { SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent } from './testing/caldav-series-server.js';
import { FOURTH, SERIES, THURSDAYS } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const with_ = (block: string[], start: string, ...lines: string[]) => block.flatMap(line => (line.startsWith(start) ? lines : [line]));
/** The fourth occurrence as edited by itself, with these lines after its name. */
const fourth = (...lines: string[]) => vevent(at('RECURRENCE-ID', '20270128T090000'), ...lines, 'SEQUENCE:3');
const AT_ITS_OWN = at('DTSTART', '20270128T090000');
const title = 'New';

// The stub server expands a rule by its spelling, and a length that cannot be read breaks it: with this one it goes by `lists` alone.
const UNLISTED = with_(SERIES, 'RRULE', 'RRULE:INTERVAL=1;FREQ=WEEKLY');
interface Options { starts?: string[]; from?: string; lists?: string }
/** `lists` is the record the server lists occurrences from, where it is not the stored one. */
function serverOf(stored: string, { starts = THURSDAYS, lists = stored }: Options) {
  return makeSeriesServer(stored, { starts, shows: () => expand(lists, starts, -Infinity, Infinity) });
}
async function plan(stored: string, fields: UpdateEventFields, options: Options = {}) {
  const { client } = serverOf(stored, options);
  return (await client.planCalendarUpdate(UID, { fromOccurrence: options.from ?? FOURTH, ...fields })).series!;
}
/** The record of the new series, unfolded, its new event id replaced. */
async function created(stored: string, fields: UpdateEventFields, options: Options = {}): Promise<{ data: string; blocks: string[][] }> {
  const { client, held } = serverOf(stored, options);
  const { split } = await client.updateCalendarEvent(UID, { fromOccurrence: options.from ?? FOURTH, ...fields });
  const sent = [...held].find(([url]) => url.includes(encodeURIComponent(split!.newEventId)) || url.includes(split!.newEventId))![1].data;
  const data = sent.replace(/\r?\n[ \t]/g, '').replaceAll(split!.newEventId, 'NEW');
  return { data: sent, blocks: eventBlocks(data.replace(/\r?\n/g, '\r\n')) };
}
const links = (block: string[]) => block.filter(line => line.startsWith('RELATED-TO'));

describe('the record of the series a change makes', () => {
  it('links to the first series of the chain, not to an event it is related to in another way', async () => {
    const { blocks } = await created(record([inserted(SERIES, 'RELATED-TO;RELTYPE=PARENT:parent@example.com')]), { title });
    assert.deepEqual(links(blocks[0]), ['RELATED-TO;RELTYPE=PARENT:parent@example.com', `RELATED-TO;RELTYPE=FIRST:${UID}`]);
  });

  it('links without the space stored after an id', async () => {
    const own = await created(record([with_(SERIES, 'UID', `UID:${UID} `)]), { title });
    assert.deepEqual(links(own.blocks[0]), [`RELATED-TO;RELTYPE=FIRST:${UID}`]);
    const chained = await created(record([inserted(SERIES, 'RELATED-TO;RELTYPE=FIRST:first@example.com ')]), { title });
    assert.deepEqual(links(chained.blocks[0]), ['RELATED-TO;RELTYPE=FIRST:first@example.com']);
  });

  it('has a time zone definition as long as one can be where an edited occurrence is further on', async () => {
    const definition = ['BEGIN:VTIMEZONE', `TZID:${SYDNEY}`, 'TZUNTIL:20270401T000000Z', 'BEGIN:STANDARD', 'DTSTART:20260405T030000', 'TZOFFSETFROM:+1100', 'TZOFFSETTO:+1000', 'END:STANDARD', 'END:VTIMEZONE'];
    const far = vevent(at('RECURRENCE-ID', '20270204T090000'), at('DTSTART', '21400107T090000'), 'DURATION:PT1H', 'SUMMARY:Reunion', 'SEQUENCE:3');
    const { data } = await created(record([with_(SERIES, 'RRULE', 'RRULE:FREQ=WEEKLY;COUNT=8'), far], definition), { title });
    assert.match(data, /TZUNTIL:2127/);
  });

  it('is sent without any of the reminders the server supplied, whatever the line endings', async () => {
    const supplied = (uid: string, ...more: string[]) => ['BEGIN:VALARM', `UID:${uid}`, 'TRIGGER;RELATED=START:-PT10M', 'ACTION:DISPLAY', ...more, 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE', 'END:VALARM'];
    const own = ['BEGIN:VALARM', 'UID:own', 'TRIGGER;RELATED=START:-PT1H', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
    const FOLLOWS = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE';
    const stored = record([inserted(UNLISTED, FOLLOWS, ...supplied('one'), ...own, ...supplied('two', 'DESCRIPTION:Reminder', 'X-NOTE:a'))]);
    for (const lineEnding of ['\r\n', '\n']) {
      const { blocks } = await created(stored.replaceAll('\r\n', lineEnding), { title }, { lists: stored });
      assert.deepEqual(blocks[0].filter((_, i, all) => i >= all.indexOf('BEGIN:VALARM') && i <= all.lastIndexOf('END:VALARM')), own, JSON.stringify(lineEnding));
    }
  });
});

describe('what the occurrence a change starts at keeps, where it was edited by itself', () => {
  const keeps = async (blocks: string[][], fields: UpdateEventFields, options?: Options) => {
    const keep = (await plan(record(blocks), fields, options)).from!.keeps;
    return keep && { what: keep.what, ...(keep.now ? { now: keep.now } : {}) };
  };
  const LONG = fourth(AT_ITS_OWN, 'DURATION:PT2H', 'SUMMARY:Planning');

  it('is not its length where the call says nothing of one', async () => {
    assert.equal(await keeps([SERIES, LONG], { title }), undefined);
  });

  it('is its length where the call passes an end that keeps the series\' length', async () => {
    assert.deepEqual(await keeps([SERIES, LONG], { start: '2027-01-28T11:00:00', end: '2027-01-28T12:00:00' }), { what: ['length'] });
  });

  it('is told without its length where a move alone changes how long its day is', async () => {
    // A day long by the calendar, which is 23 hours over the night the clocks go forward.
    const starts = ['20270923', '20270930', '20271007'].map(day => `${day}T090000`);
    const series = with_(with_(SERIES, 'DTSTART', at('DTSTART', starts[0])), 'EXDATE');
    const own = vevent(at('RECURRENCE-ID', starts[1]), at('DTSTART', starts[1]), 'DURATION:P1D', 'SUMMARY:Planning', 'SEQUENCE:3');
    assert.equal(await keeps([series, own], { start: '2027-10-02T09:00:00' }, { starts, from: '2027-09-30T09:00:00' }), undefined);
  });

  it('is told where its length, or that of the series, cannot be read', async () => {
    assert.deepEqual(await keeps([UNLISTED, fourth(AT_ITS_OWN, 'DURATION:SOON', 'SUMMARY:Offsite')], { title }, { lists: record([SERIES, fourth(AT_ITS_OWN, 'DURATION:PT1H', 'SUMMARY:Offsite')]) }), { what: ['title'] });
    const later = at('DTSTART', '20270128T140000');
    assert.deepEqual(await keeps([UNLISTED, fourth(later, 'DURATION:SOON', 'SUMMARY:Planning')], { start: '2027-01-28T10:00:00' }, { lists: record([SERIES, fourth(later, 'DURATION:PT1H', 'SUMMARY:Planning')]) }), { what: ['start'] });
    assert.deepEqual(await keeps([with_(UNLISTED, 'DURATION', 'DURATION:SOON'), fourth(later, 'DURATION:PT1H', 'SUMMARY:Planning')], { start: '2027-01-28T10:00:00', end: '2027-01-28T11:00:00' },
      { lists: record([SERIES, fourth(later, 'DURATION:PT1H', 'SUMMARY:Planning')]) }), { what: ['start'] });
  });

  it('is its start where the first occurrence of the series now ends after the year 9999', async () => {
    const own = fourth(at('DTSTART', '20270128T091500'), 'DURATION:PT10M', 'SUMMARY:Planning');
    assert.deepEqual(await keeps([SERIES, own], { start: '9999-12-31T23:30:00' }), { what: ['start'] });
  });

  it('is nothing where it is named by a day its zone skipped, and a move takes the start of the series to another', async () => {
    // Samoa had no 30 December 2011, so the occurrence of that day is at 9:00 on the 31st.
    const apia = (name: string, clock: string) => `${name};TZID=Pacific/Apia:${clock}`;
    const starts = ['20111216', '20111223', '20111230', '20120106'].map(day => `${day}T090000`);
    const weekly = with_(with_(SERIES, 'DTSTART', apia('DTSTART', starts[0])), 'EXDATE');
    const own = vevent(apia('RECURRENCE-ID', starts[2]), apia('DTSTART', starts[2]), 'DURATION:PT1H', 'SUMMARY:Offsite', 'SEQUENCE:3');
    setDefaultTimezone('Pacific/Apia');
    try {
      const told = async (start: string) => (await plan(record([weekly, own], []), { title, start }, { starts, from: '2011-12-31T09:00:00' })).from!.keeps;
      assert.deepEqual(await told('2011-12-31T10:00:00'), { what: ['title'], under: '2011-12-31T10:00:00' });
      assert.equal(await told('2012-01-01T09:00:00'), undefined);
    } finally {
      setDefaultTimezone(SYDNEY);
    }
  });

  it('is nothing where it goes with the series to another time zone, and is listed among those with a new start', async () => {
    const { from, zone } = await plan(record([SERIES, fourth(AT_ITS_OWN, 'DURATION:PT1H', 'SUMMARY:Planning', 'LOCATION:Room 2')]),
      { start: '2027-01-28T09:00:00', end: '2027-01-28T10:00:00', timeZone: 'Australia/Brisbane' });
    assert.equal(from!.keeps, undefined);
    assert.deepEqual(zone!.retimed, [{ of: FOURTH, start: '2027-01-28T10:00:00' }]);
  });

  it('is a start told once, not again in the list of edited occurrences a switch to all-day leaves', async () => {
    const other = vevent(at('RECURRENCE-ID', '20270204T090000'), at('DTSTART', '20270206T140000'), 'DURATION:PT1H', 'SUMMARY:Planning', 'SEQUENCE:3');
    const { from, switched } = await plan(record([SERIES, fourth(at('DTSTART', '20270130T140000'), 'DURATION:PT1H', 'SUMMARY:Planning'), other]), { start: '2027-01-28' });
    assert.equal(from!.keeps?.now?.start, '2027-01-30');
    assert.deepEqual(switched!.edited, [{ of: '2027-02-04T09:00:00', start: '2027-02-06' }]);
  });

  describe('on the night daylight saving starts', () => {
    const starts = ['20271001', '20271002', '20271003', '20271004'];
    const cut = async (clock: string, name: string, from: string, start: string) => {
      const clocks = starts.map(day => `${day}T${clock}`);
      const series = with_(with_(with_(SERIES, 'DTSTART', at('DTSTART', clocks[0])), 'EXDATE'), 'RRULE', 'RRULE:FREQ=DAILY');
      const edited = vevent(at('RECURRENCE-ID', `20271003T${name}`), at('DTSTART', `20271003T${name}`), 'DURATION:PT1H', 'SUMMARY:Offsite', 'SEQUENCE:3');
      return (await plan(record([series, edited]), { start, title }, { starts: clocks, from })).from!;
    };

    it('is told of the first one of the new series, whichever clock of the skipped hour it is stored by', async () => {
      for (const name of ['023000', '033000']) {
        assert.deepEqual((await cut('023000', name, '2027-10-03T03:30:00', '2027-10-03T04:00:00')).keeps, { what: ['title'], under: '2027-10-03T04:00:00' }, name);
      }
    });

    it('is not told of an occurrence that a move puts on the start of the series', async () => {
      assert.equal((await cut('090000', '100000', '2027-10-03T09:00:00', '2027-10-03T02:30:00')).keeps, undefined);
    });
  });
});

describe('the dates both series are on', () => {
  const days = (from: number, to: number, clock: string) => Array.from({ length: to - from + 1 }, (_, i) => `202701${String(from + i).padStart(2, '0')}T${clock}`);
  const daily = (line: string, ...more: string[]) => vevent(line, 'DURATION:PT30M', 'RRULE:FREQ=DAILY', 'SUMMARY:Medicine', 'SEQUENCE:3', ...more);

  it('are the days a series with no time zone has, whatever the hour', async () => {
    const { from } = await plan(record([daily('DTSTART:20270107T200000')], []), { start: '2027-01-10T20:00:00' }, { starts: days(7, 20, '200000'), from: '2027-01-12T20:00:00' });
    assert.deepEqual(from!.bothOn, { count: 2, first: ['2027-01-10', '2027-01-11'] });
  });

  it('are listed in order, that of an edited occurrence among them', async () => {
    const early = vevent(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '20270111T140000'), 'DURATION:PT30M', 'SUMMARY:Medicine', 'SEQUENCE:3');
    const { from } = await plan(record([daily(at('DTSTART', '20270107T090000')), early]), { start: '2027-01-09T09:00:00' }, { starts: days(7, 20, '090000'), from: '2027-01-12T09:00:00' });
    assert.deepEqual(from!.bothOn, { count: 3, first: ['2027-01-09', '2027-01-10', '2027-01-11'] });
  });

  it('are none where the new series starts after its rule has ended', async () => {
    const { from, pastEnd } = await plan(record([with_(SERIES, 'RRULE', 'RRULE:FREQ=WEEKLY;UNTIL=20270225T125959Z')]), { start: '2027-03-04T09:00:00' });
    assert.equal(from!.bothOn, undefined);
    assert.ok(pastEnd);
  });

  describe('where the configured clock is 25 hours ahead of the series\'', () => {
    const hostZone = Intl.DateTimeFormat().resolvedOptions().timeZone;
    const hostTz = process.env.TZ;
    before(() => { process.env.TZ = 'UTC'; setDefaultTimezone('Pacific/Kiritimati'); });
    after(() => {
      setDefaultTimezone(SYDNEY);
      process.env.TZ = hostZone;
      if (hostTz === undefined) delete process.env.TZ; else process.env.TZ = hostTz;
    });

    it('are dates on the configured clock', async () => {
      // 23:10 there is shown as 00:10 two days later.
      const PAGO = 'Pacific/Pago_Pago';
      const { from } = await plan(record([daily(`DTSTART;TZID=${PAGO}:20270107T231000`)], []), { start: '2027-01-13T23:40:00' }, { starts: days(7, 20, '231000'), from: '2027-01-14T00:10:00' });
      assert.deepEqual(from!.bothOn, { count: 1, first: ['2027-01-13'] });
    });
  });
});
