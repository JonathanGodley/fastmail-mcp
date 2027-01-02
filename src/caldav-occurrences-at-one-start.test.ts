// Occurrences the calendar server leaves out of its list because another one took their start: which
// of them a listing and a write still know of, and the order an edited series is written in (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { updateCalendarEventContent } from './caldav-write-text.js';
import { InvalidInputError } from './coerce.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand, property, stamp } from './testing/caldav-expansion.js';
import { EVENT_URL, SYDNEY, UID, at, makeSeriesServer, record, vevent } from './testing/caldav-series-server.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const DAYS = ['0107', '0114', '0121', '0128', '0204', '0211', '0218', '0225', '0304', '0311'].map(day => `2027${day}`);
/** A line at 9:00 on the nth Thursday from 7 January 2027, counted from 0. */
const on = (name: string, n: number, clock = '090000') => at(name, `${DAYS[n]}T${clock}`);
const day = (n: number) => DAYS[n].replace(/(\d{4})(\d{2})(\d{2})/, '$1-$2-$3');
const iso = (n: number, clock = '09:00:00') => `${day(n)}T${clock}`;
const HOUR = 'DURATION:PT1H';

const weekly = (rule = 'FREQ=WEEKLY', ...lines: string[]) => vevent(on('DTSTART', 0), `RRULE:${rule}`, 'SUMMARY:Planning', 'SEQUENCE:3', ...(lines.length ? lines : [HOUR]));
const edited = (title: string, name: string, start: string, ...lines: string[]) => vevent(name, start, `SUMMARY:${title}`, 'SEQUENCE:3', ...(lines.length ? lines : [HOUR]));
/** The occurrence of the nth Thursday, edited to start on the `to`th. */
const moved = (n: number, to: number, ...lines: string[]) => edited(`${n} to ${to}`, on('RECURRENCE-ID', n), on('DTSTART', to), ...lines);

interface Options { starts?: string[]; /** Makes the stored record one the stub can expand. */ lists?: (data: string) => string }

/** A server that lists any rule's occurrences, given as `starts`, and hands a listing the stored record. */
function serve(blocks: string[][], { starts = DAYS.map(d => `${d}T090000`), lists = data => data }: Options = {}) {
  const made = makeSeriesServer(record(blocks), { starts });
  const dav = (made.client as any).client;
  const read = dav.fetchCalendarObjects;
  dav.fetchCalendarObjects = async (p: any) => {
    if (!p.expand || p.objectUrls) return read(p);
    const { start, end } = p.timeRange;
    made.requests.push(`list ${start} to ${end}`);
    const shown = expand(lists(made.held.get(EVENT_URL)!.data), starts, Date.parse(start), Date.parse(end));
    return shown.length === 0 ? [] : [{ data: ['BEGIN:VCALENDAR', ...shown.flat(), 'END:VCALENDAR'].join('\r\n'), url: EVENT_URL, etag: '"v0"' }];
  };
  dav.calendarMultiGet = async (p: { objectUrls: string[] }) =>
    p.objectUrls.map(href => ({ href, props: { getetag: '"v0"', calendarData: { _cdata: made.held.get(EVENT_URL)!.data } } }));
  return made;
}

/** The rows of a listing, each as its title, start and end. */
async function listed(blocks: string[][], options?: Options, from = '2027-01-01', to = '2027-03-01') {
  const { events } = await serve(blocks, options).client.getCalendarEvents(undefined, 50, from, to);
  return events.map(e => `${e.title} ${e.start} ${e.end}`);
}
const row = (title: string, n: number, end = iso(n, '10:00:00')) => `${title} ${iso(n)} ${end}`;
const own = (...ns: number[]) => ns.map(n => row('Planning', n));

const refusal = (pattern: RegExp) => (err: unknown) => {
  assert.ok(err instanceof InvalidInputError, `expected InvalidInputError, got ${err}`);
  assert.match(err.message, pattern);
  return true;
};
const changeAll = (blocks: string[][], fields: object) => {
  const made = serve(blocks);
  return { ...made, call: made.client.updateCalendarEvent(UID, { series: true, ...fields }) };
};
const daily = { recurrenceRule: { frequency: 'daily' } };

/** The first took the second's start, and the second, moved on, is stored after it: the server then lists nothing there. */
const CLEARED = [moved(1, 2), moved(2, 5)];

describe('a listing of a series with an occurrence the server left out', () => {
  it('has the one another was moved away from, with its own length', async () => {
    const rest = [...own(0), row('1 to 2', 2), ...own(3, 4), ...own(5), row('2 to 5', 5), ...own(6, 7)];
    assert.deepEqual((await listed([weekly(), ...CLEARED])).sort(), rest.sort());
  });

  it('has a hidden one that began before the window where it is still on in it', async () => {
    const inWindow = (length: string) => listed([weekly(), moved(1, 2, length), moved(2, 5)], undefined, '2027-01-27', '2027-01-29');
    assert.deepEqual(await inWindow('DURATION:P10D'), [`1 to 2 ${iso(2)} 2027-01-31T09:00:00`, ...own(3)]);
    assert.deepEqual(await inWindow(HOUR), own(3));
  });

  it('reads an end with no time zone on the configured clock where the start is in a zone', async () => {
    const rows = await listed([weekly(), moved(1, 2, 'DTEND:20270121T110000'), moved(2, 5)]);
    assert.ok(rows.includes(row('1 to 2', 2, iso(2, '11:00:00'))), rows.join('\n'));
  });

  it('takes a hidden one whose length cannot be read as having none', async () => {
    const { client } = serve([weekly(), moved(1, 2, 'DURATION:soon'), moved(2, 5)], { lists: data => data.replace('DURATION:soon', HOUR) });
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-01-01', '2027-03-01');
    const hidden = events.find(e => e.title === '1 to 2');
    assert.deepEqual([hidden?.start, hidden?.end], [iso(2), undefined]);
  });

  it('gives an all-day occurrence stored without a length its one day', async () => {
    const date = (name: string, n: number) => `${name};VALUE=DATE:${DAYS[n]}`;
    const series = vevent(date('DTSTART', 0), 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3');
    const other = vevent(date('RECURRENCE-ID', 1), date('DTSTART', 2), 'SUMMARY:Moved', 'SEQUENCE:3');
    const rows = await listed([series, other], { starts: DAYS }, '2027-01-20', '2027-01-23');
    assert.deepEqual(rows.sort(), ['Moved 2027-01-21 2027-01-22', 'Planning 2027-01-21 2027-01-22']);
  });

  it('names a hidden one of a series with no time zone by its own clock', async () => {
    const line = (name: string, n: number) => `${name}:${DAYS[n]}T090000`;
    const series = vevent(line('DTSTART', 0), HOUR, 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3');
    const [one, two] = [[1, 2], [2, 5]].map(([n, to]) => vevent(line('RECURRENCE-ID', n), line('DTSTART', to), HOUR, `SUMMARY:${n} to ${to}`, 'SEQUENCE:3'));
    const rows = await listed([series, one, two]);
    assert.ok(rows.includes(row('1 to 2', 2)), rows.join('\n'));
  });

  it('counts a length in days from the clock daylight saving skips, not from the one the start falls at', async () => {
    const night = (name: string, date: string) => at(name, `2027${date}T023000`);
    const series = vevent(night('DTSTART', '0930'), 'DURATION:P1D', 'RRULE:FREQ=DAILY', 'SUMMARY:Planning', 'SEQUENCE:3');
    // Sydney's clocks go from 2:00 to 3:00 on 3 October 2027.
    const other = edited('Moved', night('RECURRENCE-ID', '1005'), night('DTSTART', '1003'));
    const starts = ['0930', '1001', '1002', '1003', '1004', '1005', '1006'].map(d => `2027${d}T023000`);
    const rows = await listed([series, other], { starts }, '2027-10-03', '2027-10-04');
    assert.ok(rows.includes('Planning 2027-10-03T03:30:00 2027-10-04T02:30:00'), rows.join('\n'));
  });

  it('leaves out what cannot be told: two edited copies of one, and every one beside a name that cannot be placed', async () => {
    const copies = await listed([weekly(), moved(1, 2), moved(1, 3), moved(2, 5), moved(3, 6)]);
    assert.deepEqual(copies.filter(r => r.startsWith('1 to')), []);

    const unplaced = edited('Unplaced', on('RECURRENCE-ID', 3).replace('TZID=', 'TZID=/'), on('DTSTART', 4, '110000'));
    const rows = await listed([weekly(), ...CLEARED, unplaced], { lists: data => data.replace('TZID=/', 'TZID=') });
    assert.deepEqual(rows.filter(r => r.startsWith('1 to')), []);
  });

  it('adds none to a series with extra dates, or with an edit that reaches later occurrences', async () => {
    const extra = [weekly('FREQ=WEEKLY', HOUR, at('RDATE', '20270108T120000')), ...CLEARED];
    const ranged = [weekly(), moved(1, 2), edited('2 to 5', on('RECURRENCE-ID', 2).replace(';', ';RANGE=THISANDFUTURE;'), on('DTSTART', 5))];
    for (const blocks of [extra, ranged]) {
      const rows = await listed(blocks);
      assert.deepEqual(rows.filter(r => r.startsWith('1 to')), []);
      assert.ok(rows.includes(row('2 to 5', 5)));
    }
  });

  it('adds no first occurrence to a series whose rule ends before it', async () => {
    assert.deepEqual(await listed([weekly('FREQ=WEEKLY;UNTIL=20261231T215959Z'), moved(1, 0)], { starts: [] }), [row('1 to 0', 0)]);
  });
});

describe('a new rule or time for a series with occurrences at one start', () => {
  it('counts no shared start where the rule ends before the first occurrence', async () => {
    const { call } = changeAll([weekly('FREQ=WEEKLY;UNTIL=20261231T215959Z'), edited('Moved', on('RECURRENCE-ID', 1), on('DTSTART', 2, '110000'))],
      { start: iso(0, '10:00:00'), end: iso(0, '11:00:00') });
    assert.equal((await call).series?.sharedStarts, undefined);
  });

  it('is refused for one stored in two edited copies that another moved away from, saying where it is', async () => {
    const gone = changeAll([weekly(), moved(1, 2), moved(1, 1), moved(2, 5)], daily);
    await assert.rejects(gone.call, refusal(/the edited occurrence of 2027-01-14T09:00:00, which starts at 2027-01-21T09:00:00, is stored in two edited copies/));
    assert.equal(gone.writes.length, 0);

    // On the Friday only the new rule gives an occurrence; the other shared start was there before.
    const friday = edited('Friday', on('RECURRENCE-ID', 1), at('DTSTART', '20270115T090000'));
    await assert.rejects(changeAll([weekly(), friday, moved(1, 1), moved(2, 3)], daily).call,
      refusal(/the edited occurrence of 2027-01-14T09:00:00, which starts at 2027-01-15T09:00:00, is stored in two edited copies/));
    // The old rule is outside the repeat menu, so whether the start was shared before is not known.
    await assert.rejects(changeAll([weekly('FREQ=WEEKLY;BYSETPOS=1'), moved(1, 2), moved(1, 4)], daily).call,
      refusal(/the edited occurrence of 2027-01-14T09:00:00, which starts at 2027-01-21T09:00:00, is stored in two edited copies/));
  });

  it('is refused for one stored in two edited copies whose start a new time zone changes, saying where it would be', async () => {
    const copies = [edited('Own start', on('RECURRENCE-ID', 1), on('DTSTART', 2, '100000')), moved(1, 1)];
    const refused = refusal(/the edited occurrence of 2027-01-14T09:00:00, which would then start at 2027-01-21T12:00:00, is stored in two edited copies/);
    // 10:00 in Tokyo is 12:00 in Sydney.
    const tokyo = (year: number, day = '01-07') => ({ start: `${year}-${day}T10:00:00`, end: `${year}-${day}T11:00:00`, timeZone: 'Asia/Tokyo' });
    await assert.rejects(changeAll([weekly(), moved(3, 4), ...copies], tokyo(2027)).call, refused);
    // From 1926 a daily rule is too long to step as far as 2027, so whether the start was shared before is not known.
    const long = vevent(at('DTSTART', '19260920T090000'), 'RRULE:FREQ=DAILY', HOUR, 'SUMMARY:Planning', 'SEQUENCE:3');
    await assert.rejects(changeAll([long, ...copies], { ...tokyo(1927, '09-20'), moveSeriesTo: true }).call, refused);
  });

  it('takes one moved to a start another had left, beside one whose name cannot be placed', async () => {
    const unplaced = edited('Unplaced', on('RECURRENCE-ID', 3).replace('TZID=', 'TZID=/'), on('DTSTART', 4, '110000'));
    // The one shared start is the one the third was moved to.
    assert.equal((await changeAll([weekly(), moved(2, 5), moved(1, 2), unplaced], daily).call).series?.sharedStarts, 1);
  });

  it('is refused where a move leaves two at each other\'s starts, saying of one whose own start stays that it starts there', async () => {
    // The series goes from 9:00 to 10:00, and with it the starts the two edited ones stand for.
    const swap = [[1, 2], [2, 1]].map(([n, to]) => edited(`${n}`, on('RECURRENCE-ID', n), on('DTSTART', to, '100000')));
    const { call, writes } = changeAll([weekly(), ...swap], { start: iso(0, '10:00:00'), end: iso(0, '11:00:00') });
    await assert.rejects(call, refusal(/the edited occurrence of 2027-01-(14T09:00:00, which starts at 2027-01-21|21T09:00:00, which starts at 2027-01-14)T10:00:00, and another would then have taken each other's starts/));
    assert.equal(writes.length, 0);
  });

  it('is refused, naming the scope of the call, where two would have taken each other\'s starts', async () => {
    const swap = [[4, 5], [5, 4]].map(([n, to]) => edited(`${n}`, on('RECURRENCE-ID', n), on('DTSTART', to, '100000')));
    const { client, writes } = serve([weekly(), ...swap]);
    await assert.rejects(client.updateCalendarEvent(UID, { fromOccurrence: iso(3), start: iso(3, '10:00:00'), end: iso(3, '11:00:00') }),
      refusal(/would then have taken each other's starts, .*Give that occurrence another start first, with occurrence in place of fromOccurrence/));
    assert.equal(writes.length, 0);
  });
});

describe('an all-day occurrence stored as a clock', () => {
  const textOf = (result: Parameters<typeof updateCalendarEventContent>[0]) => updateCalendarEventContent(result, '')[0].text;
  const SHARED = / 1 start now has more than one occurrence\./;
  const dateOf = (n: number) => `;VALUE=DATE:${DAYS[n]}`;
  const camp = vevent(`DTSTART${dateOf(0)}`, 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp', 'SEQUENCE:3');
  /** The occurrence of the nth Thursday, on Saturday 30 January at `clock`. */
  const stored = (n: number, clock: string) =>
    vevent(`RECURRENCE-ID${dateOf(n)}`, `DTSTART:20270130T${clock}`, 'DURATION:P1D', 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE', `SUMMARY:Camp ${n}`, 'SEQUENCE:3');

  it('shares its start with an occurrence moved to its day only where it is stored at midnight', async () => {
    const told = async (clock: string) =>
      textOf(await serve([camp, stored(3, clock)], { starts: DAYS }).client.updateCalendarEvent(UID, { occurrence: day(5), start: '2027-01-30', end: '2027-01-31' }));
    const shares = / Another occurrence of the series starts at that time too\./;
    assert.match(await told('000000'), shares);
    for (const clock of ['000001', '000030', '000059', '000100']) assert.doesNotMatch(await told(clock), shares, clock);
  });

  it('is counted as at one start with another only where both are stored at the same clock', async () => {
    const told = async (clock: string, other: string) =>
      textOf(await serve([camp, stored(3, clock), stored(5, other)], { starts: DAYS }).client.updateCalendarEvent(UID, { series: true, recurrenceRule: { frequency: 'weekly', interval: 2 } }));
    assert.match(await told('000030', '000030'), SHARED);
    assert.doesNotMatch(await told('000030', '000000'), SHARED);
  });

  it('is listed where another hides it, each on its own day', async () => {
    assert.deepEqual((await listed([camp, stored(3, '000030'), stored(5, '000030')], { starts: DAYS }, '2027-01-29', '2027-02-02')).sort(),
      ['Camp 3 2027-01-30 2027-01-31', 'Camp 5 2027-01-30 2027-01-31']);
  });
});

describe('the order edited occurrences are written in', () => {
  /** Moves a last occurrence out of the way of the others, and gives the record then stored. */
  async function written(moves: Array<[number, number]>) {
    const { client, writes } = serve([weekly(), ...moves.map(([n, to]) => moved(n, to)), moved(7, 8)]);
    await client.updateCalendarEvent(UID, { occurrence: iso(7), start: iso(9), end: iso(9, '10:00:00') });
    return writes[0].body!.join('\r\n');
  }

  it('has the server list an occurrence at every start an edited one has', async () => {
    const cases: Array<Array<[number, number]>> = [
      [[1, 2], [2, 4], [4, 4]],
      [[4, 4], [5, 1], [1, 4], [2, 4], [3, 4]],
      // Two edited copies of one occurrence.
      [[3, 3], [3, 5]],
      [[4, 3], [4, 4], [4, 3], [3, 5], [3, 4]],
    ];
    for (const moves of cases) {
      const shown = expand(await written(moves), DAYS.map(d => `${d}T090000`), 0, Infinity).map(block => property(block, 'DTSTART'));
      // Sydney is 11 hours ahead of UTC on all of these days.
      for (const [, to] of moves) {
        assert.ok(shown.includes(`DTSTART:${stamp(Date.parse(`${iso(to)}+11:00`))}`), `${JSON.stringify(moves)} lists nothing at ${iso(to)}: ${shown.join()}`);
      }
    }
  });

  /** The titles of the others, in the order then stored. */
  const orderOf = async (moves: Array<[number, number]>) =>
    eventBlocks(await written(moves)).slice(1, -1).map(block => property(block, 'SUMMARY')!.slice('SUMMARY:'.length));

  it('takes from the end the latest stored one still at its old start, or whose old start no edited one has, or one after it has', async () => {
    assert.deepEqual(await orderOf([[4, 0], [3, 0], [3, 4], [4, 3], [5, 3]]), ['4 to 0', '3 to 0', '4 to 3', '3 to 4', '5 to 3']);
    assert.deepEqual(await orderOf([[1, 2], [2, 3], [3, 3]]), ['2 to 3', '1 to 2', '3 to 3']);
  });

  it('takes the latest stored one where those left took each other\'s starts', async () => {
    assert.deepEqual(await orderOf([[1, 4], [4, 1], [2, 3], [3, 5]]), ['1 to 4', '4 to 1', '3 to 5', '2 to 3']);
  });

  it('is left as stored where it lists one at every start already', async () => {
    const moves: Array<[number, number]> = [[2, 4], [6, 2], [3, 2], [5, 4], [1, 1]];
    assert.deepEqual(await orderOf(moves), moves.map(([n, to]) => `${n} to ${to}`));
  });

  it('is left as stored where no order lists more of them', async () => {
    assert.deepEqual(await orderOf([[1, 4], [2, 3], [4, 1]]), ['1 to 4', '2 to 3', '4 to 1']);
  });

  it('is left as stored by a change of no time', async () => {
    const { call, writes } = changeAll([weekly(), ...CLEARED], { title: 'New' });
    await call;
    assert.deepEqual(eventBlocks(writes[0].body!.join('\r\n')).map(block => property(block, 'SUMMARY')), ['SUMMARY:New', 'SUMMARY:1 to 2', 'SUMMARY:2 to 5']);
  });
});

describe('what a write to one occurrence reads of the server', () => {
  const lists = (requests: unknown[]) => requests.filter(r => String(r).startsWith('list '));
  const READ = `read ${EVENT_URL}`;

  /** Deletes the second occurrence, with the fifth and sixth both moved to `start`. */
  async function deleteBeside(start: string, length = HOUR) {
    const { client, requests } = serve([weekly(), ...[4, 5].map(n => edited(`${n}`, on('RECURRENCE-ID', n), at('DTSTART', start), length))]);
    await client.deleteCalendarEvent(UID, iso(1));
    return lists(requests);
  }

  it('looks further for another occurrence unless a hidden one is on within 14 hours of it', async () => {
    const near = ['list 2027-01-13T08:00:00Z to 2027-01-14T12:00:00Z', 'list 2027-01-13T08:00:00Z to 2027-01-14T12:00:00Z'];
    // The window is from 19:00 the day before to 23:00, with its end left out.
    assert.deepEqual(await deleteBeside('20270114T220000'), near);
    assert.deepEqual(await deleteBeside('20270113T183000'), near);
    assert.deepEqual(await deleteBeside('20270113T190000', 'DURATION:PT0S'), near);
    for (const start of ['20270114T230000', '20270113T180000']) assert.ok((await deleteBeside(start)).length > near.length, start);
  });

  it('reads the record again after the write only where it can hold a hidden one', async () => {
    const reads = async (blocks: string[][], options?: Options) => {
      const { client, requests } = serve(blocks, options);
      await client.deleteCalendarEvent(UID, iso(1));
      return requests.filter(r => r === READ).length;
    };
    const plain = await reads([weekly()]);
    assert.equal(await reads([weekly(), ...[moved(3, 4), moved(4, 6)]]), plain + 1);
    // Nothing says what a rule outside the repeat menu gives at the start taken.
    assert.equal(await reads([weekly('FREQ=WEEKLY;BYSETPOS=1'), moved(3, 5)]), plain);
    // With one start unread, which are hidden cannot be told.
    const unread = edited('Unread', on('RECURRENCE-ID', 3), at('DTSTART', 'soon'));
    assert.equal(await reads([weekly(), unread], { lists: data => data.replace(/T;TZID=[^:]*:soon/, `T;TZID=${SYDNEY}:20270128T090000`) }), plain);
  });
});
