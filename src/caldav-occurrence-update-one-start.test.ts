// Changing and reading one occurrence of a repeating event (#146).

import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CALENDAR_MAX_OCCURRENCES_PER_SERIES } from './caldav-window.js';
import { updateCalendarEventContent } from './caldav-write-text.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand, property, valueOf } from './testing/caldav-expansion.js';
import {
  accepted, ALARM, change, FOURTH, makeServer, putCount, putObject, record, refuses, SERIES, SHIFTED,
  SYDNEY, THURSDAYS, UID, vevent, type ServerOptions,
} from './testing/caldav-occurrence-update-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

describe('two occurrences at one start', () => {
  const title = 'New';
  const at = (rid: string, start: string, ...more: string[]) => vevent(`RECURRENCE-ID;TZID=${SYDNEY}:${rid}T090000`, `DTSTART;TZID=${SYDNEY}:${start}`, 'DURATION:PT1H', ...more);
  const OVER = at('20270204', '20270128T090000', 'SUMMARY:Moved');
  const FIFTH = '2027-02-04T09:00:00';
  /** Every row of a listing of January to March, as [the occurrence, its start, its end, its title]; the first occurrence has no recurrenceId. */
  async function rows(data: string, starts: string[], options?: ServerOptions, days = ['2027-01-01', '2027-03-01'], expanded = data) {
    const { client, dav } = makeServer(expanded, starts, options);
    (dav as any).calendarMultiGet = mock.fn(async ({ objectUrls }: { objectUrls: string[] }) => objectUrls.map(href => ({ href, props: { getetag: '"v0"', calendarData: data } })));
    const { events } = await accepted(client.getCalendarEvents(undefined, 50, days[0], days[1]));
    assert.ok(events.every(e => e.isRecurring));
    return events.map(e => [e.recurrenceId ?? 'first', e.start, e.end, e.title]);
  }
  const both = [[FOURTH, FOURTH, '2027-01-28T10:00:00', 'Planning'], [FIFTH, FOURTH, '2027-01-28T10:00:00', 'Moved']];
  const at28 = (listed: unknown[][]) => listed.filter(([, start]) => start === FOURTH).sort();

  it('are both listed, the one the server leaves out from the rule or from its own block', async () => {
    const plain = await rows(record([SERIES]), THURSDAYS);
    const listed = await rows(record([SERIES, OVER]), THURSDAYS);
    assert.equal(listed.length, plain.length, 'none is lost, and none is there twice');
    assert.deepEqual(at28(listed), both);
    const edited = at('20270128', '20270202T150000', 'SUMMARY:Early');
    for (const pair of [[edited, at('20270204', '20270202T150000', 'SUMMARY:Late')], [at('20270204', '20270202T150000', 'SUMMARY:Late'), edited]]) {
      const two = await rows(record([SERIES, ...pair]), THURSDAYS);
      assert.equal(two.length, plain.length);
      assert.deepEqual(two.filter(([, start]) => start === '2027-02-02T15:00:00').map(row => row[3]).sort(), ['Early', 'Late']);
    }
    // The first occurrence has no name in a listing, hidden or not.
    assert.deepEqual((await rows(record([SERIES, at('20270204', '20270107T090000', 'SUMMARY:Moved')]), THURSDAYS)).slice(0, 2).sort(),
      [[FIFTH, '2027-01-07T09:00:00', '2027-01-07T10:00:00', 'Moved'], ['first', '2027-01-07T09:00:00', '2027-01-07T10:00:00', 'Planning']]);
    // A server that lists both itself has neither added to.
    const own = expand(record([SERIES]), THURSDAYS, 0, Infinity).find(b => b.includes('RECURRENCE-ID:20270127T220000Z'))!;
    assert.deepEqual(at28(await rows(record([SERIES, OVER]), THURSDAYS, { shows: blocks => [...blocks, own] })), both);
    // A deleted occurrence is not one, and a window that holds neither lists neither.
    assert.equal((await rows(record([SERIES, at('20270204', '20270121T090000')]), THURSDAYS)).filter(([, start]) => start === '2027-01-21T09:00:00').length, 1);
    assert.deepEqual(await rows(record([SERIES, OVER]), THURSDAYS, undefined, ['2027-02-11', '2027-02-11']), [['2027-02-11T09:00:00', '2027-02-11T09:00:00', '2027-02-11T10:00:00', 'Planning']]);
  });

  it('are listed on an all-day and a floating series, and where one is a day and the other a time', async () => {
    const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
    const days = ['20270104', '20270111', '20270118'];
    const allDay = vevent(day('DTSTART', days[0]), 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;COUNT=3', 'SUMMARY:Stocktake');
    assert.deepEqual((await rows(record([allDay, vevent(day('RECURRENCE-ID', days[1]), day('DTSTART', days[2]), 'DURATION:P2D', 'SUMMARY:Moved')], []), days)).sort(), [
      ['2027-01-11', '2027-01-18', '2027-01-20', 'Moved'], ['2027-01-18', '2027-01-18', '2027-01-19', 'Stocktake'], ['first', '2027-01-04', '2027-01-05', 'Stocktake']]);
    // 11:00 in Sydney is midnight UTC, where the server has a day start.
    assert.deepEqual((await rows(record([allDay, vevent(day('RECURRENCE-ID', days[1]), `DTSTART;TZID=${SYDNEY}:20270118T110000`, 'DURATION:PT1H', 'SUMMARY:Moved')]), days)).sort(), [
      ['2027-01-11', '2027-01-18T11:00:00', '2027-01-18T12:00:00', 'Moved'], ['2027-01-18', '2027-01-18', '2027-01-19', 'Stocktake'], ['first', '2027-01-04', '2027-01-05', 'Stocktake']]);
    const clocks = days.map(d => `${d}T080000`);
    const floating = vevent(`DTSTART:${clocks[0]}`, 'DTEND:20270104T093000', 'RRULE:FREQ=WEEKLY;COUNT=3', 'SUMMARY:Camp');
    assert.deepEqual((await rows(record([floating, vevent(`RECURRENCE-ID:${clocks[1]}`, `DTSTART:${clocks[2]}`, 'DURATION:PT1H', 'SUMMARY:Moved')], []), clocks)).slice(1).sort(), [
      ['2027-01-11T08:00:00', '2027-01-18T08:00:00', '2027-01-18T09:00:00', 'Moved'], ['2027-01-18T08:00:00', '2027-01-18T08:00:00', '2027-01-18T09:30:00', 'Camp']]);
    // A clock with no zone in an all-day series, hidden by one stored after it at that time in UTC.
    const marked = vevent(day('RECURRENCE-ID', days[1]), 'DTSTART:20270113T123000', 'DURATION:PT2H', 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE', 'SUMMARY:Kept');
    const over = vevent(day('RECURRENCE-ID', days[2]), 'DTSTART:20270113T123000Z', 'DURATION:PT1H', 'SUMMARY:Moved');
    assert.deepEqual((await rows(record([allDay, marked, over], []), days)).slice(1).sort(), [['2027-01-11', '2027-01-13', '2027-01-14', 'Kept'], ['2027-01-18', '2027-01-13T23:30:00', '2027-01-14T00:30:00', 'Moved']]);
  });

  it('is told apart where one was moved to the start another left, which the server lists by the order they are stored in', async () => {
    const [left, took] = [at('20270128', '20270202T150000', 'SUMMARY:Left'), at('20270204', '20270128T090000', 'SUMMARY:Took')];
    for (const blocks of [[left, took], [took, left]]) assert.equal(at28(await rows(record([SERIES, ...blocks]), THURSDAYS)).map(r => r[3]).join(), 'Took');
  });

  it('every occurrence is listed once, wherever two edited ones start and in whichever order they are stored', async () => {
    const series = SERIES.filter(l => !l.startsWith('EXDATE'));
    const names = ['20270114', '20270121', '20270128'];
    const starts = [...names.map(day => `${day}T090000`), '20270119T150000'];
    const iso = (clock: string) => clock.replace(/^(\d{4})(\d{2})(\d{2})T(\d{2})(\d{2})(\d{2})$/, '$1-$2-$3T$4:$5:$6');
    for (const [a, b] of names.flatMap(x => names.filter(y => y !== x).map(y => [x, y]))) {
      for (const [startA, startB] of starts.flatMap(x => starts.map(y => [x, y]))) {
        const listed = await rows(record([series, at(a, startA), at(b, startB)]), THURSDAYS, undefined, ['2027-01-08', '2027-02-03']);
        const wanted = names.map(day => [iso(`${day}T090000`), iso(day === a ? startA : day === b ? startB : `${day}T090000`)]);
        assert.deepEqual(listed.map(row => row.slice(0, 2)).sort(), wanted.sort(), `${a} at ${startA}, ${b} at ${startB}`);
      }
    }
  });

  it('count towards the most occurrences a listing takes of one series, in the window it is for', async () => {
    // Daily for longer than that, each edited to one start: the server lists one of them.
    const days = Array.from({ length: CALENDAR_MAX_OCCURRENCES_PER_SERIES + 1 }, (_, i) => new Date(Date.UTC(2010, 0, 1 + i)).toISOString().slice(0, 10).replace(/-/g, ''));
    const daily = SERIES.filter(l => !l.startsWith('EXDATE')).map(l => (l.startsWith('RRULE') ? 'RRULE:FREQ=DAILY' : l.startsWith('DTSTART') ? `DTSTART;TZID=${SYDNEY}:20100101T090000` : l));
    const crowded = record([daily, ...days.map(day => at(day, '20270202T150000'))]);
    await assert.rejects(() => rows(crowded, ['20270218T090000'], undefined, ['2027-02-02', '2027-02-02']).catch((err: Error) => { throw new Error(err.message); }), /expands to \d+ occurrences in the range searched for this window/);
    assert.equal((await rows(crowded, ['20270218T090000'], undefined, ['2027-02-18', '2027-02-18'])).length, 1);
  });

  it('are listed without reading the whole record again for every row', async () => {
    const days = Array.from({ length: 2500 }, (_, i) => new Date(Date.UTC(2010, 0, 1 + i)).toISOString().slice(0, 10).replace(/-/g, ''));
    const daily = SERIES.filter(l => !l.startsWith('EXDATE')).map(l => (l.startsWith('RRULE') ? 'RRULE:FREQ=DAILY' : l.startsWith('DTSTART') ? `DTSTART;TZID=${SYDNEY}:20100101T090000` : l));
    const { client, dav } = makeServer(record([daily, ...days.map(day => at(day, '20270202T150000'))]), []);
    (dav as any).calendarMultiGet = mock.fn(async ({ objectUrls }: { objectUrls: string[] }) => objectUrls.map(href => ({ href, props: { getetag: '"v0"', calendarData: record([daily, ...days.map(day => at(day, '20270202T150000'))]) } })));
    const began = performance.now();
    assert.equal((await accepted(client.getCalendarEvents(undefined, 1, '2027-02-02', '2027-02-02'))).total, days.length);
    // About a second; a read of every block for every row takes most of a minute.
    assert.ok(performance.now() - began < 15_000);
  });

  it('a record this server cannot place every block of is still listed', async () => {
    const day = 'VALUE=DATE:20270128';
    const odd: Record<string, string[][]> = {
      'no start': [OVER, vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270211T090000`, 'DURATION:PT1H')],
      'a start in an unknown zone': [OVER, vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270211T090000`, 'DTSTART;TZID=Nowhere/Land:20270128T090000')],
      'a name in an unknown zone': [OVER, vevent('RECURRENCE-ID;TZID=Nowhere/Land:20270211T090000', `DTSTART;TZID=${SYDNEY}:20270128T090000`)],
      'a name that is a day': [OVER, vevent(`RECURRENCE-ID;${day}`, `DTSTART;${day}`)],
      'a start that is no date': [OVER, vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270211T090000`, 'DTSTART:soon')],
      'a name that is no date': [OVER, vevent('RECURRENCE-ID:soon', `DTSTART;TZID=${SYDNEY}:20270128T090000`)],
      'an empty name': [OVER, vevent('RECURRENCE-ID:', `DTSTART;TZID=${SYDNEY}:20270128T090000`)],
      'two copies': [OVER, OVER],
      'an end that is no date': [OVER, vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270211T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, 'DTEND:soon')],
    };
    // Expanded from the plain series, since what the server makes of such a block is not what is tested.
    const from = record([SERIES, OVER]);
    for (const [name, blocks] of Object.entries(odd)) {
      const listed = await rows(record([SERIES, ...blocks]), THURSDAYS, undefined, undefined, from);
      assert.ok(listed.some(([of, start]) => of === FIFTH && start === FOURTH), name);
    }
    const allDay = vevent('DTSTART;VALUE=DATE:20270104', 'RRULE:FREQ=WEEKLY;COUNT=3', 'SUMMARY:Stocktake');
    const timedName = vevent('RECURRENCE-ID:20270111T000000Z', 'DTSTART;VALUE=DATE:20270118');
    assert.equal((await rows(record([allDay, timedName], []), ['20270104', '20270111'], undefined, undefined, record([allDay], []))).length >= 2, true);
    for (const rule of ['FREQ=NEVER', 'FREQ=SECONDLY', '', 'FREQ=DAILY;UNTIL=x', 'FREQ=DAILY;INTERVAL=0', 'FREQ=DAILY;COUNT=-1']) {
      const strange = SERIES.map(l => (l.startsWith('RRULE') ? `RRULE:${rule}` : l));
      assert.ok((await rows(record([strange, OVER]), THURSDAYS, undefined, undefined, from)).length > 0, rule);
    }
  });

  it('a series with a date this server cannot read, or place in four-digit years, is listed as the server gives it', async () => {
    const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
    const daily = (start: string) => vevent(start, 'DURATION:P1D', 'RRULE:FREQ=DAILY;COUNT=9', 'SUMMARY:Camp');
    const edited = vevent(day('RECURRENCE-ID', '20270107'), day('DTSTART', '20270108'), 'DURATION:P1D', 'SUMMARY:Moved');
    const days = ['20270105', '20270106', '20270107', '20270108', '20270109'];
    const listed = await rows(record([daily(day('DTSTART', '20270105T000000')), edited], []), days, undefined, undefined, record([daily(day('DTSTART', '20270105')), edited], []));
    assert.deepEqual(listed.map(row => row[1]), ['2027-01-05', '2027-01-06', '2027-01-08', '2027-01-09']);

    const newYork = (name: string, clock: string) => `${name};TZID=America/New_York:${clock}`;
    const weekly = vevent(newYork('DTSTART', '20271108T000000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Night');
    const late = vevent(newYork('RECURRENCE-ID', '99991231T235959'), newYork('DTSTART', '20271227T000000'), 'DURATION:PT1H', 'SUMMARY:Late');
    const moved = vevent(newYork('RECURRENCE-ID', '20271115T000000'), 'DTSTART:20271227T050000Z', 'DURATION:PT1H', 'SUMMARY:Moved');
    const mondays = ['20271108', '20271115', '20271122', '20271129'].map(d => `${d}T000000`);
    assert.ok((await rows(record([weekly, late, moved], []), mondays, undefined, ['2027-11-01', '2027-11-30'])).length > 0);
    assert.equal((await accepted(makeServer(record([weekly, late, moved], []), mondays).client.getCalendarEventById(UID, '2027-11-22T05:00:00Z'))).event.title, 'Night');
  });

  it('no stored form of a start, a name, an exclusion, a length or a rule fails a listing', async () => {
    const forms = ['', ':', ':soon', ':20270128', ':20270128T090000', ':20270128T090000Z', ':20271332T996199Z', ':00000000T000000', ':99991231T235959Z', ';VALUE=DATE:', ';VALUE=DATE:20270128', ';VALUE=DATE:20270128T000000', ';VALUE=DATE:99991231', ';VALUE=DATE:20271399',
      `;TZID=${SYDNEY}:20270128T090000`, `;TZID=${SYDNEY}:20270128`, ';TZID=America/New_York:99991231T235959', `;TZID=${SYDNEY}:00010101T000000`, ';TZID=Nowhere/Land:20270128T090000', ';TZID=:20270128T090000', ';TZID="Australia/Sydney:20270128T090000'];
    const lengths = ['DURATION:soon', 'DURATION:-P1D', 'DURATION:P99999999999D', 'DURATION:P9999999999999999999W', 'DTEND:soon', 'DTEND;VALUE=DATE:20270129', 'DTEND:99991231T235959Z', 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE'];
    const rules = ['RRULE:', 'RRULE:FREQ=WEEKLY;UNTIL=99991231T235959Z', 'RRULE:FREQ=WEEKLY;UNTIL=00000000', 'RRULE:FREQ=WEEKLY;COUNT=99999999999', 'RRULE:FREQ=YEARLY;INTERVAL=9999'];
    const plain = record([SERIES]);
    const allDay = vevent('DTSTART;VALUE=DATE:20270107', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning');
    for (const series of [SERIES, allDay]) {
      const put = (name: string, line: string) => series.map(l => (l.startsWith(name) ? line : l));
      const records = [
        ...forms.flatMap(form => [put('DTSTART', `DTSTART${form}`), [...series.slice(0, -1), `EXDATE${form}`, 'END:VEVENT']]).map(changed => [changed, OVER]),
        ...lengths.map(line => [put('DURATION', line), OVER]), ...rules.map(line => [put('RRULE', line), OVER]),
        ...forms.flatMap(form => forms.map(other => [series, OVER, vevent(`RECURRENCE-ID${form}`, `DTSTART${other}`, 'DURATION:PT1H')])),
        ...forms.flatMap(form => lengths.map(line => [series, OVER, vevent(`RECURRENCE-ID${form}`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, line)])),
      ];
      for (const blocks of records) {
        const listed = await rows(record(blocks), THURSDAYS, undefined, undefined, plain).catch((err: Error) => err.message);
        // One named on the series' clock takes the place of the series' own, wherever it starts itself.
        const least = blocks.some(block => block.some(line => /^RECURRENCE-ID(;TZID=)?:20270128T090000$/.test(line))) ? 5 : 6;
        assert.ok(Array.isArray(listed) && listed.length >= least, `${listed}\n${blocks.flat().join('\n')}`);
      }
    }
  });

  it('are both read by the starts the series gave them', async () => {
    const { client } = makeServer(record([SERIES, OVER]), THURSDAYS);
    for (const [occurrence, wanted] of [[FOURTH, 'Planning'], [FIFTH, 'Moved']]) {
      const { event } = await accepted(client.getCalendarEventById(UID, occurrence));
      assert.deepEqual([event.title, event.start, event.end], [wanted, FOURTH, '2027-01-28T10:00:00']);
    }
    // Deleted, it is not one that is hidden.
    await assert.rejects(() => makeServer(record([SERIES, at('20270204', '20270121T090000')]), THURSDAYS).client.getCalendarEventById(UID, '2027-01-21T09:00:00'), /is not a current occurrence/);
  });

  it('is how one occurrence can be left, with no exclusion, and the result and the plan say so', async () => {
    const { blocks, result, stored } = await change(record([SERIES]), THURSDAYS, { occurrence: FIFTH, start: FOURTH });
    assert.deepEqual(blocks[0].filter(l => l.startsWith('EXDATE')), SERIES.filter(l => l.startsWith('EXDATE')));
    assert.deepEqual(blocks[1].filter(l => /^(RECURRENCE-ID|DTSTART|DURATION)/.test(l)), [`RECURRENCE-ID;TZID=${SYDNEY}:20270204T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, 'DURATION:PT1H']);
    assert.deepEqual([result.sharesStart, result.unconfirmed], [true, undefined]);
    assert.match(updateCalendarEventContent(result, '')[0].text, / Another occurrence of the series starts at that time too\./);
    assert.equal(at28(await rows(stored(), THURSDAYS)).length, 2);
    const planned = await makeServer(record([SERIES]), THURSDAYS).client.planCalendarUpdate(UID, { occurrence: FIFTH, start: FOURTH });
    assert.equal(planned.occurrence?.sharesStart, true);
    // Its own start is no other's.
    assert.equal((await change(record([SERIES]), THURSDAYS, { occurrence: FOURTH, start: FOURTH, end: '2027-01-28T12:00:00' })).result.sharesStart, undefined);
  });

  it('can each be changed, and moved apart again', async () => {
    const over = record([SERIES, OVER]);
    for (const occurrence of [FOURTH, FIFTH]) {
      const { result, stored } = await change(over, THURSDAYS, { occurrence, title });
      assert.equal(result.unconfirmed, undefined, occurrence);
      assert.deepEqual(at28(await rows(stored(), THURSDAYS)).find(([name]) => name === occurrence)?.[3], title);
    }
    for (const occurrence of [FOURTH, FIFTH]) {
      const { result, stored } = await change(over, THURSDAYS, { occurrence, start: '2027-02-02T15:00:00' });
      assert.deepEqual([result.unconfirmed, result.sharesStart], [undefined, undefined], occurrence);
      const listed = await rows(stored(), THURSDAYS);
      assert.equal(at28(listed).length, 1);
      assert.equal(listed.find(([name]) => name === occurrence)?.[1], '2027-02-02T15:00:00');
    }
  });

  it('a block that takes a start another left is stored after that other', async () => {
    const [took, left] = [at('20270204', '20270202T150000', 'SUMMARY:Took'), at('20270128', '20270129T100000', 'SUMMARY:Left')];
    const { blocks, result } = await change(record([SERIES, took, left]), THURSDAYS, { occurrence: FIFTH, start: FOURTH });
    assert.deepEqual(blocks.slice(1).map(b => b.find(l => l.startsWith('SUMMARY'))), ['SUMMARY:Left', 'SUMMARY:Took']);
    assert.deepEqual([result.unconfirmed, result.sharesStart], [undefined, undefined]);
    // One far from the change that the new order brings into the server's listing is no other change.
    const far = await change(record([SERIES, at('20270225', '20270218T090000'), at('20270218', '20270219T150000')]), THURSDAYS, { occurrence: FOURTH, start: '2027-01-28T11:00:00' });
    assert.equal(far.result.unconfirmed, undefined);
  });

  /** How many of the starts edited occurrences have are left with nothing by blocks stored in this order, each as [the start it stands for, its own]. */
  const leftEmpty = (edits: string[][]) => {
    const held = new Map<string, boolean>();
    for (const [name, start] of edits) {
      if (name !== start) held.set(name, false);
      held.set(start, true);
    }
    return new Set(edits.map(([, start]) => start).filter(start => !held.get(start))).size;
  };
  const orders = <T>(list: T[]): T[][] => (list.length < 2 ? [list] : list.flatMap((first, i) => orders(list.filter((_, at) => at !== i)).map(rest => [first, ...rest])));
  const fewest = (edits: string[][]) => Math.min(...orders(edits).map(leftEmpty));
  const editsOf = (blocks: string[][]) => blocks.slice(1).map(b => ['RECURRENCE-ID', 'DTSTART'].map(name => valueOf(property(b, name)!)));

  it('are stored in the order the server lists the most of, wherever two or three edited ones start, and a move is refused only where none lists all', async () => {
    const series = vevent('DTSTART;VALUE=DATE:20270107', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Stocktake', 'SEQUENCE:3');
    const four = ['20270114', '20270121', '20270128', '20270204'];
    const days = THURSDAYS.map(d => d.slice(0, 8));
    const edit = (name: string, start: string) => vevent(`RECURRENCE-ID;VALUE=DATE:${name}`, `DTSTART;VALUE=DATE:${start}`, 'DURATION:P1D', 'SEQUENCE:3');
    const iso = (d: string) => `${d.slice(0, 4)}-${d.slice(4, 6)}-${d.slice(6)}`;
    const wrong: string[] = [];
    let [stored, refused] = [0, 0];
    // Which two of the four are edited makes no difference to where they are listed.
    for (const [a, b] of [four.slice(0, 2), four.slice(0, 2).reverse()]) {
      for (const [startA, startB] of four.flatMap(x => four.map(y => [x, y]))) {
        const was = [[a, startA], [b, startB]];
        for (const [name, to] of four.flatMap(x => four.map(y => [x, y]))) {
          const { client, dav } = makeServer(record([series, edit(a, startA), edit(b, startB)], []), days);
          const refusal = await client.updateCalendarEvent(UID, { occurrence: iso(name), start: iso(to) }).then(result => result.unconfirmed?.failure, (err: Error) => err.message);
          const is = [...was.filter(([n]) => n !== name), [name, to]];
          const says = `${was.join(' ')}, then ${name} to ${to}: ${refusal ?? 'stored'}`;
          if (refusal !== undefined) {
            refused += 1;
            if (!/taken each other's starts/.test(refusal) || fewest(is) === 0) wrong.push(says);
          } else if (putCount(dav) === 1) {
            stored += 1;
            const edits = editsOf(eventBlocks(putObject(dav).calendarObject.data as string));
            if (leftEmpty(edits) > fewest(is) || leftEmpty(edits) > fewest(was)) wrong.push(`${says} as ${edits.join(' ')}`);
          }
        }
      }
    }
    assert.deepEqual(wrong, []);
    assert.ok(stored > 300 && refused > 20, `${stored} stored, ${refused} refused`);
    // One that took a start two others share leaves its own to one of them.
    const pair = [at('20270128', '20270121T090000'), at('20270204', '20270121T090000')];
    const { blocks } = await change(record([SERIES.filter(l => !l.startsWith('EXDATE')), ...pair]), THURSDAYS, { occurrence: '2027-01-21T09:00:00', start: FOURTH });
    assert.deepEqual(editsOf(blocks).map(([name]) => name), ['20270128T090000', '20270121T090000', '20270204T090000']);
  });

  it('may not be left with nothing listed at one of them, as where two took each other\'s starts', async () => {
    const one = record([SERIES, at('20270128', '20270204T090000', 'SUMMARY:A')]);
    await refuses(one, THURSDAYS, { occurrence: FIFTH, start: FOURTH },
      /cannot be moved to start at "2027-01-28T09:00:00": it and another edited occurrence would then have taken each other's starts, and the calendar server would not list both\. Nothing was changed\. Move the other one to another start first\.$/);
    // Stored so elsewhere, a change to another occurrence is still made, and each reads.
    const swapped = record([SERIES, at('20270128', '20270204T090000', 'SUMMARY:A'), at('20270204', '20270128T090000', 'SUMMARY:B')]);
    assert.equal((await change(swapped, THURSDAYS, { occurrence: '2027-02-11T09:00:00', start: '2027-02-12T09:00:00' })).result.unconfirmed, undefined);
    for (const [occurrence, wanted] of [[FOURTH, 'A'], [FIFTH, 'B']]) {
      assert.equal((await accepted(makeServer(swapped, THURSDAYS).client.getCalendarEventById(UID, occurrence))).event.title, wanted);
    }
    // And one of the two can be moved out of it.
    assert.equal((await change(swapped, THURSDAYS, { occurrence: FIFTH, start: '2027-02-02T15:00:00' })).result.unconfirmed, undefined);
  });

  it('a write that stores the hidden one otherwise than asked is undone, and one that cannot be read again is not confirmed', async () => {
    const over = record([SERIES, OVER]);
    const { client } = makeServer(over, THURSDAYS, { stores: written => written.replace('SUMMARY:New', 'SUMMARY:Other') });
    await assert.rejects(() => client.updateCalendarEvent(UID, { occurrence: FOURTH, title: 'New' }), /Nothing was changed: .* after the write the calendar server does not show the change on it/);
    const offline = makeServer(over, THURSDAYS, { reread: 'fails' });
    assert.match((await accepted(offline.client.updateCalendarEvent(UID, { occurrence: FOURTH, title: 'New' }))).unconfirmed?.failure ?? '', /^Not confirmed: /);
  });

  it('a write whose block is gone from the record is not confirmed where the series has a line of its location in its description', async () => {
    const texts = ['DESCRIPTION:Agenda', 'LOCATION:Room 2\\nLevel 3'];
    const series = [...SERIES.slice(0, -1), ...SHIFTED, 'END:VEVENT'];
    const mine = at('20270128', '20270128T090000', 'SUMMARY:Mine', 'TRANSP:OPAQUE', 'SEQUENCE:3', ...texts, ...ALARM);
    // Two others at one start, so that the check reads the record.
    const over = at('20270211', '20270204T090000', 'SUMMARY:Moved', 'SEQUENCE:3');
    const { client } = makeServer(record([series, mine, over]), THURSDAYS, {
      stores: () => record([series, over]),
      // The listing still has the block.
      shows: (blocks, puts) => (puts === 0 ? blocks : blocks.map(b => (property(b, 'RECURRENCE-ID') === 'RECURRENCE-ID:20270127T220000Z'
        ? b.map(l => (l.startsWith('LOCATION:') ? texts[1] : l === SHIFTED[0] ? texts[0] : l)) : b))),
    });
    const { unconfirmed } = await accepted(client.updateCalendarEvent(UID, { occurrence: FOURTH, title: 'Planning' }));
    assert.match(unconfirmed?.failure ?? 'taken as done', /the record read back does not hold that occurrence as an edited one/);
  });

  it('a write after which the server shows one more at the old start than the rule gives there is undone', async () => {
    const early = record([SERIES, at('20270204', '20270202T150000')]);
    const extra = ['BEGIN:VEVENT', 'DTSTART:20270202T040000Z', 'DTEND:20270202T050000Z', 'RECURRENCE-ID:20270202T040000Z', 'SUMMARY:Planning', 'END:VEVENT'];
    const { client } = makeServer(early, THURSDAYS, { shows: (blocks, puts) => (puts === 1 ? [...blocks, extra] : blocks) });
    await assert.rejects(() => client.updateCalendarEvent(UID, { occurrence: FIFTH, start: '2027-02-03T15:00:00' }), /^SeriesWriteError: Nothing was changed: .* after the write the calendar server shows another occurrence of the series changed too/);
  });

  it('are refused where two edited copies stand for one occurrence', async () => {
    await refuses(record([SERIES, OVER, OVER]), THURSDAYS, { occurrence: FIFTH, title }, /it stores more than one edited copy of that occurrence/);
  });
});
