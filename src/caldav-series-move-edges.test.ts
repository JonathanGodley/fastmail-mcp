// What a new start, zone, kind or rule for a whole series, or for an occurrence and every later
// one, does at the edges of its rule, and the words each refusal is given in (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import type { UpdateEventFields } from './caldav-write-results.js';
import { InvalidInputError } from './coerce.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, property } from './testing/caldav-expansion.js';
import { SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent } from './testing/caldav-series-server.js';
import { FOURTH, SERIES, THURSDAYS } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

/** `block` with each line starting as a key does replaced by that key's value; undefined takes it out. */
const swapped = (block: string[], changes: Record<string, string | undefined>) => {
  for (const key of Object.keys(changes)) assert.ok(block.some(line => line.startsWith(key)), `the fixture has a line starting ${key}`);
  return block.flatMap((line) => {
    const key = Object.keys(changes).find(k => line.startsWith(k));
    return key === undefined ? [line] : changes[key] === undefined ? [] : [changes[key]!];
  });
};
const CAMP = vevent('DTSTART;VALUE=DATE:20270107', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp');
const FLOATING = vevent('DTSTART:20270107T200000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp');
/** Wednesdays in UTC, which are Thursdays at 9:00 in Sydney. */
const UTC = vevent('DTSTART:20270106T220000Z', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Call');
const ruled = (block: string[], rule: string, ...lines: string[]) => inserted(swapped(block, { RRULE: `RRULE:${rule}` }), ...lines);

const serve = (block: string[]) => makeSeriesServer(record([block]), { starts: THURSDAYS });
async function change(block: string[], fields: UpdateEventFields) {
  const server = serve(block);
  const result = await server.client.updateCalendarEvent(UID, { series: true, ...fields }).catch((err: Error) => assert.fail(`refused: ${err.message}`));
  return { ...server, result, sent: server.writes.length === 0 ? [] : eventBlocks(server.writes[0].body!.join('\r\n'))[0] };
}
const plan = async (block: string[], fields: UpdateEventFields) => (await serve(block).client.planCalendarUpdate(UID, { series: true, ...fields })).series;
async function refused(block: string[], fields: UpdateEventFields, message: string) {
  const { client, writes } = serve(block);
  await assert.rejects(() => client.updateCalendarEvent(UID, fields), (err: unknown) => {
    assert.ok(err instanceof InvalidInputError, `expected InvalidInputError, got ${err}`);
    assert.equal(err.message, message);
    return true;
  });
  assert.equal(writes.length, 0);
}

describe('a start or an end on another date that is refused', () => {
  const NOT_A_ROW = 'start and end are the first occurrence\'s own times, not a later row\'s. ';
  const cannot = (title: string, why: string) => `"${title}" is a repeating event, but all of it cannot be changed here in one call: ${why}. Nothing was changed.`;
  const moved = (title: string, from: string, clock: string) => cannot(title, `its first occurrence starts at ${from}, and the start passed is on another date${clock}. ${NOT_A_ROW}`
    + 'To move every occurrence by those days, pass moveSeriesTo: true as well; to change one occurrence, pass occurrence instead of series');

  it('names no clock for dates, and the new zone\'s where the series had none', async () => {
    await refused(CAMP, { series: true, start: '2027-01-08' }, moved('Camp', '2027-01-07', ''));
    await refused(FLOATING, { series: true, start: '2027-01-08T09:00:00', end: '2027-01-08T10:00:00', timeZone: 'Asia/Tokyo' }, moved('Camp', '2027-01-07T20:00:00', ' on the clock of "Asia/Tokyo" than that start is'));
  });

  it('for an occurrence and every later one, speaks of that occurrence alone', async () => {
    await refused(SERIES, { fromOccurrence: FOURTH, end: '2027-01-30T10:00:00' }, `"Planning" is a repeating event, but one occurrence of it and every later one cannot be changed here: the series has that occurrence at ${FOURTH}, `
      + `and the end passed is on another date than its end there on the clock of the series' zone, "${SYDNEY}". If that end is meant, pass start with it. Nothing was changed.`);
  });
});

describe('a repeat rule passed back for a series', () => {
  const weekly = { frequency: 'weekly' };

  it('is no change where it is the stored one in other words, a space after that aside', async () => {
    const tokyo = swapped(SERIES, { DTSTART: 'DTSTART;TZID=Asia/Tokyo:20270107T070000', EXDATE: undefined, RRULE: 'RRULE:FREQ=WEEKLY;BYDAY=TH;UNTIL=20270604T145959Z' });
    const cases: Array<[string[], UpdateEventFields['recurrenceRule']]> = [
      [ruled(SERIES, 'FREQ=WEEKLY;COUNT=4 '), { ...weekly, count: 4 }],
      [ruled(SERIES, 'FREQ=WEEKLY;BYDAY=TH;COUNT=4 '), { ...weekly, count: 4 }],
      // The last second of 4 June in Tokyo, which a read shows as 0:59:59 on the 5th.
      [tokyo, { ...weekly, until: '2027-06-04' }],
    ];
    for (const [block, recurrenceRule] of cases) {
      const { result, writes } = await change(block, { recurrenceRule });
      assert.deepEqual([result.unchanged, writes.length], [{ of: 'series' }, 0], property(block, 'RRULE'));
    }
  });

  it('is no change where a number is passed as text, one value as a list, or a list as text', async () => {
    const cases: Array<[stored: string, recurrenceRule: UpdateEventFields['recurrenceRule']]> = [
      ['FREQ=MONTHLY;BYMONTHDAY=7', { frequency: 'monthly', byMonthDay: ['7'] }],
      ['FREQ=MONTHLY;BYMONTHDAY=7', { frequency: 'monthly', byMonthDay: '7' }],
      ['FREQ=MONTHLY;BYMONTHDAY=7,21', { frequency: 'monthly', byMonthDay: ['7', '21'] }],
      ['FREQ=MONTHLY;BYMONTHDAY=7,21', { frequency: 'monthly', byMonthDay: '7,21' }],
      ['FREQ=YEARLY;BYMONTH=1', { frequency: 'yearly', byMonth: 'january' }],
      ['FREQ=YEARLY;BYMONTH=1,7', { frequency: 'yearly', byMonth: 'january,july' }],
      ['FREQ=WEEKLY;INTERVAL=2', { frequency: ['weekly'], interval: [2] }],
    ];
    for (const [stored, recurrenceRule] of cases) {
      const { result, writes } = await change(ruled(SERIES, stored), { recurrenceRule });
      assert.deepEqual([result.unchanged, writes.length], [{ of: 'series' }, 0], JSON.stringify(recurrenceRule));
    }
  });

  it('replaces a stored one that has no value, or ends too far on to be written', async () => {
    for (const block of [swapped(CAMP, { RRULE: 'RRULE;X-NOTE=1' }), ruled(CAMP, 'FREQ=YEARLY;COUNT=500')]) {
      assert.equal(property((await change(block, { recurrenceRule: { ...weekly, count: 4 } })).sent, 'RRULE'), 'RRULE:FREQ=WEEKLY;COUNT=4');
    }
  });

  it('is judged where the series\' zone cannot be resolved', async () => {
    await refused(swapped(SERIES, { DTSTART: 'DTSTART;TZID=Nowhere/Invented:20270107T090000', EXDATE: undefined }), { series: true, recurrenceRule: { ...weekly, count: 4 } }, 'start is in a time zone this server cannot read.');
  });

  it('is not taken for the stored one by the letters of its parts run together', async () => {
    await refused(ruled(SERIES, 'FREQ=MONTHLY;BYMONTHDAY=7'), { series: true, recurrenceRule: { frequency: 'monthly', byMonth: ['Day7'] } },
      'recurrenceRule "byMonth" is not supported. A new series takes frequency, interval, byDay, and count or until.');
    await refused(ruled(SERIES, 'FREQ=WEEKLY;INTERVAL=2'), { series: true, recurrenceRule: { frequency: 'weeklyinterval=2' } }, 'recurrenceRule.frequency must be daily, weekly, monthly or yearly.');
  });

  describe('is refused where the text of one part spells others of the stored rule', () => {
    const NOT_A_FREQUENCY = 'recurrenceRule.frequency must be daily, weekly, monthly or yearly.';
    const FORTNIGHTLY = 'FREQ=WEEKLY;INTERVAL=2';
    const spelled = { frequency: 'weekly;interval=2' };
    const cases: Array<[title: string, stored: string, fields: UpdateEventFields, message: string]> = [
      ['a frequency, for the whole series', FORTNIGHTLY, { series: true, recurrenceRule: spelled }, NOT_A_FREQUENCY],
      ['a frequency beside a new title', FORTNIGHTLY, { series: true, title: 'New', recurrenceRule: spelled }, NOT_A_FREQUENCY],
      ['a frequency, from an occurrence on', FORTNIGHTLY, { fromOccurrence: '2027-02-04T09:00:00', recurrenceRule: spelled }, NOT_A_FREQUENCY],
      ['a count', 'FREQ=WEEKLY;COUNT=8', { series: true, recurrenceRule: { count: '8;frequency=weekly' } }, NOT_A_FREQUENCY],
      ['one weekday that is two', 'FREQ=WEEKLY;BYDAY=TH,FR', { series: true, recurrenceRule: { ...weekly, byDay: ['thursday,friday'] } },
        'recurrenceRule.byDay must list weekdays by name, such as "monday", on a weekly rule.'],
      ['the name of a part', FORTNIGHTLY, { series: true, recurrenceRule: { 'frequency=weekly;interval': 2 } }, NOT_A_FREQUENCY],
      ['an empty entry, by the word null', 'FREQ=YEARLY;RSCALE=NULL', { series: true, title: 'New', recurrenceRule: { frequency: 'yearly', rscale: [null] } },
        'recurrenceRule "rscale" is not supported. A new series takes frequency, interval, byDay, and count or until.'],
    ];
    for (const [title, stored, fields, message] of cases) it(title, () => refused(ruled(SERIES, stored), fields, message));
  });
});

describe('a series stored in UTC', () => {
  it('takes one side in a zone the call names, and stays in UTC', async () => {
    const start = await change(UTC, { start: '2027-01-07T08:00:00', timeZone: 'Asia/Tokyo' });
    assert.equal(property(start.sent, 'DTSTART'), 'DTSTART:20270106T230000Z');
    const end = await change(UTC, { end: '2027-01-07T08:30:00', timeZone: 'Asia/Tokyo' });
    assert.deepEqual([property(end.sent, 'DTSTART'), property(end.sent, 'DURATION')], ['DTSTART:20270106T220000Z', 'DURATION:PT1H30M']);
  });

  it('becomes all-day by a monthly rule from the 27th in UTC, the 28th as listed', async () => {
    const { sent } = await change(ruled(swapped(UTC, { DTSTART: 'DTSTART:20270127T220000Z' }), 'FREQ=MONTHLY'), { start: '2027-01-28' });
    assert.deepEqual([property(sent, 'DTSTART'), property(sent, 'RRULE')], ['DTSTART;VALUE=DATE:20270128', 'RRULE:FREQ=MONTHLY']);
  });

  it('becomes all-day with the one day its rule names moved to the day listed, later or earlier', async () => {
    assert.equal(property((await change(ruled(UTC, 'FREQ=WEEKLY;INTERVAL=2;BYDAY=WE'), { start: '2027-01-07' })).sent, 'RRULE'), 'RRULE:FREQ=WEEKLY;INTERVAL=2;BYDAY=TH');
    setDefaultTimezone('America/New_York');
    try {
      const evening = ruled(swapped(UTC, { DTSTART: 'DTSTART:20270107T020000Z' }), 'FREQ=WEEKLY;BYDAY=TH');
      assert.equal(property((await change(evening, { start: '2027-01-06' })).sent, 'RRULE'), 'RRULE:FREQ=WEEKLY;BYDAY=WE');
    } finally {
      setDefaultTimezone(SYDNEY);
    }
  });

  it('keeps the end its rule is stored with, where that is too far on to step to', async () => {
    const lateEvening = swapped(UTC, { DTSTART: 'DTSTART:20270106T133000Z' });
    const { sent } = await change(ruled(lateEvening, 'FREQ=DAILY;UNTIL=22000101T000000Z'), { start: '2027-01-07' });
    assert.equal(property(sent, 'RRULE'), 'RRULE:FREQ=DAILY;UNTIL=22000101T000000Z');
  });

  it('counts the dates off the listing as all of them once a year of steps has none', async () => {
    // Brisbane's clocks last changed on 1 March 1992. A daily series can be stepped for 36,601
    // days, so these two end 366 days and 365 days after the last date that differs.
    setDefaultTimezone('Australia/Brisbane');
    try {
      const startsOn = (daysPast: number) => new Date(Date.UTC(1992, 1, 29) + (daysPast - 36_600) * 86_400_000).toISOString().slice(0, 10);
      const othersFor = async (daysPast: number) => {
        const date = startsOn(daysPast);
        return (await plan(ruled(swapped(UTC, { DTSTART: `DTSTART:${date.replace(/-/g, '')}T133000Z` }), 'FREQ=DAILY;UNTIL=21000101T000000Z'), { start: date }))?.switched?.otherDates;
      };
      const [year, less] = [await othersFor(366), await othersFor(365)];
      assert.ok(year!.count > 0);
      assert.deepEqual([year!.atLeast, less!.atLeast], [undefined, true]);
    } finally {
      setDefaultTimezone(SYDNEY);
    }
  });
});

it('an all-day series given times ends on the last day its rule names, a space after that aside', async () => {
  const { sent } = await change(ruled(CAMP, 'FREQ=WEEKLY;UNTIL=20270601 '), { start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00' });
  assert.equal(property(sent, 'RRULE'), 'RRULE:FREQ=WEEKLY;UNTIL=20270601T135959Z');
});

describe('a deleted occurrence whose date the moved series still has', () => {
  it('is told where the series is moved to other days of the month', async () => {
    const monthly = ruled(swapped(CAMP, { DTSTART: 'DTSTART;VALUE=DATE:20270115' }), 'FREQ=MONTHLY;COUNT=12', 'EXDATE;VALUE=DATE:20270415');
    assert.deepEqual((await plan(monthly, { start: '2027-02-04', moveSeriesTo: true }))?.move?.undeleted, ['2027-04-15']);
  });

  it('is told where it was the last one, for a series with no zone', async () => {
    const block = ruled(FLOATING, 'FREQ=WEEKLY;UNTIL=20270128T235959Z', 'EXDATE:20270128T200000');
    assert.deepEqual((await plan(block, { start: '2027-01-14T20:00:00', moveSeriesTo: true }))?.move?.undeleted, ['2027-01-28T20:00:00']);
  });

  it('is told in the first century', async () => {
    const block = ruled(swapped(CAMP, { DTSTART: 'DTSTART;VALUE=DATE:00500106' }), 'FREQ=WEEKLY;UNTIL=00500127T000000Z', 'EXDATE;VALUE=DATE:00500127');
    assert.deepEqual((await plan(block, { start: '0050-01-13', moveSeriesTo: true }))?.move?.undeleted, ['0050-01-27']);
  });

  it('is told where it moves to another time on the last date', async () => {
    const block = ruled(swapped(SERIES, { EXDATE: at('EXDATE', '20270121T100000') }), 'FREQ=MONTHLY;BYMONTHDAY=7');
    const fields = { start: '2027-01-08T09:00:00', moveSeriesTo: true, recurrenceRule: { frequency: 'weekly', count: 3 } };
    assert.deepEqual((await plan(block, fields))?.move?.undeleted, ['2027-01-21T10:00:00']);
  });
});

describe('how many occurrences a move leaves a series', () => {
  it('is told for a rule stored after a space', async () => {
    assert.deepEqual((await plan(ruled(CAMP, ' FREQ=WEEKLY;UNTIL=20270128T000000Z'), { start: '2027-01-14', moveSeriesTo: true }))?.move?.fewer, { before: 4, after: 3, until: '2027-01-28' });
  });

  it('is not told where the rule ended before the old start', async () => {
    const shift = await plan(ruled(UTC, 'FREQ=WEEKLY;UNTIL=20270106T213000Z'), { start: '2027-01-07T08:00:00' });
    assert.ok(shift);
    assert.equal(shift.recount, undefined);
  });

  it('is not told where the new last one is too far on to step to', async () => {
    const last = new Date(Date.UTC(2027, 0, 7) + 36_600 * 86_400_000).toISOString().slice(0, 10).replace(/-/g, '');
    const move = (await plan(ruled(CAMP, `FREQ=DAILY;UNTIL=${last}`), { start: '2027-01-06', moveSeriesTo: true }))?.move;
    assert.ok(move);
    assert.deepEqual([move.fewer, move.more], [undefined, undefined]);
  });
});
