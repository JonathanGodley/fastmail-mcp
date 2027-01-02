// The offset a time zone definition stored on an event gives at a moment (#146).

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { definitionOffsetMs } from './caldav-zone-offset.js';

const HOUR = 3_600_000;

const part = (from: string, to: string, start: string, ...rest: string[]) =>
  ['BEGIN:STANDARD', `TZOFFSETFROM:${from}`, `TZOFFSETTO:${to}`, `DTSTART:${start}`, ...rest, 'END:STANDARD'].join('\n');

/** The moment a clock ten hours ahead of UTC shows, which is what the clock read before each change below. */
const clock = (local: string) => Date.parse(`${local}+10:00`);

/**
 * The offset in hours at `by`, of a zone put on +10 at `since` and on +11 by each change `rule`
 * makes: 11 says it made one between the two, 10 that it did not, undefined that it was not read.
 */
function hoursAt(rule: string, since: string, by: number, start = '20000101T020000'): number | undefined {
  const offset = definitionOffsetMs([part('+1000', '+1000', since), part('+1000', '+1100', start, `RRULE:${rule}`)].join('\n'), by);
  return offset === undefined ? undefined : offset / HOUR;
}

/** Whether `rule` changes the clocks at 02:00 on `day` of 2020, on that clock, and not a moment before. */
function assertChangesOn(day: string, rule: string): void {
  const at = clock(`2020-${day}T02:00:00`);
  assert.deepEqual([hoursAt(rule, '20200101T000000', at - 1), hoursAt(rule, '20200101T000000', at)], [10, 11], rule);
}

/** 8 March 2020, the second Sunday of that month. */
const MARCH = 'FREQ=YEARLY;BYMONTH=3;BYDAY=2SU';

describe('the offset a stored time zone definition gives', () => {
  it('counts the seconds an offset states, and takes one with a space after it', () => {
    const offsetOf = (to: string) => definitionOffsetMs(part('+0000', to, '20000101T000000'), Date.UTC(2026, 0, 1));
    assert.equal(offsetOf('+100430'), 10 * HOUR + 4 * 60_000 + 30_000);
    assert.equal(offsetOf('-1000 '), -10 * HOUR);
  });

  it('is not known where an offset is missing or is not one', () => {
    for (const to of ['x+1000', '+1000x', '+10']) assert.equal(definitionOffsetMs(part('+0000', to, '20000101T000000'), Date.UTC(2026, 0, 1)), undefined, to);
    const missing = part('+0000', '+1000', '20000101T000000').replace('TZOFFSETTO:+1000\n', '');
    assert.equal(definitionOffsetMs(missing, Date.UTC(2026, 0, 1)), undefined);
  });

  it('changes at the moment a yearly rule names, by weekday, by date or by both', () => {
    assertChangesOn('03-08', MARCH);
    for (const [day, name] of [['03-01', '1SU'], ['03-02', '1MO'], ['03-03', '1TU'], ['03-04', '1WE'], ['03-05', '1TH'], ['03-06', '1FR'], ['03-07', '1SA'], ['03-30', '-1MO']]) {
      assertChangesOn(day, `FREQ=YEARLY;BYMONTH=3;BYDAY=${name}`);
    }
    assertChangesOn('01-12', 'FREQ=YEARLY;BYMONTH=1;BYDAY=2SU');
    assertChangesOn('12-13', 'FREQ=YEARLY;BYMONTH=12;BYDAY=2SU');
    assertChangesOn('10-01', 'FREQ=YEARLY;BYMONTH=10;BYMONTHDAY=1');
    assertChangesOn('10-31', 'FREQ=YEARLY;BYMONTH=10;BYMONTHDAY=31');
    assertChangesOn('03-08', 'FREQ=YEARLY;BYMONTH=3;BYMONTHDAY=8,9,10,11,12,13,14;BYDAY=SU');
  });

  it('reads a rule with a space after it, a stated interval of one, or a first day of the week', () => {
    for (const rule of [`${MARCH} `, `${MARCH};INTERVAL=1`, `${MARCH};WKST=MO`]) assertChangesOn('03-08', rule);
  });

  it('is not known where a rule is not one day of one month a year', () => {
    const rules = [
      'FREQ=MONTHLY;BYMONTH=3;BYDAY=2SU', 'FREQ=YEARLY;BYMONTH=0;BYDAY=2SU', 'FREQ=YEARLY;BYMONTH=13;BYDAY=2SU',
      'FREQ=YEARLY;BYMONTH=3;BYDAY=12SU', 'FREQ=YEARLY;BYMONTH=3;BYDAY=2SU,3SU', 'FREQ=YEARLY;BYMONTH=3;BYDAY=2SU,3SU;BYMONTHDAY=8',
      'FREQ=YEARLY;BYMONTH=3', 'FREQ=YEARLY;BYMONTH=3;BYMONTHDAY=8,9',
      'FREQ=YEARLY;BYMONTH=3;BYMONTHDAY=0', 'FREQ=YEARLY;BYMONTH=3;BYMONTHDAY=32', 'FREQ=YEARLY;BYMONTH=3;BYMONTHDAY=-1',
    ];
    for (const rule of rules) assert.equal(hoursAt(rule, '20200101T000000', clock('2020-06-01T00:00:00')), undefined, rule);
  });

  it('is not known where the end of a rule is not a date or a time', () => {
    for (const until of ['', 'x20300101', '20300101x', '20300101T00', '2030']) {
      assert.equal(hoursAt(`${MARCH};UNTIL=${until}`, '20200101T000000', clock('2020-06-01T00:00:00')), undefined, until);
    }
  });

  describe('a rule that ends', () => {
    const inJune = (until: string, start?: string) => hoursAt(`${MARCH};UNTIL=${until}`, '20200101T000000', clock('2020-06-01T00:00:00'), start);

    it('on a date makes the change of that date, and none on the next', () => {
      assert.deepEqual([inJune('20200308'), inJune('20200307')], [11, 10]);
      // A change at midnight is the next date's.
      assert.deepEqual([inJune('20200308', '20000101T000000'), inJune('20200307', '20000101T000000')], [11, 10]);
    });

    it('at a time makes the change of that very second, on the clock from before it or in UTC', () => {
      const start = '20000101T023015';
      assert.deepEqual([inJune('20200308T023015', start), inJune('20200308T023014', start)], [11, 10]);
      assert.deepEqual([inJune('20200307T163015Z', start), inJune('20200307T163014Z', start)], [11, 10]);
    });
  });

  it('counts a rule\'s changes from the start of its part, the first in that same year', () => {
    assert.equal(hoursAt(MARCH, '20000201T000000', clock('2000-06-01T00:00:00')), 11);
    // The part starts in June, after the date its rule names in that year.
    assert.equal(hoursAt(MARCH, '20200101T000000', clock('2020-04-01T00:00:00'), '20200601T020000'), 10);
  });

  it('goes by the later of two days one rule gives in a year', () => {
    assert.equal(hoursAt('FREQ=YEARLY;BYMONTH=3;BYDAY=SU;BYMONTHDAY=1,8', '20200304T000000', clock('2020-06-01T00:00:00')), 11);
  });
});
