import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { MAX_RECURRENCE_STEPS, byDayAfterMove, endsBeforeStart, lastOccurrence, menuRuleProblem, occurrencePosition, occurrencesAt } from './recurrence-step.js';
import type { SeriesStart } from './recurrence-step.js';
import type { CalendarRecurrenceRule } from './caldav-client.js';

const SYDNEY = 'Australia/Sydney';
const last = (rule: CalendarRecurrenceRule, at: SeriesStart) => {
  const result = lastOccurrence(rule, at);
  return result.kind === 'last' ? [result.start, result.position] : result.kind;
};
/** Every occurrence's start, by asking for the last one of ever higher counts. */
const starts = (rule: CalendarRecurrenceRule, at: SeriesStart, n: number) =>
  Array.from({ length: n }, (_, i) => (last({ ...rule, count: i + 1 }, at) as [string, number])[0]);

describe('a rule after its series moves to another date', () => {
  // 1 February 2027 is a Monday, and 1 to 7 February one of each weekday.
  const WEEK = ['monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday'];
  const SECOND = [['monday', 'wednesday', 'friday'], ['tuesday', 'thursday'], ['monday', 'wednesday', 'friday'], ['tuesday', 'thursday'],
    ['monday', 'wednesday', 'friday'], ['saturday', 'sunday'], ['saturday', 'sunday']];
  const feb = (i: number) => `2027-02-0${i + 1}`;
  const weekly = (byDay: string[] | undefined, from: string, to: string) => byDayAfterMove({ frequency: 'weekly', byDay }, from, to);
  const monthly = (byDay: string | undefined, from: string, to: string) => byDayAfterMove({ frequency: 'monthly', byDay: byDay === undefined ? undefined : [byDay] }, from, to);

  it('a weekly rule with no weekday named, a daily, a yearly and a monthly one on the day of the month stay', () => {
    for (const frequency of ['daily', 'weekly', 'monthly', 'yearly']) assert.equal(byDayAfterMove({ frequency }, feb(0), feb(3)), undefined, frequency);
  });

  it('the second weekly choice becomes the second one of the new weekday, from and to every weekday', () => {
    for (const [i, from] of SECOND.entries()) {
      for (const [j, to] of SECOND.entries()) assert.deepEqual(weekly(from, feb(i), j === i ? '2027-02-15' : feb(j)), j === i ? SECOND[0] : to, `${WEEK[i]} to ${WEEK[j]}`);
    }
  });

  it('Monday to Friday stays from any of those days to another, and is dropped at the weekend', () => {
    for (const i of [0, 1, 2, 3, 4]) {
      for (const j of [0, 1, 2, 3, 4]) assert.deepEqual(weekly(WEEK.slice(0, 5), feb(i), feb(j)), WEEK.slice(0, 5), `${i} ${j}`);
      for (const j of [5, 6]) assert.equal(weekly(WEEK.slice(0, 5), feb(i), feb(j)), undefined, `${i} ${j}`);
    }
  });

  it('any other weekly set keeps its days and gains the new one, a single named day included', () => {
    assert.deepEqual(weekly(['monday', 'wednesday', 'thursday'], feb(2), feb(4)), ['monday', 'wednesday', 'thursday', 'friday']);
    assert.deepEqual(weekly(['tuesday'], feb(1), feb(3)), ['tuesday', 'thursday']);
    assert.deepEqual(weekly(['sunday', 'friday'], feb(4), feb(0)), ['monday', 'friday', 'sunday']);
    assert.deepEqual(weekly(['tuesday'], feb(1), '2027-02-09'), ['tuesday'], 'a day it has already');
    // The second choice of another weekday is not one of this start's.
    assert.deepEqual(weekly(['monday', 'tuesday', 'thursday'], feb(0), feb(2)), ['monday', 'tuesday', 'wednesday', 'thursday']);
  });

  it('an ordinal weekday becomes the new date\'s own, up to the 5th', () => {
    for (const [to, expected] of [['2027-01-26', '4th tuesday'], ['2027-01-29', '5th friday'], ['2027-02-01', '1st monday'], ['2027-02-07', '1st sunday'],
      ['2027-02-08', '2nd monday'], ['2027-02-14', '2nd sunday'], ['2027-02-15', '3rd monday'], ['2027-02-28', '4th sunday']]) {
      assert.deepEqual(monthly('2nd tuesday', '2027-01-12', to), [expected], to);
    }
    assert.deepEqual(monthly('5th friday', '2027-01-29', '2027-02-22'), ['4th monday']);
  });

  it('the last of a weekday stays the last where the new date is one, and is the day of the month elsewhere', () => {
    assert.deepEqual(monthly('last tuesday', '2027-01-26', '2027-01-28'), ['last thursday']);
    assert.equal(monthly('last tuesday', '2027-01-26', '2027-01-21'), undefined);
    assert.deepEqual(monthly('last tuesday', '2027-01-26', '2027-01-25'), ['last monday']);
    assert.equal(monthly('last tuesday', '2027-01-26', '2027-01-24'), undefined);
    assert.deepEqual(monthly('last tuesday', '2027-01-26', '2027-02-22'), ['last monday']);
  });

  it('a new time on the same date changes nothing', () => {
    assert.deepEqual(byDayAfterMove({ frequency: 'weekly', byDay: ['friday', 'monday'] }, '2027-02-01T09:00:00', '2027-02-01T11:00:00'), ['friday', 'monday']);
  });

  it('is known to end before its start, by the date or by the instant', () => {
    const at = { start: '2027-02-06T09:00:00', zone: SYDNEY };
    assert.equal(endsBeforeStart({ frequency: 'weekly', until: '2027-02-05T23:59:59' }, at), true);
    assert.equal(endsBeforeStart({ frequency: 'weekly', until: '2027-02-06' }, at), false);
    assert.equal(endsBeforeStart({ frequency: 'weekly', count: 1 }, at), false);
    assert.equal(endsBeforeStart({ frequency: 'weekly', until: '2027-02-05' }, { start: '2027-02-06' }), true);
  });
});

describe('the menu-rule stepper', () => {
  describe('lastOccurrence, by count', () => {
    it('counts the start as occurrence 1', () => {
      assert.deepEqual(last({ frequency: 'daily', count: 1 }, { start: '2027-03-10' }), ['2027-03-10', 1]);
      assert.deepEqual(last({ frequency: 'daily', count: 3 }, { start: '2027-03-10' }), ['2027-03-12', 3]);
    });

    it('keeps the form of the start: a date, a floating clock, a clock in a zone', () => {
      assert.deepEqual(last({ frequency: 'daily', interval: 30, count: 2 }, { start: '2027-03-10' }), ['2027-04-09', 2]);
      assert.deepEqual(last({ frequency: 'daily', interval: 30, count: 2 }, { start: '2027-03-10T09:00:00' }), ['2027-04-09T09:00:00', 2]);
      // Sydney's clocks go back on 4 April 2027; adding 24-hour days would give 08:00.
      assert.deepEqual(last({ frequency: 'daily', interval: 30, count: 2 }, { start: '2027-03-10T09:00:00', zone: SYDNEY }), ['2027-04-09T09:00:00', 2]);
    });

    it('steps weeks on the start\'s weekday, and on a set of weekdays in calendar order', () => {
      assert.deepEqual(starts({ frequency: 'weekly' }, { start: '2027-03-10' }, 3), ['2027-03-10', '2027-03-17', '2027-03-24']);
      // Wednesday start: the Monday of its own week is before it.
      assert.deepEqual(starts({ frequency: 'weekly', byDay: ['friday', 'monday', 'wednesday', 'monday'] }, { start: '2027-03-10' }, 5),
        ['2027-03-10', '2027-03-12', '2027-03-15', '2027-03-17', '2027-03-19']);
    });

    it('skips whole Monday-to-Sunday weeks on a weekly interval', () => {
      // Sunday 14 March ends its week, so the next Saturday and Sunday are those of the week after next.
      assert.deepEqual(starts({ frequency: 'weekly', interval: 2, byDay: ['saturday', 'sunday'] }, { start: '2027-03-14' }, 4),
        ['2027-03-14', '2027-03-27', '2027-03-28', '2027-04-10']);
    });

    it('skips the months that lack the start\'s day', () => {
      assert.deepEqual(starts({ frequency: 'monthly' }, { start: '2027-01-31' }, 5),
        ['2027-01-31', '2027-03-31', '2027-05-31', '2027-07-31', '2027-08-31']);
      assert.deepEqual(starts({ frequency: 'monthly', interval: 11 }, { start: '2027-12-30' }, 3), ['2027-12-30', '2028-11-30', '2029-10-30']);
    });

    it('skips the years that lack 29 February, a century year included', () => {
      assert.deepEqual(starts({ frequency: 'yearly' }, { start: '2092-02-29' }, 3), ['2092-02-29', '2096-02-29', '2104-02-29']);
      assert.deepEqual(starts({ frequency: 'yearly', interval: 3 }, { start: '2028-02-29' }, 2), ['2028-02-29', '2040-02-29']);
      assert.deepEqual(starts({ frequency: 'yearly', interval: 2 }, { start: '2027-03-10' }, 2), ['2027-03-10', '2029-03-10']);
    });

    it('steps from each weekday', () => {
      for (const [i, day] of ['monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday'].entries()) {
        assert.deepEqual(starts({ frequency: 'weekly', byDay: [day] }, { start: `2027-03-0${i + 1}` }, 2), [`2027-03-0${i + 1}`, `2027-03-${String(i + 8).padStart(2, '0')}`]);
      }
    });

    it('finds an ordinal weekday and the last one of each month', () => {
      assert.deepEqual(starts({ frequency: 'monthly', byDay: ['3rd tuesday'] }, { start: '2027-02-16' }, 4),
        ['2027-02-16', '2027-03-16', '2027-04-20', '2027-05-18']);
      assert.deepEqual(starts({ frequency: 'monthly', byDay: ['last friday'] }, { start: '2027-01-29' }, 4),
        ['2027-01-29', '2027-02-26', '2027-03-26', '2027-04-30']);
      assert.deepEqual(starts({ frequency: 'monthly', byDay: ['1st monday'] }, { start: '2027-02-01' }, 3), ['2027-02-01', '2027-03-01', '2027-04-05']);
      assert.deepEqual(starts({ frequency: 'monthly', byDay: ['last sunday'] }, { start: '2027-01-31' }, 2), ['2027-01-31', '2027-02-28']);
    });

    it('finds the 5th of a weekday, skipping the months that have four', () => {
      assert.deepEqual(starts({ frequency: 'monthly', byDay: ['5th friday'] }, { start: '2027-01-29' }, 4),
        ['2027-01-29', '2027-04-30', '2027-07-30', '2027-10-29']);
      assert.deepEqual(last({ frequency: 'monthly', byDay: ['5th friday'], until: '2027-07-29' }, { start: '2027-01-29' }), ['2027-04-30', 2]);
      assert.deepEqual(occurrencePosition({ frequency: 'monthly', byDay: ['5th friday'] }, { start: '2027-01-29' }, '2027-02-26'), { kind: 'not-an-occurrence' });
    });

    it('steps dates before 1970, whose weekdays count back from it', () => {
      assert.deepEqual(starts({ frequency: 'weekly', byDay: ['sunday', 'monday'] }, { start: '1969-12-22T09:00:00' }, 3),
        ['1969-12-22T09:00:00', '1969-12-28T09:00:00', '1969-12-29T09:00:00']);
    });
  });

  describe('lastOccurrence, by until', () => {
    it('includes an occurrence at until itself, and not one a second later', () => {
      const at = { start: '2027-03-10T09:00:00', zone: SYDNEY };
      assert.deepEqual(last({ frequency: 'daily', until: '2027-03-12T09:00:00' }, at), ['2027-03-12T09:00:00', 3]);
      assert.deepEqual(last({ frequency: 'daily', until: '2027-03-12T08:59:59' }, at), ['2027-03-11T09:00:00', 2]);
      assert.deepEqual(last({ frequency: 'daily', until: '2027-03-11T22:00:00Z' }, at), ['2027-03-12T09:00:00', 3]);
      assert.deepEqual(last({ frequency: 'daily', until: '2027-03-11T21:59:59Z' }, at), ['2027-03-11T09:00:00', 2]);
    });

    it('takes a date as its whole day on the series\' clock, and as a date on an all-day series', () => {
      assert.deepEqual(last({ frequency: 'daily', until: '2027-03-12' }, { start: '2027-03-10T23:59:59', zone: SYDNEY, untilZone: 'UTC' }), ['2027-03-12T23:59:59', 3]);
      assert.deepEqual(last({ frequency: 'daily', until: '2027-03-12' }, { start: '2027-03-10' }), ['2027-03-12', 3]);
      assert.deepEqual(last({ frequency: 'daily', until: '2027-03-12' }, { start: '2027-03-10T00:00:00' }), ['2027-03-12T00:00:00', 3]);
      assert.deepEqual(last({ frequency: 'daily', until: '2027-03-10' }, { start: '2027-03-10' }), ['2027-03-10', 1]);
    });

    it('reads a plain until in the zone it is shown in, not the event\'s', () => {
      // 09:00 in Sydney on 12 March is 17:00 on the 11th in New York (UTC-5 until 14 March).
      const at = { start: '2027-03-10T09:00:00', zone: SYDNEY, untilZone: 'America/New_York' };
      assert.deepEqual(last({ frequency: 'daily', until: '2027-03-11T17:00:00' }, at), ['2027-03-12T09:00:00', 3]);
      assert.deepEqual(last({ frequency: 'daily', until: '2027-03-11T16:59:59' }, at), ['2027-03-11T09:00:00', 2]);
    });

    it('compares a floating series\' clock with a plain until, whatever the zone', () => {
      assert.deepEqual(last({ frequency: 'daily', until: '2027-03-12T09:00:00' }, { start: '2027-03-10T09:00:00' }), ['2027-03-12T09:00:00', 3]);
      const at = { start: '2027-03-10T09:00:00', untilZone: 'America/New_York' };
      assert.deepEqual(last({ frequency: 'daily', until: '2027-03-12T09:00:00' }, at), ['2027-03-12T09:00:00', 3]);
      const problem = 'must be a real date, or a date and time with no Z or offset, because the times of this event have no time zone';
      assert.deepEqual(menuRuleProblem({ frequency: 'daily', until: '2027-03-12T14:00:00Z' }, at), { part: 'until', problem });
    });

    it('decides by instant beside a clock change', () => {
      // Sydney skips 02:00-03:00 on 3 October 2027, so that day's 02:30 falls at 03:30.
      const skipped = { start: '2027-10-01T02:30:00', zone: SYDNEY };
      assert.deepEqual(last({ frequency: 'daily', until: '2027-10-03T03:15:00' }, skipped), ['2027-10-02T02:30:00', 2]);
      assert.deepEqual(last({ frequency: 'daily', until: '2027-10-03T03:30:00' }, skipped), ['2027-10-03T02:30:00', 3]);
      // It repeats 02:00-03:00 on 4 April 2027: 02:45 is its first pass, before the second 02:15.
      const repeated = { start: '2027-04-03T02:45:00', zone: SYDNEY };
      assert.deepEqual(last({ frequency: 'daily', until: '2027-04-04T02:15:00+10:00' }, repeated), ['2027-04-04T02:45:00', 2]);
    });
  });

  it('answers forever for a rule with neither', () => {
    assert.equal(last({ frequency: 'monthly', interval: 3 }, { start: '2027-03-10' }), 'forever');
  });

  describe('its bound', () => {
    it('finishes a rule of exactly the step limit, by count and by until, and gives up one past it', () => {
      assert.equal(MAX_RECURRENCE_STEPS, 36_601);
      const at = { start: '2027-01-01' };
      const end = new Date(Date.UTC(2027, 0, MAX_RECURRENCE_STEPS)).toISOString().slice(0, 10);
      const after = new Date(Date.UTC(2027, 0, MAX_RECURRENCE_STEPS + 1)).toISOString().slice(0, 10);
      assert.deepEqual(last({ frequency: 'daily', count: MAX_RECURRENCE_STEPS }, at), [end, MAX_RECURRENCE_STEPS]);
      assert.deepEqual(last({ frequency: 'daily', until: end }, at), [end, MAX_RECURRENCE_STEPS]);
      assert.equal(last({ frequency: 'daily', count: MAX_RECURRENCE_STEPS + 1 }, at), 'limit');
      assert.equal(last({ frequency: 'daily', until: after }, at), 'limit');
      assert.deepEqual(occurrencePosition({ frequency: 'daily' }, at, end), { kind: 'position', position: MAX_RECURRENCE_STEPS });
      assert.deepEqual(occurrencePosition({ frequency: 'daily' }, at, after), { kind: 'limit' });
    });

    it('counts a skipped month as a step', () => {
      // 54,000 months, of which only the 31,500 with a 31st are occurrences.
      assert.equal(last({ frequency: 'monthly', until: '9999-12-31' }, { start: '5500-01-31' }), 'limit');
    });

    it('answers limit for a count that runs past the year 9999, and the true end for an until in it', () => {
      assert.equal(last({ frequency: 'yearly', count: 3 }, { start: '9998-03-10' }), 'limit');
      assert.equal(last({ frequency: 'monthly', count: 2 }, { start: '9999-12-10' }), 'limit');
      assert.equal(last({ frequency: 'weekly', byDay: ['friday', 'saturday'], count: 2 }, { start: '9999-12-31' }), 'limit');
      assert.deepEqual(last({ frequency: 'daily', count: 1 }, { start: '9999-12-31' }), ['9999-12-31', 1]);
      assert.deepEqual(last({ frequency: 'yearly', until: '9999-12-31' }, { start: '9998-03-10' }), ['9999-03-10', 2]);
      assert.deepEqual(last({ frequency: 'weekly', byDay: ['friday', 'saturday'], until: '9999-12-31' }, { start: '9999-12-31' }), ['9999-12-31', 1]);
      assert.deepEqual(occurrencePosition({ frequency: 'yearly' }, { start: '9998-03-10' }, '9999-12-31'), { kind: 'not-an-occurrence' });
    });

    it('returns quickly on hostile input', () => {
      const huge = 999_999_999;
      const at = { start: '2027-03-10T09:00:00', zone: SYDNEY };
      const rules: CalendarRecurrenceRule[] = ['daily', 'weekly', 'monthly', 'yearly'].flatMap(frequency => [
        { frequency, count: huge },
        { frequency, interval: huge, count: huge },
        { frequency, interval: Number.MAX_SAFE_INTEGER, count: Number.MAX_SAFE_INTEGER },
        { frequency, until: '9999-12-31T23:59:59Z' },
        { frequency, interval: huge, until: '9999-12-31' },
        { frequency },
      ]);
      const began = performance.now();
      for (const rule of rules) {
        lastOccurrence(rule, at);
        occurrencePosition(rule, at, '9999-12-31T09:00:00');
      }
      const each = (performance.now() - began) / (rules.length * 2);
      assert.ok(each < 250, `${each} ms a call`);
      assert.equal(last(rules[0], at), 'limit');
      assert.equal(last(rules[1], at), 'limit');
      assert.deepEqual(last(rules[4], at), ['2027-03-10T09:00:00', 1]);
    });
  });

  describe('occurrencePosition', () => {
    it('gives the 1-based position, and says when a date is not an occurrence', () => {
      const rule = { frequency: 'monthly' };
      const at = { start: '2027-01-31' };
      assert.deepEqual(occurrencePosition(rule, at, '2027-01-31'), { kind: 'position', position: 1 });
      assert.deepEqual(occurrencePosition(rule, at, '2027-05-31'), { kind: 'position', position: 3 });
      for (const no of ['2027-04-30', '2026-12-31', '2027-05-31T00:00:00', '2027-05-31T00:00:00Z', '2027-02-31', 'soon']) {
        assert.deepEqual(occurrencePosition(rule, at, no), { kind: 'not-an-occurrence' }, no);
      }
    });

    it('stops at the rule\'s own end', () => {
      const at = { start: '2027-03-10' };
      assert.deepEqual(occurrencePosition({ frequency: 'daily', count: 3 }, at, '2027-03-12'), { kind: 'position', position: 3 });
      assert.deepEqual(occurrencePosition({ frequency: 'daily', count: 3 }, at, '2027-03-13'), { kind: 'not-an-occurrence' });
      assert.deepEqual(occurrencePosition({ frequency: 'daily', until: '2027-03-12' }, at, '2027-03-13'), { kind: 'not-an-occurrence' });
    });

    it('matches a clock, or an instant where the series has a zone', () => {
      const at = { start: '2027-10-01T02:30:00', zone: SYDNEY };
      const rule = { frequency: 'daily' };
      assert.deepEqual(occurrencePosition(rule, at, '2027-10-02T02:30:00'), { kind: 'position', position: 2 });
      assert.deepEqual(occurrencePosition(rule, at, '2027-10-02T02:31:00'), { kind: 'not-an-occurrence' });
      assert.deepEqual(occurrencePosition(rule, at, '2027-10-01T16:30:00Z'), { kind: 'position', position: 2 });
      assert.deepEqual(occurrencePosition(rule, at, '2027-10-02'), { kind: 'not-an-occurrence' });
      assert.deepEqual(occurrencePosition(rule, at, '2027-02-30T02:30:00'), { kind: 'not-an-occurrence' });
      assert.deepEqual(occurrencePosition(rule, at, 'soon'), { kind: 'not-an-occurrence' });
      // The skipped 02:30 of 3 October is shown, and answered, at 03:30.
      assert.deepEqual(occurrencePosition(rule, at, '2027-10-03T03:30:00'), { kind: 'position', position: 3 });
      assert.deepEqual(occurrencePosition(rule, at, '2027-10-03T02:30:00'), { kind: 'position', position: 3 });
      assert.deepEqual(occurrencePosition(rule, at, '2027-10-04T02:30:00'), { kind: 'position', position: 4 });
      const floating = { start: '2027-10-01T02:30:00' };
      assert.deepEqual(occurrencePosition(rule, floating, '2027-10-03T02:30:00'), { kind: 'position', position: 3 });
      assert.deepEqual(occurrencePosition(rule, floating, '2027-10-03T03:30:00'), { kind: 'not-an-occurrence' });
    });
  });

  describe('menuRuleProblem', () => {
    const at = { start: '2027-03-10T09:00:00', zone: SYDNEY }; // a Wednesday, the 2nd of its month

    it('passes every shape the menu writes', () => {
      for (const rule of [
        { frequency: 'daily' }, { frequency: 'weekly', interval: 2 }, { frequency: 'yearly', count: 5 },
        { frequency: 'weekly', byDay: ['monday', 'wednesday'], until: '2027-06-30' },
        { frequency: 'monthly', byDay: ['2nd wednesday'], until: '2027-06-30T09:00:00+10:00' },
        { frequency: 'monthly', interval: undefined, byMonth: undefined },
      ]) assert.equal(menuRuleProblem(rule, at), undefined, JSON.stringify(rule));
      for (const byDay of ['4th friday', 'last friday']) {
        assert.equal(menuRuleProblem({ frequency: 'monthly', byDay: [byDay] }, { start: '2027-02-26' }), undefined, byDay);
      }
    });

    it('names the part that is outside, on every one', () => {
      const cases: Array<[string, Partial<CalendarRecurrenceRule>]> = [
        ['frequency', { frequency: 'hourly' }], ['frequency', { frequency: 'WEEKLY' }],
        ['interval', { interval: 0 }], ['interval', { interval: 1.5 }], ['interval', { interval: Infinity }],
        ['count', { count: 0 }], ['count', { count: NaN }], ['count', { count: 2, until: '2027-06-30' }],
        ['until', { until: '2027-03-09' }], ['until', { until: '2027-03-10T08:59:59' }], ['until', { until: '2027-02-30' }],
        ['until', { until: '2027-06-30T24:00:00Z' }], ['until', { until: 'June' }], ['until', { until: '2027-06-30T09:00' }],
        ['until', { until: '2027-06-30T09:00:00+10:00 ' }], ['until', { until: '2027-06-30T09:00:00.5Z' }],
        ['byDay', { byDay: ['wednesday'] }], ['byDay', { frequency: 'yearly', byDay: ['2nd wednesday'] }],
        ['byDay', { frequency: 'weekly', byDay: [] }], ['byDay', { frequency: 'weekly', byDay: ['monday'] }],
        ['byDay', { frequency: 'weekly', byDay: ['wednesday', '1st monday'] }],
        ['byDay', { frequency: 'monthly', byDay: ['wednesday'] }], ['byDay', { frequency: 'monthly', byDay: ['1st wednesday'] }],
        ['byDay', { frequency: 'monthly', byDay: ['5th wednesday'] }], ['byDay', { frequency: 'monthly', byDay: ['4th-last wednesday'] }],
        ['byDay', { frequency: 'monthly', byDay: ['2nd wednesday', '3rd wednesday'] }],
        ['byMonth', { byMonth: ['march'] }], ['byMonthDay', { byMonthDay: [10] }], ['byYearDay', { byYearDay: [1] }],
        ['byWeekNo', { byWeekNo: [1] }], ['byHour', { byHour: [9] }], ['byMinute', { byMinute: [0] }], ['bySecond', { bySecond: [0] }],
        ['bySetPosition', { bySetPosition: [1] }], ['firstDayOfWeek', { firstDayOfWeek: 'sunday' }],
        ['rscale', { rscale: 'gregorian' }], ['skip', { skip: 'omit' }],
      ];
      for (const [part, rule] of cases) {
        assert.equal(menuRuleProblem({ frequency: 'daily', ...rule }, at)?.part, part, JSON.stringify(rule));
      }
    });

    it('says why, in words that follow the part\'s name', () => {
      const why = (rule: Partial<CalendarRecurrenceRule>, start: SeriesStart = at) => {
        const found = menuRuleProblem({ frequency: 'daily', ...rule }, start);
        return `${found?.part} ${found?.problem}`;
      };
      assert.equal(why({}, { start: 'soon' }), 'start must be a real date, or a date and time with no Z or offset');
      assert.equal(why({}, { ...at, zone: 'Example/Nowhere' }), 'start is in a time zone this server cannot read');
      assert.equal(why({ frequency: 'hourly' }), 'frequency must be daily, weekly, monthly or yearly');
      assert.equal(why({ byHour: [9] }), 'byHour is not supported');
      assert.equal(why({ interval: 0 }), 'interval must be a whole number of 1 or more');
      assert.equal(why({ frequency: 'weekly', byDay: ['1st monday'] }), 'byDay must list weekdays by name, such as "monday", on a weekly rule');
      assert.equal(why({ frequency: 'weekly', byDay: ['monday'] }), 'byDay must include the weekday of the start');
      assert.equal(why({ frequency: 'monthly', byDay: ['monday'] }),
        'byDay must be one weekday from "1st" to "5th" or "last", such as "2nd tuesday", on a monthly rule');
      assert.equal(why({ frequency: 'monthly', byDay: ['6th monday'] }),
        'byDay must be one weekday from "1st" to "5th" or "last", such as "2nd tuesday", on a monthly rule');
      assert.equal(why({ frequency: 'monthly', byDay: ['5th wednesday'] }), 'byDay must be the weekday of the month the start falls on');
      assert.equal(why({ frequency: 'monthly', byDay: ['1st monday'] }), 'byDay must be the weekday of the month the start falls on');
      assert.equal(why({ byDay: ['monday'] }), 'byDay is supported only on a weekly or monthly rule');
      assert.equal(why({ count: 2, until: '2027-06-30' }), 'count cannot be given together with until');
      assert.equal(why({ count: 0 }), 'count must be a whole number of 1 or more');
      assert.equal(why({ until: 'June' }), 'until must be a real date, or a date and time');
      assert.equal(why({ until: '2027-06-30T09:00:00' }, { start: '2027-03-10' }), 'until must be a real date');
      assert.equal(why({ until: '2027-03-09' }), 'until is before the start');
    });

    it('takes no instant for until where nothing says which zone the series is in', () => {
      assert.equal(menuRuleProblem({ frequency: 'daily', until: '2027-06-30T09:00:00Z' }, { start: '2027-03-10T09:00:00' })?.part, 'until');
    });

    it('names the part, and never throws, for a value of any other type', () => {
      const wrong: unknown[] = [null, 5, NaN, 10n, true, '', 'monday', Symbol('x'), {}, [], [null], [5], [['2nd wednesday']], [['wednesday']], new Array(1), () => 1];
      const check = (rule: Record<string, unknown>, part: string) => {
        const found = menuRuleProblem(rule as unknown as CalendarRecurrenceRule, at);
        assert.equal(found?.part, part, `${String(rule.frequency)} ${part}`);
      };
      for (const value of wrong) {
        check({ frequency: value }, 'frequency');
        for (const frequency of ['daily', 'weekly', 'monthly', 'yearly']) {
          check({ frequency, byDay: value }, 'byDay');
          check({ frequency, until: value }, 'until');
          if (value !== 5) {
            check({ frequency, interval: value }, 'interval');
            check({ frequency, count: value }, 'count');
          }
        }
      }
    });

    it('reports an offset out of range in until', () => {
      for (const offset of ['+24:30', '+10:60', '+99:99', '-24:00']) {
        assert.equal(menuRuleProblem({ frequency: 'daily', until: `2027-06-30T09:00:00${offset}` }, at)?.part, 'until', offset);
        assert.deepEqual(occurrencePosition({ frequency: 'daily' }, at, `2027-06-30T09:00:00${offset}`), { kind: 'not-an-occurrence' }, offset);
      }
      assert.equal(menuRuleProblem({ frequency: 'daily', until: '2027-06-30T09:00:00+23:59' }, at), undefined);
    });

    it('reports a start or a zone it cannot read', () => {
      for (const start of ['2027-02-30', '2027-03-10T09:00:00Z', '2027-03-10T24:00:00', '']) {
        assert.equal(menuRuleProblem({ frequency: 'daily' }, { start })?.part, 'start', start);
      }
      assert.equal(menuRuleProblem({ frequency: 'daily' }, { ...at, zone: 'Example/Nowhere' })?.part, 'start');
      assert.equal(menuRuleProblem({ frequency: 'daily' }, { ...at, untilZone: 'Example/Nowhere' })?.part, 'start');
    });

    it('is enforced by the steppers, on the rules that hung an earlier expander (#93)', () => {
      for (const rule of [
        { frequency: 'daily', byHour: [9], byMinute: [0], bySecond: [0, 1, 2] },
        { frequency: 'weekly', byDay: ['wednesday'], byHour: [9, 10], bySecond: [0] },
        { frequency: 'monthly', byMonthDay: [1, 2, 3], byHour: [1] },
        { frequency: 'daily', byMonth: ['february'], byMonthDay: [30] },
      ]) {
        assert.throws(() => lastOccurrence(rule, at), /was not checked before it was stepped/);
        assert.throws(() => occurrencePosition(rule, at, at.start), /was not checked before it was stepped/);
      }
    });
  });
});

describe('the occurrences a rule gives at a set of instants', () => {
  const utc = (text: string) => Date.parse(`${text}Z`);

  it('are the ones it gives one at a time, in a zone, with none, and for dates', () => {
    const sydney = { start: '2027-10-01T02:30:00', zone: SYDNEY };
    const rule = { frequency: 'daily', count: 5 };
    // 3 October 2027 skips 2:00 to 3:00, so that day's is at 3:30.
    const asked: Array<[string, 'occurrence' | 'none']> = [
      ['2027-09-30T16:30:00', 'occurrence'], ['2027-10-02T16:30:00', 'occurrence'], ['2027-10-03T15:30:00', 'occurrence'], ['2027-10-02T15:30:00', 'none'],
      ['2027-10-05T15:30:00', 'none'], ['2027-09-29T16:30:00', 'none'],
    ];
    const given = occurrencesAt(rule, sydney, asked.map(([at]) => utc(at)));
    for (const [at, is] of asked) {
      assert.equal(given(utc(at)), is, at);
      assert.equal(occurrencePosition(rule, sydney, `${at}Z`).kind, is === 'occurrence' ? 'position' : 'not-an-occurrence', at);
    }
    const floating = occurrencesAt(rule, { start: '2027-10-01T02:30:00' }, [utc('2027-10-03T02:30:00'), utc('2027-10-03T03:30:00')]);
    assert.deepEqual([floating(utc('2027-10-03T02:30:00')), floating(utc('2027-10-03T03:30:00'))], ['occurrence', 'none']);
    const days = occurrencesAt({ frequency: 'weekly' }, { start: '2027-10-01' }, [utc('2027-10-08T00:00:00'), utc('2027-10-08T01:00:00')]);
    assert.deepEqual([days(utc('2027-10-08T00:00:00')), days(utc('2027-10-08T01:00:00'))], ['occurrence', 'none']);
  });

  it('are not known past the most steps taken', () => {
    const near = Date.parse('2027-01-01') + 86_400_000 * (MAX_RECURRENCE_STEPS - 5);
    const [off, far] = [near + 3_600_000, near + 86_400_000 * 10];
    const given = occurrencesAt({ frequency: 'daily' }, { start: '2027-01-01' }, [off, near, far]);
    assert.deepEqual([given(near), given(off), given(far)], ['occurrence', 'none', 'limit']);
  });
});
