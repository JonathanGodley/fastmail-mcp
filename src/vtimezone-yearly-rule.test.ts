import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import {
  MAX_VTIMEZONE_SPAN_DAYS, findTransitions, generateVTimezone, yearlyZoneRule, type YearlyChange,
  type ZoneRule,
} from './vtimezone.js';
import { changesWritten, clockMs, firstWrong, unfold } from './testing/vtimezone-text.js';
import { resolveCalendarInstantMs, zoneOffsetMsAt } from './coerce.js';
import { observances, utc } from './testing/vtimezone-helpers.js';

describe('yearlyZoneRule', () => {
  const DAY_MS = 24 * 60 * 60 * 1000;
  const HOUR_MS = 60 * 60 * 1000;

  /**
   * The offset a rule gives at each instant, worked out here from the rule alone: every date a
   * change can fall on is tried, so nothing is shared with the arithmetic under test.
   */
  function offsetsByRule(rule: ZoneRule, fromMs: number, toMs: number): { onsets: number[]; at: (ms: number) => number } {
    if (rule.changes === undefined) return { onsets: [], at: () => rule.offsetMs };
    const all: Array<{ ms: number; before: number; after: number }> = [];
    for (let year = new Date(fromMs).getUTCFullYear() - 2; year <= new Date(toMs).getUTCFullYear() + 1; year++) {
      for (const change of rule.changes) {
        const days = [0, 1, 2, 3, 4, 5, 6].map(n => new Date(Date.UTC(year, change.month - 1, change.firstDay + n)))
          .filter(d => d.getUTCDay() === change.weekday);
        assert.equal(days.length, 1);
        assert.equal(days[0].getUTCMonth(), change.month - 1);
        all.push({ ms: days[0].getTime() + change.wallSecond * 1000 - change.fromOffsetMs, before: change.fromOffsetMs, after: change.toOffsetMs });
      }
    }
    all.sort((a, b) => a.ms - b.ms);
    all.slice(1).forEach((change, i) => assert.equal(change.before, all[i].after));
    let next = 0;
    return {
      onsets: all.map(change => change.ms).filter(ms => ms > fromMs && ms <= toMs),
      // Asked in ascending order only.
      at: ms => {
        while (next < all.length && all[next].ms <= ms) next++;
        return all[next - 1].after;
      },
    };
  }

  /** The first instant at which the rule and the runtime disagree. */
  function firstDisagreement(zone: string, rule: ZoneRule, fromMs: number, toMs: number): string | undefined {
    const { onsets, at } = offsetsByRule(rule, fromMs, toMs);
    const samples = [fromMs, toMs];
    for (let ms = fromMs; ms < toMs; ms += 7 * DAY_MS) samples.push(ms);
    for (const ms of onsets) samples.push(ms - 1000, ms);
    const wrong = samples.sort((a, b) => a - b).find(ms => at(ms) !== zoneOffsetMsAt(ms, zone));
    return wrong === undefined ? undefined : new Date(wrong).toISOString();
  }

  const FROM = utc('2027-01-01T00:00:00Z');
  const CENTURY_ON = FROM + MAX_VTIMEZONE_SPAN_DAYS * DAY_MS;
  const change = (month: number, weekday: number, firstDay: number, hour: number, from: number, to: number) =>
    ({ month, weekday, firstDay, wallSecond: hour * 3600, fromOffsetMs: from * HOUR_MS, toOffsetMs: to * HOUR_MS });

  for (const [zone, ...changes] of [
    ['Australia/Sydney', change(4, 0, 1, 3, 11, 10), change(10, 0, 1, 2, 10, 11)],
    ['America/New_York', change(3, 0, 8, 2, -5, -4), change(11, 0, 1, 2, -4, -5)],
    ['Europe/London', change(3, 0, 25, 1, 0, 1), change(10, 0, 25, 2, 1, 0)],
  ] as Array<[string, YearlyChange, YearlyChange]>) {
    it(`reads the same rule for ${zone} from an hour as from a century`, () => {
      assert.equal(firstDisagreement(zone, { changes }, FROM, CENTURY_ON), undefined, 'the runtime follows another rule');
      assert.deepEqual(yearlyZoneRule(zone, FROM, FROM + HOUR_MS), { changes });
      assert.deepEqual(yearlyZoneRule(zone, FROM, CENTURY_ON), { changes });
    });
  }

  it('reads one offset for a zone that never changes', () => {
    assert.deepEqual(yearlyZoneRule('Asia/Hong_Kong', FROM, CENTURY_ON), { offsetMs: 8 * HOUR_MS });
  });

  it('finds the rule of a span that ends before the rule changes, and none for one that crosses the change', () => {
    // The United States moved from April and October to March and November in 2007.
    const NEW_YORK = 'America/New_York';
    const old: ZoneRule = { changes: [change(4, 0, 1, 2, -5, -4), change(10, 0, 25, 2, -4, -5)] };
    const [start, lastDay] = [utc('2000-01-01T00:00:00Z'), utc('2006-12-31T00:00:00Z')];
    assert.equal(firstDisagreement(NEW_YORK, old, start, lastDay), undefined, 'the runtime follows another rule');
    assert.deepEqual(yearlyZoneRule(NEW_YORK, start, lastDay), old);
    assert.equal(yearlyZoneRule(NEW_YORK, start, utc('2007-03-11T07:00:00Z')), null);
    assert.deepEqual(yearlyZoneRule(NEW_YORK, start, utc('2007-03-11T06:59:59Z')), old);
  });

  it('takes the last week of the month where a short span leaves the seven days open', () => {
    // On the 30th and the 29th of October, before the rule changed in 2007.
    const rule = yearlyZoneRule('America/New_York', utc('2005-01-01T00:00:00Z'), utc('2006-12-31T00:00:00Z'));
    assert.deepEqual(rule, { changes: [change(4, 0, 1, 2, -5, -4), change(10, 0, 25, 2, -4, -5)] });
  });

  it('finds none where the changes only look alike: another month, no way back, or another offset', () => {
    const dates = (zone: string, from: string, to: string) =>
      findTransitions(zone, utc(from), utc(to)).map(x => new Date(x.utcMs + x.fromOffsetMs).toISOString().slice(0, 10));
    // Sydney's daylight saving began on 27 August for the 2000 Olympics.
    const olympics = ['1999-01-01T00:00:00Z', '2001-01-01T00:00:00Z'] as const;
    assert.deepEqual(dates('Australia/Sydney', ...olympics), ['1999-03-28', '1999-10-31', '2000-03-26', '2000-08-27']);
    assert.equal(yearlyZoneRule('Australia/Sydney', utc(olympics[0]), utc(olympics[1])), null);
    // Apia moved across the date line in the middle of its daylight saving, from -10 to +14 and then +13.
    const dateLine = ['2011-10-01T00:00:00Z', '2012-05-01T00:00:00Z'] as const;
    assert.equal(dates('Pacific/Apia', ...dateLine).length, 2);
    assert.equal(yearlyZoneRule('Pacific/Apia', utc(dateLine[0]), utc(dateLine[1])), null);
    // Inuvik changed on its usual day in April 1979, but by two hours and for good.
    const twoHours = ['1977-01-01T00:00:00Z', '1979-06-01T00:00:00Z'] as const;
    assert.deepEqual(dates('America/Inuvik', ...twoHours), ['1977-04-24', '1977-10-30', '1978-04-30', '1978-10-29', '1979-04-29']);
    assert.equal(yearlyZoneRule('America/Inuvik', utc(twoHours[0]), utc(twoHours[1])), null);
  });

  it('finds none for a change made once, or one that moves with the lunar year', () => {
    assert.equal(findTransitions('Europe/Moscow', utc('2014-06-01T00:00:00Z'), utc('2015-06-01T00:00:00Z')).length, 1);
    assert.equal(yearlyZoneRule('Europe/Moscow', utc('2014-06-01T00:00:00Z'), utc('2015-06-01T00:00:00Z')), null);
    // Past years, which a later release of the zone data does not rewrite.
    const [start, end] = [utc('2013-01-01T00:00:00Z'), utc('2018-01-01T00:00:00Z')];
    assert.ok(findTransitions('Africa/Casablanca', start, end).length > 10);
    assert.equal(yearlyZoneRule('Africa/Casablanca', start, end), null);
  });

  it('reads a rule at the end of the year 9999', () => {
    const start = utc('9999-12-30T00:00:00Z');
    const rule = yearlyZoneRule('Australia/Sydney', start, start + DAY_MS);
    assert.deepEqual(rule, { changes: [change(4, 0, 1, 3, 11, 10), change(10, 0, 1, 2, 10, 11)] });
  });
});

describe('the definition written for a zone with a rule', () => {
  const DAY_MS = 24 * 60 * 60 * 1000;
  // A weekly hour from 9:00 on Monday 11 January 2027 in the zone, as the web app's were made.
  const nine = (zone: string) => resolveCalendarInstantMs('2027-01-11T09:00:00', zone);
  const century = (start: number) => start + MAX_VTIMEZONE_SPAN_DAYS * DAY_MS;
  const forever = (zone: string, start = nine(zone)) => generateVTimezone(zone, start, century(start), '\r\n', true);

  const part = (kind: string, from: string, to: string, start: string, rule?: string) =>
    [`BEGIN:${kind}`, 'TZNAME:n', `TZOFFSETFROM:${from}`, `TZOFFSETTO:${to}`, `DTSTART:${start}`, ...(rule ? [`RRULE:FREQ=YEARLY;${rule}`] : []), `END:${kind}`];
  const block = (zone: string, parts: string[][], until?: string) =>
    ['BEGIN:VTIMEZONE', `TZID:${zone}`, `X-LIC-LOCATION:${zone}`, ...(until ? [`TZUNTIL:${until}`] : []), ...parts.flat(), 'END:VTIMEZONE'];
  const unnamed = (definition: string) => unfold(definition).map(line => line.replace(/^TZNAME:.+/, 'TZNAME:n'));

  // The web app's own blocks, read 2026-12-25, but for its LAST-MODIFIED line, the names, and the
  // start dates marked: there the app starts one part in a year whose other change differed.
  const SYDNEY = [part('STANDARD', '+1100', '+1000', '20080406T030000', 'BYMONTH=4;BYDAY=1SU'), part('DAYLIGHT', '+1000', '+1100', '20081005T020000', 'BYMONTH=10;BYDAY=1SU')];
  const BLOCKS: Array<[string, string[][]]> = [
    ['Australia/Sydney', SYDNEY],
    ['America/New_York', [part('DAYLIGHT', '-0500', '-0400', '20070311T020000', 'BYMONTH=3;BYDAY=2SU'), part('STANDARD', '-0400', '-0500', '20071104T020000', 'BYMONTH=11;BYDAY=1SU')]],
    // The app's DAYLIGHT part starts on 29 March 1981.
    ['Europe/London', [part('DAYLIGHT', '+0000', '+0100', '19960331T010000', 'BYMONTH=3;BYDAY=-1SU'), part('STANDARD', '+0100', '+0000', '19961027T020000', 'BYMONTH=10;BYDAY=-1SU')]],
    ['Asia/Hong_Kong', [part('STANDARD', '+0800', '+0800', '20270111T090000')]],
    // The app's STANDARD part starts on 7 April 2019.
    ['America/Santiago', [part('STANDARD', '-0300', '-0400', '20230402T000000', 'BYMONTH=4;BYMONTHDAY=2,3,4,5,6,7,8;BYDAY=SU'),
      part('DAYLIGHT', '-0400', '-0300', '20230903T000000', 'BYMONTH=9;BYMONTHDAY=2,3,4,5,6,7,8;BYDAY=SU')]],
    ['Asia/Jerusalem', [part('DAYLIGHT', '+0200', '+0300', '20130329T020000', 'BYMONTH=3;BYMONTHDAY=23,24,25,26,27,28,29;BYDAY=FR'),
      part('STANDARD', '+0300', '+0200', '20131027T020000', 'BYMONTH=10;BYDAY=-1SU')]],
    ['America/Nuuk', [part('DAYLIGHT', '-0200', '-0100', '20240330T230000', 'BYMONTH=3;BYMONTHDAY=24,25,26,27,28,29,30;BYDAY=SA'),
      part('STANDARD', '-0100', '-0200', '20241027T000000', 'BYMONTH=10;BYDAY=-1SU')]],
  ];
  for (const [zone, parts] of BLOCKS) {
    it(`writes the web app's block for a series in ${zone} with no end`, () => {
      const expected = block(zone, parts);
      assert.equal(firstWrong(zone, expected.join('\r\n'), century(nine(zone))), undefined, 'the runtime follows another rule');
      assert.deepEqual(unnamed(forever(zone)), expected);
    });
  }

  it('bounds the same block where the event ends', () => {
    const start = nine('Australia/Sydney');
    assert.deepEqual(unnamed(generateVTimezone('Australia/Sydney', start, start + 60 * 60 * 1000)), block('Australia/Sydney', SYDNEY, '20270110T230000Z'));
    const hongKong = nine('Asia/Hong_Kong');
    assert.deepEqual(unnamed(generateVTimezone('Asia/Hong_Kong', hongKong, hongKong + 60 * 60 * 1000)),
      block('Asia/Hong_Kong', [part('STANDARD', '+0800', '+0800', '20270111T090000')], '20270111T020000Z'));
  });

  it('lists the changes one by one, with an end, where no rule holds for the whole span', () => {
    // The United States changed its dates in 2007.
    const start = utc('2005-01-10T14:00:00Z');
    const definition = forever('America/New_York', start);
    assert.equal(changesWritten(definition, century(start)).length, unfold(definition).filter(l => l.startsWith('DTSTART:')).length);
    assert.match(definition, /\r\nTZUNTIL:2105/);
    assert.doesNotMatch(definition, /RRULE|X-LIC-LOCATION/);
    assert.equal(firstWrong('America/New_York', definition, century(start)), undefined);
  });

  it('lists the change in force where the rule has not yet made one', () => {
    // On 1 February 2007 the winter time in force had begun under the old dates.
    const start = utc('2007-02-01T14:00:00Z');
    const definition = generateVTimezone('America/New_York', start, start + 1000);
    assert.deepEqual(observances(definition).map(o => o.dtstart), ['20061029T020000']);
    assert.doesNotMatch(definition, /RRULE/);
  });

  it('lists the change in force where others come between it and the rule', () => {
    // On 1 July 2015 Morocco was in the break it took from daylight saving for Ramadan. The changes
    // after that day fit two yearly dates, and the October one did come in 2014, but not in force.
    const start = utc('2015-07-01T12:00:00Z');
    const definition = generateVTimezone('Africa/Casablanca', start, start + 1000);
    assert.deepEqual(observances(definition).map(o => o.dtstart), ['20150614T030000']);
    assert.doesNotMatch(definition, /RRULE/);
  });

  it('starts a rule in 1970 at the earliest, and no more than a century before the event', () => {
    const starts = (zone: string, iso: string) => observances(generateVTimezone(zone, utc(iso), utc(iso) + 1000)).map(o => o.dtstart.slice(0, 4));
    assert.deepEqual(starts('America/New_York', '2300-06-01T00:00:00Z'), ['2200', '2200']);
    // New York kept these dates from 1967 to 1973.
    assert.equal(findTransitions('America/New_York', utc('1967-02-01T00:00:00Z'), utc('1973-12-01T00:00:00Z')).length, 14);
    assert.deepEqual(starts('America/New_York', '1972-06-01T00:00:00Z'), ['1970', '1970']);
  });

  it('writes no year past 9999 for a zone whose clock is already there', () => {
    const start = utc('9999-12-31T20:00:00Z');
    assert.deepEqual(observances(generateVTimezone('Asia/Tokyo', start, start + 1000)).map(o => o.dtstart), ['99981231T050000']);
  });

  it('names a part by its abbreviation where some English locale of the runtime has one, else by its offset', () => {
    const LOCALES = ['en-US', 'en-AU', 'en-GB', 'en-HK', 'en-IN', 'en-IE', 'en-ZA', 'en-NZ', 'en-CA'];
    const nameIn = (locale: string, zone: string, ms: number) =>
      new Intl.DateTimeFormat(locale, { timeZone: zone, timeZoneName: 'short' }).formatToParts(ms).find(p => p.type === 'timeZoneName')!.value;
    const expected = (zone: string, ms: number) =>
      LOCALES.map(l => nameIn(l, zone, ms)).find(n => /^[A-Za-z]+$/.test(n)) ?? nameIn('en-US', zone, ms);
    for (const [zone] of BLOCKS) {
      const start = nine(zone);
      // Two days on, the change has been made on every clock.
      for (const o of observances(generateVTimezone(zone, start, start + 1000))) {
        assert.equal(o.name, expected(zone, clockMs(o.dtstart) + 2 * DAY_MS), zone);
      }
    }
    assert.match(observances(forever('America/Santiago'))[0].name, /^GMT/);
  });
});
