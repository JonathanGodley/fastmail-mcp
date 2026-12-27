// Yearly rules read beside the year a zone changed them, and definitions at their edges: an
// event that starts at a change, a weekday change, the year 10000, a second one in the same zone.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { findTransitions, generateVTimezone, yearlyZoneRule } from './vtimezone.js';
import { firstWrong, unfold } from './testing/vtimezone-text.js';

const HOUR_MS = 3_600_000;
const utc = (iso: string) => Date.parse(iso);
const change = (month: number, firstDay: number, clock: string, from: number, to: number) => {
  const [hour, minute] = clock.split(':').map(Number);
  return { month, weekday: 0, firstDay, wallSecond: hour * 3600 + minute * 60, fromOffsetMs: from * HOUR_MS, toOffsetMs: to * HOUR_MS };
};
const linesOf = (definition: string, name: string) => unfold(definition).filter(line => line.startsWith(`${name}:`)).map(line => line.slice(name.length + 1));

describe('a yearly rule', () => {
  const ruleOf = (zone: string, from: string, to: string) => yearlyZoneRule(zone, utc(from), utc(to));

  it('is found up to the last change a zone made before giving up daylight saving', () => {
    // Moscow made its last change under the rule in October 2010, and stayed on summer time from March 2011.
    assert.deepEqual(ruleOf('Europe/Moscow', '2007-06-01T00:00:00Z', '2007-06-02T00:00:00Z'),
      { changes: [change(10, 25, '3:00', 4, 3), change(3, 25, '2:00', 3, 4)] });
  });

  it('is found from one year of it', () => {
    // New York's last year under its old dates.
    assert.deepEqual(ruleOf('America/New_York', '2006-01-01T00:00:00Z', '2006-12-31T00:00:00Z'),
      { changes: [change(4, 1, '2:00', -5, -4), change(10, 25, '2:00', -4, -5)] });
  });

  it('covers the first change of the year whose second one breaks it', () => {
    // Sydney changed on 26 March 2000 as usual, then in August for the Olympics.
    assert.deepEqual(ruleOf('Australia/Sydney', '1998-01-01T00:00:00Z', '2000-06-01T00:00:00Z'),
      { changes: [change(3, 25, '3:00', 11, 10), change(10, 25, '2:00', 10, 11)] });
  });

  it('is by the fourth weekday where the days seen fit that and the last one alike', () => {
    // 28 March 1999 and 26 March 2000.
    assert.deepEqual(ruleOf('Australia/Sydney', '1999-01-01T00:00:00Z', '2000-06-01T00:00:00Z'),
      { changes: [change(3, 22, '3:00', 11, 10), change(10, 25, '2:00', 10, 11)] });
  });

  it('keeps the minutes of a change that is not on the hour', () => {
    // Newfoundland changed at one minute past midnight.
    assert.deepEqual(ruleOf('America/St_Johns', '2000-01-01T00:00:00Z', '2005-12-31T00:00:00Z'),
      { changes: [change(4, 1, '0:01', -3.5, -2.5), change(10, 25, '0:01', -2.5, -3.5)] });
  });
});

describe('a definition by rule', () => {
  it('names the weekday of a change that is not at a weekend', () => {
    // Istanbul's change of March 2014 was put off to a Monday; Khartoum's of October came on the 15th.
    for (const [zone, iso, rule] of [
      ['Europe/Istanbul', '2013-12-02T09:00:00Z', 'FREQ=YEARLY;BYMONTH=3;BYDAY=-1MO'],
      ['Africa/Khartoum', '1974-06-03T09:00:00Z', 'FREQ=YEARLY;BYMONTH=10;BYDAY=3TU'],
      ['Africa/Khartoum', '1975-06-02T09:00:00Z', 'FREQ=YEARLY;BYMONTH=10;BYDAY=3WE'],
      ['Africa/Khartoum', '1981-06-01T09:00:00Z', 'FREQ=YEARLY;BYMONTH=10;BYDAY=3TH'],
    ]) {
      const definition = generateVTimezone(zone, utc(iso), utc(iso) + HOUR_MS);
      assert.ok(linesOf(definition, 'RRULE').includes(rule), definition);
      assert.equal(firstWrong(zone, definition, utc(iso) + HOUR_MS), undefined, zone);
    }
  });

  it('starts with the change an event starts at', () => {
    const start = utc('2026-10-03T16:00:00Z');
    assert.equal(findTransitions('Australia/Sydney', start - 1000, start).length, 1);
    const definition = generateVTimezone('Australia/Sydney', start, start + HOUR_MS);
    assert.deepEqual(linesOf(definition, 'RRULE'), ['FREQ=YEARLY;BYMONTH=4;BYDAY=1SU', 'FREQ=YEARLY;BYMONTH=10;BYDAY=1SU']);
  });

  it('has both changes where only the second of the year came under the rule', () => {
    // Cuba changed on 1 April 2012, then on the dates it has kept since from November.
    const start = utc('2012-12-01T12:00:00Z');
    const definition = generateVTimezone('America/Havana', start, start + HOUR_MS);
    assert.deepEqual(linesOf(definition, 'DTSTART'), ['20121104T010000', '20130310T000000']);
    assert.equal(firstWrong('America/Havana', definition, utc('2020-01-01T00:00:00Z')), undefined);
  });
});

it('a definition for a clock that reaches the year 10000 as the event starts has no five-digit year', () => {
  const start = utc('9999-12-31T15:00:00Z');
  assert.deepEqual(linesOf(generateVTimezone('Asia/Tokyo', start, start + 1000), 'DTSTART'), ['99981231T000000']);
});

it('a second definition in a zone builds no formatter', () => {
  const start = utc('2026-06-01T00:00:00Z');
  const original = Intl.DateTimeFormat;
  let built = 0;
  Intl.DateTimeFormat = function (...args: ConstructorParameters<typeof Intl.DateTimeFormat>) {
    built++;
    return new original(...args);
  } as unknown as typeof Intl.DateTimeFormat;
  try {
    const first = generateVTimezone('Pacific/Chatham', start, start + 1000);
    assert.ok(built > 0);
    built = 0;
    assert.equal(generateVTimezone('Pacific/Chatham', start, start + 1000), first);
    assert.equal(built, 0);
  } finally {
    Intl.DateTimeFormat = original;
  }
});
