// The test server's expansion against what Fastmail was measured to answer
// (docs/fastmail-action-availability.md, "One occurrence on floating time").

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { expand, property } from './testing/caldav-expansion.js';
import { record, vevent } from './testing/caldav-series-server.js';

const DAYS = Array.from({ length: 7 }, (_, i) => `202706${String(7 + i).padStart(2, '0')}`);

const WIDE: [number, number] = [Date.UTC(2027, 5, 9, 12), Date.UTC(2027, 5, 11)];

/** The start and name of each block a range holds of a daily series, the edited one being that of the 10th. */
function shown(clock: string, seriesZone: string, name: string, start: string, [from, to] = WIDE) {
  const series = vevent(`DTSTART${seriesZone}:20270607T${clock}`, 'DURATION:PT1H', 'RRULE:FREQ=DAILY', 'SUMMARY:Planning');
  const edited = vevent(name, start, 'DURATION:PT1H', 'SUMMARY:Offsite');
  return expand(record([series, edited]), DAYS.map(day => `${day}T${clock}`), from, to)
    .map(block => ['DTSTART', 'RECURRENCE-ID', 'SUMMARY'].map(line => property(block, line)?.split(':')[1]));
}

describe('the test server\'s answer for an edited occurrence with the digits of its name', () => {
  const own = ['20270610T090000Z', '20270610T090000Z', 'Planning'];

  it('has the series\' own beside one with a zone in a series with none, east and west of UTC', () => {
    assert.deepEqual(shown('090000', '', 'RECURRENCE-ID:20270610T090000', 'DTSTART;TZID=Australia/Sydney:20270610T090000'),
      [['20270609T230000Z', '20270610T090000Z', 'Offsite'], own]);
    assert.deepEqual(shown('090000', '', 'RECURRENCE-ID:20270610T090000', 'DTSTART;TZID=America/New_York:20270610T090000'),
      [own, ['20270610T130000Z', '20270610T090000Z', 'Offsite']]);
  });

  it('has either alone for a range that holds only its moment', () => {
    const [sydney, newYork] = ['Australia/Sydney', 'America/New_York']
      .map(zone => (from: number, to: number) => shown('090000', '', 'RECURRENCE-ID:20270610T090000', `DTSTART;TZID=${zone}:20270610T090000`, [Date.UTC(2027, 5, 10, from), Date.UTC(2027, 5, 10, to)]));
    assert.deepEqual(sydney(0, 24), [own]);
    assert.deepEqual(newYork(8, 11), [own]);
    assert.deepEqual(sydney(-2, 0), [['20270609T230000Z', '20270610T090000Z', 'Offsite']]);
    assert.deepEqual(newYork(12, 14), [['20270610T130000Z', '20270610T090000Z', 'Offsite']]);
  });

  it('has the series\' own beside one with no zone in a series with one', () => {
    assert.deepEqual(shown('090000', ';TZID=Australia/Sydney', 'RECURRENCE-ID;TZID=Australia/Sydney:20270610T090000', 'DTSTART:20270610T090000'),
      [['20270609T230000Z', '20270609T230000Z', 'Planning'], ['20270610T090000Z', '20270609T230000Z', 'Offsite'], ['20270610T230000Z', '20270610T230000Z', 'Planning']]);
  });

  it('has the edited one alone where its digits differ, or where both have a zone', () => {
    assert.deepEqual(shown('130000', '', 'RECURRENCE-ID:20270610T130000', 'DTSTART;TZID=Asia/Tokyo:20270610T110000'),
      [['20270609T130000Z', '20270609T130000Z', 'Planning'], ['20270610T020000Z', '20270610T130000Z', 'Offsite']]);
    assert.deepEqual(shown('090000', ';TZID=Australia/Sydney', 'RECURRENCE-ID;TZID=Australia/Sydney:20270610T090000', 'DTSTART;TZID=America/New_York:20270610T090000'),
      [['20270610T130000Z', '20270609T230000Z', 'Offsite'], ['20270610T230000Z', '20270610T230000Z', 'Planning']]);
  });
});
