import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { parseCalendarObject } from './caldav-event-parse.js';
import { parseICalDuration } from './ical-duration.js';

describe('parseICalDuration', () => {
  it('parses PT2H', () => {
    assert.equal(parseICalDuration('PT2H', '2026-04-01T10:00:00Z'), '2026-04-01T12:00:00Z');
  });

  it('parses P1D', () => {
    assert.equal(parseICalDuration('P1D', '2026-04-01T10:00:00Z'), '2026-04-02T10:00:00Z');
  });

  it('parses P1W', () => {
    assert.equal(parseICalDuration('P1W', '2026-04-01T10:00:00Z'), '2026-04-08T10:00:00Z');
  });

  it('parses P1DT2H30M', () => {
    assert.equal(parseICalDuration('P1DT2H30M', '2026-04-01T10:00:00Z'), '2026-04-02T12:30:00Z');
  });

  it('parses PT90M', () => {
    assert.equal(parseICalDuration('PT90M', '2026-04-01T10:00:00Z'), '2026-04-01T11:30:00Z');
  });

  it('parses PT0S (zero duration)', () => {
    assert.equal(parseICalDuration('PT0S', '2026-04-01T10:00:00Z'), '2026-04-01T10:00:00Z');
  });

  it('parses P1DT0H0M0S (verbose)', () => {
    assert.equal(parseICalDuration('P1DT0H0M0S', '2026-04-01T10:00:00Z'), '2026-04-02T10:00:00Z');
  });

  it('returns undefined for malformed input', () => {
    assert.equal(parseICalDuration('2H', '2026-04-01T10:00:00Z'), undefined);
    assert.equal(parseICalDuration('PTXYZ', '2026-04-01T10:00:00Z'), undefined);
  });

  it('rejects bare P', () => {
    assert.equal(parseICalDuration('P', '2026-04-01T10:00:00Z'), undefined);
  });

  it('rejects P1DT (T with no time components)', () => {
    assert.equal(parseICalDuration('P1DT', '2026-04-01T10:00:00Z'), undefined);
  });

  it('handles date-only start', () => {
    assert.equal(parseICalDuration('P1D', '2026-04-01'), '2026-04-02');
  });

  it('returns floating time for floating start (no Z)', () => {
    const result = parseICalDuration('PT2H', '2026-04-01T10:00:00');
    assert.equal(result, '2026-04-01T12:00:00');
    assert.ok(!result!.includes('Z'), 'floating start should produce floating end');
  });

  it('rejects trailing garbage after a value that would otherwise parse (P1DX)', () => {
    assert.equal(parseICalDuration('P1DX', '2026-01-01T00:00:00'), undefined);
  });

  it('rejects leading garbage before an otherwise-valid value (XP1D)', () => {
    assert.equal(parseICalDuration('XP1D', '2026-01-01T00:00:00'), undefined);
  });

  it('parses a double-digit day count (P10D)', () => {
    assert.equal(parseICalDuration('P10D', '2026-01-01T00:00:00'), '2026-01-11T00:00:00');
  });

  it('parses a double-digit week count (P10W)', () => {
    assert.equal(parseICalDuration('P10W', '2026-01-01T00:00:00'), '2026-03-12T00:00:00');
  });

  it('parses a double-digit hour count (PT10H)', () => {
    assert.equal(parseICalDuration('PT10H', '2026-01-01T00:00:00'), '2026-01-01T10:00:00');
  });

  it('parses a double-digit second count (PT10S)', () => {
    assert.equal(parseICalDuration('PT10S', '2026-01-01T00:00:00'), '2026-01-01T00:00:10');
  });

  it('honours a leading negative sign, subtracting rather than adding the duration', () => {
    assert.equal(parseICalDuration('-PT1H', '2026-01-01T00:00:00'), '2025-12-31T23:00:00');
  });

  it('parses a single-digit second count (PT30S)', () => {
    assert.equal(parseICalDuration('PT30S', '2026-01-01T00:00:00'), '2026-01-01T00:00:30');
  });

  it('keeps a floating start\'s year below 1000 as written, four digits wide', () => {
    assert.equal(parseICalDuration('PT1H', '0026-01-01T10:00:00'), '0026-01-01T11:00:00');
    assert.equal(parseICalDuration('PT1H', '0999-01-01T10:00:00'), '0999-01-01T11:00:00');
  });

  it('keeps an end landing in year 0001 or year 9999', () => {
    assert.equal(parseICalDuration('-PT1H', '0001-01-01T01:00:00'), '0001-01-01T00:00:00');
    assert.equal(parseICalDuration('PT1H', '9999-12-31T22:00:00'), '9999-12-31T23:00:00');
  });

  it('gives no end for a start in no shape it reads, rather than one read in the host zone', () => {
    // An expanded-year start parses, but as process-local time, and formatICalDate passes
    // through a DTSTART value it does not recognise.
    assert.equal(parseICalDuration('PT1H', '+002026-04-01T10:00:00'), undefined);
    assert.equal(parseICalDuration('PT1H', '+002026-04-01T10:00:00', 'Australia/Sydney'), undefined);
    assert.equal(parseICalDuration('PT1H', '2026-04-01T10:00:00+10:00'), '2026-04-01T01:00:00Z');
    assert.equal(parseICalDuration('PT1H', '2026-04-01T10:00:00-0500'), '2026-04-01T16:00:00Z');
  });

  it('gives no end for a floating start when the end falls outside years 0001-9999', () => {
    assert.equal(parseICalDuration('-P400D', '0001-01-01T10:00:00'), undefined);
    assert.equal(parseICalDuration('P2D', '9999-12-31T10:00:00'), undefined);
  });

  it('gives no end for a date-only start when the end falls outside years 0001-9999', () => {
    assert.equal(parseICalDuration('-P1D', '0001-01-01'), undefined);
    assert.equal(parseICalDuration('P1D', '9999-12-31'), undefined);
  });

  it('gives no end for a UTC start when the end falls outside years 0001-9999', () => {
    assert.equal(parseICalDuration('P1D', '9999-12-31T10:00:00Z'), undefined);
  });
});

// Australia/Sydney in 2026: clocks go back 03:00 AEDT -> 02:00 AEST on Sunday 5 April, and
// forward 02:00 AEST -> 03:00 AEDT on Sunday 4 October. The zone is passed explicitly, so none
// of these depend on the host's zone.
describe('parseICalDuration from a zoned start', () => {
  const SYDNEY = 'Australia/Sydney';

  it('adds hours as elapsed time across a spring-forward: PT6H from 23:00 ends at 06:00', () => {
    // 23:00 AEST is 13:00Z; six hours later is 19:00Z, which is 06:00 AEDT.
    assert.equal(parseICalDuration('PT6H', '2026-10-03T23:00:00', SYDNEY), '2026-10-04T06:00:00');
  });

  it('adds hours as elapsed time across a fall-back: PT6H from 23:00 ends at 04:00', () => {
    // 23:00 AEDT is 12:00Z; six hours later is 18:00Z, which is 04:00 AEST.
    assert.equal(parseICalDuration('PT6H', '2026-04-04T23:00:00', SYDNEY), '2026-04-05T04:00:00');
  });

  it('keeps a day nominal across a spring-forward: P1D from 23:00 ends at 23:00 the next day', () => {
    assert.equal(parseICalDuration('P1D', '2026-10-03T23:00:00', SYDNEY), '2026-10-04T23:00:00');
  });

  it('moves a nominal end that falls in the skipped hour forward by the gap', () => {
    // 02:30 on 4 October does not exist in Sydney; the resolver moves it forward an hour.
    assert.equal(parseICalDuration('P1D', '2026-10-03T02:30:00', SYDNEY), '2026-10-04T03:30:00');
  });

  it('resolves a nominal end in the repeated hour to the earlier instant', () => {
    // 02:30 on 5 April happens twice: 15:30Z (AEDT) and 16:30Z (AEST). An hour on from the
    // earlier is 16:30Z, the second 02:30, which a bare 02:30 would read back as 15:30Z; from
    // the later it would be 17:30Z.
    assert.equal(parseICalDuration('P1DT1H', '2026-04-04T02:30:00', SYDNEY), '2026-04-04T16:30:00Z');
  });

  it('gives an end in the second occurrence of a repeated hour in UTC, and one in the first as a wall clock', () => {
    // New York falls back 02:00 EDT -> 01:00 EST on 1 November 2026. 00:30 EDT is 04:30Z.
    // PT1H is 05:30Z, the first 01:30 (EDT); PT2H is 06:30Z, the second 01:30 (EST).
    const NEW_YORK = 'America/New_York';
    assert.equal(parseICalDuration('PT1H', '2026-11-01T00:30:00', NEW_YORK), '2026-11-01T01:30:00');
    assert.equal(parseICalDuration('PT2H', '2026-11-01T00:30:00', NEW_YORK), '2026-11-01T06:30:00Z');
  });

  it('reads a DURATION event ending in the second occurrence of a repeated hour with a UTC end and no endTimeZone', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:fall-back-duration@example.com',
      'DTSTART;TZID=America/New_York:20261101T003000',
      'DURATION:PT2H',
      'SUMMARY:Late session',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const event = parseCalendarObject({ data, url: '' }, { configuredZone: 'UTC' });
    assert.equal(event.end, '2026-11-01T06:30:00Z');
    assert.equal(event.endTimeZone, undefined);
  });

  it('gives no end when the end falls outside years 0001-9999', () => {
    assert.equal(parseICalDuration('P2D', '9999-12-31T10:00:00', SYDNEY), undefined);
    assert.equal(parseICalDuration('-P400D', '0001-01-01T10:00:00', SYDNEY), undefined);
  });

  it('gives no end when the wall clock passes year 9999 though the instant does not', () => {
    // Kiritimati is UTC+14: 08:00 on 31 December 9999 is 18:00Z the day before, and 26 hours
    // on is 20:00Z on the 31st, which is 10:00 on 1 January 10000 there.
    assert.equal(parseICalDuration('PT26H', '9999-12-31T08:00:00', 'Pacific/Kiritimati'), undefined);
  });

  it('gives no end, rather than throwing, when the exact part passes the end beyond Date\'s range', () => {
    assert.equal(parseICalDuration('PT2400000000H', '2026-11-01T00:30:00', 'America/New_York'), undefined);
  });

  it('reads a DURATION event whose end is beyond Date\'s range with no end, rather than failing the read', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:huge-duration@example.com',
      'DTSTART;TZID=America/New_York:20261101T003000',
      'DURATION:PT2400000000H',
      'SUMMARY:Endless',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const event = parseCalendarObject({ data, url: '' }, { configuredZone: 'UTC' });
    assert.equal(event.start, '2026-11-01T00:30:00');
    assert.equal(event.end, undefined);
  });

  it('applies the nominal days before the exact time: P1DT6H from 23:00 across a spring-forward', () => {
    // P1D lands on 3 October 23:00 AEST; PT6H then crosses the transition.
    assert.equal(parseICalDuration('P1DT6H', '2026-10-02T23:00:00', SYDNEY), '2026-10-04T06:00:00');
  });

  it('returns undefined for a malformed DURATION on a zoned start', () => {
    assert.equal(parseICalDuration('PXYZ', '2026-04-01T10:00:00', SYDNEY), undefined);
  });

  it('keeps a UTC or date-only start\'s own form when a zone is passed', () => {
    assert.equal(parseICalDuration('PT1H', '2026-04-01T10:00:00Z', SYDNEY), '2026-04-01T11:00:00Z');
    assert.equal(parseICalDuration('P1D', '2026-04-01', SYDNEY), '2026-04-02');
  });

  it('keeps a zoned end landing in year 0001 or year 9999', () => {
    assert.equal(parseICalDuration('-PT1H', '0001-01-01T01:00:00', SYDNEY), '0001-01-01T00:00:00');
    assert.equal(parseICalDuration('PT1H', '9999-12-31T22:00:00', SYDNEY), '9999-12-31T23:00:00');
  });

  it('keeps naive arithmetic for a TZID the runtime cannot resolve', () => {
    assert.equal(parseICalDuration('PT6H', '2026-10-03T23:00:00', 'Vendor Standard Time'), '2026-10-04T05:00:00');
  });

  it('computes a DURATION event\'s end in DTSTART\'s zone on a read', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:dst-duration@example.com',
      'DTSTART;TZID=Australia/Sydney:20261003T230000',
      'DURATION:PT6H',
      'SUMMARY:Overnight shift',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const event = parseCalendarObject({ data, url: '' }, { configuredZone: 'UTC' });
    assert.equal(event.start, '2026-10-03T23:00:00');
    assert.equal(event.end, '2026-10-04T06:00:00');
    assert.equal(event.timeZone, SYDNEY);
  });
});
