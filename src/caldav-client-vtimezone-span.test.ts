import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { regenerateVTimezones } from './ical-vtimezone.js';
import { resolveCalendarInstantMs, InvalidInputError } from './coerce.js';

// RFC 5545 §3.6.5 requires a VTIMEZONE for every TZID used.
describe('VTIMEZONE embedding (#166)', () => {
  describe('regenerateVTimezones — span computation and block replacement (#166)', () => {
    it('generates no block for a Z value that also carries a TZID', () => {
      const data = [
        'BEGIN:VCALENDAR', 'BEGIN:VEVENT',
        'UID:z-tzid@fm', 'DTSTART;TZID=Pacific/Auckland:20260320T083000Z',
        'DTEND;TZID=Asia/Tokyo:20260320T093000Z', 'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      assert.ok(!regenerateVTimezones(data, '\r\n').includes('BEGIN:VTIMEZONE'));
    });

    it('computes the span from BOTH DTSTART and DTEND, not just one, when they straddle a DST transition', () => {
      // New York's March 2007 transition, the first under its new dates: a span from before it has
      // its changes listed, so the start shows as the October 2006 change in force there and the
      // end as the TZUNTIL. BEGIN:VEVENT is deliberately the second line, so the "no VEVENT found"
      // fallback position (append at the very end) is distinguishable from the real one even when
      // the real index is small.
      const dtstart = 'DTSTART;TZID=America/New_York:20070310T010000';
      const dtend = 'DTEND;TZID=America/New_York:20070311T040000';
      const data = [
        'BEGIN:VCALENDAR', 'BEGIN:VEVENT',
        'UID:straddle@fm', 'DTSTAMP:20260301T000000Z',
        dtstart, dtend, 'SUMMARY:Straddle',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const result = regenerateVTimezones(data, '\r\n');
      const block = (result.match(/BEGIN:VTIMEZONE[\s\S]*?END:VTIMEZONE/) ?? [''])[0];
      assert.deepEqual([...block.matchAll(/DTSTART:(.*)/g)].map(m => m[1]), ['20061029T020000', '20070311T020000'], block);
      assert.ok(block.includes('TZUNTIL:20070311T080000Z'), block);
      const lines = result.split('\r\n');
      assert.equal(lines[0], 'BEGIN:VCALENDAR');
      assert.equal(lines[1], 'BEGIN:VTIMEZONE');
      assert.equal(lines[lines.indexOf('BEGIN:VEVENT') - 1], 'END:VTIMEZONE');
    });

    it('computes the span from DTSTART + DURATION when DTEND is absent, after a start-only update', () => {
      // Same Sydney October transition the DTSTART/DTEND test above uses. No stored DTEND: the
      // 6-hour DURATION (RFC 5545 §3.6.1's alternative to DTEND) has to supply the span's real
      // end, and that computed end crosses the transition just as a real DTEND would (#166).
      // Per RFC 5545 §3.3.6 the hour component is EXACT elapsed time, not wall-clock-nominal: six
      // real hours from 23:00 crossing the spring-forward lands at local 06:00 the next day, not
      // the naive 05:00 a plain wall-clock add would give.
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
        'UID:duration-span@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Australia/Sydney:20261003T230000', 'DURATION:PT6H', 'SUMMARY:Duration',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const result = regenerateVTimezones(data, '\r\n');
      const block = (result.match(/BEGIN:VTIMEZONE[\s\S]*?END:VTIMEZONE/) ?? [''])[0];
      assert.equal((block.match(/BEGIN:(?:STANDARD|DAYLIGHT)/g) || []).length, 2, block);
      const endMs = resolveCalendarInstantMs('2026-10-04T06:00:00', 'Australia/Sydney');
      const expectedTzuntil = new Date(endMs).toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');
      assert.ok(block.includes(`TZUNTIL:${expectedTzuntil}`), `${block}\nexpected ${expectedTzuntil}`);
    });

    it('resolves a DURATION carrying hours, minutes AND seconds together, not just the largest unit', () => {
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
        'UID:hms-duration@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Australia/Sydney:20261003T230000', 'DURATION:PT1H30M15S', 'SUMMARY:HMS',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const result = regenerateVTimezones(data, '\r\n');
      const block = (result.match(/BEGIN:VTIMEZONE[\s\S]*?END:VTIMEZONE/) ?? [''])[0];
      assert.ok(block.includes('TZUNTIL:20261003T143015Z'), block);
    });

    it('resolves a DURATION given in weeks (RFC 5545 §3.3.6)', () => {
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
        'UID:week-duration@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Australia/Sydney:20260930T090000', 'DURATION:P1W', 'SUMMARY:Week',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const result = regenerateVTimezones(data, '\r\n');
      const block = (result.match(/BEGIN:VTIMEZONE[\s\S]*?END:VTIMEZONE/) ?? [''])[0];
      assert.equal((block.match(/BEGIN:(?:STANDARD|DAYLIGHT)/g) || []).length, 2, block);
      assert.ok(block.includes('TZUNTIL:20261006T220000Z'), block);
    });

    it('tolerates a trailing space on a stored length value', () => {
      // Same DTSTART/DURATION pair as the transition-crossing DURATION test above; only the
      // trailing space on the value itself is new.
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
        'UID:duration-trailing-space@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Australia/Sydney:20261003T230000', 'DURATION:PT6H ', 'SUMMARY:Duration',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const result = regenerateVTimezones(data, '\r\n');
      const block = (result.match(/BEGIN:VTIMEZONE[\s\S]*?END:VTIMEZONE/) ?? [''])[0];
      const endMs = resolveCalendarInstantMs('2026-10-04T06:00:00', 'Australia/Sydney');
      const expectedTzuntil = new Date(endMs).toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');
      assert.ok(block.includes(`TZUNTIL:${expectedTzuntil}`), `${block}\nexpected ${expectedTzuntil}`);
    });

    it('computes the span from DTSTART alone when DURATION does not parse, rather than throwing', () => {
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
        'UID:garbage-duration@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Australia/Sydney:20261004T000000', 'DURATION:garbage', 'SUMMARY:Garbage',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const result = regenerateVTimezones(data, '\r\n');
      const block = (result.match(/BEGIN:VTIMEZONE[\s\S]*?END:VTIMEZONE/) ?? [''])[0];
      assert.ok(block.includes('TZUNTIL:20261003T140000Z'), block);
    });

    it('covers the date an edited occurrence replaces where that block has neither a start nor an end', () => {
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
        'UID:no-start@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Australia/Sydney:20261001T090000', 'DTEND;TZID=Australia/Sydney:20261001T100000',
        'END:VEVENT', 'BEGIN:VEVENT',
        'UID:no-start@fm', 'DTSTAMP:20260301T000000Z',
        'RECURRENCE-ID;TZID=Australia/Sydney:20261008T090000', 'SUMMARY:No start',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      let result = '';
      assert.doesNotThrow(() => { result = regenerateVTimezones(data, '\r\n'); });
      assert.ok(result.includes('TZUNTIL:20261007T220000Z'), result);
    });

    it('takes the span end from DTEND when a VEVENT stores both DTEND and DURATION', () => {
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
        'UID:dtend-and-duration@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Australia/Sydney:20261001T000000',
        'DTEND;TZID=Australia/Sydney:20261003T013000',
        'DURATION:P10D',
        'SUMMARY:Both',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const result = regenerateVTimezones(data, '\r\n');
      const block = (result.match(/BEGIN:VTIMEZONE[\s\S]*?END:VTIMEZONE/) ?? [''])[0];
      assert.ok(block.includes('TZUNTIL:20261002T153000Z'), block);
    });

    it('computes a single-instant span from DTSTART alone, with no DTEND and no DURATION at all', () => {
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
        'UID:dtstart-only@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Australia/Sydney:20261003T010000', 'SUMMARY:Only start',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const result = regenerateVTimezones(data, '\r\n');
      const block = (result.match(/BEGIN:VTIMEZONE[\s\S]*?END:VTIMEZONE/) ?? [''])[0];
      assert.ok(block.includes('TZUNTIL:20261002T150000Z'), block);
    });

    it('does not throw a TypeError for a zoned DTEND with no DTSTART at all', () => {
      // Whatever the current computation does with a missing DTSTART, it must not crash outright:
      // this pins the actual behaviour (a span computed from DTEND alone) rather than a guess.
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
        'UID:no-dtstart@fm', 'DTSTAMP:20260301T000000Z',
        'DTEND;TZID=Australia/Sydney:20260320T100000',
        'SUMMARY:No start',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      assert.doesNotThrow(() => regenerateVTimezones(data, '\r\n'));
      const result = regenerateVTimezones(data, '\r\n');
      const block = (result.match(/BEGIN:VTIMEZONE[\s\S]*?END:VTIMEZONE/) ?? [''])[0];
      assert.ok(block.includes('TZUNTIL:20260319T230000Z'), block);
    });

    it('refuses a stored DTSTART that does not resolve to an instant', () => {
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
        'UID:bad-dtstart@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Europe/Rome:whenever', 'DTEND;TZID=Europe/Rome:20260320T100000',
        'SUMMARY:Bad start',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      assert.throws(() => regenerateVTimezones(data, '\r\n'), /Cannot place start in time in its time zone\./);
    });

    it('does not remap a short-year zoned DTSTART into the wrong century when a DURATION day-shift is applied', () => {
      // `Date.UTC` maps a two-digit year (0-99) to 19xx. Year 0026 lands in that range, so a
      // day-shift built on a bare `Date.UTC(y, mo - 1, d)` reads it as 1926 — a nineteen-century
      // error the fix works around the same way `nextDateOnly` already does elsewhere in this
      // file: shift a whole 400-year Gregorian cycle away for the arithmetic, then back.
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
        'UID:short-year-duration@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Australia/Sydney:00260320T090000', 'DURATION:P1D', 'SUMMARY:Old',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const result = regenerateVTimezones(data, '\r\n');
      const block = (result.match(/BEGIN:VTIMEZONE[\s\S]*?END:VTIMEZONE/) ?? [''])[0];
      assert.ok(!block.includes('1926'), block);
      const endMs = resolveCalendarInstantMs('0026-03-21T09:00:00', 'Australia/Sydney');
      const expectedTzuntil = new Date(endMs).toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');
      assert.ok(block.includes(`TZUNTIL:${expectedTzuntil}`), `${block}\nexpected ${expectedTzuntil}`);
    });

    it('resolves a DURATION span for a pre-1000 zoned DTSTART instead of throwing on an unpadded year string', () => {
      // The day-shifted year is read back off a `Date` with `getUTCFullYear()` and dropped
      // straight into a template string. For a year under 1000 that yields a 1-3 digit year
      // (e.g. "826"), and the downstream instant resolver requires a strict 4-digit year — so
      // without padding, an unpadded short year would fail to parse and throw, rather than
      // computing a span, for every zoned DTSTART before 1000 with any DURATION at all.
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
        'UID:pre-1000-duration@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Australia/Sydney:08260320T090000', 'DURATION:PT6H', 'SUMMARY:Old',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      // No assertion on offset-block count: tzdata's real transition history for this zone does
      // not reach back this far, so a genuine LMT-only fixed offset with no DST is expected —
      // the point of this test is that a span is computed at all, rather than throwing.
      const result = regenerateVTimezones(data, '\r\n');
      const block = (result.match(/BEGIN:VTIMEZONE[\s\S]*?END:VTIMEZONE/) ?? [''])[0];
      assert.ok(block.includes('TZID:Australia/Sydney') && /TZUNTIL:08260320T\d{6}Z/.test(block), block);
    });

    it('refuses a DTEND far enough out that generating its VTIMEZONE would be unbounded work (#166)', () => {
      // A DTEND in year 9999 is the reachable ceiling (validateAndFormatICalDate's own limit).
      // The span bound in generateVTimezone has to be reachable through this wired-up path, not
      // just directly against the generator.
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
        'UID:huge-span@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Australia/Sydney:20260101T000000', 'DTEND;TZID=Australia/Sydney:99991230T230000',
        'SUMMARY:Too long',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      assert.throws(() => regenerateVTimezones(data, '\r\n'), InvalidInputError);
    });

    it('refuses a DURATION whose end lands in year 10000, reachable through this path with a span short enough to clear the century bound (#166)', () => {
      // DTSTART is 99991231T090000 Sydney, DURATION:PT48H: the span is two days, far under
      // MAX_VTIMEZONE_SPAN_DAYS, so only a bound on the span's END instant (not its length) can
      // catch this. Confirms the year-10000 ceiling is reachable through regenerateVTimezones,
      // not just directly against generateVTimezone.
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
        'UID:huge-end@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Australia/Sydney:99991231T090000', 'DURATION:PT48H', 'SUMMARY:Too far ahead',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      assert.throws(() => regenerateVTimezones(data, '\r\n'), (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /this far ahead/);
        return true;
      });
    });

    it('refuses a year-9999 DTSTART whose DURATION cannot resolve to an instant, for a reason unrelated to either span bound (#166)', () => {
      // Same DTSTART as the PT48H case above, but with the nominal-day-shift DURATION form
      // (P2D rather than PT48H): resolveDurationEndMs's own arithmetic for a day-count
      // DURATION fails to resolve here, independently of both MAX_VTIMEZONE_SPAN_DAYS and the
      // year-10000 ceiling.
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
        'UID:huge-p2d@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Australia/Sydney:99991231T090000', 'DURATION:P2D', 'SUMMARY:P2D',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      assert.throws(() => regenerateVTimezones(data, '\r\n'), /Cannot place the end the event's stored length gives in time\./);
    });

    it('gives BOTH zones of a cross-zone event the SAME combined span, TZUNTIL at the real end (#166)', () => {
      // A flight: DTSTART in one zone, DTEND in another. Each zone's own narrower span would
      // leave the departure zone's block stopping at takeoff instead of covering the moment the
      // event moves into the arrival zone — both blocks must share ONE combined [min,max] range
      // instead.
      const dtstart = 'DTSTART;TZID=America/New_York:20260320T090000';
      const dtend = 'DTEND;TZID=Europe/London:20260320T150000';
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
        'UID:cross-zone@fm', 'DTSTAMP:20260301T000000Z',
        dtstart, dtend, 'SUMMARY:Flight',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const result = regenerateVTimezones(data, '\r\n');
      const endMs = resolveCalendarInstantMs('2026-03-20T15:00:00', 'Europe/London');
      const expectedTzuntil = new Date(endMs).toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');
      const blocks = [...result.matchAll(/BEGIN:VTIMEZONE[\s\S]*?END:VTIMEZONE/g)].map(m => m[0]);
      assert.equal(blocks.length, 2, result);
      const nyBlock = blocks.find(b => b.includes('TZID:America/New_York'));
      const londonBlock = blocks.find(b => b.includes('TZID:Europe/London'));
      assert.ok(nyBlock && nyBlock.includes(`TZUNTIL:${expectedTzuntil}`), result);
      assert.ok(londonBlock && londonBlock.includes(`TZUNTIL:${expectedTzuntil}`), result);
    });

    it('takes the one zoned block\'s span from its own instant alone, when the other end is plain UTC (#166)', () => {
      // A UTC-designated end names no TZID and needs no VTIMEZONE of its own; it must not widen
      // the ONE zoned block's span either, the way a second real zone would in the flight test
      // above. A UTC DTEND two years out pins that this is not simply "widest referenced zone".
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
        'UID:mixed-zone-utc@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Europe/Rome:20260320T080000', 'DTEND:20280320T100000Z', 'SUMMARY:Mixed',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const result = regenerateVTimezones(data, '\r\n');
      const blocks = [...result.matchAll(/BEGIN:VTIMEZONE[\s\S]*?END:VTIMEZONE/g)].map(m => m[0]);
      assert.equal(blocks.length, 1, result);
      assert.ok(blocks[0].includes('TZUNTIL:20260320T070000Z'), result);
    });
  });
});
