import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { removeOrphanedVTimezones, regenerateVTimezones } from './ical-vtimezone.js';
import { resolveCalendarInstantMs, InvalidInputError } from './coerce.js';
import { generateVTimezone } from './vtimezone.js';

// RFC 5545 §3.6.5 requires a VTIMEZONE for every TZID used.
describe('VTIMEZONE embedding (#166)', () => {
  describe('regenerateVTimezones — span computation and block replacement (#166)', () => {
    it('replaces exactly the stale block for the re-zoned TZID, leaving an unrelated zone\'s block untouched and in place', () => {
      const nyBlock = [
        'BEGIN:VTIMEZONE', 'TZID:America/New_York',
        'BEGIN:STANDARD', 'DTSTART:20250101T000000', 'TZOFFSETFROM:-0500', 'TZOFFSETTO:-0500', 'TZNAME:EST', 'END:STANDARD',
        'END:VTIMEZONE',
      ].join('\r\n');
      const staleSydneyBlock = [
        'BEGIN:VTIMEZONE', 'TZID:Australia/Sydney', 'TZUNTIL:20260101T000000Z',
        'BEGIN:STANDARD', 'DTSTART:20250101T000000', 'TZOFFSETFROM:+1000', 'TZOFFSETTO:+1000', 'TZNAME:AEST', 'END:STANDARD',
        'END:VTIMEZONE',
      ].join('\r\n');
      const dtstart = 'DTSTART;TZID=Australia/Sydney:20260320T090000';
      const dtend = 'DTEND;TZID=Australia/Sydney:20260320T100000';
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//x//', nyBlock, staleSydneyBlock,
        'BEGIN:VEVENT', 'UID:two-blocks@fm', 'DTSTAMP:20260301T000000Z',
        dtstart, dtend, 'SUMMARY:Two blocks',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const result = regenerateVTimezones(data, '\r\n');
      const startMs = resolveCalendarInstantMs('2026-03-20T09:00:00', 'Australia/Sydney');
      const endMs = resolveCalendarInstantMs('2026-03-20T10:00:00', 'Australia/Sydney');
      const freshSydneyBlock = generateVTimezone('Australia/Sydney', startMs, endMs, '\r\n');
      const expected = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//x//', nyBlock, freshSydneyBlock,
        'BEGIN:VEVENT', 'UID:two-blocks@fm', 'DTSTAMP:20260301T000000Z',
        dtstart, dtend, 'SUMMARY:Two blocks',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      assert.equal(result, expected);
    });

    it('returns the data unchanged when there is no VEVENT to read a span from', () => {
      const data = 'BEGIN:VCALENDAR\r\nVERSION:2.0\r\nEND:VCALENDAR';
      assert.equal(regenerateVTimezones(data, '\r\n'), data);
    });

    it('tolerates bare-LF stored data when replacing a stale block', () => {
      const staleBlock = [
        'BEGIN:VTIMEZONE', 'TZID:Australia/Sydney', 'TZUNTIL:20260101T000000Z',
        'BEGIN:STANDARD', 'DTSTART:20250101T000000', 'TZOFFSETFROM:+1000', 'TZOFFSETTO:+1000', 'TZNAME:AEST', 'END:STANDARD',
        'END:VTIMEZONE',
      ].join('\n');
      const dtstart = 'DTSTART;TZID=Australia/Sydney:20260320T090000';
      const dtend = 'DTEND;TZID=Australia/Sydney:20260320T100000';
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', staleBlock,
        'BEGIN:VEVENT', 'UID:lf-only@fm', 'DTSTAMP:20260301T000000Z',
        dtstart, dtend, 'SUMMARY:LF',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\n');
      const result = regenerateVTimezones(data, '\n');
      assert.ok(!result.includes('TZUNTIL:20260101T000000Z'), result);
      assert.equal((result.match(/TZID:Australia\/Sydney/g) || []).length, 1, result);
    });

    it('refuses a stored resource whose VTIMEZONE block is missing its END:VTIMEZONE', () => {
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0',
        'BEGIN:VTIMEZONE', 'TZID:Australia/Sydney',
        'BEGIN:VEVENT', 'UID:malformed@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Australia/Sydney:20260320T090000', 'DTEND;TZID=Australia/Sydney:20260320T100000',
        'SUMMARY:Malformed',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      assert.throws(() => regenerateVTimezones(data, '\r\n'), InvalidInputError);
    });

    it('refuses when an unterminated VTIMEZONE block is followed by a complete one, rather than borrowing its END', () => {
      // Evil/Zone's BEGIN:VTIMEZONE has no END:VTIMEZONE of its own. Without a nested-BEGIN
      // check, the scan would keep looking forward and use the COMPLETE Sydney block's own
      // END:VTIMEZONE to close it instead, merging the two into one bogus block and never
      // reporting anything malformed.
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0',
        'BEGIN:VTIMEZONE', 'TZID:Evil/Zone',
        'BEGIN:VTIMEZONE', 'TZID:Australia/Sydney',
        'BEGIN:STANDARD', 'DTSTART:20250405T030000', 'TZOFFSETFROM:+1100', 'TZOFFSETTO:+1000', 'TZNAME:AEST', 'END:STANDARD',
        'END:VTIMEZONE',
        'BEGIN:VEVENT', 'UID:evil-zone@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Australia/Sydney:20260320T090000', 'DTEND;TZID=Australia/Sydney:20260320T100000',
        'SUMMARY:Bypass attempt',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      assert.throws(() => regenerateVTimezones(data, '\r\n'), (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /never closed/);
        return true;
      });
    });

    it('refuses removeOrphanedVTimezones input whose first VTIMEZONE is unterminated, rather than deleting the block a later reference still needs', () => {
      // Same shape as the bypass above, hit directly against the orphan sweep rather than through
      // regenerateVTimezones: DTSTART/DTEND are plain UTC, so regenerateVTimezones's own early
      // return (no usable zone referenced there) would otherwise let this reach the sweep
      // unchecked — only the EXDATE references Australia/Sydney.
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0',
        'BEGIN:VTIMEZONE', 'TZID:Evil/Zone',
        'BEGIN:VTIMEZONE', 'TZID:Australia/Sydney',
        'BEGIN:STANDARD', 'DTSTART:20250405T030000', 'TZOFFSETFROM:+1100', 'TZOFFSETTO:+1000', 'TZNAME:AEST', 'END:STANDARD',
        'END:VTIMEZONE',
        'BEGIN:VEVENT', 'UID:orphan-sweep@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART:20260320T090000Z', 'DTEND:20260320T100000Z',
        'EXDATE;TZID=Australia/Sydney:20260327T090000',
        'SUMMARY:Orphan sweep bypass',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      assert.throws(() => removeOrphanedVTimezones(data), InvalidInputError);
    });

    it('refuses a VEVENT nested inside a VTIMEZONE, rather than treating the whole thing as one orphaned block and deleting the event', () => {
      // Nothing here re-opens VTIMEZONE, so a nested-BEGIN check alone misses it. Unrefused, the
      // scan reads the VEVENT's own END:VTIMEZONE as closing Evil/Zone's block, TZID parses as
      // Evil/Zone, finds it unreferenced, and deletes the entire event along with it.
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0',
        'BEGIN:VTIMEZONE', 'TZID:Evil/Zone',
        'BEGIN:VEVENT', 'UID:victim@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART:20260320T090000Z', 'DTEND:20260320T100000Z',
        'SUMMARY:Victim',
        'END:VEVENT', 'END:VTIMEZONE', 'END:VCALENDAR',
      ].join('\r\n');
      assert.throws(() => removeOrphanedVTimezones(data), InvalidInputError);
    });

    it('refuses a mixed-case begin:vtimezone nested inside a VTIMEZONE block', () => {
      // Lower-cased `begin:vtimezone` for the real Australia/Sydney block: structuralLine's
      // exact-case match reads it as ordinary block content, not as a second BEGIN, so the outer
      // Evil/Zone block's TZID is what the scan reports and the genuinely-referenced Sydney
      // block is buried inside it rather than recognized as its own block.
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0',
        'BEGIN:VTIMEZONE', 'TZID:Evil/Zone',
        'begin:vtimezone', 'TZID:Australia/Sydney',
        'BEGIN:STANDARD', 'DTSTART:20250405T030000', 'TZOFFSETFROM:+1100', 'TZOFFSETTO:+1000', 'TZNAME:AEST', 'END:STANDARD',
        'END:VTIMEZONE',
        'BEGIN:VEVENT', 'UID:mixed-case@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Australia/Sydney:20260320T090000', 'DTEND;TZID=Australia/Sydney:20260320T100000',
        'SUMMARY:Mixed case bypass',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      assert.throws(() => regenerateVTimezones(data, '\r\n'), InvalidInputError);
    });

    it('refuses a VTIMEZONE nested inside a VEVENT, rather than treating it as a sibling block and splicing out real DTSTART/DTEND with it', () => {
      // A VTIMEZONE nested inside a VEVENT has no foreign BEGIN: of its own — there is nothing
      // between its BEGIN and END but the VEVENT's own DTSTART/DTEND — so a check that only
      // refuses a VTIMEZONE's wrong CHILDREN never notices this one opened at the wrong DEPTH.
      // Unrefused, the orphan sweep reads Australia/Sydney as unreferenced (its real DTSTART/
      // DTEND sit inside this stray block rather than as the VEVENT's own properties) and
      // splices out the whole range, taking the event's actual start/end with it.
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0',
        'BEGIN:VEVENT', 'UID:victim@fm', 'DTSTAMP:20260101T000000Z',
        'BEGIN:VTIMEZONE', 'TZID:Australia/Sydney',
        'DTSTART;TZID=Australia/Sydney:20261004T010000', 'DTEND;TZID=Australia/Sydney:20261004T040000',
        'END:VTIMEZONE',
        'SUMMARY:s',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      assert.throws(() => removeOrphanedVTimezones(data), InvalidInputError);
    });

    it('recognizes a top-level mixed-case begin:VTIMEZONE/end:VTIMEZONE and replaces it, rather than leaving it beside a freshly inserted duplicate', () => {
      // Every line here is spelled correctly EXCEPT the top-level BEGIN:/END:VTIMEZONE case —
      // the shape stripVTimezoneBlockFor's own doc comment says it exists to prevent: two blocks
      // disagreeing about the same TZID left for a reader to pick between.
      const staleBlock = [
        'begin:VTIMEZONE', 'TZID:Australia/Sydney',
        'BEGIN:STANDARD', 'DTSTART:20250405T030000', 'TZOFFSETFROM:+1100', 'TZOFFSETTO:+1000', 'TZNAME:AEST', 'END:STANDARD',
        'end:VTIMEZONE',
      ].join('\r\n');
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0',
        staleBlock,
        'BEGIN:VEVENT', 'UID:mixed-top@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Australia/Sydney:20260320T090000', 'DTEND;TZID=Australia/Sydney:20260320T100000',
        'SUMMARY:Mixed case top-level',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const result = regenerateVTimezones(data, '\r\n');
      assert.equal((result.match(/BEGIN:VTIMEZONE/gi) || []).length, 1, result);
    });

    it('names a VTIMEZONE with no END: at all as unterminated', () => {
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0',
        'BEGIN:VTIMEZONE', 'TZID:Australia/Sydney',
        'END:VCALENDAR',
      ].join('\r\n');
      assert.throws(() => removeOrphanedVTimezones(data), /never closed/);
    });

    it('names the fault as unterminated, not malformed, when nothing ever closes the VTIMEZONE a VEVENT was smuggled into', () => {
      // Same shape as "refuses a stored resource whose VTIMEZONE block is missing its
      // END:VTIMEZONE" above: no END:VTIMEZONE anywhere in this payload at all. The block never
      // terminates, which is always the right fault to report regardless of what else went
      // wrong inside it — a foreign VEVENT child included.
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0',
        'BEGIN:VTIMEZONE', 'TZID:Australia/Sydney',
        'BEGIN:VEVENT', 'UID:malformed@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Australia/Sydney:20260320T090000', 'DTEND;TZID=Australia/Sydney:20260320T100000',
        'SUMMARY:Malformed',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      assert.throws(() => regenerateVTimezones(data, '\r\n'), /never closed/);
    });

    it('refuses a VEVENT nested inside a STANDARD (#166)', () => {
      // A BEGIN:VEVENT sitting inside a STANDARD has 'STANDARD', not 'VTIMEZONE', on top of the
      // stack — a check that only looks at a VTIMEZONE's DIRECT children never sees it. Unrefused,
      // the whole VEVENT ends up inside the recorded block's start..end range, so
      // removeOrphanedVTimezones's reference scan never sees its DTSTART;TZID=, calls the zone
      // orphaned, and splices the range — event included — out entirely.
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//x//EN',
        'BEGIN:VTIMEZONE', 'TZID:America/New_York',
        'BEGIN:STANDARD', 'DTSTART:19701101T020000', 'TZOFFSETFROM:-0400', 'TZOFFSETTO:-0500',
        'BEGIN:VEVENT', 'UID:real-event@example.com', 'SUMMARY:The one and only event',
        'DTSTART;TZID=Europe/London:20260601T090000', 'DTEND;TZID=Europe/London:20260601T100000',
        'END:VEVENT', 'END:STANDARD', 'END:VTIMEZONE', 'END:VCALENDAR',
      ].join('\r\n');
      assert.throws(() => removeOrphanedVTimezones(regenerateVTimezones(data, '\r\n')), InvalidInputError);
    });

    it('refuses a STANDARD nested inside a STANDARD (#166)', () => {
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0',
        'BEGIN:VTIMEZONE', 'TZID:Nested/Standard',
        'BEGIN:STANDARD', 'DTSTART:19700101T000000', 'TZOFFSETFROM:+0000', 'TZOFFSETTO:+0000',
        'BEGIN:STANDARD', 'DTSTART:19700101T000000', 'TZOFFSETFROM:+0000', 'TZOFFSETTO:+0000', 'END:STANDARD',
        'END:STANDARD',
        'END:VTIMEZONE', 'END:VCALENDAR',
      ].join('\r\n');
      assert.throws(() => removeOrphanedVTimezones(data), /malformed/);
    });

    it('refuses a VEVENT nested directly inside a VTIMEZONE, with the VTIMEZONE at physical line index 1 and no VERSION line', () => {
      // No VERSION:2.0 line at all: the depth-tracking scan has to find the VTIMEZONE's boundary
      // from BEGIN:/END: lines alone, not from any assumption about which line starts the body.
      const data = [
        'BEGIN:VCALENDAR',
        'BEGIN:VTIMEZONE', 'TZID:Europe/Paris',
        'BEGIN:VEVENT', 'UID:inner@fm', 'DTSTART:20260101T000000Z', 'END:VEVENT',
        'END:VTIMEZONE',
        'BEGIN:VEVENT', 'UID:real@fm', 'DTSTART;TZID=Europe/Paris:20260101T090000', 'END:VEVENT',
        'END:VCALENDAR',
      ].join('\r\n');
      assert.throws(() => removeOrphanedVTimezones(data), /malformed time zone definition/);
    });

    it('refuses the same shape with the VEVENT nested inside a DAYLIGHT instead of a STANDARD (#166)', () => {
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//x//EN',
        'BEGIN:VTIMEZONE', 'TZID:America/New_York',
        'BEGIN:DAYLIGHT', 'DTSTART:19700308T020000', 'TZOFFSETFROM:-0500', 'TZOFFSETTO:-0400',
        'BEGIN:VEVENT', 'UID:real-event@example.com', 'SUMMARY:The one and only event',
        'DTSTART;TZID=Europe/London:20260601T090000', 'DTEND;TZID=Europe/London:20260601T100000',
        'END:VEVENT', 'END:DAYLIGHT', 'END:VTIMEZONE', 'END:VCALENDAR',
      ].join('\r\n');
      assert.throws(() => removeOrphanedVTimezones(regenerateVTimezones(data, '\r\n')), InvalidInputError);
    });

    it('refuses a second BEGIN:VTIMEZONE nested inside a STANDARD, rather than absorbing its definition into the outer block (#166)', () => {
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0',
        'BEGIN:VTIMEZONE', 'TZID:Outer',
        'BEGIN:STANDARD', 'DTSTART:19700101T000000', 'TZOFFSETFROM:+0000', 'TZOFFSETTO:+0000',
        'BEGIN:VTIMEZONE', 'TZID:Inner',
        'BEGIN:STANDARD', 'DTSTART:19700101T000000', 'TZOFFSETFROM:+0000', 'TZOFFSETTO:+0000', 'END:STANDARD',
        'END:VTIMEZONE',
        'END:STANDARD',
        'END:VTIMEZONE', 'END:VCALENDAR',
      ].join('\r\n');
      assert.throws(() => removeOrphanedVTimezones(data), InvalidInputError);
    });

    it('gives an alias pair (differently spelled but zone-identical TZIDs) each their own literal block, none dangling (#166)', () => {
      // US/Pacific and America/Los_Angeles name the same physical zone. Only a stale block for
      // one spelling exists to start with, standing in for "start-only update, end already
      // stored under the other spelling".
      const staleBlock = [
        'BEGIN:VTIMEZONE', 'TZID:US/Pacific',
        'BEGIN:STANDARD', 'DTSTART:20250101T000000', 'TZOFFSETFROM:-0800', 'TZOFFSETTO:-0800', 'TZNAME:PST', 'END:STANDARD',
        'END:VTIMEZONE',
      ].join('\r\n');
      const dtstart = 'DTSTART;TZID=US/Pacific:20260320T090000';
      const dtend = 'DTEND;TZID=America/Los_Angeles:20260320T100000';
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', staleBlock,
        'BEGIN:VEVENT', 'UID:alias-pair@fm', 'DTSTAMP:20260301T000000Z',
        dtstart, dtend, 'SUMMARY:Alias pair',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      let result = regenerateVTimezones(data, '\r\n');
      result = removeOrphanedVTimezones(result);
      assert.ok(result.includes('TZID:US/Pacific'), result);
      assert.ok(result.includes('TZID:America/Los_Angeles'), result);
      assert.equal((result.match(/BEGIN:VTIMEZONE/g) || []).length, 2, result);
    });

    it('keeps a bare-LF resource entirely LF, the freshly generated block included (#166)', () => {
      // generateVTimezone's own lineEnding parameter DEFAULTS to '\r\n' when not given one explicitly.
      const dtstart = 'DTSTART;TZID=Australia/Sydney:20260320T090000';
      const dtend = 'DTEND;TZID=Australia/Sydney:20260320T100000';
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
        'UID:bare-lf-fresh@fm', 'DTSTAMP:20260301T000000Z',
        dtstart, dtend, 'SUMMARY:Bare LF',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\n');
      const result = regenerateVTimezones(data, '\n');
      assert.ok(!result.includes('\r'), result);
      assert.ok(result.includes('BEGIN:VTIMEZONE\nTZID:Australia/Sydney'), result);
      const vtzIdx = result.indexOf('BEGIN:VTIMEZONE');
      const veventIdx = result.indexOf('BEGIN:VEVENT');
      const endCalIdx = result.indexOf('END:VCALENDAR');
      assert.ok(vtzIdx !== -1 && vtzIdx < veventIdx && veventIdx < endCalIdx, result);
    });

    it('matches a stale VTIMEZONE block by its TZID even when TZID is not the first line inside it (#166)', () => {
      // extractVTimezoneBlocks reads TZID with parseICalValue, which scans every content line in
      // the block rather than assuming a fixed position.
      const staleBlock = [
        'BEGIN:VTIMEZONE',
        'LAST-MODIFIED:20240101T000000Z',
        'TZID:Australia/Sydney',
        'BEGIN:STANDARD', 'DTSTART:20250101T000000', 'TZOFFSETFROM:+1000', 'TZOFFSETTO:+1000', 'TZNAME:AEST', 'END:STANDARD',
        'END:VTIMEZONE',
      ].join('\r\n');
      const dtstart = 'DTSTART;TZID=Australia/Sydney:20260320T090000';
      const dtend = 'DTEND;TZID=Australia/Sydney:20260320T100000';
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', staleBlock,
        'BEGIN:VEVENT', 'UID:tzid-not-first@fm', 'DTSTAMP:20260301T000000Z',
        dtstart, dtend, 'SUMMARY:TZID not first',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const result = regenerateVTimezones(data, '\r\n');
      // Exactly one VTIMEZONE block remains: the stale one was recognised as Sydney's own (by
      // matching TZID anywhere inside the block) and replaced, rather than left in place beside
      // a second, freshly-inserted one.
      assert.equal((result.match(/BEGIN:VTIMEZONE/g) || []).length, 1, result);
      assert.ok(!result.includes('LAST-MODIFIED:20240101T000000Z'), result);
    });
  });
});
