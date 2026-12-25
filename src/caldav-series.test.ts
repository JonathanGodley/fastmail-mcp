// The time zone definition and the end of a whole repeating record (#146).

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { InvalidInputError, resolveCalendarInstantMs } from './coerce.js';
import { regenerateVTimezones, seriesEndMs } from './caldav-client.js';
import { SeriesTooLongError } from './recurrence-step.js';
import { MAX_VTIMEZONE_SPAN_DAYS } from './vtimezone.js';

const SYDNEY = 'Australia/Sydney';
const NINE = [`DTSTART;TZID=${SYDNEY}:20270310T090000`, 'DURATION:PT1H'];
const vevent = (...lines: string[]) => ['BEGIN:VEVENT', 'UID:series@example.com', ...lines, 'END:VEVENT'];
const record = (...blocks: string[][]) => ['BEGIN:VCALENDAR', 'VERSION:2.0', ...blocks.flat(), 'END:VCALENDAR'].join('\r\n');
const definition = (tzid: string, ...extra: string[]) => ['BEGIN:VTIMEZONE', `TZID:${tzid}`, ...extra,
  'BEGIN:STANDARD', 'DTSTART:19700405T030000', 'RRULE:FREQ=YEARLY;BYMONTH=4;BYDAY=1SU', 'TZOFFSETFROM:+1100', 'TZOFFSETTO:+1000', 'END:STANDARD',
  'END:VTIMEZONE'];
const at = (clock: string, zone = SYDNEY) => resolveCalendarInstantMs(clock, zone);
const stamp = (ms: number) => new Date(ms).toISOString().replace(/[-:]|\.\d{3}/g, '');
const CENTURY_MS = MAX_VTIMEZONE_SPAN_DAYS * 24 * 60 * 60 * 1000;

describe('regenerateVTimezones on a record that repeats', () => {
  /** Each definition in the result, by zone, with the end it is bounded at. */
  const ends = (data: string, overlong?: 'refuse' | 'as-forever') =>
    [...regenerateVTimezones(data, '\r\n', overlong).matchAll(/BEGIN:VTIMEZONE\r\nTZID:(\S+)\r\n(?:TZUNTIL:(\S+))?/g)].map(m => [m[1], m[2]]);

  it('covers a counted or ended menu rule to the end of its last occurrence', () => {
    const expected = [[SYDNEY, stamp(at('2027-05-05T10:00:00'))]];
    assert.deepEqual(ends(record(vevent(...NINE, 'RRULE:FREQ=WEEKLY;COUNT=9'))), expected);
    assert.deepEqual(ends(record(vevent(...NINE, 'RRULE:FREQ=WEEKLY;UNTIL=20270504T230000Z'))), expected);
    assert.deepEqual(ends(record(vevent(...NINE, 'RRULE:FREQ=WEEKLY;UNTIL=20270504T225959Z'))), [[SYDNEY, stamp(at('2027-04-28T10:00:00'))]]);
    assert.deepEqual(ends(record(vevent(NINE[0], `DTEND;TZID=${SYDNEY}:20270310T100000`, 'RRULE:FREQ=WEEKLY;COUNT=9'))), expected);
  });

  it('covers a rule with no end, or outside the menu, for the longest span from the first start', () => {
    const expected = [[SYDNEY, stamp(at('2027-03-10T09:00:00') + CENTURY_MS)]];
    for (const rule of [
      'RRULE:FREQ=WEEKLY', 'RRULE:FREQ=DAILY;BYHOUR=9;COUNT=3', 'RRULE:FREQ=FORTNIGHTLY', 'RRULE:FREQ=WEEKLY;COUNT=2\r\nRRULE:FREQ=DAILY;COUNT=2',
      'RRULE:FREQ=WEEKLY;COUNT=2\r\nEXRULE:FREQ=DAILY',
    ]) assert.deepEqual(ends(record(vevent(...NINE, rule))), expected, rule);
  });

  it('covers every edited occurrence, before, between and after the series\' own, in its own zone', () => {
    const edited = (id: string, ...lines: string[]) => vevent(`RECURRENCE-ID;TZID=${SYDNEY}:${id}T090000`, ...lines);
    const master = vevent(...NINE, 'RRULE:FREQ=DAILY;COUNT=3');
    const later = edited('20270312', 'DTSTART;TZID=Pacific/Auckland:20270601T090000', 'DTEND;TZID=Asia/Tokyo:20270601T090000');
    const until = stamp(at('2027-06-01T09:00:00', 'Asia/Tokyo'));
    const expected = [[SYDNEY, until], ['Pacific/Auckland', until], ['Asia/Tokyo', until]];
    assert.deepEqual(ends(record(master, later)), expected);
    // The series block is the one with no RECURRENCE-ID, wherever it stands.
    assert.deepEqual(ends(record(later, master)).sort(), expected.sort());

    const earlier = edited('20270310', `DTSTART;TZID=${SYDNEY}:20260115T090000`, 'DURATION:PT1H');
    // The April and October 2026 changes are covered only by a span from the edited occurrence.
    const covered = regenerateVTimezones(record(master, earlier), '\r\n');
    assert.match(covered, /DTSTART:20260405T030000/);
    assert.match(covered, /DTSTART:20261004T020000/);
    assert.deepEqual(ends(record(vevent(...NINE, 'RRULE:FREQ=DAILY'), earlier)), [[SYDNEY, stamp(at('2026-01-15T09:00:00') + CENTURY_MS)]]);
  });

  it('covers the date an edited occurrence replaces, which a changed rule can leave past the last', () => {
    const data = record(vevent(...NINE, 'RRULE:FREQ=DAILY;COUNT=2'),
      vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270701T090000`, 'DTSTART:20270311T000000Z', 'DTEND:20270311T010000Z'));
    assert.deepEqual(ends(data), [[SYDNEY, stamp(at('2027-07-01T09:00:00'))]]);
    // It can name a zone nothing else in the record does.
    assert.deepEqual(ends(data.replace(`RECURRENCE-ID;TZID=${SYDNEY}`, 'RECURRENCE-ID;TZID=Asia/Tokyo')).map(([zone]) => zone), [SYDNEY, 'Asia/Tokyo']);
  });

  it('names the value of an edited occurrence it cannot place', () => {
    const master = vevent(...NINE, 'RRULE:FREQ=DAILY;COUNT=2');
    const refusal = (...lines: string[]) => () => regenerateVTimezones(record(master, vevent(...lines)), '\r\n');
    assert.throws(refusal('RECURRENCE-ID:20270311T000000Z', `DTSTART;TZID=${SYDNEY}:soon`), /Cannot place the start of an edited occurrence in time/);
    assert.throws(refusal(`RECURRENCE-ID;TZID=${SYDNEY}:soon`, ...NINE), /Cannot place the date an edited occurrence replaces in time/);
  });

  it('covers the longest span when the length of the series cannot be read', () => {
    assert.deepEqual(ends(record(vevent(NINE[0], 'DTEND;TZID=Example/Nowhere:20270310T100000', 'RRULE:FREQ=DAILY;COUNT=2'))),
      [[SYDNEY, stamp(at('2027-03-10T09:00:00') + CENTURY_MS)]]);
  });

  it('covers only the edited occurrences of a series that needs no definition itself', () => {
    const edited = vevent('RECURRENCE-ID;VALUE=DATE:20270311', ...NINE);
    for (const start of ['DTSTART;VALUE=DATE:20270310', 'DTSTART:20270310T090000', 'DTSTART:20270310T090000Z']) {
      assert.deepEqual(ends(record(vevent(start, 'RRULE:FREQ=DAILY'), edited)), [[SYDNEY, stamp(at('2027-03-10T10:00:00'))]], start);
    }
    const allDay = record(vevent('DTSTART;VALUE=DATE:20270310', 'RRULE:FREQ=DAILY'));
    assert.equal(regenerateVTimezones(allDay, '\r\n'), allDay);
  });

  it('leaves a definition with no end bound as stored, and replaces a bounded one', () => {
    const unbounded = record(definition(SYDNEY), vevent(...NINE, 'RRULE:FREQ=WEEKLY'));
    assert.equal(regenerateVTimezones(unbounded, '\r\n'), unbounded);
    const bounded = record(definition(SYDNEY, 'TZUNTIL:20270401T000000Z'), vevent(...NINE, 'RRULE:FREQ=WEEKLY;COUNT=9'));
    assert.deepEqual(ends(bounded), [[SYDNEY, stamp(at('2027-05-05T10:00:00'))]]);
    // Of two for one zone, a bounded one is enough to replace both.
    const twice = record(definition(SYDNEY), definition(SYDNEY, 'TZUNTIL:20270401T000000Z'), vevent(...NINE, 'RRULE:FREQ=WEEKLY;COUNT=9'));
    assert.deepEqual(ends(twice), [[SYDNEY, stamp(at('2027-05-05T10:00:00'))]]);
    // One zone's bound says nothing about another's.
    const other = record(definition('Asia/Tokyo', 'TZUNTIL:20270401T000000Z'), definition(SYDNEY), vevent(...NINE, 'RRULE:FREQ=WEEKLY'));
    assert.equal(regenerateVTimezones(other, '\r\n'), other);
    // A record of edited occurrences alone states no rule but still repeats.
    const orphans = record(definition(SYDNEY), ...['11', '12'].map(d => vevent(`RECURRENCE-ID;TZID=${SYDNEY}:202703${d}T090000`, ...NINE)));
    assert.equal(regenerateVTimezones(orphans, '\r\n'), orphans);
    // Only the zone that needs one gets one.
    const mixed = record(definition(SYDNEY), vevent(...NINE, 'RRULE:FREQ=WEEKLY;COUNT=2'),
      vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270317T090000`, 'DTSTART;TZID=Asia/Tokyo:20270317T090000', 'DURATION:PT1H'));
    assert.deepEqual(ends(mixed), [[SYDNEY, undefined], ['Asia/Tokyo', stamp(at('2027-03-17T10:00:00', 'Asia/Tokyo'))]]);
  });

  it('still replaces an unbounded definition on an event that does not repeat', () => {
    assert.deepEqual(ends(record(definition(SYDNEY), vevent(...NINE))), [[SYDNEY, stamp(at('2027-03-10T10:00:00'))]]);
  });

  it('refuses a menu rule longer than the longest span, or treats it as having no end when told it is stored', () => {
    const forever = [[SYDNEY, stamp(at('2027-03-10T09:00:00') + CENTURY_MS)]];
    for (const rule of ['FREQ=WEEKLY;COUNT=5300', 'FREQ=DAILY;COUNT=999999999', 'FREQ=DAILY;UNTIL=99991231T000000Z']) {
      const data = record(vevent(...NINE, `RRULE:${rule}`));
      assert.throws(() => regenerateVTimezones(data, '\r\n'), (err: Error) => {
        assert.ok(err instanceof SeriesTooLongError && err instanceof InvalidInputError);
        assert.match(err.message, /more than 36600 days .*longest this server can write\. Give it fewer occurrences/);
        return true;
      }, rule);
      assert.deepEqual(ends(data, 'as-forever'), forever, rule);
    }
    assert.deepEqual(ends(record(vevent(...NINE, 'RRULE:FREQ=WEEKLY;COUNT=9')), 'as-forever'), [[SYDNEY, stamp(at('2027-05-05T10:00:00'))]]);
    // 36,600 days is 5,228 weeks and 4 days.
    assert.equal(ends(record(vevent(...NINE, 'RRULE:FREQ=WEEKLY;COUNT=5229'))).length, 1);
    assert.throws(() => regenerateVTimezones(record(vevent(...NINE, 'RRULE:FREQ=WEEKLY;COUNT=5230')), '\r\n'), SeriesTooLongError);
  });

  it('caps a rule treated as endless at the longest span, leaving a later edited occurrence uncovered', () => {
    const far = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:21400310T090000`, `DTSTART;TZID=${SYDNEY}:21400310T090000`, 'DURATION:PT1H');
    const capped = [[SYDNEY, stamp(at('2027-03-10T09:00:00') + CENTURY_MS)]];
    const forever = record(vevent(...NINE, 'RRULE:FREQ=YEARLY'), far);
    assert.deepEqual(ends(forever), capped);
    assert.deepEqual(ends(forever, 'as-forever'), capped);
    assert.deepEqual(ends(record(vevent(...NINE, 'RRULE:FREQ=YEARLY;COUNT=200'), far), 'as-forever'), capped);
    // A stored rule that ends in reach is still not blocked by an edited occurrence that does not.
    assert.deepEqual(ends(record(vevent(...NINE, 'RRULE:FREQ=YEARLY;COUNT=2'), far), 'as-forever'), capped);
  });

  it('caps a rule treated as endless at the last second of the year 9999', () => {
    const from = (year: string, rule: string) => record(vevent(`DTSTART;TZID=${SYDNEY}:${year}0310T090000`, 'DURATION:PT1H', `RRULE:${rule}`));
    const capped = [[SYDNEY, '99991231T235959Z']];
    assert.deepEqual(ends(from('9950', 'FREQ=WEEKLY')), capped);
    assert.deepEqual(ends(from('9950', 'FREQ=WEEKLY'), 'as-forever'), capped);
    assert.deepEqual(ends(from('9990', 'FREQ=YEARLY;COUNT=20'), 'as-forever'), capped);
    // 23:00 on 31 December in New York is already the year 10000 in UTC.
    assert.deepEqual(ends(record(vevent('DTSTART;TZID=America/New_York:99991231T230000', 'RRULE:FREQ=DAILY'))), [['America/New_York', '99991231T235959Z']]);
  });

  it('says so when it is the year 9999 that a menu rule runs past', () => {
    const start = `DTSTART;TZID=${SYDNEY}:99900310T090000`;
    for (const lines of [[start, 'RRULE:FREQ=YEARLY;COUNT=20'], [start, `DTEND;TZID=${SYDNEY}:99910110T090000`, 'RRULE:FREQ=YEARLY;COUNT=10']]) {
      assert.throws(() => regenerateVTimezones(record(vevent(...lines)), '\r\n'), (err: Error) => {
        assert.ok(err instanceof SeriesTooLongError);
        assert.equal(err.message, 'This repeating event has an end, but runs past the year 9999, the last this server can write. Give it fewer occurrences or an earlier end.');
        return true;
      });
    }
  });

  it('refuses a record that lists dates, in whichever block', () => {
    const data = record(vevent(...NINE, 'RRULE:FREQ=DAILY'), vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270311T090000`, ...NINE, 'RDATE:20270401T000000Z'));
    assert.throws(() => regenerateVTimezones(data, '\r\n'), /repeating event that lists its dates/);
  });
});

describe('seriesEndMs', () => {
  const end = (...blocks: string[][]) => seriesEndMs(record(...blocks), SYDNEY);
  const editedTo = (start: string, ...rest: string[]) =>
    vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270311T090000`, `DTSTART;TZID=${SYDNEY}:${start}`, 'DURATION:PT2H', ...rest);

  it('is the end of the last occurrence of a counted or ended menu rule', () => {
    assert.equal(end(vevent(...NINE, 'RRULE:FREQ=WEEKLY;COUNT=9')), at('2027-05-05T10:00:00'));
    assert.equal(end(vevent(...NINE, 'RRULE:FREQ=WEEKLY;UNTIL=20270505T135959Z')), at('2027-05-05T10:00:00'));
    assert.equal(end(vevent('DTSTART:20270310T090000Z', 'DTEND:20270310T093000Z', 'RRULE:FREQ=DAILY;COUNT=2')), Date.parse('2027-03-11T09:30:00Z'));
    assert.equal(end(vevent('DTSTART:20270310T090000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;UNTIL=20270505T090000')), at('2027-05-05T10:00:00'));
    assert.equal(end(vevent('DTSTART:20270310T090000Z', 'RRULE:FREQ=DAILY;UNTIL=20270312T090000Z')), Date.parse('2027-03-12T09:00:00Z'));
    assert.equal(end(vevent('DTSTART:20270310T090000Z', 'RRULE:FREQ=DAILY;UNTIL=20270312T085959Z')), Date.parse('2027-03-11T09:00:00Z'));
  });

  it('gives the last occurrence the elapsed length a timed end states, across a clock change', () => {
    // Sydney's 4 April 2027 has 25 hours: 23:00 to 07:00 is eight hours, which end at 06:00 that night.
    const overnight = [`DTSTART;TZID=${SYDNEY}:20270327T230000`, `DTEND;TZID=${SYDNEY}:20270328T070000`];
    assert.equal(end(vevent(...overnight, 'RRULE:FREQ=WEEKLY;COUNT=2')), at('2027-04-04T06:00:00'));
    assert.equal(end(vevent(overnight[0], 'DTEND;TZID=UTC:20270327T200000', 'RRULE:FREQ=WEEKLY;COUNT=2')), at('2027-04-04T06:00:00'));
  });

  it('ends an all-day series at local midnight after its last day, however long each occurrence is', () => {
    const start = 'DTSTART;VALUE=DATE:20270310';
    assert.equal(end(vevent(start, 'RRULE:FREQ=WEEKLY;UNTIL=20270407T000000Z')), at('2027-04-08'));
    // Midnight UTC on 7 April is still the 6th in New York.
    assert.equal(seriesEndMs(record(vevent(start, 'RRULE:FREQ=WEEKLY;UNTIL=20270407T000000Z')), 'America/New_York'), at('2027-04-08', 'America/New_York'));
    assert.equal(end(vevent(start, 'DTEND;VALUE=DATE:20270312', 'RRULE:FREQ=WEEKLY;COUNT=5')), at('2027-04-09'));
    assert.equal(end(vevent(start, 'DURATION:P2D', 'RRULE:FREQ=WEEKLY;COUNT=5')), at('2027-04-09'));
    assert.equal(end(vevent(start, start.replace('DTSTART', 'DTEND'), 'RRULE:FREQ=WEEKLY;COUNT=5')), at('2027-04-08'));
  });

  it('is an edited occurrence\'s end when that is later, and not when it is earlier', () => {
    const master = vevent(...NINE, 'RRULE:FREQ=DAILY;COUNT=3');
    assert.equal(end(master, editedTo('20270601T090000')), at('2027-06-01T11:00:00'));
    assert.equal(end(editedTo('20270601T090000'), master), at('2027-06-01T11:00:00'));
    assert.equal(end(master, editedTo('20270101T090000')), at('2027-03-12T10:00:00'));
  });

  it('never comes for a rule with no end, outside the menu or past the step limit, whatever was edited', () => {
    for (const rule of ['RRULE:FREQ=WEEKLY', 'RRULE:FREQ=DAILY;BYHOUR=9;COUNT=3', 'RRULE:FREQ=DAILY;COUNT=40000', 'RRULE:FREQ=WEEKLY;BYDAY=MO;COUNT=2',
      'RRULE:FREQ=DAILY;COUNT=2\r\nRDATE:20270401T000000Z', 'RRULE:FREQ=DAILY;COUNT=2\r\nEXRULE:FREQ=DAILY', 'RDATE:20270401T000000Z']) {
      assert.equal(end(vevent(...NINE, rule)), undefined, rule);
      assert.equal(end(vevent(...NINE, rule), editedTo('20270601T090000')), undefined, rule);
    }
  });

  it('is the true end of a rule longer than a definition can cover, where the stepper reaches it', () => {
    assert.equal(end(vevent(`DTSTART;TZID=${SYDNEY}:19000310T090000`, 'DURATION:PT1H', 'RRULE:FREQ=YEARLY;COUNT=110')), at('2009-03-10T10:00:00'));
  });

  it('never comes when a block reaches further than one occurrence, or cannot be placed', () => {
    const master = vevent(...NINE, 'RRULE:FREQ=DAILY;COUNT=3');
    assert.equal(end(master, vevent('RECURRENCE-ID;RANGE=THISANDFUTURE:20270311T000000Z', ...NINE)), undefined);
    assert.equal(end(master, editedTo('20270311T090000', 'RRULE:FREQ=DAILY')), undefined);
    assert.equal(end(master, vevent('RECURRENCE-ID:20270311T000000Z', 'DTSTART;TZID=Example/Nowhere:20270311T090000')), undefined);
    assert.equal(end(vevent('DTSTART;TZID=Example/Nowhere:20270310T090000', 'RRULE:FREQ=DAILY;UNTIL=20270401T000000Z')), undefined);
    assert.equal(end(vevent('RRULE:FREQ=DAILY;COUNT=3')), undefined);
    assert.equal(end(master, master), undefined);
    assert.equal(end(), undefined);
  });

  it('is an event\'s own end when it does not repeat', () => {
    assert.equal(end(vevent(...NINE)), at('2027-03-10T10:00:00'));
  });
});
