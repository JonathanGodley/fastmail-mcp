// The time zone definition and the end of a whole repeating record (#146).

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { InvalidInputError, resolveCalendarInstantMs } from './coerce.js';
import { seriesEndMs } from './caldav-series-end.js';
import { regenerateVTimezones } from './ical-vtimezone.js';
import { SeriesTooLongError } from './recurrence-step.js';
import { MAX_VTIMEZONE_SPAN_DAYS } from './vtimezone.js';
import { changesWritten, firstWrong } from './testing/vtimezone-text.js';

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

// New York changed its dates in 2007, so a series from 2005 with no end has its changes listed.
const NEW_YORK = 'America/New_York';
const FROM_2005 = [`DTSTART;TZID=${NEW_YORK}:20050110T090000`, 'DURATION:PT1H'];
const LISTED = [[NEW_YORK, stamp(at('2005-01-10T09:00:00', NEW_YORK) + CENTURY_MS)]];

describe('regenerateVTimezones on a record that repeats', () => {
  /** Each definition in the result, by zone, with the end it is bounded at. */
  const ends = (data: string, overlong?: 'refuse' | 'as-forever') =>
    [...regenerateVTimezones(data, '\r\n', overlong).matchAll(/BEGIN:VTIMEZONE\r\nTZID:(\S+)\r\n(?:X-LIC-LOCATION:\S+\r\n)?(?:TZUNTIL:(\S+))?/g)].map(m => [m[1], m[2]]);

  it('covers a counted menu rule to the end of its last occurrence, and an ended one to its UNTIL plus the length', () => {
    const expected = [[SYDNEY, stamp(at('2027-05-05T10:00:00'))]];
    assert.deepEqual(ends(record(vevent(...NINE, 'RRULE:FREQ=WEEKLY;COUNT=9'))), expected);
    assert.deepEqual(ends(record(vevent(...NINE, 'RRULE:FREQ=WEEKLY;UNTIL=20270504T230000Z'))), expected);
    assert.deepEqual(ends(record(vevent(...NINE, 'RRULE:FREQ=WEEKLY;UNTIL=20270504T225959Z'))), [[SYDNEY, '20270504T235959Z']]);
    assert.deepEqual(ends(record(vevent(NINE[0], `DTEND;TZID=${SYDNEY}:20270310T100000`, 'RRULE:FREQ=WEEKLY;COUNT=9'))), expected);
    // An UNTIL with no Z is on the series' own clock; a date takes in its whole day.
    assert.deepEqual(ends(record(vevent(...NINE, 'RRULE:FREQ=WEEKLY;UNTIL=20270504T090000'))), [[SYDNEY, stamp(at('2027-05-04T10:00:00'))]]);
    assert.deepEqual(ends(record(vevent(...NINE, 'RRULE:FREQ=WEEKLY;UNTIL=20270504'))), [[SYDNEY, stamp(at('2027-05-05T00:59:59'))]]);
    // The last occurrence is in reach and the UNTIL is not.
    const past = record(vevent(...NINE, 'RRULE:FREQ=YEARLY;UNTIL=21271231T000000Z'));
    assert.doesNotThrow(() => ends(past));
    assert.deepEqual(ends(past), [[SYDNEY, stamp(at('2027-03-10T09:00:00') + CENTURY_MS)]]);
  });

  it('gives a rule with no end, or outside the menu, a definition with none, or the longest list from the first start', () => {
    for (const rule of [
      'RRULE:FREQ=WEEKLY', 'RRULE:FREQ=DAILY;BYHOUR=9;COUNT=3', 'RRULE:FREQ=FORTNIGHTLY', 'RRULE:FREQ=WEEKLY;COUNT=2\r\nRRULE:FREQ=DAILY;COUNT=2',
      'RRULE:FREQ=WEEKLY;COUNT=2\r\nEXRULE:FREQ=DAILY',
    ]) {
      assert.deepEqual(ends(record(vevent(...NINE, rule))), [[SYDNEY, undefined]], rule);
      assert.deepEqual(ends(record(vevent(...FROM_2005, rule))), LISTED, rule);
    }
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

    // A zone with one offset is defined from the earliest value in the record.
    const earlier = edited('20270310', 'DTSTART;TZID=Asia/Tokyo:20260115T090000', 'DURATION:PT1H');
    assert.match(regenerateVTimezones(record(master, earlier), '\r\n'), /TZID:Asia\/Tokyo\r\n[^]*?DTSTART:20260115T090000\r\nEND:STANDARD/);
    const before = vevent(`RECURRENCE-ID;TZID=${NEW_YORK}:20050110T090000`, `DTSTART;TZID=${NEW_YORK}:20041201T090000`, 'DURATION:PT1H');
    assert.deepEqual(ends(record(vevent(...FROM_2005, 'RRULE:FREQ=DAILY'), before)), [[NEW_YORK, stamp(at('2004-12-01T09:00:00', NEW_YORK) + CENTURY_MS)]]);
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
    const unread = 'DTEND;TZID=Example/Nowhere:20270310T100000';
    assert.deepEqual(ends(record(vevent(NINE[0], unread, 'RRULE:FREQ=DAILY;COUNT=2'))), [[SYDNEY, undefined]]);
    assert.deepEqual(ends(record(vevent(FROM_2005[0], unread, 'RRULE:FREQ=DAILY;COUNT=2'))), LISTED);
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

  describe('once an occurrence has moved', () => {
    const moved = (zone: string, id: string, to: string) => vevent(`RECURRENCE-ID;TZID=${zone}:${id}`, `DTSTART;TZID=${zone}:${to}`, 'DURATION:PT1H');
    const weekly = (zone: string, start: string) => vevent(`DTSTART;TZID=${zone}:${start}`, 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY');
    const definitionOf = (data: string) => data.slice(data.indexOf('BEGIN:VTIMEZONE'), data.indexOf('BEGIN:VEVENT')).trimEnd();
    const again = (stored: string, series: string[], ...edits: string[][]) =>
      definitionOf(regenerateVTimezones(record(stored.split('\r\n'), series, ...edits), '\r\n'));
    const written = (series: string[]) => definitionOf(regenerateVTimezones(record(series), '\r\n'));

    it('leaves a yearly definition that still covers every occurrence', () => {
      const series = weekly(SYDNEY, '20270310T090000');
      // Marked, since the same definition written afresh would read the same.
      const yearly = written(series).replace('BEGIN:STANDARD', 'X-EXAMPLE-NOTE:kept\r\nBEGIN:STANDARD');
      assert.match(yearly, /RRULE:FREQ=YEARLY/);
      assert.equal(again(yearly, series, moved(SYDNEY, '20270317T090000', '20100317T090000'), moved(SYDNEY, '20270324T090000', '21900324T090000')), yearly);
      // Sydney's first part starts at 3:00 on 6 April 2008, summer time.
      assert.equal(again(yearly, series, moved(SYDNEY, '20270317T090000', '20080406T040000')), yearly);
      assert.notEqual(again(yearly, series, moved(SYDNEY, '20270317T090000', '20080406T010000')), yearly);
    });

    it('lists again, from the earliest occurrence, where it listed', () => {
      const series = vevent(...FROM_2005, 'RRULE:FREQ=WEEKLY');
      const relisted = again(written(series), series, moved(NEW_YORK, '20050117T090000', '20030117T090000'));
      assert.doesNotMatch(relisted, /RRULE/);
      assert.match(relisted, new RegExp(`TZUNTIL:${stamp(at('2003-01-17T09:00:00', NEW_YORK) + CENTURY_MS)}`));
      assert.match(relisted, /DTSTART:20021027T020000/);
      // Also where the list already covers the new date: it is after the list's first change, of 31 October 2004.
      const earlier = again(written(series), series, moved(NEW_YORK, '20050117T090000', '20041115T090000'));
      assert.match(earlier, new RegExp(`TZUNTIL:${stamp(at('2004-11-15T09:00:00', NEW_YORK) + CENTURY_MS)}`));
    });

    it('reads a definition\'s first date to the second, on the offset before it', () => {
      const HONG_KONG = 'Asia/Hong_Kong';
      const series = weekly(HONG_KONG, '20270111T090000');
      // Midnight at 4:30:15 behind UTC is 12:30:15 in Hong Kong. The lines end in a space, as some programs leave them.
      const odd = ['BEGIN:VTIMEZONE', `TZID:${HONG_KONG}`, 'BEGIN:STANDARD', 'DTSTART:20270104T000000 ', 'TZOFFSETFROM:-043015 ', 'TZOFFSETTO:+0800',
        'END:STANDARD', 'END:VTIMEZONE'].join('\r\n');
      assert.equal(again(odd, series, moved(HONG_KONG, '20270118T090000', '20270104T123015')), odd);
      assert.notEqual(again(odd, series, moved(HONG_KONG, '20270118T090000', '20270104T123014')), odd);
    });

    // The offset at the new date differs from the one the first definition starts with. `past` is a
    // history every release of the zone data has; the rest follow changes of 2026.
    for (const [zone, start, to, past] of [
      ['America/Mexico_City', '20230109T090000', '20220701T090000', true],
      ['America/Sao_Paulo', '20200106T090000', '20181220T090000', true],
      ['Europe/Istanbul', '20170102T090000', '20160110T090000', true],
      ['Asia/Amman', '20230102T090000', '20220110T090000', true],
      ['America/Nuuk', '20270111T090000', '20230110T090000', true],
      ['Africa/Casablanca', '20260921T090000', '20260918T090000', false],
      ['America/Winnipeg', '20260309T090000', '20260306T090000', false],
      ['America/Vancouver', '20270111T090000', '20260115T090000', false],
    ] as Array<[string, string, string, boolean]>) {
      it(`replaces one that starts after the occurrence's new date: ${zone}`, () => {
        const series = weekly(zone, start);
        const first = written(series);
        const movedMs = at(to.replace(/^(....)(..)(..T..)(..)(..)$/, '$1-$2-$3:$4:$5'), zone);
        if (past) assert.ok(changesWritten(first, movedMs)[0].ms > movedMs, first);
        const second = again(first, series, moved(zone, `${start.slice(0, 8)}T090000`, to));
        assert.ok(changesWritten(second, movedMs)[0].ms <= movedMs, second);
        assert.equal(firstWrong(zone, second, movedMs + 20 * 366 * 24 * 60 * 60 * 1000), undefined);
      });
    }

    it('replaces another program\'s too, but not one whose dates it cannot read', () => {
      const series = weekly('Asia/Hong_Kong', '20270111T090000');
      const edit = moved('Asia/Hong_Kong', '20270118T090000', '20270104T090000');
      // As the web app writes it.
      const app = ['BEGIN:VTIMEZONE', 'TZID:Asia/Hong_Kong', 'LAST-MODIFIED:20261217T181449Z', 'X-LIC-LOCATION:Asia/Hong_Kong',
        'BEGIN:STANDARD', 'TZNAME:HKT', 'TZOFFSETFROM:+0800', 'TZOFFSETTO:+0800', 'DTSTART:20270111T090000', 'END:STANDARD', 'END:VTIMEZONE'].join('\r\n');
      assert.equal(again(app, series), app);
      assert.match(again(app, series, edit), /DTSTART:20270104T090000\r\nEND:STANDARD/);
      for (const unread of [app.replace('DTSTART:20270111T090000', 'DTSTART:soon'), app.replace('\r\nDTSTART:20270111T090000', ''),
        app.replace('TZOFFSETFROM:+0800\r\n', ''), app.replace('FROM:+0800', 'FROM:+0800x'), app.replace('FROM:+0800', 'FROM:x+0800')]) {
        assert.equal(again(unread, series, edit), unread);
      }
    });
  });

  it('still replaces an unbounded definition on an event that does not repeat', () => {
    assert.deepEqual(ends(record(definition(SYDNEY), vevent(...NINE))), [[SYDNEY, stamp(at('2027-03-10T10:00:00'))]]);
  });

  it('refuses a menu rule longer than the longest span, or treats it as having no end when told it is stored', () => {
    const forever = [[SYDNEY, undefined]];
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

  it('caps the list of a rule treated as endless at the longest span, leaving a later edited occurrence uncovered', () => {
    const far = (zone: string) => vevent(`RECURRENCE-ID;TZID=${zone}:21400310T090000`, `DTSTART;TZID=${zone}:21400310T090000`, 'DURATION:PT1H');
    const forever = record(vevent(...FROM_2005, 'RRULE:FREQ=YEARLY'), far(NEW_YORK));
    assert.deepEqual(ends(forever), LISTED);
    assert.deepEqual(ends(forever, 'as-forever'), LISTED);
    assert.deepEqual(ends(record(vevent(...FROM_2005, 'RRULE:FREQ=YEARLY;COUNT=200'), far(NEW_YORK)), 'as-forever'), LISTED);
    // A stored rule that ends in reach is still not blocked by an edited occurrence that does not.
    assert.deepEqual(ends(record(vevent(...NINE, 'RRULE:FREQ=YEARLY;COUNT=2'), far(SYDNEY)), 'as-forever'),
      [[SYDNEY, stamp(at('2027-03-10T09:00:00') + CENTURY_MS)]]);
  });

  it('writes a rule treated as endless near the year 9999', () => {
    const from = (year: string, rule: string) => record(vevent(`DTSTART;TZID=${SYDNEY}:${year}0310T090000`, 'DURATION:PT1H', `RRULE:${rule}`));
    const capped = [[SYDNEY, undefined]];
    assert.deepEqual(ends(from('9950', 'FREQ=WEEKLY')), capped);
    assert.deepEqual(ends(from('9950', 'FREQ=WEEKLY'), 'as-forever'), capped);
    assert.deepEqual(ends(from('9990', 'FREQ=YEARLY;COUNT=20'), 'as-forever'), capped);
    // 23:00 on 31 December in New York is already the year 10000 in UTC.
    assert.deepEqual(ends(record(vevent('DTSTART;TZID=America/New_York:99991231T230000', 'RRULE:FREQ=DAILY'))), [['America/New_York', undefined]]);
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
    // One that ends before its start is over with that start.
    assert.equal(seriesEndMs(record(vevent(start, 'RRULE:FREQ=WEEKLY;UNTIL=20270301T000000Z')), 'America/New_York'), at('2027-03-11', 'America/New_York'));
    assert.equal(end(vevent(start, 'DTEND;VALUE=DATE:20270312', 'RRULE:FREQ=WEEKLY;COUNT=5')), at('2027-04-09'));
    assert.equal(end(vevent(start, 'DURATION:P2D', 'RRULE:FREQ=WEEKLY;COUNT=5')), at('2027-04-09'));
    assert.equal(end(vevent(start, start.replace('DTSTART', 'DTEND'), 'RRULE:FREQ=WEEKLY;COUNT=5')), at('2027-04-08'));
  });

  it('is an edited occurrence\'s end when that is later, and not when it is earlier', () => {
    const master = vevent(...NINE, 'RRULE:FREQ=DAILY;COUNT=3');
    assert.equal(end(master, editedTo('20270601T090000')), at('2027-06-01T11:00:00'));
    assert.equal(end(editedTo('20270601T090000'), master), at('2027-06-01T11:00:00'));
    assert.equal(end(master, editedTo('20270101T090000')), at('2027-03-12T10:00:00'));
    // All-day, though it is stored as a clock with no zone.
    assert.equal(end(vevent('DTSTART;VALUE=DATE:20270310', 'RRULE:FREQ=DAILY;COUNT=3'), vevent('RECURRENCE-ID;VALUE=DATE:20270311',
      'DTSTART:20270601T133000', 'DURATION:PT1H', 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE')), at('2027-06-02'));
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
