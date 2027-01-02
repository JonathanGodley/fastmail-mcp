// How far a repeating event reaches: where its rule ends, as passed and as stored, and which time
// zone definitions its record gets for that (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { seriesEndMs } from './caldav-series-end.js';
import { coerceRecurrenceRule, recurrenceRuleLine } from './ical-recurrence-rule.js';
import { regenerateVTimezones, removeOrphanedVTimezones } from './ical-vtimezone.js';
import { InvalidInputError } from './coerce.js';
import { MAX_VTIMEZONE_SPAN_DAYS } from './vtimezone.js';

const DAY_MS = 24 * 60 * 60 * 1000;
const SYDNEY = 'Australia/Sydney';
const BRISBANE = 'Australia/Brisbane';
const NEW_YORK = 'America/New_York';

const vevent = (...lines: string[]) => ['BEGIN:VEVENT', 'UID:rules@example.com', ...lines, 'END:VEVENT'];
const calendar = (...lines: string[]) => ['BEGIN:VCALENDAR', ...lines, 'END:VCALENDAR'].join('\r\n');
const says = (message: string) => (err: unknown) => {
  assert.ok(err instanceof InvalidInputError, `expected InvalidInputError, got ${err}`);
  assert.equal(err.message, message);
  return true;
};

describe('when a series ends, from its stored rule', () => {
  const inNewYork = (rule: string) => calendar(...vevent(`DTSTART;TZID=${NEW_YORK}:20270107T090000`, 'DURATION:PT1H', rule));

  it('an end stored with no Z is on the clock of the series, not the configured one', () => {
    assert.equal(seriesEndMs(inNewYork('RRULE:FREQ=WEEKLY;UNTIL=20270121T090000'), SYDNEY), Date.parse('2027-01-21T15:00:00Z'));
  });

  it('space after a rule is no part of it', () => {
    assert.equal(seriesEndMs(inNewYork('RRULE:FREQ=WEEKLY;COUNT=2 '), SYDNEY), Date.parse('2027-01-14T15:00:00Z'));
  });

  it('a stored end in no form a calendar record has gives none, though it reads as a time elsewhere', () => {
    const data = calendar(...vevent(`DTSTART;TZID=${NEW_YORK}:20270107T090000`, 'DTEND:Jan 7 2027 15:00 Z (UTC)'));
    assert.equal(seriesEndMs(data, SYDNEY), undefined);
  });

  it('a rule line that holds no value gives no end', () => {
    assert.equal(seriesEndMs(inNewYork('RRULE;FREQ=WEEKLY'), SYDNEY), undefined);
  });
});

describe('a repeat rule as passed', () => {
  it('takes a count from text only where it is all digits', () => {
    assert.equal(coerceRecurrenceRule({ frequency: 'daily', count: ' 12 ' })?.count, 12);
    for (const text of ['1e3', 'x10', '10x', '1.5']) {
      assert.equal(coerceRecurrenceRule({ frequency: 'daily', count: text })?.count, text);
    }
  });

  it('is told which weekday the start is on only for a start in a zone', () => {
    const rule = { frequency: 'weekly', byDay: ['monday'] };
    const start = '2027-01-07T09:00:00';
    assert.throws(() => recurrenceRuleLine(rule, { start, untilZone: SYDNEY }), says('recurrenceRule.byDay must include the weekday of the start.'));
    assert.throws(() => recurrenceRuleLine(rule, { start, zone: NEW_YORK, untilZone: SYDNEY }),
      says('recurrenceRule.byDay must include the weekday of the start, a thursday on the clock of "America/New_York".'));
  });

  describe('whose last occurrence is as far on as a definition reaches', () => {
    const hostZone = Intl.DateTimeFormat().resolvedOptions().timeZone;
    const hostTz = process.env.TZ;
    before(() => { process.env.TZ = SYDNEY; });
    after(() => {
      process.env.TZ = hostZone;
      if (hostTz === undefined) delete process.env.TZ; else process.env.TZ = hostTz;
    });

    it('is written, though the clock of the host changes between the two dates', () => {
      const at = { start: '2027-03-01T09:00:00', zone: BRISBANE };
      assert.equal(recurrenceRuleLine({ frequency: 'daily', count: MAX_VTIMEZONE_SPAN_DAYS + 1 }, at), `RRULE:FREQ=DAILY;COUNT=${MAX_VTIMEZONE_SPAN_DAYS + 1}`);
      assert.throws(() => recurrenceRuleLine({ frequency: 'daily', count: MAX_VTIMEZONE_SPAN_DAYS + 2 }, at), /runs for more than 36600 days/);
    });
  });

  it('is refused for the year it reaches where the longest span ends as the year 10000 begins', () => {
    const start = new Date(Date.UTC(10000, 0, 1) - MAX_VTIMEZONE_SPAN_DAYS * DAY_MS).toISOString().slice(0, 10);
    assert.throws(() => recurrenceRuleLine({ frequency: 'daily', count: MAX_VTIMEZONE_SPAN_DAYS + 5 }, { start }), /runs past the year 9999/);
  });

  it('is refused where its end is the first instant of the year 10000', () => {
    const at = { start: '9999-12-02T09:00:00', zone: NEW_YORK };
    assert.equal(recurrenceRuleLine({ frequency: 'weekly', until: '9999-12-31T18:59:59' }, at), 'RRULE:FREQ=WEEKLY;UNTIL=99991231T235959Z');
    assert.throws(() => recurrenceRuleLine({ frequency: 'weekly', until: '9999-12-31T19:00:00' }, at), /runs past the year 9999/);
  });
});

describe('the time zone definitions a changed record gets', () => {
  const definition = (zone: string, start = '19700101T000000', ...more: string[]) =>
    ['BEGIN:VTIMEZONE', `TZID:${zone}`, ...more, 'BEGIN:STANDARD', `DTSTART:${start}`, 'TZOFFSETFROM:+1000', 'TZOFFSETTO:+1000', 'END:STANDARD', 'END:VTIMEZONE'];
  const daily = (zone: string, count: number, length = 'PT1H') => vevent(`DTSTART;TZID=${zone}:20270107T090000`, `DURATION:${length}`, `RRULE:FREQ=DAILY;COUNT=${count}`);
  const moved = (zone: string, start: string) => vevent(`RECURRENCE-ID;TZID=${zone}:20270108T090000`, `DTSTART;TZID=${zone}:${start}`, 'DURATION:PT1H');
  const FOREVER = 'as-forever';

  it('go by the first line of each kind', () => {
    const data = calendar(...vevent('DTSTART:20270107T090000Z', `DTSTART;TZID=${NEW_YORK}:20270107T090000`, 'DURATION:PT1H'));
    assert.equal(regenerateVTimezones(data, '\r\n'), data);
  });

  it('are not looked at where no time names a zone', () => {
    const data = calendar('BEGIN:VTIMEZONE', 'TZID:Broken', 'BEGIN:VALARM', 'END:VALARM', 'END:VTIMEZONE', ...vevent('DTSTART:20270107T090000Z', 'DURATION:PT1H', 'RRULE:FREQ=DAILY;COUNT=2'));
    assert.equal(regenerateVTimezones(data, '\r\n'), data);
  });

  it('are refused for one event longer than any can reach, and capped for a series', () => {
    const FAR = '21400107T090000';
    const tooLong = /^InvalidInputError: Event spans \d+ days; a time zone definition can cover at most 36600 days\./;
    const single = calendar(...vevent(`DTSTART;TZID=${BRISBANE}:20270107T090000`, `DTEND;TZID=${BRISBANE}:${FAR}`));
    assert.throws(() => regenerateVTimezones(single, '\r\n', FOREVER), tooLong);
    const series = calendar(...daily(BRISBANE, 3), ...moved(BRISBANE, FAR));
    assert.throws(() => regenerateVTimezones(series, '\r\n', 'refuse'), tooLong);
    assert.match(regenerateVTimezones(series, '\r\n', FOREVER), /TZUNTIL:2127/);
  });

  it('reach a last occurrence that ends exactly as far on as one can', () => {
    assert.match(regenerateVTimezones(calendar(...daily(BRISBANE, MAX_VTIMEZONE_SPAN_DAYS, 'PT24H')), '\r\n', 'refuse'), /TZUNTIL:2127/);
    assert.throws(() => regenerateVTimezones(calendar(...daily(BRISBANE, MAX_VTIMEZONE_SPAN_DAYS, 'PT24H1S')), '\r\n', 'refuse'), /runs for more than 36600 days/);
  });

  it('stay as stored on a series where they have no end, whatever the line endings', () => {
    const data = calendar(...definition(BRISBANE), ...daily(BRISBANE, 3));
    assert.equal(regenerateVTimezones(data, '\r\n'), data);
    const bare = data.replaceAll('\r\n', '\n');
    assert.equal(regenerateVTimezones(bare, '\n'), bare);
  });

  it('are replaced where they have an end, though it is their last line', () => {
    const bounded = definition(BRISBANE);
    bounded.splice(-1, 0, 'TZUNTIL:20270108T000000Z');
    const after = regenerateVTimezones(calendar(...bounded, ...daily(BRISBANE, 30)), '\r\n');
    assert.match(after, /TZUNTIL:20270205T000000Z/);
    assert.doesNotMatch(after, /TZUNTIL:20270108/);
  });

  it('are replaced where they start after the series, though a comment in them reads like the start of a part', () => {
    for (const comment of ['COMMENT:see BEGIN:STANDARD', 'COMMENT:see\rBEGIN:STANDARDS']) {
      const after = regenerateVTimezones(calendar(...definition(BRISBANE, '20280101T000000', comment), ...daily(BRISBANE, 3)), '\r\n');
      assert.doesNotMatch(after, /DTSTART:20280101T000000/, JSON.stringify(comment));
    }
  });

  it('go once nothing names them, for those named before the change, whatever its line endings', () => {
    const before = calendar(...definition(BRISBANE), ...vevent(`DTSTART;TZID=${BRISBANE}:20270107T090000`, 'DURATION:PT1H')).replaceAll('\r\n', '\n');
    const after = calendar(...definition(BRISBANE), ...vevent('DTSTART:20270106T230000Z', 'DURATION:PT1H'));
    assert.equal(removeOrphanedVTimezones(after, before), calendar(...vevent('DTSTART:20270106T230000Z', 'DURATION:PT1H')));
    const never = calendar(...vevent('DTSTART:20270106T230000Z')).replaceAll('\r\n', '\n');
    assert.equal(removeOrphanedVTimezones(after, never), after);
  });
});
