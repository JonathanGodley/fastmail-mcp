// Changing a whole repeating event (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { updateCalendarEventContent } from './caldav-write-text.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import {
  accepted, at, BOUNDED, changeAll, changed, definitionOf, EDITED, makeServer, record, refusesAll,
  series, sorted, swapped, SYDNEY, title, UID, vevent,
} from './testing/caldav-whole-series-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

describe('update_calendar_event series: a move to another date', () => {
  const moveTo = async (stored: string[][], day: string, fields: UpdateEventFields = {}) => {
    const call = { start: `${day}T09:00:00`, moveSeriesTo: true, ...fields };
    const { blocks, result, data } = await changeAll(record(stored), call);
    const plan = await accepted(makeServer(record(stored)).client.planCalendarUpdate(UID, { series: true, ...call }));
    const { move, pastEnd } = result.series ?? {};
    assert.deepEqual({ move: plan.series?.move, pastEnd: plan.series?.pastEnd }, { move, pastEnd }, 'the prompt says what the result does');
    return { blocks, move, pastEnd, data, rule: blocks[0].find(l => l.startsWith('RRULE:'))?.slice(6), text: updateCalendarEventContent(result, '')[0].text };
  };

  // Starts are on or after 1 February 2027, a Monday, but for the monthly ones.
  const rules: Array<[what: string, from: string, rule: string, to: string, after: string, words?: [string, string]]> = [
    ['daily', '20270201', 'FREQ=DAILY;INTERVAL=3;COUNT=9', '2027-02-04', 'FREQ=DAILY;INTERVAL=3;COUNT=9'],
    ['yearly', '20270201', 'FREQ=YEARLY', '2027-02-04', 'FREQ=YEARLY'],
    ['weekly with no weekday named', '20270201', 'FREQ=WEEKLY;INTERVAL=2', '2027-01-28', 'FREQ=WEEKLY;INTERVAL=2'],
    ['the second weekly choice', '20270206', 'FREQ=WEEKLY;BYDAY=SA,SU', '2027-01-25', 'FREQ=WEEKLY;BYDAY=MO,WE,FR', ['weekly on Saturday and Sunday', 'weekly on Monday, Wednesday and Friday']],
    ['the second weekly choice, with its other parts', '20270202', 'BYDAY=TU,TH;FREQ=WEEKLY;INTERVAL=2;COUNT=8;WKST=MO', '2027-02-06', 'BYDAY=SA,SU;FREQ=WEEKLY;INTERVAL=2;COUNT=8;WKST=MO',
      ['every 2 weeks on Tuesday and Thursday', 'every 2 weeks on Saturday and Sunday']],
    ['the second weekly choice to one that has the same', '20270201', 'FREQ=WEEKLY;BYDAY=FR,MO,WE', '2027-02-03', 'FREQ=WEEKLY;BYDAY=FR,MO,WE'],
    ['Monday to Friday, to a weekday', '20270201', 'FREQ=WEEKLY;BYDAY=MO,TU,WE,TH,FR', '2027-02-05', 'FREQ=WEEKLY;BYDAY=MO,TU,WE,TH,FR'],
    ['Monday to Friday, to a Saturday', '20270201', 'FREQ=WEEKLY;BYDAY=MO,TU,WE,TH,FR', '2027-02-06', 'FREQ=WEEKLY', ['weekly on Monday, Tuesday, Wednesday, Thursday and Friday', 'weekly']],
    ['the weekend, where the rule names its days first', '20270201', 'BYDAY=MO,TU,WE,TH,FR;FREQ=WEEKLY', '2027-02-06', 'FREQ=WEEKLY', ['weekly on Monday, Tuesday, Wednesday, Thursday and Friday', 'weekly']],
    ['another weekly set', '20270203', 'FREQ=WEEKLY;BYDAY=MO,WE,TH', '2027-02-05', 'FREQ=WEEKLY;BYDAY=MO,WE,TH,FR', ['weekly on Monday, Wednesday and Thursday', 'weekly on Monday, Wednesday, Thursday and Friday']],
    ['one named weekday', '20270202', 'FREQ=WEEKLY;BYDAY=TU', '2027-02-04', 'FREQ=WEEKLY;BYDAY=TU,TH', ['weekly on Tuesday', 'weekly on Tuesday and Thursday']],
    ['monthly on the day of the month', '20270201', 'FREQ=MONTHLY', '2027-02-04', 'FREQ=MONTHLY'],
    ['monthly on the 2nd of a weekday, to a 4th that is the last too', '20270112', 'FREQ=MONTHLY;BYDAY=2TU', '2027-01-26', 'FREQ=MONTHLY;BYDAY=4TU', ['monthly on the 2nd Tuesday', 'monthly on the 4th Tuesday']],
    ['monthly on the 2nd of a weekday, to a 5th', '20270112', 'FREQ=MONTHLY;BYDAY=2TU;COUNT=4', '2027-01-29', 'FREQ=MONTHLY;BYDAY=5FR;COUNT=4', ['monthly on the 2nd Tuesday', 'monthly on the 5th Friday']],
    ['monthly on the last of a weekday, to a last one', '20270126', 'FREQ=MONTHLY;BYDAY=-1TU', '2027-01-28', 'FREQ=MONTHLY;BYDAY=-1TH', ['monthly on the last Tuesday', 'monthly on the last Thursday']],
    ['monthly on the last of a weekday, elsewhere', '20270126', 'FREQ=MONTHLY;BYDAY=-1TU', '2027-01-21', 'FREQ=MONTHLY', ['monthly on the last Tuesday', 'monthly']],
  ];
  for (const [what, from, before, to, after, words] of rules) {
    it(`the rule afterwards: ${what}`, async () => {
      const { rule, move, text } = await moveTo([series(`${from}T090000`, before)], to);
      assert.equal(rule, after);
      const first = `${from.slice(0, 4)}-${from.slice(4, 6)}-${from.slice(6)}T09:00:00`;
      assert.deepEqual(move, { from: first, ...(words ? { rule: { before: words[0], after: words[1] } } : {}) });
      assert.ok(text.includes(`The first start was ${first}. ${words ? `The repeat rule changed from ${words[0]} to ${words[1]}. ` : ''}Start ${to}T09:00:00`), text);
    });
  }

  it('moves to an earlier date with its deleted and edited occurrences, its number raised once and its definition kept', async () => {
    const stored = [series('20270201T090000', 'FREQ=WEEKLY', at('EXDATE', '20270208T090000')),
      vevent(at('RECURRENCE-ID', '20270215T090000'), at('DTSTART', '20270215T090000'), 'DURATION:PT1H', 'SUMMARY:Edited', 'SEQUENCE:3'),
      vevent(at('RECURRENCE-ID', '20270222T090000'), at('DTSTART', '20270222T153000'), 'DURATION:PT2H', 'SUMMARY:Own', 'SEQUENCE:2')];
    const { blocks, data } = await moveTo(stored, '2027-01-29');
    assert.deepEqual(sorted(blocks), sorted([
      changed(stored[0], { DTSTART: at('DTSTART', '20270129T090000'), EXDATE: at('EXDATE', '20270205T090000') }),
      changed(stored[1], { RECURRENCE: at('RECURRENCE-ID', '20270212T090000'), DTSTART: at('DTSTART', '20270212T090000') }),
      changed(stored[2], { RECURRENCE: at('RECURRENCE-ID', '20270219T090000') }),
    ]));
    assert.equal(definitionOf(data), definitionOf(EDITED));
  });

  it('a move of the date and the time in one call moves both, and a new rule in it is used as passed', async () => {
    const stored = [series('20270201T090000', 'FREQ=WEEKLY;BYDAY=MO,WE,FR', at('EXDATE', '20270203T090000'))];
    const both = await moveTo(stored, '2027-02-02', { start: '2027-02-02T10:30:00', end: '2027-02-02T12:00:00' });
    assert.deepEqual(sorted(both.blocks), sorted([changed(stored[0], {
      DTSTART: at('DTSTART', '20270202T103000'), DURATION: 'DURATION:PT1H30M', RRULE: 'RRULE:FREQ=WEEKLY;BYDAY=TU,TH', EXDATE: at('EXDATE', '20270204T103000'),
    })]));
    const passed = await moveTo(stored, '2027-02-02', { recurrenceRule: { frequency: 'weekly', byDay: ['tuesday', 'sunday'] } });
    assert.equal(passed.rule, 'FREQ=WEEKLY;BYDAY=TU,SU');
    assert.equal(passed.move?.rule, undefined, 'the caller named it');
  });

  it('an end date in the rule stays on its day, and is told where it leaves the rule fewer occurrences', async () => {
    const until = '2027-03-01T23:59:59';
    const { rule, move, text } = await moveTo([series('20270201T090000', 'FREQ=WEEKLY;UNTIL=20270301T125959Z')], '2027-02-03');
    assert.equal(rule, 'FREQ=WEEKLY;UNTIL=20270301T125959Z');
    assert.deepEqual(move?.fewer, { before: 5, after: 4, until });
    assert.match(text, /The rule still ends on 2027-03-01T23:59:59, up to which it now gives 4 occurrences, not 5\./);
    assert.deepEqual((await moveTo([series('20270201T090000', 'FREQ=WEEKLY;UNTIL=20270301T125959Z')], '2027-01-29')).move, { from: '2027-02-01T09:00:00' }, 'as many as before');
    const earlier = await moveTo([series('20270105T090000', 'FREQ=WEEKLY;UNTIL=20270202T125959Z')], '2026-12-01');
    assert.deepEqual(earlier.move?.more, { before: 5, after: 10, until: '2027-02-02T23:59:59' });
    assert.match(earlier.text, /The rule still ends on 2027-02-02T23:59:59, up to which it now gives 10 occurrences, not 5\./);
    // A rule passed in the same call is the caller's own.
    const passed = { recurrenceRule: { frequency: 'weekly', until: '2027-03-01' } };
    for (const day of ['2027-02-03', '2027-01-04']) {
      assert.deepEqual((await moveTo([series('20270201T090000', 'FREQ=WEEKLY;UNTIL=20270301T125959Z')], day, passed)).move, { from: '2027-02-01T09:00:00' }, day);
    }
    const split = await moveTo([series('20270201T090000', 'FREQ=WEEKLY;UNTIL=20270228T220000Z')], '2027-02-03');
    assert.equal(split.rule, 'FREQ=WEEKLY;UNTIL=20270301T125959Z', 'an end partway through a day becomes the end of that day');
    const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
    const allDay = vevent(day('DTSTART', '20270201'), 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;UNTIL=20270301T000000Z', day('EXDATE', '20270208'), 'SEQUENCE:3');
    const moved = await moveTo([allDay], '', { start: '2027-02-03' });
    assert.equal(moved.rule, 'FREQ=WEEKLY;UNTIL=20270301T000000Z');
    assert.deepEqual(moved.move, { from: '2027-02-01', fewer: { before: 5, after: 4, until: '2027-03-01' } });
  });

  it('a deletion that no longer matches a date the rule gives is told, with the date it was made on', async () => {
    // 11 February, a Thursday, goes to Saturday the 13th, which the rule does not give; the rule gives the 11th again.
    const stored = series('20270203T090000', 'FREQ=WEEKLY;BYDAY=MO,WE,TH', at('EXDATE', '20270211T090000,20270217T090000,20270211T090000'));
    const { blocks, move, text } = await moveTo([stored], '2027-02-05');
    assert.ok(blocks[0].includes(at('EXDATE', '20270213T090000,20270219T090000,20270213T090000')), blocks[0].join('\n'));
    assert.deepEqual(move?.undeleted, ['2027-02-11T09:00:00']);
    assert.match(text, / 1 deleted occurrence is no longer left out, because its exclusion does not fall on a date the rule now gives: it was deleted from 2027-02-11T09:00:00\./);
    const two = await moveTo([series('20270112T090000', 'FREQ=MONTHLY;BYDAY=2TU', at('EXDATE', '20270209T090000,20270309T090000'))], '2027-01-14');
    assert.deepEqual(two.move?.undeleted, undefined, 'both Thursdays are 2nd ones too');
    const monthly = await moveTo([series('20270126T090000', 'FREQ=MONTHLY;BYDAY=-1TU', at('EXDATE', '20270223T090000,20270330T090000'))], '2027-01-21');
    assert.deepEqual(monthly.move?.undeleted, ['2027-02-23T09:00:00', '2027-03-30T09:00:00']);
    assert.match(monthly.text, / 2 deleted occurrences are no longer left out, because their exclusions do not fall on a date the rule now gives: they were deleted from 2027-02-23T09:00:00, 2027-03-30T09:00:00\./);
  });

  it('a deletion that never matched an occurrence, or that goes past the rule\'s end, is not', async () => {
    const stray = await moveTo([series('20270203T090000', 'FREQ=WEEKLY;BYDAY=MO,WE,TH', at('EXDATE', '20270212T090000'))], '2027-02-05');
    assert.equal(stray.move?.undeleted, undefined);
    const last = await moveTo([series('20270201T090000', 'FREQ=WEEKLY;UNTIL=20270301T125959Z', at('EXDATE', '20270301T090000'))], '2027-02-03');
    assert.equal(last.move?.undeleted, undefined);
    // Past the end, but the rule gives its own date again.
    const again = await moveTo([series('20270203T090000', 'FREQ=WEEKLY;BYDAY=MO,WE,TH;UNTIL=20270212T125959Z', at('EXDATE', '20270211T090000'))], '2027-02-05');
    assert.deepEqual(again.move?.undeleted, ['2027-02-11T09:00:00']);
  });

  it('an edited occurrence that no longer replaces one the rule gives is counted', async () => {
    const edited = (day: string) => vevent(at('RECURRENCE-ID', `${day}T090000`), at('DTSTART', `${day}T090000`), 'DURATION:PT1H', 'SUMMARY:Edited', 'SEQUENCE:3');
    const stored = series('20270203T090000', 'FREQ=WEEKLY;BYDAY=MO,WE,TH');
    const one = await moveTo([stored, edited('20270211'), edited('20270210')], '2027-02-05');
    assert.equal(one.move?.extra, 1);
    assert.match(one.text, / 1 edited occurrence no longer stands in for one the rule gives, so it is an extra one\./);
    const two = await moveTo([stored, edited('20270211'), edited('20270218')], '2027-02-05');
    assert.match(two.text, / 2 edited occurrences no longer stand in for ones the rule gives, so they are extra ones\./);
    // The rule replaced is not one that can be asked, so each is taken for one of its occurrences.
    const hourly = await moveTo([series('20270203T090000', 'FREQ=HOURLY'), edited('20270211')], '2027-02-04', { recurrenceRule: { frequency: 'monthly' } });
    assert.equal(hourly.move?.extra, 1);
  });

  describe('past the rule\'s end', () => {
    const ended = series('20270201T090000', 'FREQ=WEEKLY;UNTIL=20270222T125959Z', at('EXDATE', '20270208T090000'));
    const edited = vevent(at('RECURRENCE-ID', '20270215T090000'), at('DTSTART', '20270315T090000'), 'DURATION:PT1H', 'SUMMARY:Edited', 'SEQUENCE:3');
    const said = (listed: string, shownOnce = ', and Fastmail shows it once, on its first date') => ` The end of the repeat rule, 2027-02-22T23:59:59, is now before the first start. The calendar server lists no occurrence of the series${listed}. `
      + `The series can still be read by its id${shownOnce}.`;

    it('is taken, and what is listed afterwards is told', async () => {
      const { blocks, move, pastEnd, text } = await moveTo([ended, edited], '2027-03-01');
      assert.deepEqual(sorted(blocks), sorted([
        changed(ended, { DTSTART: at('DTSTART', '20270301T090000'), EXDATE: at('EXDATE', '20270308T090000') }),
        changed(edited, { RECURRENCE: at('RECURRENCE-ID', '20270315T090000') }),
      ]));
      assert.deepEqual(move, { from: '2027-02-01T09:00:00' });
      assert.deepEqual(pastEnd, { until: '2027-02-22T23:59:59', edited: 1 });
      assert.ok(text.includes(said(' except its 1 edited one')), text);
      assert.ok((await moveTo([ended], '2027-03-01')).text.includes(said('')));
      const early = await moveTo([ended, swapped(edited, { DTSTART: at('DTSTART', '20270224T090000') })], '2027-03-01');
      assert.ok(early.text.includes(said(' except its 1 edited one')), 'one that itself starts before the first start is listed too');
    });

    it('does not say Fastmail shows it on a first date that is deleted or edited to another start', async () => {
      const deleted = await moveTo([swapped(ended, { EXDATE: at('EXDATE', '20270201T090000') })], '2027-03-01');
      assert.deepEqual(deleted.pastEnd, { until: '2027-02-22T23:59:59', edited: 0, firstGone: true });
      assert.ok(deleted.text.includes(said('', '')), deleted.text);
      const first = vevent(at('RECURRENCE-ID', '20270201T090000'), at('DTSTART', '20270201T090000'), 'DURATION:PT1H', 'SUMMARY:Edited', 'SEQUENCE:3');
      assert.deepEqual((await moveTo([ended, swapped(first, { DTSTART: at('DTSTART', '20270401T090000') })], '2027-03-01')).pastEnd, { until: '2027-02-22T23:59:59', edited: 1, firstGone: true });
      assert.deepEqual((await moveTo([ended, first], '2027-03-01')).pastEnd, { until: '2027-02-22T23:59:59', edited: 1 });
    });

    it('leaves a definition that reaches the first occurrence\'s end, or a later edited one\'s', async () => {
      const ends = async (stored: string[][]) => definitionOf((await changeAll(record(stored, BOUNDED), { start: '2027-03-01T09:00:00', moveSeriesTo: true })).data).match(/^TZUNTIL:.*$/gm);
      assert.deepEqual(await ends([ended]), ['TZUNTIL:20270228T230000Z']);
      assert.deepEqual(await ends([ended, edited]), ['TZUNTIL:20270314T230000Z']);
    });

    it('leaves a series that still takes a field, its own values and a new time, and needs a rule to go to another date', async () => {
      const past = series('20270301T090000', 'FREQ=WEEKLY;UNTIL=20270222T125959Z');
      const follower = vevent(at('RECURRENCE-ID', '20270315T090000'), at('DTSTART', '20270315T090000'), 'DURATION:PT1H', 'SEQUENCE:3');
      assert.deepEqual((await changeAll(record([past, edited]), { title })).result.series, undefined, 'only a move says what is listed');
      const { client, puts } = makeServer(record([past, edited]));
      const same = { start: '2027-03-01T09:00:00', recurrenceRule: { until: '2027-02-22T23:59:59', frequency: 'weekly' } };
      assert.deepEqual((await accepted(client.updateCalendarEvent(UID, { series: true, ...same }))).unchanged, { of: 'series' });
      assert.equal(puts.length, 0);
      const { result, blocks } = await changeAll(record([past, follower]), { start: '2027-03-01T11:00:00' });
      assert.ok(blocks[1].includes(at('DTSTART', '20270315T110000')));
      assert.deepEqual(result.series, { pastEnd: { until: '2027-02-22T23:59:59', edited: 1 } });
      const move = { start: '2027-02-15T09:00:00', moveSeriesTo: true };
      await refusesAll(record([past]), move, /its first occurrence starts at 2027-03-01T09:00:00, and its repeat rule ends before that, so its days cannot be moved with the start\. Pass recurrenceRule too, /);
      await refusesAll(record([past]), { ...move, start: '2027-03-02T09:00:00', recurrenceRule: same.recurrenceRule }, /^recurrenceRule\.until is before the start\.$/);
      assert.ok((await changeAll(record([past]), { ...move, recurrenceRule: { frequency: 'weekly' } })).blocks[0].includes('RRULE:FREQ=WEEKLY'));
    });

    it('may put an edited occurrence on the new first start, and keep two on one', async () => {
      const first = await changeAll(record([ended, edited]), { start: '2027-03-15T09:00:00', moveSeriesTo: true });
      assert.equal(first.result.series?.sharedStarts, 1);
      const two = await changeAll(record([ended, edited, vevent(at('RECURRENCE-ID', '20270222T090000'), at('DTSTART', '20270315T090000'), 'DURATION:PT1H', 'SEQUENCE:3')]),
        { start: '2027-03-01T09:00:00', moveSeriesTo: true });
      assert.equal(two.result.series?.sharedStarts, 1);
    });

    it('leaves a series whose edited occurrences can be read, and which can be read by its id', async () => {
      const past = record([series('20270301T090000', 'FREQ=WEEKLY;UNTIL=20270222T125959Z'), edited]);
      const { event } = await accepted(makeServer(past).client.getCalendarEventById(UID));
      assert.equal(event.start, '2027-03-01T09:00:00');
      assert.deepEqual(event.recurrenceRule, { frequency: 'weekly', until: '2027-02-22T23:59:59' });
    });
  });
});
