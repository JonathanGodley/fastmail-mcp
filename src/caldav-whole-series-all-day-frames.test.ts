// Changing a whole repeating event (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { describeMoveEffects, updateCalendarEventContent } from './caldav-write-text.js';
import type { UpdateCalendarEventResult } from './caldav-write-results.js';
import { InvalidInputError } from './coerce.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import {
  accepted, at, changeAll, inserted, makeServer, record, refusesAll, swapped, SYDNEY, UID, vevent,
} from './testing/caldav-whole-series-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

describe('update_calendar_event series: between all-day and timed', () => {
  const MARK = 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE';
  const [DEFAULTS, OWN_FLAG] = ['TRUE', 'FALSE'].map(value => `X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:${value}`);
  const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
  const alarm = (trigger: string, uid = 'alarm-1', ...more: string[]) => ['BEGIN:VALARM', `UID:${uid}`, `TRIGGER;RELATED=START:${trigger}`, 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', ...more, 'END:VALARM'];
  const times = (block: string[]) => block.filter(l => /^(DTSTART|DTEND|DURATION|SHOW-WITHOUT-TIME|RECURRENCE-ID|RRULE|EXDATE|TRANSP)/.test(l)).sort();
  /** The alarms and the line that says whether the defaults are followed. */
  const reminding = (block: string[]) => block.filter(l => /^(TRIGGER|X-JMAP-USEDEFAULTALERTS)/.test(l));
  const toDays = { start: '2027-01-18' };

  describe('a series stored in UTC, whose dates are those a listing shows', () => {
    // 09:00 in Sydney from Tuesday 5 January 2027, the day before in UTC.
    const utc = (rule: string, ...more: string[]) => vevent('DTSTART:20270104T220000Z', 'DURATION:PT1H', `RRULE:${rule}`, 'SEQUENCE:3', ...more);
    const lines = (blocks: string[][]) => blocks.map(b => b.filter(l => /^(DTSTART|EXDATE|RECURRENCE-ID|RRULE)/.test(l)));

    it('is moved to another date by another date than the one shown, and only then', async () => {
      const daily = record([utc('FREQ=DAILY;UNTIL=20270114T220000Z', 'EXDATE:20270106T220000Z'), vevent('RECURRENCE-ID:20270108T220000Z', 'DTSTART:20270109T230000Z', 'DURATION:PT1H', 'SEQUENCE:3')], []);
      await refusesAll(daily, { start: '2027-01-04' }, /its first occurrence is on 2027-01-05, as list_calendar_events shows it \(get_calendar_event shows it in UTC\), and the start passed is another date\. To make the series all-day where it is, pass "2027-01-05" as start; to move every occurrence to another date too, pass moveSeriesTo: true as well/);
      const { blocks, result } = await changeAll(daily, { start: '2027-01-05' });
      assert.deepEqual(lines(blocks), [
        [day('DTSTART', '20270105'), 'RRULE:FREQ=DAILY;UNTIL=20270115T000000Z', day('EXDATE', '20270107')], [day('RECURRENCE-ID', '20270109'), 'DTSTART:20270110T100000']]);
      assert.equal(result.series?.move, undefined);
      assert.doesNotMatch(updateCalendarEventContent(result, '')[0].text, /another date|occurrences, not/);
      const moved = await changeAll(daily, { start: '2027-01-04', moveSeriesTo: true });
      assert.deepEqual(lines(moved.blocks)[0], [day('DTSTART', '20270104'), 'RRULE:FREQ=DAILY;UNTIL=20270115T000000Z', day('EXDATE', '20270106')]);
      assert.deepEqual(moved.result.series?.move, { from: '2027-01-05T09:00:00', more: { before: 11, after: 12, until: '2027-01-15' } });
    });

    it('shown on another date once the clocks change, keeps each deletion on the occurrence it is of', async () => {
      // 00:30 on Tuesday 2 March in Sydney, and 23:30 on Monday 12 April.
      const nightly = vevent('DTSTART:20270301T133000Z', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3', 'EXDATE:20270412T133000Z');
      const { blocks, result } = await changeAll(record([nightly], []), { start: '2027-03-02' });
      assert.deepEqual(lines(blocks), [[day('DTSTART', '20270302'), 'RRULE:FREQ=WEEKLY', day('EXDATE', '20270413')]]);
      assert.equal(result.series?.move, undefined);
    });

    const said = (result: UpdateCalendarEventResult) => updateCalendarEventContent(result, '')[0].text;
    const inUtc = (start: string, rule: string, ...more: string[]) => record([vevent(`DTSTART:${start}`, 'DURATION:PT1H', `RRULE:${rule}`, 'SEQUENCE:3', ...more)], []);
    const ruleOf = (blocks: string[][]) => blocks[0].find(l => l.startsWith('RRULE'));

    it('says which occurrences are then on another date than a listing gave, where the clocks change', async () => {
      // Midnight on Mondays from 22 March in Sydney, and 23:00 on Sundays from 4 April.
      const autumn = inUtc('20270321T130000Z', 'FREQ=WEEKLY;COUNT=5');
      const { blocks, result } = await changeAll(autumn, { start: '2027-03-22' });
      assert.equal(ruleOf(blocks), 'RRULE:FREQ=WEEKLY;COUNT=5');
      const listed = '3 occurrences are now on another date than list_calendar_events showed: the one of 2027-04-04 at 2027-04-05, the one of 2027-04-11 at 2027-04-12, the one of 2027-04-18 at 2027-04-19';
      assert.ok(said(result).includes(` ${listed}.`), said(result));
      const plan = await accepted(makeServer(autumn).client.planCalendarUpdate(UID, { series: true, start: '2027-03-22' }));
      assert.equal(describeMoveEffects(plan.series!).otherDates, listed);
      // One deleted is on none, and one with a start of its own is told among the edited ones.
      const own = vevent('RECURRENCE-ID:20270411T130000Z', 'DTSTART:20270413T010000Z', 'DURATION:PT1H', 'SEQUENCE:3');
      const { result: fewer } = await changeAll(record([vevent('DTSTART:20270321T130000Z', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=5', 'EXDATE:20270404T130000Z', 'SEQUENCE:3'), own], []), { start: '2027-03-22' });
      assert.ok(said(fewer).includes(' 1 occurrence is now on another date than list_calendar_events showed: the one of 2027-04-18 at 2027-04-19.'), said(fewer));
      // The list is bounded, and one with no end is not counted.
      const { result: long } = await changeAll(inUtc('20270321T130000Z', 'FREQ=DAILY;COUNT=60'), { start: '2027-03-22' });
      assert.match(said(long), / 46 occurrences are now on another date than list_calendar_events showed: the one of 2027-04-04 at 2027-04-05, .*the one of 2027-04-23 at 2027-04-24, …and 26 more\./);
      const { result: endless } = await changeAll(inUtc('20270321T130000Z', 'FREQ=DAILY'), { start: '2027-03-22' });
      assert.match(said(endless), / At least 20 occurrences are now on another date than list_calendar_events showed: the one of 2027-04-04 at 2027-04-05, .*the one of 2027-04-23 at 2027-04-24, …and later ones\./);
      const { result: moved } = await changeAll(autumn, { start: '2027-03-23', moveSeriesTo: true });
      assert.ok(said(moved).includes(' 3 occurrences moved by another number of days than the first: the one of 2027-04-04 at 2027-04-06, the one of 2027-04-11 at 2027-04-13, the one of 2027-04-18 at 2027-04-20.'), said(moved));
      const { result: same } = await changeAll(inUtc('20270321T010000Z', 'FREQ=WEEKLY;COUNT=5'), { start: '2027-03-21' });
      assert.doesNotMatch(said(same), /another/);
    });

    it('keeps its number of occurrences where the clocks put its last one on another date', async () => {
      for (const [start, rule, first, ends] of [
        ['20270304T133000Z', 'FREQ=WEEKLY;UNTIL=20270408T133000Z', '2027-03-05', '20270409'],
        ['20270930T133000Z', 'FREQ=DAILY;UNTIL=20271007T133000Z', '2027-09-30', '20271007'],
        // To the end of that day in Sydney, and partway through a later one.
        ['20270930T133000Z', 'FREQ=DAILY;UNTIL=20271008T125959Z', '2027-09-30', '20271007'],
        ['20270304T133000Z', 'FREQ=WEEKLY;UNTIL=20270412T050000Z', '2027-03-05', '20270409'],
      ]) {
        const { blocks, result } = await changeAll(inUtc(start, rule), { start: first });
        assert.equal(ruleOf(blocks), `RRULE:${rule.split(';')[0]};UNTIL=${ends}T000000Z`);
        assert.doesNotMatch(said(result), /occurrences, not/);
        assert.ok(result.series?.ruleEnd?.after === `${ends.slice(0, 4)}-${ends.slice(4, 6)}-${ends.slice(6)}`, 'the end is told');
      }
      // Moved as well, the end is where it would be without the move.
      const { blocks } = await changeAll(inUtc('20270304T133000Z', 'FREQ=WEEKLY;UNTIL=20270408T133000Z'), { start: '2027-03-04', moveSeriesTo: true });
      assert.equal(ruleOf(blocks), 'RRULE:FREQ=WEEKLY;UNTIL=20270409T000000Z');
      // With every one on the date a listing gave, an end partway through a later day is on that day.
      const { blocks: partway, result } = await changeAll(inUtc('20270104T220000Z', 'FREQ=DAILY;UNTIL=20270108T210000Z'), { start: '2027-01-05' });
      assert.equal(ruleOf(partway), 'RRULE:FREQ=DAILY;UNTIL=20270109T000000Z');
      assert.match(said(result), /The rule still ends on 2027-01-09, up to which it now gives 5 occurrences, not 4\./);
      // The occurrence on another date counts for the end where it is deleted.
      const { blocks: deleted } = await changeAll(inUtc('20270304T133000Z', 'FREQ=WEEKLY;UNTIL=20270408T133000Z', 'EXDATE:20270408T133000Z'), { start: '2027-03-05' });
      assert.equal(ruleOf(deleted), 'RRULE:FREQ=WEEKLY;UNTIL=20270409T000000Z');
    });

    it('does not say the rule still ends on a date its end was moved to', async () => {
      const thrice = inUtc('20270329T130000Z', 'FREQ=WEEKLY;BYDAY=MO,WE,FR;UNTIL=20270414T130000Z');
      const change = { start: '2027-04-01', moveSeriesTo: true };
      const { result } = await changeAll(thrice, change);
      assert.match(said(result), /The end of the repeat rule moved from 2027-04-14T23:00:00 to 2027-04-15\./);
      const fewer = 'The rule now ends on 2027-04-15, up to which it now gives 7 occurrences, not 8';
      assert.ok(said(result).includes(` ${fewer}.`), said(result));
      const plan = await accepted(makeServer(thrice).client.planCalendarUpdate(UID, { series: true, ...change }));
      assert.equal(describeMoveEffects(plan.series!).fewer, fewer);
    });

    const inZone = async <T>(zone: string, run: () => Promise<T>) => {
      setDefaultTimezone(zone);
      try { return await run(); } finally { setDefaultTimezone(SYDNEY); }
    };

    it('says there are later ones on another date only where there can be', async () => {
      // 23:30 on Sundays in Sao Paulo, and 00:30 on Mondays in the summers up to the last one its clocks changed in.
      const { result } = await inZone('America/Sao_Paulo', () => changeAll(inUtc('20181001T023000Z', 'FREQ=WEEKLY'), { start: '2018-09-30' }));
      assert.match(said(result), / 15 occurrences are now on another date than list_calendar_events showed: the one of 2018-11-05 at 2018-11-04, .*the one of 2019-02-11 at 2019-02-10\./);
      assert.doesNotMatch(said(result), /At least|later ones/);
      // With an end too far off to reach, the same clocks leave none later and Sydney's do.
      const { result: far } = await inZone('America/Sao_Paulo', () => changeAll(inUtc('20181001T023000Z', 'FREQ=DAILY;UNTIL=22000101T023000Z'), { start: '2018-09-30' }));
      assert.doesNotMatch(said(far), /At least|later ones/);
      const { result: on } = await changeAll(inUtc('20270321T130000Z', 'FREQ=DAILY;UNTIL=22000101T130000Z'), { start: '2027-03-22' });
      assert.match(said(on), / At least \d+ occurrences are now on another date .*, …and \d+ more, …and later ones\./);
      // A yearly one, whose date is before the change in some years only.
      const { result: yearly } = await changeAll(inUtc('20270403T133000Z', 'FREQ=YEARLY'), { start: '2027-04-04' });
      assert.match(said(yearly), / At least 20 occurrences are now on another date .*, …and later ones\./);
      // A year earlier there are 33 of them: deletions leave one more than are listed, then as many.
      for (const [deleted, atLeast] of [[12, true], [13, undefined]] as const) {
        const exclusions = Array.from({ length: deleted }, (_, i) => `EXDATE:${new Date(Date.UTC(2017, 9, 16 + 7 * i)).toISOString().slice(0, 10).replaceAll('-', '')}T023000Z`);
        const { result: some } = await inZone('America/Sao_Paulo', () => changeAll(inUtc('20171002T023000Z', 'FREQ=WEEKLY', ...exclusions), { start: '2017-10-01' }));
        const { count, atLeast: more, first } = some.series!.switched!.otherDates!;
        assert.deepEqual([count, more, first.length], [20, atLeast, 20]);
      }
    });

    it('lists the first 20 a moved rule gives, and none that it does not', async () => {
      const fridays = record([
        vevent('DTSTART:20270326T040000Z', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;BYDAY=FR,MO', 'SEQUENCE:3', 'EXDATE:20270426T040000Z', 'EXDATE:20270712T040000Z'),
      ], []);
      const { blocks, result } = await inZone('America/New_York', () => changeAll(fridays, { start: '2027-04-05', moveSeriesTo: true }));
      const { count, atLeast, first } = result.series!.switched!.otherDates!;
      assert.deepEqual([count, atLeast, first.length], [20, true, 20]);
      const days = ruleOf(blocks)!.match(/BYDAY=(.*)/)![1].split(',');
      for (const { start } of first) assert.ok(days.includes(['SU', 'MO', 'TU', 'WE', 'TH', 'FR', 'SA'][new Date(start).getUTCDay()]), `${start} is not on ${days.join()}`);
    });

    it('says the same where the series\' own rule is passed back, and only what a new rule gives', async () => {
      const weekly = inUtc('20270304T133000Z', 'FREQ=WEEKLY');
      const { result: alone } = await changeAll(weekly, { start: '2027-03-05' });
      const { blocks, result } = await changeAll(weekly, { start: '2027-03-05', recurrenceRule: { frequency: 'weekly' } });
      assert.equal(ruleOf(blocks), 'RRULE:FREQ=WEEKLY');
      assert.equal(alone.series!.switched!.otherDates!.count, 20);
      assert.deepEqual(result.series!.switched!.otherDates, alone.series!.switched!.otherDates);
      const other = async (rule: object) => (await changeAll(weekly, { start: '2027-03-05', recurrenceRule: rule })).result.series!.switched!.otherDates;
      assert.equal(await other({ frequency: 'weekly', count: 5 }), undefined);
      const one = { count: 1, first: [{ of: '2027-04-08', start: '2027-04-09' }] };
      assert.deepEqual(await other({ frequency: 'weekly', count: 6 }), one);
      // Counted in full where the new rule ends, though the old one did not.
      const { count, atLeast } = (await other({ frequency: 'weekly', count: 60 }))!;
      assert.deepEqual([count, atLeast], [29, undefined]);
      // Only the ones there were can be on another date, however long the new rule goes on.
      const six = inUtc('20270304T133000Z', 'FREQ=WEEKLY;COUNT=6');
      assert.deepEqual((await changeAll(six, { start: '2027-03-05', recurrenceRule: { frequency: 'weekly' } })).result.series!.switched!.otherDates, one);
      // The new rule is stepped to the limit before the old one ends.
      const { result: far } = await changeAll(inUtc('20270304T133000Z', 'FREQ=WEEKLY;UNTIL=24000101T000000Z'), { start: '2027-03-05', recurrenceRule: { frequency: 'daily' } });
      assert.match(said(far), / At least 2621 occurrences are now on another date /);
    });

    it('counts an edited occurrence that follows the series among those on another date, not one with its own start', async () => {
      const retitled = vevent('RECURRENCE-ID:20270404T130000Z', 'DTSTART:20270404T130000Z', 'DURATION:PT1H', 'SUMMARY:Review', 'SEQUENCE:3');
      const own = vevent('RECURRENCE-ID:20270411T130000Z', 'DTSTART:20270413T010000Z', 'DURATION:PT1H', 'SEQUENCE:3');
      const { result } = await changeAll(record([vevent('DTSTART:20270321T130000Z', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=5', 'SEQUENCE:3'), retitled, own], []), { start: '2027-03-22' });
      assert.deepEqual(result.series!.switched!.otherDates, { count: 2, first: [{ of: '2027-04-04', start: '2027-04-05' }, { of: '2027-04-18', start: '2027-04-19' }] });
    });

    it('at every hour of the day and on both sides of a daylight saving change, keeps its number and says every date that differs', async () => {
      const DAY = 86_400_000;
      const compact = (ms: number) => new Date(ms).toISOString().replace(/[-:]|\.\d{3}/g, '');
      const sydneyDate = new Intl.DateTimeFormat('en-CA', { timeZone: SYDNEY });
      for (const from of [Date.UTC(2027, 2, 31), Date.UTC(2027, 8, 30)]) {
        for (let hour = 0; hour < 24; hour++) {
          for (const [frequency, step] of [['DAILY', DAY], ['WEEKLY', 7 * DAY]] as const) {
            const starts = Array.from({ length: 7 }, (_, i) => from + hour * 3_600_000 + i * step);
            const listed = starts.map(ms => sydneyDate.format(ms));
            const { blocks, result } = await changeAll(inUtc(compact(starts[0]), `FREQ=${frequency};UNTIL=${compact(starts[6])}`), { start: listed[0] });
            const is = starts.map((_, i) => new Date(Date.parse(listed[0]) + i * step).toISOString().slice(0, 10));
            assert.equal(ruleOf(blocks), `RRULE:FREQ=${frequency};UNTIL=${is[6].replaceAll('-', '')}T000000Z`, compact(starts[0]));
            const wanted = listed.flatMap((of, i) => (of === is[i] ? [] : [{ of, start: is[i] }]));
            assert.deepEqual(result.series?.switched?.otherDates?.first ?? [], wanted);
          }
        }
      }
    });

    it('a deletion past the end after a move is told by the date a listing gave', async () => {
      const weekly = inUtc('20270104T220000Z', 'FREQ=WEEKLY;UNTIL=20270125T220000Z', 'EXDATE:20270125T220000Z');
      const { result } = await changeAll(weekly, { start: '2027-01-12', moveSeriesTo: true });
      assert.deepEqual(result.series?.move?.undeleted, ['2027-01-26T09:00:00']);
    });

    it('has the days of its rule go with it, and is refused where that cannot be done', async () => {
      const { blocks, result } = await changeAll(record([utc('FREQ=WEEKLY;BYDAY=MO,TH')], []), { start: '2027-01-05' });
      assert.deepEqual(lines(blocks), [[day('DTSTART', '20270105'), 'RRULE:FREQ=WEEKLY;BYDAY=TU,FR']]);
      assert.match(updateCalendarEventContent(result, '')[0].text, / The repeat rule changed from .*monday.* to .*tuesday.*\. /i);
      for (const rule of ['FREQ=MONTHLY;BYDAY=1MO', 'FREQ=WEEKLY;INTERVAL=2;BYDAY=MO,SU']) {
        await refusesAll(record([utc(rule)], []), { start: '2027-01-05' }, /its repeat rule goes by the dates in UTC, where the first occurrence is on 2027-01-04, not 2027-01-05 as list_calendar_events shows it, and this server cannot work out one rule for the dates listed\. Pass recurrenceRule too/);
      }
      const monthly = (start: string) => record([swapped(utc('FREQ=MONTHLY'), { DTSTART: `DTSTART:${start}T220000Z` })], []);
      assert.deepEqual(lines((await changeAll(monthly('20270104'), { start: '2027-01-05' })).blocks), [[day('DTSTART', '20270105'), 'RRULE:FREQ=MONTHLY']]);
      await refusesAll(monthly('20270128'), { start: '2027-01-29' }, /its repeat rule goes by the dates in UTC/);
      // The 28th is in every month and so is the 1st, but not of the same one.
      await refusesAll(monthly('20270228'), { start: '2027-03-01' }, /its repeat rule goes by the dates in UTC/);
      await changeAll(monthly('20270128'), { start: '2027-01-29', recurrenceRule: { frequency: 'monthly' } });
      // On the same date in both, nothing of the rule changes.
      assert.deepEqual(lines((await changeAll(record([swapped(utc('FREQ=MONTHLY;BYDAY=1MO'), { DTSTART: 'DTSTART:20270104T020000Z' })], []), { start: '2027-01-04' })).blocks), [[day('DTSTART', '20270104'), 'RRULE:FREQ=MONTHLY;BYDAY=1MO']]);
    });
  });

  describe('and every other change of its times, on a damaged record', () => {
    // Daily at 09:00 in Sydney from 5 January 2027.
    const daily = vevent(at('DTSTART', '20270105T090000'), 'DURATION:PT1H', 'RRULE:FREQ=DAILY;COUNT=9', 'SEQUENCE:3');
    const allDay = vevent(day('DTSTART', '20270105'), 'DURATION:P1D', 'RRULE:FREQ=DAILY;COUNT=9', 'SEQUENCE:3');
    const inUtc = vevent('DTSTART:20270104T220000Z', 'DURATION:PT1H', 'RRULE:FREQ=DAILY;UNTIL=20270112T220000Z', 'SEQUENCE:3');
    const NAME = /a deleted or edited occurrence of it is stored in a form that cannot be moved with the series/;
    const changes = [{ start: '2027-01-05' }, { start: '2027-01-05T10:00:00' }, { start: '2027-01-06T09:00:00', moveSeriesTo: true }, { start: '2027-01-06', moveSeriesTo: true }, { start: '2027-02-06T09:00:00', moveSeriesTo: true },
      { start: '2027-01-03T09:00:00', moveSeriesTo: true }, { start: '2027-01-03', moveSeriesTo: true }];
    const ruleChange = { recurrenceRule: { frequency: 'weekly' } };

    it('is refused where an edited occurrence is named by two dates or an unreadable one', async () => {
      for (const named of [at('RECURRENCE-ID', '20270107T090000,20270108T090000'), at('RECURRENCE-ID', 'soon'), 'RECURRENCE-ID:']) {
        for (const change of changes) await refusesAll(record([daily, vevent(named, at('DTSTART', '20270108T090000'), 'SEQUENCE:3')]), change, NAME);
      }
    });

    it('is refused, back as well as on, where a deleted occurrence is past the last year its date can be written in', async () => {
      for (const start of ['2027-01-06T09:00:00', '2027-01-03T09:00:00']) {
        const { client, puts } = makeServer(record([inserted(daily, 'EXDATE:99991231T235959Z')]));
        const outcome = await client.updateCalendarEvent(UID, { series: true, moveSeriesTo: true, start }).then(() => 'accepted', (err: Error) => err.message);
        assert.match(outcome, NAME, start);
        assert.equal(puts.length, 0);
      }
    });

    it('is refused, or made, but never fails on what is stored', async () => {
      const values = ['', ':', ':soon', ':20270107', ':20270107T090000', ':20270106T220000Z', ':20271332T996199Z', ':00000000T000000', ':99991231T235959Z', ';VALUE=DATE:', ';VALUE=DATE:20270107', ';VALUE=DATE:20270107T000000', ';VALUE=DATE:99991231',
        `;TZID=${SYDNEY}:20270107T090000`, `;TZID=${SYDNEY}:20270107T090000,20270108T090000`, `;TZID=${SYDNEY}:20270107`, ';TZID=America/New_York:99991231T235959', `;TZID=${SYDNEY}:00010101T000000`, ';TZID=Nowhere/Land:20270107T090000', ';TZID=:20270107T090000', ';TZID=AUS Eastern Standard Time:20270107T090000'];
      const lengths = ['DURATION:soon', 'DURATION:-P1D', 'DURATION:P99999999999D', 'DTEND:soon', 'DTEND;VALUE=DATE:20270108', 'DTEND:99991231T235959Z', 'SUMMARY:No length'];
      const rules = ['', 'FREQ=NEVER', 'FREQ=DAILY;UNTIL=soon', 'FREQ=DAILY;UNTIL=99991231T235959Z', 'FREQ=DAILY;UNTIL=00000000', 'FREQ=DAILY;UNTIL=20270107T090000', 'FREQ=DAILY;COUNT=99999999999', 'FREQ=WEEKLY;BYDAY=XX', 'FREQ=YEARLY;INTERVAL=9999'];
      let refused = 0;
      for (const series of [daily, allDay, inUtc]) {
        const edited = (name: string, start: string, length = 'DURATION:PT1H') => vevent(`RECURRENCE-ID${name}`, `DTSTART${start}`, length, 'SEQUENCE:3');
        const good = series === allDay ? ';VALUE=DATE:20270107' : series === daily ? `;TZID=${SYDNEY}:20270107T090000` : ':20270106T220000Z';
        const records = [
          ...values.flatMap(value => [[swapped(series, { DTSTART: `DTSTART${value}` })], [inserted(series, `EXDATE${value}`)], [series, edited(value, good)], [series, edited(good, value)]]),
          ...lengths.flatMap(length => [[swapped(series, { DURATION: length })], [series, edited(good, good, length)]]),
          ...rules.map(rule => [swapped(series, { RRULE: `RRULE:${rule}` })]),
        ];
        for (const blocks of records) {
          for (const change of [...changes, ruleChange, { end: '2027-01-05T11:00:00' }]) {
            const { client } = makeServer(record(blocks));
            await client.updateCalendarEvent(UID, { series: true, ...change }).catch((err: unknown) => {
              refused += 1;
              assert.ok(err instanceof InvalidInputError, `${(err as Error).stack}\n${JSON.stringify(change)}\n${blocks.flat().join('\n')}`);
            });
          }
        }
      }
      assert.ok(refused > 500, `${refused} refused`);
    });
  });

  describe('a floating series', () => {
    const floating = (start: string, rule: string, ...more: string[]) => vevent(`DTSTART:${start}`, 'DURATION:PT1H', `RRULE:${rule}`, 'SUMMARY:Stocktake', 'TRANSP:OPAQUE', 'SEQUENCE:3', ...more);
    const edited = (named: string, start: string, length: string, ...more: string[]) => vevent(`RECURRENCE-ID:${named}T110000`, start, length, 'TRANSP:OPAQUE', 'SEQUENCE:3', ...more);

    it('is made all-day as the web app makes it, on its own dates', async () => {
      const lastMonday = floating('20120625T090000', 'FREQ=MONTHLY;BYDAY=-1MO', DEFAULTS, ...alarm('-PT10M', 'alarm-9', 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE'));
      const { blocks, result } = await changeAll(record([lastMonday], []), { start: '2012-06-25' });
      assert.deepEqual(times(blocks[0]), [day('DTSTART', '20120625'), 'DURATION:P1D', 'RRULE:FREQ=MONTHLY;BYDAY=-1MO', 'TRANSP:TRANSPARENT']);
      assert.deepEqual(reminding(blocks[0]), [DEFAULTS]);
      assert.ok(blocks[0].includes('SEQUENCE:4'));
      const said = updateCalendarEventContent(result, '')[0].text;
      assert.ok(said.includes(' Every occurrence is now all-day and shown as free. The first start was 2012-06-25T09:00:00. The series\' length changed from 1 hour to 1 day. '), said);
      assert.doesNotMatch(said, /time zone|another date|in place of/);
    });

    it('has its deleted and edited occurrences go with it as a zoned series does', async () => {
      const series = floating('20270118T110000', 'FREQ=WEEKLY;UNTIL=20270301T235959Z', 'EXDATE:20270201T110000', ...alarm('-PT40M'));
      const { blocks, result } = await changeAll(record([
        series,
        edited('20270125', 'DTSTART:20270125T110000', 'DURATION:PT1H', 'SUMMARY:Own title'),
        edited('20270208', 'DTSTART:20270209T123000', 'DURATION:PT1H', ...alarm('-PT5H', 'alarm-2')),
        edited('20270215', 'DTSTART:20270215T110000', 'DURATION:PT2H'),
        edited('20270222', 'DTSTART;TZID=America/New_York:20270222T200000', 'DURATION:PT1H'),
      ]), toDays);
      assert.deepEqual(blocks.map(times), [
        [day('DTSTART', '20270118'), 'DURATION:P1D', day('EXDATE', '20270201'), 'RRULE:FREQ=WEEKLY;UNTIL=20270301T000000Z', 'TRANSP:TRANSPARENT'],
        [day('DTSTART', '20270125'), 'DURATION:P1D', day('RECURRENCE-ID', '20270125'), 'TRANSP:TRANSPARENT'],
        ['DTSTART:20270209T123000', 'DURATION:P1D', day('RECURRENCE-ID', '20270208'), MARK, 'TRANSP:TRANSPARENT'],
        ['DTSTART:20270215T000000', 'DURATION:PT2H', day('RECURRENCE-ID', '20270215'), MARK, 'TRANSP:TRANSPARENT'],
        ['DTSTART:20270222T200000', 'DURATION:P1D', day('RECURRENCE-ID', '20270222'), MARK, 'TRANSP:TRANSPARENT'],
      ]);
      assert.deepEqual(blocks.map(reminding), Array(5).fill([DEFAULTS]));
      assert.deepEqual(result.series?.length, { before: '1 hour', after: '1 day', keepOwn: 1 });
      assert.equal(result.series?.ruleEnd, undefined);
      // The one in New York was listed on the next day, on the configured clock.
      assert.deepEqual(result.series?.switched?.redated, [{ of: '2027-02-22T11:00:00', start: '2027-02-22' }]);
      assert.match(updateCalendarEventContent(result, '')[0].text, / in place of: pop-up 40 minutes before; pop-up 5 hours before\./);
    });

    it('puts no occurrence on a neighbouring day, whatever the configured zone and its clocks do', async () => {
      const late = record([floating('20270331T233000', 'FREQ=DAILY;COUNT=9', 'EXDATE:20270404T233000')], []);
      for (const zone of [SYDNEY, 'America/Los_Angeles', 'Pacific/Kiritimati']) {
        setDefaultTimezone(zone);
        try {
          const { blocks, result } = await changeAll(late, { start: '2027-03-31' });
          assert.deepEqual(times(blocks[0]), [day('DTSTART', '20270331'), 'DURATION:P1D', day('EXDATE', '20270404'), 'RRULE:FREQ=DAILY;COUNT=9', 'TRANSP:TRANSPARENT'], zone);
          assert.equal(result.series?.switched?.otherDates, undefined);
        } finally { setDefaultTimezone(SYDNEY); }
      }
    });

    it('goes to another date only with moveSeriesTo, and its refusal names no time zone', async () => {
      const weekly = record([floating('20270118T110000', 'FREQ=WEEKLY;BYDAY=MO', 'EXDATE:20270201T110000')], []);
      await refusesAll(weekly, { start: '2027-01-20' }, /its first occurrence starts at 2027-01-18T11:00:00, and the start passed is on another date\. start and end are/);
      const { blocks, result } = await changeAll(weekly, { start: '2027-01-20', moveSeriesTo: true });
      assert.deepEqual(times(blocks[0]), [day('DTSTART', '20270120'), 'DURATION:P1D', day('EXDATE', '20270203'), 'RRULE:FREQ=WEEKLY;BYDAY=MO,WE', 'TRANSP:TRANSPARENT']);
      assert.equal(result.series?.move?.from, '2027-01-18T11:00:00');
    });
  });
});
