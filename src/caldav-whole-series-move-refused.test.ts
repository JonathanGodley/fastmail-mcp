// Changing a whole repeating event (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { updateCalendarEventContent } from './caldav-write-text.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import {
  accepted, at, changeAll, EDITED, eventBlocks, FOLLOWER, makeServer, OWN, record, refuses, refusesAll,
  SERIES, swapped, SYDNEY, title, UID, vevent,
} from './testing/caldav-whole-series-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

describe('update_calendar_event series: a move that is refused', () => {
  const start = '2027-01-07T11:00:00';

  it('another date without moveSeriesTo, naming the first start', async () => {
    await refusesAll(EDITED, { start: '2027-02-04T11:00:00' }, /its first occurrence starts at 2027-01-07T09:00:00, and the start passed is on another date on the clock of the series' zone, "Australia\/Sydney"\. [\s\S]*pass moveSeriesTo: true as well[\s\S]*Nothing was changed\.$/);
    await refusesAll(EDITED, { start: '2027-02-04T11:00:00', moveSeriesTo: 'false' }, /pass moveSeriesTo: true/);
    await refusesAll(EDITED, { end: '2027-02-04T11:00:00' }, /the end passed is on another date than that occurrence's own end on the clock of the series' zone, "Australia\/Sydney"\. [\s\S]*pass start with it/);
    const overnight = record([swapped(SERIES, { DTSTART: at('DTSTART', '20270107T220000'), DURATION: 'DURATION:PT4H', EXDATE: undefined })]);
    await refusesAll(overnight, { end: '2027-01-07T23:00:00' }, /the end passed is on another date/);
    await changeAll(overnight, { end: '2027-01-08T03:00:00' });
  });

  it('the date is the one in the series\' own zone', async () => {
    // 23:30 on 6 January in New York is 15:30 on 7 January in Sydney.
    const newYork = vevent('DTSTART;TZID=America/New_York:20270106T233000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
    await refusesAll(record([newYork]), { start: '2027-01-07T16:30:00' }, /starts at 2027-01-07T15:30:00, and the start passed is on another date on the clock of the series' zone, "America\/New_York"/);
    assert.equal((await changeAll(record([newYork]), { start: '2027-01-07T16:30:00', moveSeriesTo: true })).blocks[0][3], 'DTSTART;TZID=America/New_York:20270107T003000');
  });

  it('a date move on a rule whose days cannot be moved, unless a new rule comes with it', async () => {
    const move = { start: '2027-01-08T09:00:00', moveSeriesTo: true };
    const outside = /its first occurrence starts at 2027-01-07T09:00:00, and its repeat rule is not one this server can step through, so its days cannot be moved with the start\. Pass recurrenceRule too, with the whole rule the series is to have from the new start\. Nothing was changed\.$/;
    // The last weekday of the month, weeks from Sunday, a start its own rule leaves out, and rules no menu makes.
    for (const rule of ['FREQ=MONTHLY;BYDAY=MO,TU,WE,TH,FR;BYSETPOS=-1', 'FREQ=WEEKLY;WKST=SU', 'FREQ=WEEKLY;BYDAY=MO', 'FREQ=HOURLY', 'FREQ=NEVER']) {
      const stored = record([swapped(SERIES, { RRULE: `RRULE:${rule}`, EXDATE: undefined })]);
      await refusesAll(stored, move, outside);
      const { blocks } = await changeAll(stored, { ...move, recurrenceRule: { frequency: 'weekly' } });
      assert.ok(blocks[0].includes('RRULE:FREQ=WEEKLY'), blocks[0].join('\n'));
    }
    await refusesAll(EDITED, { ...move, recurrenceRule: { frequency: 'weekly', byDay: ['thursday'] } }, /^recurrenceRule\.byDay must include the weekday of the start, a friday/);
  });

  it('moveSeriesTo or series that is not true or false, by its name', async () => {
    await refusesAll(EDITED, { start, moveSeriesTo: 'perhaps' }, /moveSeriesTo/);
    await refuses(EDITED, { title, series: 'perhaps' }, /^series /);
  });

  it('moveSeriesTo without series and a start', async () => {
    const alone = /^moveSeriesTo changes nothing by itself/;
    await refusesAll(EDITED, { title, moveSeriesTo: true }, alone);
    await refuses(EDITED, { start, moveSeriesTo: true }, alone);
    await refuses(EDITED, { start, moveSeriesTo: true, occurrence: '2027-01-28T09:00:00' }, alone);
  });

  it('a start this server cannot place', async () => {
    const unknown = record([SERIES.map(l => l.replace(SYDNEY, 'Nowhere/Land'))], []);
    await refusesAll(unknown, { start }, /time zone "Nowhere\/Land", which this server cannot resolve/);
    assert.ok((await changeAll(unknown, { title })).blocks[0].includes('SUMMARY:New'), 'a title needs no zone');
    await refusesAll(record([swapped(SERIES, { DTSTART: at('DTSTART', 'soon') })]), { start }, /its start cannot be read\./);
    await refusesAll(record([SERIES, swapped(FOLLOWER, { DURATION: at('DTEND', 'soon') })]), { start }, /the stored end of the edited occurrence of 2027-01-28T09:00:00 cannot be read\. Change that occurrence first, passing both start and end\./);
  });

  it('an exclusion or a name that cannot be moved with it, rather than leaving a deleted occurrence to come back', async () => {
    const cannot = /a deleted or edited occurrence of it is stored in a form that cannot be moved with the series\. Nothing was changed\.$/;
    for (const line of ['EXDATE;VALUE=DATE:20270121', 'EXDATE:20270121T090000', 'EXDATE;TZID=Nowhere/Land:20270121T090000', at('EXDATE', '20270121T090000,soon')]) {
      await refusesAll(record([swapped(SERIES, { EXDATE: line })]), { start }, cannot);
      await changeAll(record([swapped(SERIES, { EXDATE: line })]), { title });
    }
    await refusesAll(record([SERIES, swapped(OWN, { RECURRENCE: 'RECURRENCE-ID;VALUE=DATE:20270211' })]), { start }, cannot);
  });

  it('a rule that sets its own times of day', async () => {
    const own = /its repeat rule sets times of day of its own, or cannot be read/;
    for (const rule of ['FREQ=DAILY;BYHOUR=9,15', 'FREQ=DAILY;BYMINUTE=0,30', 'FREQ=DAILY;BYSECOND=0', 'FREQ=HOURLY;INTERVAL=5', 'FREQ=DAILY;X-ODD=1']) {
      const series = record([swapped(SERIES, { RRULE: `RRULE:${rule}` })]);
      await refusesAll(series, { start }, own);
      await changeAll(series, { end: '2027-01-07T10:30:00' });
    }
  });

  describe('two occurrences left on one start', () => {
    /** The occurrence of 11 February, edited to start at `clock`. */
    const ownAt = (clock: string) => swapped(OWN, { DTSTART: at('DTSTART', clock) });
    /** How many starts the result says are shared after the change. */
    const shared = async (stored: string, fields: Parameters<typeof changeAll>[1]) => (await changeAll(stored, fields)).result.series?.sharedStarts;

    it('are told: an edited one and one of the rule, whichever date it is on', async () => {
      const stored = record([SERIES, ownAt('20270218T110000')]);
      const { result } = await changeAll(stored, { start });
      assert.equal(result.series?.sharedStarts, 1);
      assert.match(updateCalendarEventContent(result, '')[0].text, / 1 start now has more than one occurrence\./);
      assert.equal((await accepted(makeServer(stored).client.planCalendarUpdate(UID, { series: true, start }))).series?.sharedStarts, 1);
      assert.equal(await shared(record([SERIES, ownAt('20270107T110000')]), { start }), 1);
      const date = { start: '2027-01-08T09:00:00', moveSeriesTo: true };
      assert.equal(await shared(record([SERIES, ownAt('20270219T090000')]), date), 1);
      const other = vevent(at('RECURRENCE-ID', '20270304T090000'), at('DTSTART', '20270225T110000'), 'DURATION:PT1H', 'SEQUENCE:3');
      const two = await changeAll(record([SERIES, ownAt('20270218T110000'), other]), { start });
      assert.equal(two.result.series?.sharedStarts, 2);
      assert.match(updateCalendarEventContent(two.result, '')[0].text, / 2 starts now have more than one occurrence\./);
      // Another time, another date, and the date the edited one itself then stands for.
      for (const clock of ['20270218T110100', '20270219T110000', '20270211T110000']) assert.equal(await shared(record([SERIES, ownAt(clock)]), { start }), undefined);
      assert.equal(await shared(stored, { title }), undefined);
      assert.equal(await shared(stored, { start: '2027-01-07T09:00:00', title }), undefined);
    });

    describe('where one is on floating time and the other is not', () => {
      const daily = (start: string, ...lines: string[]) => vevent(start, 'DURATION:PT1H', 'RRULE:FREQ=DAILY', 'SEQUENCE:3', ...lines);
      const zoned = daily(at('DTSTART', '20270107T130000'));
      const own = (name: string, start: string) => vevent(name, start, 'DURATION:PT1H', 'SEQUENCE:3');
      const from12 = (start: string) => own(at('RECURRENCE-ID', '20270112T130000'), start);
      const to = (clock: string) => ({ start: `2027-01-07T${clock}:00` });

      it('are not told of one that goes with the series, by the moment it had', async () => {
        assert.equal(await shared(record([zoned, from12('DTSTART:20270112T130000')]), to('00:00')), undefined);
      });

      it('are not told where only the moments are one', async () => {
        // Listed at 14:00 and 01:00: 14:00 UTC is 01:00 the next day in Sydney.
        assert.equal(await shared(record([zoned, from12('DTSTART:20270112T140000')]), to('01:00')), undefined);
        const zonedOne = own(at('RECURRENCE-ID', '20270115T130000'), at('DTSTART', '20270113T013000'));
        assert.equal(await shared(record([zoned, from12('DTSTART:20270112T143000'), zonedOne]), to('15:00')), undefined, 'two edited ones');
      });

      it('are told where a listing shows one clock, in a series with a zone', async () => {
        assert.equal(await shared(record([zoned, from12('DTSTART:20270114T150000')]), to('15:00')), 1);
        const zonedOne = own(at('RECURRENCE-ID', '20270115T130000'), at('DTSTART', '20270116T100000'));
        assert.equal(await shared(record([zoned, from12('DTSTART:20270116T100000'), zonedOne]), to('15:00')), 1, 'two edited ones');
        // Three on one start are one start.
        const third = own(at('RECURRENCE-ID', '20270117T130000'), at('DTSTART', '20270114T150000'));
        assert.equal(await shared(record([zoned, from12('DTSTART:20270114T150000'), third]), to('15:00')), 1);
      });

      it('are told where a listing shows one clock, in a series with none', async () => {
        // 20:00 in Tokyo is 22:00 in Sydney.
        const inTokyo = own('RECURRENCE-ID:20270112T130000', 'DTSTART;TZID=Asia/Tokyo:20270114T200000');
        assert.equal(await shared(record([daily('DTSTART:20270107T130000'), inTokyo]), to('22:00')), 1);
      });

      it('are told in an all-day series, whose dates start at midnight', async () => {
        const days = daily('DTSTART;VALUE=DATE:20270107');
        const midnight = own('RECURRENCE-ID;VALUE=DATE:20270112', 'DTSTART:20270115T000000');
        assert.equal(await shared(record([swapped(days, { DURATION: 'DURATION:P1D' }), midnight]), { start: '2027-01-08', moveSeriesTo: true }), 1);
      });

      it('are not told of one that is deleted, edited away or at a clock the rule gives no occurrence', async () => {
        const deleted = daily(at('DTSTART', '20270107T130000'), at('EXDATE', '20270114T130000'));
        const away = own(at('RECURRENCE-ID', '20270114T130000'), at('DTSTART', '20270114T170000'));
        const there = from12('DTSTART:20270114T150000');
        assert.equal(await shared(record([deleted, there]), to('15:00')), undefined);
        assert.equal(await shared(record([zoned, there, away]), to('15:00')), undefined);
        assert.equal(await shared(record([zoned, there]), to('15:30')), undefined);
      });

      it('are told at a clock that comes twice in the configured zone, and not at one it skips', async () => {
        // The clocks go back at 3:00 on 4 April 2027 and forward at 2:00 on 3 October.
        const ends = (date: string) => own(at('RECURRENCE-ID', '20270112T130000'), `DTSTART:${date}T023000`);
        assert.equal(await shared(record([zoned, ends('20270404')]), to('02:30')), 1);
        const utc = vevent('DTSTART:20270107T130000Z', 'DURATION:PT1H', 'RRULE:FREQ=DAILY', 'SEQUENCE:3');
        // 16:30 UTC on 3 April is the second 2:30 in Sydney.
        const second = own('RECURRENCE-ID:20270112T130000Z', 'DTSTART:20270404T023000');
        assert.equal(await shared(record([utc, second], []), { start: '2027-01-07T16:30:00Z' }), 1);
        assert.equal(await shared(record([zoned, ends('20271003')]), to('02:30')), undefined);
      });
    });

    it('unless the other one is deleted, edited to another start or past the end of the rule', async () => {
      assert.equal(await shared(record([SERIES, ownAt('20270121T110000')]), { start }), undefined);
      const vacates = swapped(FOLLOWER, { DTSTART: at('DTSTART', '20270129T080000') });
      assert.equal(await shared(record([SERIES, vacates, ownAt('20270128T110000')]), { start }), undefined);
      const ended = swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270212T125959Z' });
      assert.equal(await shared(record([ended, ownAt('20270218T110000')]), { start }), undefined);
      assert.equal(await shared(record([ended, ownAt('20270204T110000')]), { start }), 1);
    });

    it('one where another, stored after it, was moved from is stored after that other, so that the server lists it', async () => {
      const vacates = swapped(FOLLOWER, { DTSTART: at('DTSTART', '20270130T080000') });
      const names = (blocks: string[][]) => blocks.slice(1).map(b => b.find(l => l.startsWith('RECURRENCE-ID'))!.slice(-15));
      const { blocks, result } = await changeAll(record([SERIES, ownAt('20270128T110000'), vacates]), { start });
      assert.deepEqual(names(blocks), ['20270128T110000', '20270211T110000']);
      assert.equal(result.series?.sharedStarts, undefined);
      const date = { start: '2027-01-08T09:00:00', moveSeriesTo: true };
      assert.deepEqual(names((await changeAll(record([SERIES, ownAt('20270129T090000'), vacates]), date)).blocks), ['20270129T090000', '20270212T090000']);
      // As they were where neither is there.
      assert.deepEqual(names((await changeAll(record([SERIES, ownAt('20270128T113000'), vacates]), { start })).blocks), ['20270211T110000', '20270128T110000']);
    });

    it('is refused where two edited ones would take each other\'s starts, one of which the server would not list', async () => {
      const to = (named: string, clock: string) => vevent(at('RECURRENCE-ID', `${named}T090000`), at('DTSTART', clock), 'DURATION:PT1H', 'SEQUENCE:3');
      const crossed = record([SERIES, to('20270128', '20270211T110000'), to('20270211', '20270128T110000')]);
      await refusesAll(crossed, { start }, /the edited occurrence of 2027-(01-28|02-11)T09:00:00, which starts at 2027-(02-11|01-28)T11:00:00, and another would then have taken each other's starts, and the calendar server would not list both\. Give that occurrence another start first, with occurrence in place of series\. Nothing was changed\.$/);
      await changeAll(crossed, { start: '2027-01-07T12:00:00' });
      // Crossed already, they part under a new time and stay as they are under a new title.
      const now = record([SERIES, to('20270128', '20270211T090000'), to('20270211', '20270128T090000')]);
      for (const fields of [{ title }, { start }]) await changeAll(now, fields);
    });

    it('is refused so only where no order of them lists all, and stored in one that does, wherever three start and however they are stored', async () => {
      const four = ['20270114', '20270121', '20270128', '20270204'];
      const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
      // Each stands for the date before the one it is on after the move.
      const dayBefore = (value: string) => String(Number(value) - 1);
      const weekly = vevent(day('DTSTART', '20270106'), 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
      const leftEmpty = (edits: string[][]) => {
        const held = new Map<string, boolean>();
        for (const [name, own] of edits) {
          if (name !== own) held.set(name, false);
          held.set(own, true);
        }
        return edits.some(([, own]) => !held.get(own));
      };
      const orders = <T>(list: T[]): T[][] => (list.length < 2 ? [list] : list.flatMap((first, i) => orders(list.filter((_, n) => n !== i)).map(rest => [first, ...rest])));
      const wrong: string[] = [];
      const counts = { stored: 0, refused: 0 };
      // Which three of the four are edited makes no difference to where they are listed.
      for (const starts of four.flatMap(a => four.flatMap(b => four.map(c => [a, b, c])))) {
        const edits = starts.map((own, i) => [four[i], own]);
        const hasOrder = orders(edits).some(order => !leftEmpty(order));
        for (const order of orders(edits)) {
          const { client, puts } = makeServer(record([weekly, ...order.map(([name, own]) => vevent(day('RECURRENCE-ID', dayBefore(name)), day('DTSTART', own), 'DURATION:P1D', 'SEQUENCE:3'))], []));
          const refusal = await client.updateCalendarEvent(UID, { series: true, start: '2027-01-07', moveSeriesTo: true }).then(() => undefined, (err: Error) => err.message);
          counts[refusal === undefined ? 'stored' : 'refused'] += 1;
          const written = puts.length ? eventBlocks(puts[0].calendarObject.data as string).slice(1).map(b => ['RECURRENCE-ID', 'DTSTART'].map(name => b.find(l => l.startsWith(name))!.slice(-8))) : [];
          if ((refusal === undefined) !== hasOrder || (refusal !== undefined && !/taken each other's starts/.test(refusal)) || leftEmpty(written)) wrong.push(`${order.join(' ')}: ${refusal ?? written.join(' ')}`);
        }
      }
      assert.deepEqual(wrong, []);
      assert.ok(counts.stored > 250 && counts.refused > 20, JSON.stringify(counts));
      const timed = [['20270128', '20270211'], ['20270204', '20270211'], ['20270211', '20270128']].map(([name, own]) => vevent(at('RECURRENCE-ID', `${name}T090000`), at('DTSTART', `${own}T130000`), 'DURATION:PT1H', 'SEQUENCE:3'));
      await changeAll(record([SERIES, ...timed]), { start: '2027-01-07T13:00:00' });
    });

    it('under a new rule with the times as they were', async () => {
      const weekly = vevent(at('DTSTART', '20270105T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
      const own = (clock: string) => vevent(at('RECURRENCE-ID', '20270112T090000'), at('DTSTART', clock), 'DURATION:PT1H', 'SEQUENCE:3');
      const daily = { recurrenceRule: { frequency: 'daily', count: 20 } };
      assert.equal(await shared(record([weekly, own('20270115T090000')]), daily), 1);
      assert.equal(await shared(record([weekly, own('20270115T100000')]), daily), undefined);
      await refusesAll(record([weekly, own('25270115T093000')]), { recurrenceRule: { frequency: 'daily' } }, /so whether the new rule would leave it and another occurrence on one start cannot be checked\. Give it another start in Fastmail first\. Nothing was changed\.$/);
      // The rule it has, passed back, changes nothing, though the two share a start.
      assert.equal(await shared(record([weekly, own('20270119T090000')]), { title, recurrenceRule: { frequency: 'weekly', interval: 1 } }), undefined);
    });

    it('that they had already, but for two edited copies of one occurrence, which are refused', async () => {
      const weekly = vevent(at('DTSTART', '20270121T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
      const to = (named: string, clock: string) => vevent(at('RECURRENCE-ID', `${named}T090000`), at('DTSTART', clock), 'DURATION:PT1H', 'SEQUENCE:3');
      const pair = record([weekly, to('20270204', '20270206T150000'), to('20270211', '20270206T150000')]);
      assert.equal(await shared(pair, { start: '2027-01-21T11:00:00' }), 1);
      assert.equal(await shared(pair, { recurrenceRule: { frequency: 'monthly' } }), 1);
      // One of the two is where the series puts it, as a day at midnight UTC.
      const elevens = vevent(at('DTSTART', '20270121T110000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
      const onDay = (named: string) => vevent(at('RECURRENCE-ID', `${named}T110000`), 'DTSTART;VALUE=DATE:20270204', 'DURATION:P1D', 'SEQUENCE:3');
      assert.equal(await shared(record([elevens, onDay('20270204'), onDay('20270211')]), { start: '2027-01-21T12:00:00' }), 1);
      const twice = [weekly, to('20270204', '20270204T090000'), to('20270204', '20270204T090000')];
      const copies = /the edited occurrence of 2027-02-04T09:00:00, which starts at 2027-02-04T09:00:00, is stored in two edited copies, and the calendar server would not show both\. Give it another start in Fastmail first\. Nothing was changed\.$/;
      for (const stored of [record(twice), record([...twice, to('20270211', '20270212T100000')]), record([...twice, to('20270211', '20270218T090000')])]) {
        await refusesAll(stored, { start: '2027-01-21T11:00:00' }, copies);
        await refusesAll(stored, { recurrenceRule: { frequency: 'monthly' } }, copies);
        await changeAll(stored, { title });
      }
      // A move that parts the two is made.
      assert.equal(await shared(record([weekly, to('20270204', '20270211T090000')]), { start: '2027-01-21T11:00:00' }), undefined);
    });

    it('a day and a time, the day being at midnight UTC', async () => {
      const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
      const allDay = vevent(day('DTSTART', '20270105'), 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;COUNT=5', 'SEQUENCE:3');
      const timed = (clock: string) => vevent(day('RECURRENCE-ID', '20270112'), at('DTSTART', clock), 'DURATION:PT1H', 'SEQUENCE:3');
      const next = { start: '2027-01-06', end: '2027-01-07', moveSeriesTo: true };
      assert.equal(await shared(record([allDay, timed('20270120T110000')]), next), 1);
      assert.equal(await shared(record([allDay, timed('20270120T100000')]), next), undefined);

      const daily = vevent(at('DTSTART', '20270105T090000'), 'DURATION:PT30M', 'RRULE:FREQ=DAILY;COUNT=8', 'SEQUENCE:3');
      const onDay = vevent(at('RECURRENCE-ID', '20270107T090000'), day('DTSTART', '20270109'), 'DURATION:P1D', 'SEQUENCE:3');
      assert.equal(await shared(record([daily, onDay]), { start: '2027-01-05T11:00:00', end: '2027-01-05T11:30:00' }), 1);
      assert.equal(await shared(record([daily, onDay]), { start: '2027-01-05T12:00:00', end: '2027-01-05T12:30:00' }), undefined);

      const floating = vevent('DTSTART:20270105T090000', 'DURATION:PT1H', 'RRULE:FREQ=DAILY', 'SEQUENCE:3');
      const floatDay = vevent('RECURRENCE-ID:20270107T090000', day('DTSTART', '20270109'), 'DURATION:P1D', 'SEQUENCE:3');
      assert.equal(await shared(record([floating, floatDay], []), { start: '2027-01-05T00:00:00' }), 1);
      assert.equal(await shared(record([floating, floatDay], []), { start: '2027-01-05T11:00:00' }), undefined);
    });

    it('two edited ones, the one that moves with the series included', async () => {
      assert.equal(await shared(record([SERIES, FOLLOWER, ownAt('20270128T110000')]), { start }), 1);
    });

    it('on an all-day and a floating series too', async () => {
      const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
      const allDay = vevent(day('DTSTART', '20270117'), 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
      const onDay = (value: string) => vevent(day('RECURRENCE-ID', '20270124'), day('DTSTART', value), 'DURATION:P1D', 'SEQUENCE:3');
      const move = { start: '2027-01-18', moveSeriesTo: true };
      assert.equal(await shared(record([allDay, onDay('20270201')], []), move), 1);
      assert.equal(await shared(record([allDay, onDay('20270202')], []), move), undefined);
      const floating = vevent('DTSTART:20270107T090000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
      const floats = (clock: string) => vevent('RECURRENCE-ID:20270114T090000', `DTSTART:${clock}`, 'DURATION:PT1H', 'SEQUENCE:3');
      assert.equal(await shared(record([floating, floats('20270121T110000')], []), { start }), 1);
      assert.equal(await shared(record([floating, floats('20270121T100000')], []), { start }), undefined);
    });

    it('is not checked, and so refused, where the rule or a start cannot be read for it', async () => {
      const cannot = /its repeat rule is not one this server can step through, and the edited occurrence of 2027-02-11T09:00:00 has a start of its own, so whether the move would leave it and another occurrence on one start cannot be checked\. Pass recurrenceRule too, with the whole rule the series is to have\. Nothing was changed\.$/;
      const sundays = swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;WKST=SU' });
      await refusesAll(record([sundays, FOLLOWER, OWN]), { start }, cannot);
      await changeAll(record([sundays, FOLLOWER]), { start });
      await changeAll(record([sundays, OWN]), { title });
      await changeAll(record([sundays, OWN]), { start, recurrenceRule: { frequency: 'weekly' } });
      const unplaced = /the start of the edited occurrence of 2027-02-11T09:00:00 cannot be placed among the series' occurrences, so whether the move would leave it and another occurrence on one start cannot be checked\. Give it another start in Fastmail first\. Nothing was changed\.$/;
      await refusesAll(record([SERIES, swapped(OWN, { DTSTART: 'DTSTART;TZID=Nowhere/Land:20270211T093000' })]), { start }, unplaced);
      // Past the most dates this server steps a daily rule through.
      await refusesAll(record([swapped(SERIES, { RRULE: 'RRULE:FREQ=DAILY' }), ownAt('22270211T093000')]), { start }, unplaced);
    });
  });

  it('times create refuses for a series', async () => {
    // 3 October 2027: Sydney skips 02:00 to 03:00. 4 April 2027: it has them twice.
    const spring = record([swapped(SERIES, { DTSTART: at('DTSTART', '20271003T090000'), EXDATE: undefined })]);
    await refusesAll(spring, { start: '2027-10-03T01:00:00', end: '2027-10-03T02:30:00' }, /^A repeating event cannot end at "2027-10-03T02:30:00": daylight saving skips/);
    const autumn = record([swapped(SERIES, { DTSTART: at('DTSTART', '20270404T090000'), EXDATE: undefined })]);
    await refusesAll(autumn, { start: '2027-04-04T02:30:00+10:00' }, /^A repeating event cannot start in the hour that repeats/);
  });
});
