// Changing a whole repeating event (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { updateCalendarEventContent } from './caldav-write-text.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import {
  accepted, at, change, changeAll, changed, definitionOf, FOLLOWER, makeServer, OWN, record, refuses,
  refusesAll, series, SERIES, SINGLE, sorted, swapped, SYDNEY, title, UID, vevent,
} from './testing/caldav-whole-series-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

describe('update_calendar_event series: another time zone', () => {
  const NEW_YORK = 'America/New_York';
  const ny = (name: string, clock: string) => `${name};TZID=${NEW_YORK}:${clock}`;
  const NINE = { start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00', timeZone: NEW_YORK };
  /** Edited to a time in a zone of its own. */
  const TOKYO = vevent(at('RECURRENCE-ID', '20270225T090000'), 'DTSTART;TZID=Asia/Tokyo:20270225T110000', 'DURATION:PT1H', 'SUMMARY:Tokyo', 'SEQUENCE:3');
  const zones = (data: string) => [...definitionOf(data).matchAll(/^TZID:(.*)$/gm)].map(m => m[1].trim()).sort();
  const rezone = async (stored: string, fields: UpdateEventFields = NINE) => {
    const changedTo = await changeAll(stored, fields);
    const plan = await accepted(makeServer(stored).client.planCalendarUpdate(UID, { series: true, ...fields }));
    assert.deepEqual(plan.series?.zone, changedTo.result.series?.zone, 'the prompt says what the result does');
    return { ...changedTo, zone: changedTo.result.series?.zone, text: updateCalendarEventContent(changedTo.result, '')[0].text };
  };

  it('keeps every clock, puts it in the new zone, and leaves an edited start in a third zone', async () => {
    const ruled = swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270304T125959Z' });
    const { blocks, data, zone, text, result } = await rezone(record([ruled, FOLLOWER, OWN, TOKYO]));
    assert.deepEqual(sorted(blocks), sorted([
      // The end stays on 4 March, now New York's.
      changed(ruled, { DTSTART: ny('DTSTART', '20270107T090000'), EXDATE: ny('EXDATE', '20270121T090000'), RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270305T045959Z' }),
      changed(FOLLOWER, { RECURRENCE: ny('RECURRENCE-ID', '20270128T090000'), DTSTART: ny('DTSTART', '20270128T090000') }),
      changed(OWN, { RECURRENCE: ny('RECURRENCE-ID', '20270211T090000'), DTSTART: ny('DTSTART', '20270211T093000') }),
      changed(TOKYO, { RECURRENCE: ny('RECURRENCE-ID', '20270225T090000') }),
    ]));
    assert.deepEqual(zones(data), [NEW_YORK, 'Asia/Tokyo']);
    assert.deepEqual(zone, { before: SYDNEY, after: NEW_YORK, from: '2027-01-07T09:00:00', retimed: [
      { of: '2027-01-28T09:00:00', start: '2027-01-29T01:00:00' }, { of: '2027-02-11T09:00:00', start: '2027-02-12T01:30:00' }], keepStart: [{ of: '2027-02-25T09:00:00', start: '2027-02-25T13:00:00' }] });
    assert.deepEqual(result.series?.ruleEnd, { before: '2027-03-04T23:59:59', after: '2027-03-05T15:59:59' });
    assert.equal(result.series?.move, undefined);
    assert.ok(text.includes('The first start was 2027-01-07T09:00:00. The series\' time zone changed from "Australia/Sydney" to "America/New_York". '
      + 'The end of the repeat rule moved from 2027-03-04T23:59:59 to 2027-03-05T15:59:59. '
      + '2 edited occurrences now start at another time: the one of 2027-01-28T09:00:00 at 2027-01-29T01:00:00, the one of 2027-02-11T09:00:00 at 2027-02-12T01:30:00. '
      + '1 edited occurrence keeps its own start, which is not in the series\' old time zone: the one of 2027-02-25T09:00:00 at 2027-02-25T13:00:00. '
      + 'Start 2027-01-08T01:00:00 (written in zone "America/New_York" as 2027-01-07T09:00:00)'), text);
    assert.match((await rezone(record([SERIES, FOLLOWER]))).text, / 1 edited occurrence now starts at another time: the one of 2027-01-28T09:00:00 at 2027-01-29T01:00:00\./);
  });

  it('at the same clock leaves an edited occurrence in another zone or in UTC as it is stored, at the series\' digits or its own moment too', async () => {
    const titled = (start: string, ...lines: string[]) => vevent(at('RECURRENCE-ID', '20270204T090000'), start, ...lines, 'SUMMARY:Retitled', 'SEQUENCE:3');
    // 09:00 in Sydney in February is 07:00 in Tokyo and 22:00 the day before in UTC.
    for (const [start, shown] of [
      ['DTSTART;TZID=Asia/Tokyo:20270204T090000', '2027-02-04T11:00:00'], ['DTSTART;TZID=Asia/Tokyo:20270204T070000', '2027-02-04T09:00:00'],
      ['DTSTART:20270203T220000Z', '2027-02-04T09:00:00'], ['DTSTART:20270203T223000Z', '2027-02-04T09:30:00'],
    ]) {
      const { blocks, zone } = await rezone(record([SERIES, titled(start, 'DURATION:PT1H')]));
      assert.deepEqual(blocks[1].filter(line => /^(DTSTART|RECURRENCE-ID)/.test(line)).sort(), [start, ny('RECURRENCE-ID', '20270204T090000')].sort(), start);
      assert.deepEqual([zone?.retimed, zone?.keepStart], [undefined, [{ of: '2027-02-04T09:00:00', start: shown }]], start);
    }
    const longer = record([SERIES, titled('DTSTART:20270203T220000Z', 'DTEND:20270204T003000Z')]);
    for (const fields of [NINE, { ...NINE, start: '2027-01-07T10:00:00', end: '2027-01-07T11:00:00' }]) {
      const { blocks } = await rezone(longer, fields);
      assert.ok(blocks[1].includes('DTSTART:20270203T220000Z') && blocks[1].includes('DTEND:20270204T003000Z'), blocks[1].join('\n'));
    }
  });

  describe('an edited occurrence at the series\' clock, or not, when the clock or date moves', () => {
    /** The occurrence of 4 February, edited to `start`, after the change. */
    const startAfter = async (start: string, fields: UpdateEventFields, series = SERIES, name = at('RECURRENCE-ID', '20270204T090000')) => {
      const { blocks, result } = await changeAll(record([series, vevent(name, start, 'DURATION:PT1H', 'SUMMARY:Retitled', 'SEQUENCE:3')]), fields);
      return { start: blocks[1].find(line => line.startsWith('DTSTART')), name: blocks[1].find(line => line.startsWith('RECURRENCE-ID')), zone: result.series?.zone, tookAlong: result.series?.tookAlong, text: updateCalendarEventContent(result, '')[0].text };
    };
    const tokyo = (clock: string) => `DTSTART;TZID=Asia/Tokyo:${clock}`;
    const eleven = { start: '2027-01-07T11:00:00' };
    const elevenInNewYork = { ...eleven, end: '2027-01-07T12:00:00', timeZone: NEW_YORK };

    const forms: Array<[string, (clock: string) => string]> = [['another zone', tokyo], ['no zone', clock => `DTSTART:${clock}`], ['UTC', clock => `DTSTART:${clock}Z`]];
    for (const [name, form] of forms) {
      const own = form('20270204T090000');
      it(`goes with the series, still in ${name}, where it has the series' clock digits`, async () => {
        const plain = await startAfter(own, eleven);
        assert.deepEqual([plain.start, plain.name], [form('20270204T110000'), at('RECURRENCE-ID', '20270204T110000')]);
        assert.deepEqual(plain.tookAlong?.map(({ of }) => of), ['2027-02-04T09:00:00']);
        assert.ok(plain.text.includes(` 1 edited occurrence stored in another time zone than the series, in none, or at the later clock of an hour its zone skips, moved with it: the one of 2027-02-04T09:00:00 at ${plain.tookAlong![0].start}.`), plain.text);
        const dated = await startAfter(own, { start: '2027-01-08T09:00:00', moveSeriesTo: true });
        assert.deepEqual([dated.start, dated.tookAlong?.length], [form('20270205T090000'), 1]);
      });

      it(`goes with a series put in another zone too, still in ${name}`, async () => {
        const rezoned = await startAfter(own, elevenInNewYork);
        assert.deepEqual([rezoned.start, rezoned.name], [form('20270204T110000'), ny('RECURRENCE-ID', '20270204T110000')]);
        assert.deepEqual([rezoned.zone?.keepStart, rezoned.tookAlong], [undefined, undefined]);
      });
    }

    it('says nothing of one in the series\' own zone that moves with it', async () => {
      assert.equal((await startAfter(at('DTSTART', '20270204T090000'), eleven)).tookAlong, undefined);
    });

    it('stays where it has other digits, the series\' own moment included', async () => {
      // 09:00 in Sydney in February is 07:00 in Tokyo and 22:00 the day before in UTC.
      for (const own of [tokyo('20270204T070000'), 'DTSTART:20270203T220000Z', tokyo('20270204T100000')]) {
        for (const fields of [eleven, elevenInNewYork, { start: '2027-01-08T09:00:00', moveSeriesTo: true }]) assert.equal((await startAfter(own, fields)).start, own);
        assert.equal((await startAfter(own, elevenInNewYork)).zone?.keepStart?.length, 1);
      }
    });

    it('is judged by the clock of its name in the series\' zone, and of a series with no zone', async () => {
      assert.equal((await startAfter(tokyo('20270204T090000'), eleven, SERIES, 'RECURRENCE-ID:20270203T220000Z')).start, tokyo('20270204T110000'));
      const floating = vevent('DTSTART:20270107T090000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
      const name = 'RECURRENCE-ID:20270204T090000';
      assert.equal((await startAfter('DTSTART:20270204T090000Z', eleven, floating, name)).start, 'DTSTART:20270204T110000Z');
      assert.equal((await startAfter('DTSTART:20270203T220000Z', eleven, floating, name)).start, 'DTSTART:20270203T220000Z');
    });

    it('stays where its start and its name are spelled alike in UTC, the name still following the series', async () => {
      const { start, name } = await startAfter('DTSTART:20270203T220000Z', eleven, SERIES, 'RECURRENCE-ID:20270203T220000Z');
      assert.deepEqual([start, name], ['DTSTART:20270203T220000Z', 'RECURRENCE-ID:20270204T000000Z']);
    });

    it('stays in an all-day series where it is stored as midnight with no zone', async () => {
      const days = vevent('DTSTART;VALUE=DATE:20270107', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
      const { start } = await startAfter('DTSTART:20270204T000000', { start: '2027-01-08', moveSeriesTo: true }, days, 'RECURRENCE-ID;VALUE=DATE:20270204');
      assert.equal(start, 'DTSTART:20270204T000000');
    });

    it('is refused where it goes with the series and ends in a third zone', async () => {
      const two = vevent(at('RECURRENCE-ID', '20270204T090000'), tokyo('20270204T090000'), `DTEND;TZID=${NEW_YORK}:20270203T200000`, 'SEQUENCE:3');
      await refusesAll(record([SERIES, two]), eleven, /^An edited occurrence of this event starts in time zone "Asia\/Tokyo" and ends in "America\/New_York"/);
    });
  });

  it('moves the time in the same call by the difference between the two clocks', async () => {
    const { blocks } = await rezone(record([SERIES, FOLLOWER, OWN]), { start: '2027-01-07T11:00:00', end: '2027-01-07T12:30:00', timeZone: NEW_YORK });
    assert.deepEqual(sorted(blocks), sorted([
      changed(SERIES, { DTSTART: ny('DTSTART', '20270107T110000'), DURATION: 'DURATION:PT1H30M', EXDATE: ny('EXDATE', '20270121T110000') }),
      changed(FOLLOWER, { RECURRENCE: ny('RECURRENCE-ID', '20270128T110000'), DTSTART: ny('DTSTART', '20270128T110000'), DURATION: 'DURATION:PT1H30M' }),
      changed(OWN, { RECURRENCE: ny('RECURRENCE-ID', '20270211T110000'), DTSTART: ny('DTSTART', '20270211T093000') }),
    ]));
  });

  it('is on another date only where the two clocks are, and then follows as any move of the date does', async () => {
    // The moment it had, 9:00 on the 7th in Sydney, is on the 6th in New York.
    const sixth = { start: '2027-01-06T17:00:00', end: '2027-01-06T18:00:00', timeZone: NEW_YORK };
    await refusesAll(record([SERIES]), sixth, /its first occurrence starts at 2027-01-07T09:00:00, and the start passed is on another date on the clock of "America\/New_York" than that start has on the clock of "Australia\/Sydney"\. start and end are/);
    const stored = swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;BYDAY=TU,TH', EXDATE: at('EXDATE', '20270119T090000') });
    const { blocks, result, text } = await rezone(record([stored]), { ...sixth, moveSeriesTo: true });
    assert.deepEqual(sorted(blocks), sorted([changed(stored, {
      DTSTART: ny('DTSTART', '20270106T170000'), EXDATE: ny('EXDATE', '20270118T170000'), RRULE: 'RRULE:FREQ=WEEKLY;BYDAY=MO,WE,FR',
    })]));
    assert.deepEqual(result.series?.move, { from: '2027-01-07T09:00:00', rule: { before: 'weekly on Tuesday and Thursday', after: 'weekly on Monday, Wednesday and Friday' } });
    assert.equal(text.match(/The first start was/g)?.length, 1, text);
  });

  it('gives a zone to a floating series, its edited occurrences and its end', async () => {
    const floating = vevent('DTSTART:20270107T090000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;UNTIL=20270304T235959Z', 'EXDATE:20270121T090000', 'SEQUENCE:3');
    const own = vevent('RECURRENCE-ID:20270211T090000', 'DTSTART:20270211T093000', 'DTEND:20270211T113000', 'SEQUENCE:3');
    const { blocks, data, zone, text } = await rezone(record([floating, own], []));
    assert.deepEqual(sorted(blocks), sorted([
      changed(floating, { DTSTART: ny('DTSTART', '20270107T090000'), EXDATE: ny('EXDATE', '20270121T090000'), RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270305T045959Z' }),
      changed(own, { RECURRENCE: ny('RECURRENCE-ID', '20270211T090000'), DTSTART: ny('DTSTART', '20270211T093000'), DTEND: 'DURATION:PT2H' }),
    ]));
    assert.deepEqual(zones(data), [NEW_YORK]);
    assert.equal(zone?.before, null);
    assert.match(text, /The series' time zone changed from none \(floating time\) to "America\/New_York"\./);
    // On the configured clock nothing is at another time, and the zone is still a change.
    const sydney = await rezone(record([floating, own], []), { ...NINE, timeZone: SYDNEY });
    assert.ok(sydney.blocks[0].includes(at('DTSTART', '20270107T090000')));
    assert.deepEqual(sydney.zone, { before: null, after: SYDNEY, from: '2027-01-07T09:00:00' });
  });

  it('with one of the two, says only how to read it', async () => {
    const { blocks, zone } = await rezone(record([SERIES]), { start: '2027-01-06T18:00:00', timeZone: NEW_YORK });
    assert.ok(blocks[0].includes(at('DTSTART', '20270107T100000')), blocks[0].join('\n'));
    assert.equal(zone, undefined);
  });

  it('takes a new rule in the same call on the new zone\'s clock', async () => {
    const { blocks } = await rezone(record([SERIES]), { ...NINE, recurrenceRule: { frequency: 'weekly', until: '2027-02-04' } });
    assert.ok(blocks[0].includes('RRULE:FREQ=WEEKLY;UNTIL=20270205T045959Z'), blocks[0].join('\n'));
  });

  it('tells a deleted occurrence by its date in the zone it was deleted in', async () => {
    // Deleted on Monday the 11th at 9:00 in Sydney, still the 10th in New York; its exclusion goes to Sunday the 10th.
    const stored = series('20270106T090000', 'FREQ=WEEKLY;BYDAY=MO,WE,TH;UNTIL=20270111T125959Z', at('EXDATE', '20270111T090000'));
    const { result } = await rezone(record([stored]), { start: '2027-01-08T09:00:00', end: '2027-01-08T10:00:00', timeZone: NEW_YORK, moveSeriesTo: true });
    assert.deepEqual(result.series?.move?.undeleted, ['2027-01-11T09:00:00']);
  });

  it('is refused on a series in UTC, and on a timed one with an all-day occurrence', async () => {
    const utc = record([vevent('DTSTART:20270106T220000Z', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3')], []);
    await refusesAll(utc, NINE, /its times are stored in UTC, and this server does not put such a series in another time zone\. Make this change in Fastmail\. Nothing was changed\.$/);
    await changeAll(utc, { start: '2027-01-06T23:00:00', end: '2027-01-07T00:00:00', timeZone: 'UTC' });
    const allDay = vevent(at('RECURRENCE-ID', '20270211T090000'), 'DTSTART;VALUE=DATE:20270211', 'DURATION:P1D', 'SEQUENCE:3');
    await refusesAll(record([SERIES, allDay]), NINE,
      /the edited occurrence of 2027-02-11T09:00:00 is all-day, and this server does not change the time zone of a series that has such an occurrence\. Make this change in Fastmail\. Nothing was changed\.$/);
    await changeAll(record([SERIES, allDay]), { start: '2027-01-07T11:00:00' });
  });

  it('says where two occurrences then share a start, and is refused where that cannot be checked', async () => {
    // 18 February, 9:00 in New York, as an occurrence in a third zone.
    const third = swapped(TOKYO, { DTSTART: 'DTSTART;TZID=Asia/Tokyo:20270218T230000' });
    assert.equal((await rezone(record([SERIES, third]))).result.series?.sharedStarts, 1);
    const sundays = swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;WKST=SU' });
    await refusesAll(record([sundays, OWN]), NINE, /whether the move would leave it and another occurrence on one start cannot be checked/);
    assert.ok((await rezone(record([sundays, FOLLOWER]))).blocks[0].includes('RRULE:FREQ=WEEKLY;WKST=SU'));
    await refusesAll(record([swapped(SERIES, { RRULE: 'RRULE:FREQ=DAILY;BYHOUR=9,15' })]), NINE, /its repeat rule sets times of day of its own/);
  });

  it('is refused where an edited occurrence ends in another zone than it starts in', async () => {
    const two = swapped(OWN, { DURATION: 'DTEND;TZID=Asia/Tokyo:20270211T103000' });
    await refusesAll(record([SERIES, two]), NINE, /^An edited occurrence of this event starts in time zone "Australia\/Sydney" and ends in "Asia\/Tokyo"/);
  });

  it('on a series whose rule ended before its start keeps saying so', async () => {
    const { result } = await rezone(record([series('20270301T090000', 'FREQ=WEEKLY;UNTIL=20270222T125959Z')]), { ...NINE, start: '2027-03-01T09:00:00', end: '2027-03-01T10:00:00' });
    assert.deepEqual(result.series?.pastEnd, { until: '2027-02-23T15:59:59', edited: 0 });
  });
});

describe('a series that starts at a time daylight saving skips', () => {
  // 3 October 2027: Sydney skips 02:00 to 03:00, so a start at 02:30 falls at 03:30.
  const SKIPPED = '2027-10-03T02:30:00';
  const FALLS = '2027-10-03T03:30:00';
  const startingAt = (clock: string) => swapped(SERIES, { DTSTART: at('DTSTART', `20271003T${clock}`), EXDATE: at('EXDATE', `20271010T${clock}`) });
  const times = (block: string[]) => block.filter(l => /^(DTSTART|DTEND|DURATION)/.test(l));
  const startText = /Start 2027-10-03T03:30:00 \(written in zone "Australia\/Sydney" as 2027-10-03T02:30:00\)/;
  const said = (result: Parameters<typeof updateCalendarEventContent>[0]) => updateCalendarEventContent(result, '')[0].text;
  const planned = async (stored: string, fields: UpdateEventFields) => (await accepted(makeServer(stored).client.planCalendarUpdate(UID, fields))).skippedStart;
  const TOLD = { falls: FALLS, clock: SKIPPED, zone: SYDNEY };

  it('a new start there is stored as given, whatever it was, and shown where it falls', async () => {
    // From 03:30 it is the same moment that day and another time on every other.
    for (const from of ['090000', '033000']) {
      const { blocks, result } = await changeAll(record([startingAt(from)]), { start: SKIPPED });
      assert.deepEqual(blocks[0].filter(l => /^(DTSTART|DURATION|EXDATE)/.test(l)), [at('DTSTART', '20271003T023000'), 'DURATION:PT1H', at('EXDATE', '20271010T023000')], from);
      assert.match(said(result), startText);
      assert.deepEqual(await planned(record([startingAt(from)]), { series: true, start: SKIPPED }), TOLD);
    }
  });

  it('its end is judged by when it really falls', async () => {
    const { blocks } = await changeAll(record([startingAt('090000')]), { start: SKIPPED, end: '2027-10-03T04:30:00' });
    assert.deepEqual(times(blocks[0]), [at('DTSTART', '20271003T023000'), 'DURATION:PT1H']);
    await refusesAll(record([startingAt('090000')]), { start: SKIPPED, end: FALLS }, /^end must be later than start.*so it falls at 2027-10-03T03:30:00 there/);
  });

  it('the start a read shows is the one stored, and keeps it', async () => {
    const stored = record([startingAt('023000')]);
    for (const start of [SKIPPED, FALLS]) {
      const { client, puts } = makeServer(stored);
      assert.deepEqual((await accepted(client.updateCalendarEvent(UID, { series: true, start }))).unchanged, { of: 'series' });
      assert.equal(puts.length, 0);
    }
    const { blocks } = await changeAll(stored, { start: FALLS, end: '2027-10-03T05:30:00' });
    assert.deepEqual(times(blocks[0]), [at('DTSTART', '20271003T023000'), 'DURATION:PT2H']);
    const elsewhere = await changeAll(stored, { start: '2027-10-03T09:00:00' });
    assert.deepEqual(times(elsewhere.blocks[0]), [at('DTSTART', '20271003T090000'), 'DURATION:PT1H']);
    assert.equal(await planned(stored, { series: true, title }), undefined, 'the call gives no start');
  });

  it('a start skipped in one zone and stored in another is refused, and the zone to give it in is named', async () => {
    const inZone = (line: string) => record([swapped(SERIES, { DTSTART: line, EXDATE: undefined })], []);
    await refusesAll(inZone('DTSTART;TZID=Asia/Tokyo:20271003T090000'), { start: SKIPPED },
      /^A repeating event cannot start at "2027-10-03T02:30:00": daylight saving skips that time that day in time zone "Australia\/Sydney", and the start is stored in time zone "Asia\/Tokyo"\. Give the times passed on that zone's clock, with timeZone: "Asia\/Tokyo"\.$/);
    await refusesAll(inZone('DTSTART:20271003T000000Z'), { start: SKIPPED }, /, and the start is stored in time zone "UTC"\. Give the times passed on that zone's clock, with timeZone: "UTC"\.$/);
    await refusesAll(inZone('DTSTART:20271003T090000'), { start: SKIPPED, timeZone: SYDNEY }, /, and the start is stored with no time zone\. Give the times passed with no timeZone\.$/);
  });

  it('an event made to repeat keeps such a start, passed or stored, and says when it falls', async () => {
    const recurrenceRule = { frequency: 'weekly' };
    const given = await change(record([SINGLE]), { recurrenceRule, start: SKIPPED, end: '2027-10-03T04:30:00' });
    assert.deepEqual(times(given.blocks[0]), [at('DTSTART', '20271003T023000'), 'DURATION:PT1H']);
    assert.match(said(given.result), startText);
    assert.deepEqual(await planned(record([SINGLE]), { recurrenceRule, start: SKIPPED, end: '2027-10-03T04:30:00' }), TOLD);
    const held = record([vevent(at('DTSTART', '20271003T023000'), at('DTEND', '20271003T050000'), 'SEQUENCE:3')]);
    const kept = await change(held, { recurrenceRule });
    assert.deepEqual(times(kept.blocks[0]), [at('DTSTART', '20271003T023000'), 'DURATION:PT1H30M']);
    assert.match(said(kept.result), startText);
    assert.deepEqual(await planned(held, { recurrenceRule }), TOLD);
    assert.equal(await planned(record([SINGLE]), { recurrenceRule }), undefined);
    // Without a rule the start is moved forward.
    const single = await change(record([SINGLE]), { start: SKIPPED, end: '2027-10-03T04:30:00' });
    assert.ok(single.blocks[0].includes(at('DTSTART', '20271003T033000')));
  });

  it('a stored end that is not after when a skipped start really falls is refused, never kept as no length', async () => {
    const recurrenceRule = { frequency: 'weekly' };
    const refusal = (end: string) => new RegExp(`^The stored end "${end}" cannot be kept: daylight saving skips the stored start "2027-10-03T02:30:00" that day in time zone "Australia/Sydney", `
      + 'so the event really starts at 2027-10-03T03:30:00 there, and that end is not after it\\. Pass end too\\. Nothing was changed\\.$');
    for (const clock of ['030000', '033000']) {
      const held = record([vevent(at('DTSTART', '20271003T023000'), at('DTEND', `20271003T${clock}`), 'SEQUENCE:3')]);
      const end = refusal(`2027-10-03T${clock.slice(0, 2)}:${clock.slice(2, 4)}:00`);
      await refuses(held, { recurrenceRule }, end);
      await refuses(held, { recurrenceRule, start: '2027-10-04T09:00:00' }, end);
      const given = await change(held, { recurrenceRule, end: '2027-10-03T04:00:00' });
      assert.deepEqual(times(given.blocks[0]), [at('DTSTART', '20271003T023000'), 'DURATION:PT30M']);
      await refusesAll(record([swapped(startingAt('023000'), { DURATION: at('DTEND', `20271003T${clock}`) })]), { start: '2027-10-03T09:00:00' }, end);
    }
  });

  it('the start a read shows is still no change on a series with such an end, alone or beside another field', async () => {
    for (const clock of ['030000', '033000']) {
      const stored = record([swapped(startingAt('023000'), { DURATION: at('DTEND', `20271003T${clock}`) })]);
      for (const start of [FALLS, SKIPPED]) {
        const { client, puts } = makeServer(stored);
        assert.deepEqual((await accepted(client.updateCalendarEvent(UID, { series: true, start }))).unchanged, { of: 'series' }, `${clock} ${start}`);
        assert.equal(puts.length, 0);
        const { blocks } = await changeAll(stored, { start, title });
        assert.deepEqual(times(blocks[0]), [at('DTSTART', '20271003T023000'), at('DTEND', `20271003T${clock}`)]);
        assert.ok(blocks[0].includes(`SUMMARY:${title}`));
      }
    }
  });

  it('no length is told where the event has none', async () => {
    for (const lines of [[], ['DURATION:PT0S']]) {
      const { result } = await change(record([vevent(at('DTSTART', '20271003T023000'), ...lines, 'SEQUENCE:3')]), { recurrenceRule: { frequency: 'weekly' } });
      assert.match(said(result), startText);
      assert.doesNotMatch(said(result), /Each occurrence lasts/);
    }
  });

  it('a new rule alone on such a series says when the start falls, in the plan and the result', async () => {
    const recurrenceRule = { frequency: 'daily' };
    const { result } = await changeAll(record([startingAt('023000')]), { recurrenceRule });
    assert.match(said(result), startText);
    assert.deepEqual(await planned(record([startingAt('023000')]), { series: true, recurrenceRule }), TOLD);
    assert.equal(await planned(record([startingAt('023000')]), { series: true, recurrenceRule: { frequency: 'weekly' } }), undefined, 'the rule it has');
    assert.equal(await planned(record([startingAt('090000')]), { series: true, recurrenceRule }), undefined);
    assert.equal((await changeAll(record([startingAt('090000')]), { recurrenceRule })).result.start, undefined);
  });
});
