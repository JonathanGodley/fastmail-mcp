// Changing and reading one occurrence of a repeating event (#146).

import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { updateCalendarEventContent } from './caldav-write-text.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { property, valueOf, without } from './testing/caldav-expansion.js';
import {
  accepted, change, FOURTH, makeServer, putCount, putObject, record, refuses, SERIES, SYDNEY, THURSDAYS,
  UID, vevent, type ServerOptions,
} from './testing/caldav-occurrence-update-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

describe('one occurrence of a floating series', () => {
  // Weekly from Sunday 19 September 2027. In Sydney 2:30 on 3 October does not exist; on this series it does.
  const CAMP = vevent('DTSTART:20270919T023000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'EXDATE:20271010T023000', 'SUMMARY:Camp', 'SEQUENCE:3');
  const SUNDAYS = ['20270919', '20270926', '20271003', '20271010', '20271017'].map(d => `${d}T023000`);
  const THIRD = '2027-10-03T02:30:00';
  const edit = (...lines: string[]) => vevent('RECURRENCE-ID:20271003T023000', ...lines, 'SUMMARY:Camp', 'SEQUENCE:3');
  const camp = (...edited: string[][]) => record([CAMP, ...edited], []);
  const times = (block: string[]) => block.filter(l => /^(RECURRENCE-ID|DTSTART|DTEND|DURATION)/.test(l));
  const plan = async (stored: string, fields: UpdateEventFields) => accepted(makeServer(stored, SUNDAYS).client.planCalendarUpdate(UID, fields));

  it('is stored with no zone anywhere, on its own clock', async () => {
    const titled = await change(camp(), SUNDAYS, { occurrence: THIRD, title: 'Late camp' });
    assert.deepEqual(titled.blocks, [CAMP, ['BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20261225T000000Z', 'RECURRENCE-ID:20271003T023000', 'DTSTART:20271003T023000', 'DURATION:PT1H',
      'SUMMARY:Late camp', 'SEQUENCE:3', 'END:VEVENT']]);
    const { blocks, result, stored } = await change(camp(), SUNDAYS, { occurrence: THIRD, start: '2027-10-03T02:45:00', end: '2027-10-03T04:45:00' });
    assert.deepEqual(times(blocks[1]), ['RECURRENCE-ID:20271003T023000', 'DTSTART:20271003T024500', 'DURATION:PT2H']);
    assert.ok(!stored().includes('VTIMEZONE'));
    assert.deepEqual([result.start, result.end], [{ kind: 'floating', time: '2027-10-03T02:45:00' }, { kind: 'floating', time: '2027-10-03T04:45:00' }]);
    assert.equal(result.unconfirmed, undefined);
  });

  it('keeps the end of a series stored with one', async () => {
    const ended = without(CAMP, 'DURATION', 'END:VEVENT');
    const { blocks } = await change(record([[...ended, 'DTEND:20270919T033000', 'END:VEVENT']], []), SUNDAYS, { occurrence: THIRD, title: 'New' });
    assert.deepEqual(times(blocks[1]), ['RECURRENCE-ID:20271003T023000', 'DTSTART:20271003T023000', 'DTEND:20271003T033000']);
  });

  it('is found by its clock once edited, deleted or moved, and says where it was on that clock', async () => {
    const moved = edit('DTSTART:20271005T080000', 'DURATION:PT1H');
    const { blocks } = await change(camp(moved), SUNDAYS, { occurrence: THIRD, start: '2027-10-05T09:00:00', timeZone: 'floating' });
    assert.equal(blocks.length, 2);
    assert.deepEqual(times(blocks[1]), ['RECURRENCE-ID:20271003T023000', 'DTSTART:20271005T090000', 'DURATION:PT1H']);
    assert.deepEqual((await plan(camp(moved), { occurrence: THIRD, title: 'x' })).occurrence, { on: THIRD, title: 'Camp', now: '2027-10-05T08:00:00' });
    await refuses(camp(), SUNDAYS, { occurrence: '2027-10-10T02:30:00', title: 'x' }, /is not a current occurrence of "Camp"/);
    assert.equal((await change(camp(), SUNDAYS, { occurrence: THIRD, start: '2027-09-26T02:30:00' })).result.sharesStart, true);
  });

  it('shown back its own times, changes nothing', async () => {
    const { client, dav } = makeServer(camp(), SUNDAYS);
    const same = await accepted(client.updateCalendarEvent(UID, { occurrence: THIRD, start: THIRD, end: '2027-10-03T03:30:00' }));
    assert.deepEqual(same.unchanged, { of: 'occurrence' });
    assert.equal(putCount(dav), 0);
  });

  it('is read on its own clock, marked floating', async () => {
    for (const [stored, start, end] of [[camp(), THIRD, '2027-10-03T03:30:00'], [camp(edit('DTSTART:20271005T080000', 'DTEND:20271005T100000')), '2027-10-05T08:00:00', '2027-10-05T10:00:00']]) {
      const { event } = await accepted(makeServer(stored, SUNDAYS).client.getCalendarEventById(UID, THIRD));
      assert.deepEqual([event.start, event.end, event.floating, event.native], [start, end, true, undefined]);
    }
  });

  it('goes to all-day and back to a time with no zone', async () => {
    const { blocks } = await change(camp(), SUNDAYS, { occurrence: THIRD, start: '2027-10-03', end: '2027-10-04' });
    assert.deepEqual(times(blocks[1]), ['RECURRENCE-ID:20271003T023000', 'DTSTART;VALUE=DATE:20271003', 'DURATION:P1D']);
    const back = await change(camp(edit('DTSTART;VALUE=DATE:20271003', 'DURATION:P1D')), SUNDAYS, { occurrence: THIRD, start: '2027-10-03T09:00:00', end: '2027-10-03T10:00:00' });
    assert.deepEqual(times(back.blocks[1]), ['RECURRENCE-ID:20271003T023000', 'DTSTART:20271003T090000', 'DURATION:PT1H']);
  });

  it('refuses a name, a time or a zone that would place it, unless it was edited to a start in a zone', async () => {
    await refuses(camp(), SUNDAYS, { occurrence: '2027-10-03T02:30:00Z', title: 'x' }, /does not name an occurrence of "Camp": the times of this series have no time zone, so pass its clock as the row shows it, with no Z or offset\./);
    const both = { occurrence: THIRD, start: '2027-10-03T09:00:00', end: '2027-10-03T10:00:00' };
    for (const start of ['2027-10-03T09:00:00Z', '2027-10-03T09:00:00+10:00']) {
      await refuses(camp(), SUNDAYS, { occurrence: THIRD, start }, /^A start with Z or an offset cannot be passed for this occurrence: the times of its series have no time zone\. Pass start and end with neither\. Nothing was changed\.$/);
    }
    await refuses(camp(), SUNDAYS, { occurrence: THIRD, end: '2027-10-03T09:00:00Z' }, /^An end with Z or an offset cannot/);
    const zone = /^timeZone cannot be passed for this occurrence: the times of its series have no time zone\. Pass start and end with no Z or offset and no timeZone; to give every occurrence a time zone, pass both and timeZone with series: true in place of occurrence\. Nothing was changed\.$/;
    await refuses(camp(), SUNDAYS, { ...both, timeZone: SYDNEY }, zone);
    await refuses(camp(), SUNDAYS, { occurrence: THIRD, start: both.start, timeZone: 'Asia/Tokyo' }, zone);
    await refuses(camp(edit('DTSTART;VALUE=DATE:20271003', 'DURATION:P1D')), SUNDAYS, { ...both, timeZone: SYDNEY }, zone);
    const zoned = record([CAMP, edit(`DTSTART;TZID=${SYDNEY}:20271005T080000`, 'DURATION:PT1H')]);
    for (const start of ['2027-10-05T09:00:00', '2027-10-04T22:00:00Z']) {
      const { blocks } = await change(zoned, SUNDAYS, { occurrence: THIRD, start });
      assert.ok(blocks[1].includes(`DTSTART;TZID=${SYDNEY}:20271005T090000`), blocks[1].join('\n'));
    }
    assert.equal((await plan(zoned, { occurrence: THIRD, title: 'x' })).occurrence?.now, '2027-10-05T08:00:00');
  });
});

describe('an edited occurrence of an all-day series stored as a clock with no zone', () => {
  const alarm = (trigger: string) => ['BEGIN:VALARM', 'UID:alarm-1', `TRIGGER;RELATED=START:${trigger}`, 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
  const times = (block: string[]) => block.filter(l => /^(DTSTART|DTEND|DURATION|SHOW-WITHOUT-TIME|RECURRENCE-ID)/.test(l));
  const triggers = (block: string[]) => block.filter(l => l.startsWith('TRIGGER')).map(valueOf);
  const DAYS = ['20270201', '20270208', '20270215', '20270222'];
  const EIGHTH = '2027-02-08';
  const CAMP = vevent('DTSTART;VALUE=DATE:20270201', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Camp', 'TRANSP:TRANSPARENT', 'SEQUENCE:3');
  // 13:30 read as UTC is on the ninth in Sydney, so a date taken from the instant would be wrong.
  const CLOCK = 'DTSTART:20270208T133000';
  const MARK = 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE';
  const edited = (length = 'DURATION:P1D', start = CLOCK, ...more: string[]) =>
    vevent('RECURRENCE-ID;VALUE=DATE:20270208', start, length, MARK, 'SUMMARY:Stocktake', 'TRANSP:TRANSPARENT', 'SEQUENCE:3', ...more);
  const stored = (block = edited(), series = CAMP) => record([series, block], []);
  const read = async (data: string, starts = DAYS, occurrence = EIGHTH) =>
    (await accepted(makeServer(data, starts).client.getCalendarEventById(UID, occurrence))).event;
  const update = async (block: string[], fields: UpdateEventFields) => {
    const { blocks, result } = await change(stored(block), DAYS, { occurrence: EIGHTH, ...fields });
    assert.equal(result.unconfirmed, undefined);
    return { block: blocks[1], result };
  };

  /** What the listing makes of the server's expansion of `data` and of the stored record. */
  async function listed(data: string, starts: string[], day: string, options?: ServerOptions) {
    const { client, dav } = makeServer(data, starts, options);
    (dav as any).calendarMultiGet = mock.fn(async ({ objectUrls }: { objectUrls: string[] }) => objectUrls.map(href => ({ href, props: { getetag: '"v0"', calendarData: data } })));
    return (await client.getCalendarEvents(undefined, 50, day, day)).events;
  }

  it('is listed as all-day on the date of that clock, and on no other', async () => {
    const [row, ...others] = await listed(stored(), DAYS, EIGHTH);
    assert.deepEqual(others, []);
    assert.deepEqual([row.title, row.start, row.end, row.recurrenceId, row.floating, row.native], ['Stocktake', EIGHTH, '2027-02-09', EIGHTH, undefined, undefined]);
    assert.deepEqual(await listed(stored(), DAYS, '2027-02-09'), []);
  });

  it('is read as all-day, a length in hours being its one day and one in days those days', async () => {
    for (const [length, end] of [['DURATION:P1D', '2027-02-09'], ['DURATION:PT2H', '2027-02-09'], ['DURATION:PT26H', '2027-02-09'], ['DURATION:PT48H', '2027-02-09'], ['DURATION:P2D', '2027-02-10'], ['DURATION:P1W', '2027-02-15'], ['DTEND:20270210T133000', '2027-02-10']]) {
      const event = await read(stored(edited(length)));
      assert.deepEqual([event.title, event.start, event.end, event.floating, event.isRecurring], ['Stocktake', EIGHTH, end, undefined, true], length);
      assert.equal((await listed(stored(edited(length)), DAYS, EIGHTH))[0].end, end, length);
    }
    const { scheduling } = await makeServer(stored(edited('DURATION:PT2H')), DAYS).client.getCalendarEventById(UID, EIGHTH);
    assert.equal(scheduling.endMs, Date.parse('2027-02-08T13:00:00Z'), 'it ends with its day in Sydney');
  });

  it('is read at its clock where the series is timed, the mark is missing or false, or the clock has a zone', async () => {
    for (const block of [without(edited(), 'SHOW'), edited().map(l => l.replace('BOOLEAN:TRUE', 'BOOLEAN:FALSE'))]) {
      const event = await read(stored(block));
      assert.deepEqual([event.start, event.floating], ['2027-02-08T13:30:00', true]);
      assert.equal((await listed(stored(block), DAYS, EIGHTH))[0].floating, true);
    }
    const zoned = edited('DURATION:P1D', `DTSTART;TZID=${SYDNEY}:20270208T133000`);
    assert.equal((await read(stored(zoned))).start, '2027-02-08T13:30:00');
    assert.equal((await listed(stored(zoned), DAYS, EIGHTH))[0].start, '2027-02-08T13:30:00');
    const timed = [`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, 'DTSTART:20270128T133000', 'DURATION:P1D', MARK];
    const event = await read(record([SERIES, vevent(...timed)]), THURSDAYS, FOURTH);
    assert.deepEqual([event.start, event.floating], ['2027-01-28T13:30:00', true]);
    const [row] = (await listed(record([SERIES, vevent(...timed)]), THURSDAYS, '2027-01-28')).filter(r => r.recurrenceId === FOURTH);
    assert.deepEqual([row.start, row.floating], ['2027-01-28T13:30:00', true]);
  });

  it('a date named in a series that is itself timed is listed as before', async () => {
    const floating = vevent('DTSTART:20270201T133000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Camp');
    // Such a name comes back as the date it is stored as.
    const shows = (blocks: string[][]) => blocks.map(b => b.map(l => l.replace('RECURRENCE-ID:20270208T000000Z', 'RECURRENCE-ID;VALUE=DATE:20270208')));
    const [row] = await listed(record([floating, edited()], []), ['20270201T133000'], EIGHTH, { shows });
    assert.equal(row.recurrenceId, EIGHTH);
    assert.deepEqual([row.start, row.floating], ['2027-02-08T13:30:00', true]);
  });

  it('takes times in a time zone, or that name a moment, though its own clock has no zone', async () => {
    const brisbane = await update(edited(), { start: '2027-02-08T09:00:00', end: '2027-02-08T10:00:00', timeZone: 'Australia/Brisbane' });
    assert.deepEqual(times(brisbane.block), ['RECURRENCE-ID;VALUE=DATE:20270208', 'DTSTART;TZID=Australia/Brisbane:20270208T090000', 'DURATION:PT1H']);
    const moment = await update(edited(), { start: '2027-02-07T23:00:00Z', end: '2027-02-08T00:00:00Z' });
    assert.deepEqual(times(moment.block), ['RECURRENCE-ID;VALUE=DATE:20270208', `DTSTART;TZID=${SYDNEY}:20270208T100000`, 'DURATION:PT1H']);
  });

  it('a change with no dates leaves its start, its length and its mark as stored', async () => {
    const { block } = await update(edited(), { title: 'Count', location: 'Shed', transparency: 'busy' });
    assert.deepEqual(times(block), times(edited()));
    assert.ok(['SUMMARY:Count', 'LOCATION:Shed', 'TRANSP:OPAQUE', 'SEQUENCE:4'].every(l => block.includes(l)), block.join('\n'));
  });

  it('the dates a read shows, passed back, change nothing', async () => {
    const dates: UpdateEventFields[] = [{ start: EIGHTH, end: '2027-02-09' }, { start: EIGHTH }, { end: '2027-02-09' }];
    for (const length of ['DURATION:P1D', 'DURATION:PT2H']) {
      for (const shown of dates) {
        const { client, dav } = makeServer(stored(edited(length)), DAYS);
        const call = { occurrence: EIGHTH, ...shown };
        assert.deepEqual((await client.planCalendarUpdate(UID, call)).unchanged, { of: 'occurrence' }, JSON.stringify([length, shown]));
        assert.deepEqual((await client.updateCalendarEvent(UID, call)).unchanged, { of: 'occurrence' });
        assert.equal(putCount(dav), 0);
        const { block } = await update(edited(length), { title: 'Count', ...shown });
        assert.deepEqual(times(block), times(edited(length)));
      }
    }
  });

  it('new dates replace the start and the length, and take the mark away', async () => {
    const as = (start: string, days: string) => ['RECURRENCE-ID;VALUE=DATE:20270208', `DTSTART;VALUE=DATE:${start}`, `DURATION:${days}`];
    const cases: Array<[string, UpdateEventFields, string[]]> = [
      ['DURATION:P1D', { start: '2027-02-10', end: '2027-02-13' }, as('20270210', 'P3D')],
      ['DURATION:P1D', { start: '2027-02-10' }, as('20270210', 'P1D')],
      ['DURATION:PT2H', { start: '2027-02-10' }, as('20270210', 'P1D')],
      ['DURATION:P2D', { start: '2027-02-10' }, as('20270210', 'P2D')],
      ['DURATION:PT2H', { end: '2027-02-11' }, as('20270208', 'P3D')],
    ];
    for (const [length, fields, expected] of cases) {
      const { block } = await update(edited(length), fields);
      assert.deepEqual(times(block), expected, JSON.stringify([length, fields]));
      assert.ok(block.includes('SEQUENCE:4'));
    }
    const { block, result } = await update(edited(), { start: '2027-02-10' });
    assert.equal(result.start?.time, '2027-02-10');
    assert.equal(block.filter(l => l.startsWith('DTSTART')).length, 1);
  });

  it('can be given a time, with both start and end, and not with one', async () => {
    const { block } = await update(edited('DURATION:P1D', CLOCK, ...alarm('-PT1H')), { start: '2027-02-08T15:00:00', end: '2027-02-08T16:00:00' });
    assert.deepEqual(times(block), ['RECURRENCE-ID;VALUE=DATE:20270208', `DTSTART;TZID=${SYDNEY}:20270208T150000`, 'DURATION:PT1H']);
    assert.deepEqual(triggers(block), ['-PT1H'], 'a reminder stays as long before the start');
    await refuses(stored(), DAYS, { occurrence: EIGHTH, start: '2027-02-08T15:00:00' }, /^start "2027-02-08T15:00:00" is a time and the event is all-day, so its length cannot be kept\. Pass end as well\. Nothing was changed\.$/);
  });

  it('its reminders are given in the all-day form, on the clock they go off at', async () => {
    const withAlarm = edited('DURATION:P1D', CLOCK, ...alarm('-PT1H'));
    const atHalfPastTwelve = { daysBefore: 0, at: '12:30', action: 'display' };
    assert.deepEqual((await read(stored(withAlarm))).reminders, [atHalfPastTwelve]);
    const added = await update(withAlarm, { reminders: [atHalfPastTwelve, { daysBefore: 1, at: '09:00' }] as any });
    assert.deepEqual(triggers(added.block), ['-PT1H', '-PT28H30M']);
    assert.ok(added.block.includes('SEQUENCE:3'), 'reminders alone raise nothing');
    assert.deepEqual((await read(stored(added.block))).reminders?.map(r => [r.daysBefore, r.at]), [[0, '12:30'], [1, '09:00']]);
    await refuses(stored(withAlarm), DAYS, { occurrence: EIGHTH, reminders: [{ amount: 1, unit: 'hours' }] }, /this event is all-day: give /);
  });

  it('its reminders keep their day and clock when new dates replace that start', async () => {
    const own = edited('DURATION:P1D', CLOCK, ...alarm('-PT1H'));
    const { block } = await update(own, { start: '2027-02-10' });
    assert.deepEqual(triggers(block), ['PT12H30M']);
    const both = await update(own, { start: '2027-02-10', reminders: [{ daysBefore: 0, at: '12:30' }, { daysBefore: 1, at: '09:00' }] as any });
    assert.deepEqual(triggers(both.block), ['PT12H30M', '-PT15H']);
    // One the server supplies from the calendar's defaults is the server's own to place.
    const byDefault = edited('DURATION:P1D', CLOCK, 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE', ...alarm('-PT1H').flatMap((l, i) => (i ? [l] : [l, 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE'])));
    assert.deepEqual(triggers((await update(byDefault, { start: '2027-02-10' })).block), ['-PT1H']);
  });

  it('a reminder this server cannot write keeps its day and clock too, and is no reason to undo the change', async () => {
    const custom = (...lines: string[]) => ['BEGIN:VALARM', 'UID:alarm-2', ...lines, 'DESCRIPTION:Reminder', 'END:VALARM'];
    // From 12:30, the clock stored.
    const cases: Array<[string, string[], string[]]> = [
      ['an email to someone else', custom('ACTION:EMAIL', 'TRIGGER:-PT3H30M', 'SUMMARY:s', 'ATTENDEE:mailto:other@example.com'), ['TRIGGER:PT9H']],
      ['a sound', custom('ACTION:AUDIO', 'TRIGGER:-PT30M'), ['TRIGGER:PT12H']],
      ['one that repeats', custom('ACTION:DISPLAY', 'TRIGGER:-PT30M', 'REPEAT:2', 'DURATION:PT5M'), ['TRIGGER:PT12H']],
      ['two at one offset', [...custom('ACTION:DISPLAY', 'TRIGGER:-PT30M', 'X-ODD:1'), ...custom('ACTION:DISPLAY', 'TRIGGER:-PT30M', 'X-ODD:1')], ['TRIGGER:PT12H', 'TRIGGER:PT12H']],
      ['one the day after', custom('ACTION:DISPLAY', 'TRIGGER:PT12H'), ['TRIGGER:PT24H30M']],
      ['one with a parameter of its own', custom('ACTION:DISPLAY', 'TRIGGER;X-ODD=1:-PT30M'), ['TRIGGER;X-ODD=1:PT12H']],
      ['one with part of a minute', custom('ACTION:DISPLAY', 'TRIGGER:-PT90S'), ['TRIGGER:PT12H28M30S']],
      ['one that reaches a whole day', custom('ACTION:DISPLAY', 'TRIGGER:PT11H30M'), ['TRIGGER:P1D']],
      ['one from the end', custom('ACTION:DISPLAY', 'TRIGGER;RELATED=END:-PT30M'), ['TRIGGER;RELATED=END:-PT30M']],
      ['one from the end, in quotes', custom('ACTION:DISPLAY', 'TRIGGER;RELATED="END":-PT30M'), ['TRIGGER;RELATED="END":-PT30M']],
      ['one at a moment of its own', custom('ACTION:DISPLAY', 'TRIGGER;VALUE=DATE-TIME:20270207T220000Z'), ['TRIGGER;VALUE=DATE-TIME:20270207T220000Z']],
    ];
    for (const [name, lines, expected] of cases) {
      const { block } = await update(edited('DURATION:P1D', 'DTSTART:20270208T123000', ...lines), { end: '2027-02-10' });
      assert.deepEqual(block.filter(l => l.startsWith('TRIGGER')), expected, name);
      assert.ok(block.includes('DURATION:P2D'), name);
    }
  });

  it('new dates are kept where the server\'s expansion does not say the reminders are the calendar\'s defaults', async () => {
    const FLAG = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE';
    const own = alarm('-PT1H').map(l => l.replace('alarm-1', 'alarm-2'));
    const block = edited('DURATION:P1D', CLOCK, FLAG, ...alarm('-PT2H').flatMap((l, i) => (i ? [l] : [l, 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE'])), ...own);
    const shows = (blocks: string[][]) => blocks.map(b => without(b, 'X-JMAP-USEDEFAULTALERTS'));
    const { blocks } = await change(stored(block), DAYS, { occurrence: EIGHTH, start: '2027-02-10' }, { shows });
    assert.deepEqual(triggers(blocks[1]), ['-PT2H', 'PT12H30M']);
  });

  it('new dates are kept where its mark for the default reminders is stored twice, the first of them the one that counts', async () => {
    const shows = (blocks: string[][]) => blocks.map(b => without(b, 'X-JMAP-USEDEFAULTALERTS'));
    for (const values of [['TRUE', 'FALSE'], ['FALSE', 'TRUE']]) {
      const block = edited('DURATION:P1D', CLOCK, ...values.map(value => `X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:${value}`));
      const { result, blocks } = await change(stored(block), DAYS, { occurrence: EIGHTH, start: '2027-02-10' }, { shows });
      assert.equal(result.unconfirmed, undefined);
      assert.equal(property(blocks[1], 'DTSTART'), 'DTSTART;VALUE=DATE:20270210', values.join());
    }
  });

  it('new dates that gave an error and were not stored read as unchanged, whether or not the expansion says so of the defaults', async () => {
    const shows = (blocks: string[][]) => blocks.map(b => without(b, 'X-JMAP-USEDEFAULTALERTS'));
    for (const value of ['TRUE', 'FALSE']) {
      const { client } = makeServer(stored(edited('DURATION:P1D', CLOCK, `X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:${value}`)), DAYS, { shows, statuses: [500] });
      const { unconfirmed } = await client.updateCalendarEvent(UID, { occurrence: EIGHTH, start: '2027-02-10' }).catch((err: Error) => ({ unconfirmed: { failure: err.message } }));
      assert.match(unconfirmed?.failure ?? '', /The series read as unchanged just afterwards, but the write may still land/, value);
    }
  });

  it('is planned with its date, and is no obstacle to a change of another occurrence', async () => {
    const moved = edited('DURATION:P1D', 'DTSTART:20270210T133000');
    const { client } = makeServer(stored(moved), DAYS);
    assert.deepEqual((await client.planCalendarUpdate(UID, { occurrence: EIGHTH, title: 'Count' })).occurrence, { on: EIGHTH, title: 'Stocktake', now: '2027-02-10' });
    // On the day that one is on, at midnight, where the server shows both; at the same moment they share a start.
    const other = await change(stored(moved), DAYS, { occurrence: '2027-02-15', start: '2027-02-10' });
    assert.deepEqual([other.result.unconfirmed, other.result.sharesStart], [undefined, undefined]);
    const both = await change(stored(edited('DURATION:PT2H', 'DTSTART:20270210T000000')), DAYS, { occurrence: '2027-02-15', start: '2027-02-10' });
    assert.deepEqual([both.result.unconfirmed, both.result.sharesStart], [undefined, true]);
  });
});

describe('one occurrence at a time daylight saving skips', () => {
  // Sundays at 02:30. Sydney goes from 02:00 to 03:00 on 3 October 2027, so that one falls at 03:30.
  const NIGHTLY = vevent(`DTSTART;TZID=${SYDNEY}:20270926T023000`, 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Backup', 'TRANSP:OPAQUE', 'SEQUENCE:3');
  const SUNDAYS = ['20270926', '20271003', '20271010', '20271017'].map(d => `${d}T023000`);
  const FALLS = '2027-10-03T03:30:00';
  const NAMED = [`RECURRENCE-ID;TZID=${SYDNEY}:20271003T023000`, `DTSTART;TZID=${SYDNEY}:20271003T023000`, 'DURATION:PT1H'];
  const times = (block: string[]) => block.filter(l => /^(DTSTART|DTEND|DURATION|RECURRENCE-ID)/.test(l));
  const said = (result: Parameters<typeof updateCalendarEventContent>[0]) => updateCalendarEventContent(result, '')[0].text;

  it('is found by the time the listing shows, and stored by the series\' own clock', async () => {
    const { blocks, result } = await change(record([NIGHTLY]), SUNDAYS, { occurrence: FALLS, title: 'Backup, full' });
    assert.equal(result.unconfirmed, undefined);
    assert.deepEqual(times(blocks[1]), NAMED);
    const { event } = await accepted(makeServer(record([NIGHTLY]), SUNDAYS).client.getCalendarEventById(UID, FALLS));
    assert.deepEqual([event.start, event.end], [FALLS, '2027-10-03T04:30:00']);
    // Its own instant finds it too; the clock the zone skips names nothing.
    await change(record([NIGHTLY]), SUNDAYS, { occurrence: '2027-10-02T16:30:00Z', title: 'x' });
    await refuses(record([NIGHTLY]), SUNDAYS, { occurrence: '2027-10-03T02:30:00', title: 'x' }, /that clock does not exist in the configured time zone/);
    // The plan names it as the listing does.
    assert.deepEqual((await makeServer(record([NIGHTLY]), SUNDAYS).client.planCalendarUpdate(UID, { occurrence: FALLS, title: 'x' })).occurrence, { on: FALLS, title: 'Backup' });
  });

  it('is found again once it is edited, and passing back what is shown changes nothing', async () => {
    const edited = vevent(...NAMED, 'SUMMARY:Backup, full', 'TRANSP:OPAQUE', 'SEQUENCE:3');
    const { blocks } = await change(record([NIGHTLY, edited]), SUNDAYS, { occurrence: FALLS, location: 'Rack 2' });
    assert.equal(blocks.length, 2);
    assert.deepEqual(times(blocks[1]), NAMED);
    for (const start of [FALLS, '2027-10-03T02:30:00']) {
      const { client, dav } = makeServer(record([NIGHTLY]), SUNDAYS);
      assert.deepEqual((await accepted(client.updateCalendarEvent(UID, { occurrence: FALLS, start }))).unchanged, { of: 'occurrence' }, start);
      assert.equal(putCount(dav), 0);
    }
    const longer = await change(record([NIGHTLY]), SUNDAYS, { occurrence: FALLS, start: FALLS, end: '2027-10-03T05:30:00' });
    assert.deepEqual(times(longer.blocks[1]), [...NAMED.slice(0, 2), 'DURATION:PT2H']);
  });

  it('one stored with an end not after when it falls takes the start a read shows as no change, and no other', async () => {
    const edited = vevent(...NAMED.slice(0, 2), `DTEND;TZID=${SYDNEY}:20271003T033000`, 'SUMMARY:Backup, full', 'TRANSP:OPAQUE', 'SEQUENCE:3');
    const { blocks } = await change(record([NIGHTLY, edited]), SUNDAYS, { occurrence: FALLS, start: FALLS, title: 'k' });
    assert.deepEqual(times(blocks[1]), [...NAMED.slice(0, 2), `DTEND;TZID=${SYDNEY}:20271003T033000`]);
    assert.ok(blocks[1].includes('SUMMARY:k'));
    await refuses(record([NIGHTLY, edited]), SUNDAYS, { occurrence: FALLS, start: '2027-10-03T09:00:00' }, /^The stored end "2027-10-03T03:30:00" cannot be kept: /);
  });

  it('is deleted by the series\' own clock, and the result says where it falls and what was written', async () => {
    const { client, dav } = makeServer(record([NIGHTLY]), SUNDAYS);
    const { occurrence } = await accepted(client.deleteCalendarEvent(UID, FALLS));
    assert.ok((putObject(dav).calendarObject.data as string).includes(`EXDATE;TZID=${SYDNEY}:20271003T023000`));
    assert.equal(occurrence?.failure, undefined);
    assert.deepEqual([occurrence?.excluded, occurrence?.writtenAs], [FALLS, '2027-10-03T02:30:00']);
    // Said of no other occurrence.
    assert.equal((await makeServer(record([NIGHTLY]), SUNDAYS).client.deleteCalendarEvent(UID, '2027-10-10T02:30:00')).occurrence?.writtenAs, undefined);
  });

  {
    for (const [zone, clock, starts, shown] of [
      ['Australia/Lord_Howe', '021500', ['20270926', '20271003'], '2027-10-02T15:45:00Z'],
      ['America/Santiago', '003000', ['20270829', '20270905'], '2027-09-05T04:30:00Z'],
      // Nuuk skips 23:00 to midnight on 27 March 2027.
      ['America/Nuuk', '233000', ['20270320', '20270327'], '2027-03-28T01:30:00Z'],
    ] as Array<[string, string, string[], string]>) {
      const series = vevent(`DTSTART;TZID=${zone}:${starts[0]}T${clock}`, 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Backup', 'SEQUENCE:3');
      it(`is found where the clocks of ${zone} skip it`, async () => {
        const { blocks } = await change(record([series], []), starts.map(d => `${d}T${clock}`), { occurrence: shown, title: 'x' });
        assert.deepEqual(times(blocks[1]).slice(0, 2), [`RECURRENCE-ID;TZID=${zone}:${starts[1]}T${clock}`, `DTSTART;TZID=${zone}:${starts[1]}T${clock}`]);
      });
    }
  }

  it('one that is really at another time of day is still not changed', async () => {
    const odd = [...SUNDAYS, '20271010T033000'];
    await refuses(record([NIGHTLY]), odd, { occurrence: '2027-10-10T03:30:00', title: 'x' }, /is not at the series' own start time of day/);
  });

  it('a delete is refused, with nothing written, where two occurrences fall at that time', async () => {
    const twice = vevent(`DTSTART;TZID=${SYDNEY}:20271001T023000`, 'DURATION:PT1H', 'RRULE:FREQ=DAILY;COUNT=12;BYHOUR=2,3', 'SUMMARY:Backup', 'SEQUENCE:3');
    const starts = ['01', '02', '03', '04'].flatMap(d => [`202710${d}T023000`, `202710${d}T033000`]);
    // The stub holds one occurrence at an instant, so the second at 03:30 is added here.
    const shows = (blocks: string[][]) => blocks.flatMap(b => (b.includes('DTSTART:20271002T163000Z') ? [b, b] : [b]));
    const { client, dav } = makeServer(record([twice]), starts, { shows });
    await assert.rejects(() => client.deleteCalendarEvent(UID, FALLS),
      { name: 'InvalidInputError', message: 'The calendar server\'s expansion of "Backup" around occurrence "2027-10-03T03:30:00" cannot be used: the answer holds one occurrence more than once. Nothing was deleted.' });
    assert.equal(putCount(dav), 0);
    await client.deleteCalendarEvent(UID, '2027-10-04T02:30:00');
    assert.equal(putCount(dav), 1);
  });

  it('a delete is not refused because two others fall at one time near it', async () => {
    const series = vevent(`DTSTART;TZID=${SYDNEY}:20271001T123000`, 'DURATION:PT30M', 'RRULE:FREQ=DAILY;COUNT=24;BYHOUR=2,3,12', 'SUMMARY:Backup', 'SEQUENCE:3');
    const starts = ['20271001T123000', ...['02', '03', '04'].flatMap(d => ['02', '03', '12'].map(h => `202710${d}T${h}3000`))];
    const shows = (blocks: string[][]) => blocks.flatMap(b => (b.includes('DTSTART:20271002T163000Z') ? [b, b] : [b]));
    const { client, dav } = makeServer(record([series]), starts, { shows });
    const { occurrence } = await accepted(client.deleteCalendarEvent(UID, '2027-10-03T12:30:00'));
    assert.equal(occurrence?.failure, undefined);
    assert.ok((putObject(dav).calendarObject.data as string).includes(`EXDATE;TZID=${SYDNEY}:20271003T123000`));
  });

  it('a new start there is stored as given, and shown where it falls', async () => {
    const { blocks, result } = await change(record([SERIES]), THURSDAYS, { occurrence: FOURTH, start: '2027-10-03T02:30:00' });
    assert.equal(result.unconfirmed, undefined);
    assert.deepEqual(times(blocks[1]), [`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20271003T023000`, 'DURATION:PT1H']);
    assert.match(said(result), /Start 2027-10-03T03:30:00 \(written in zone "Australia\/Sydney" as 2027-10-03T02:30:00\)\./);
    const { client } = makeServer(record([SERIES]), THURSDAYS);
    assert.deepEqual((await client.planCalendarUpdate(UID, { occurrence: FOURTH, start: '2027-10-03T02:30:00' })).skippedStart,
      { falls: FALLS, clock: '2027-10-03T02:30:00', zone: SYDNEY });
    assert.equal((await client.planCalendarUpdate(UID, { occurrence: FOURTH, start: FALLS })).skippedStart, undefined);
    assert.equal((await makeServer(record([NIGHTLY]), SUNDAYS).client.planCalendarUpdate(UID, { occurrence: FALLS, title: 'x' })).skippedStart, undefined, 'the call gives no start');
  });

  it('its end is judged by when it really falls', async () => {
    const start = '2027-10-03T02:30:00';
    const { blocks } = await change(record([SERIES]), THURSDAYS, { occurrence: FOURTH, start, end: '2027-10-03T04:30:00' });
    assert.ok(blocks[1].includes('DURATION:PT1H'));
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH, start, end: FALLS }, /^end must be later than start.*so it falls at 2027-10-03T03:30:00 there/);
  });

  it('a new start skipped in one zone and stored in another is refused, and the zone to give it in is named', async () => {
    const tokyo = vevent('DTSTART;TZID=Asia/Tokyo:20270107T090000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3');
    const occurrence = '2027-01-28T09:00:00+09:00';
    await refuses(record([tokyo], []), THURSDAYS, { occurrence, start: '2027-10-03T02:30:00' },
      /^An occurrence of a repeating event cannot start at "2027-10-03T02:30:00": daylight saving skips that time that day in time zone "Australia\/Sydney", and the start is stored in time zone "Asia\/Tokyo"\. Give the times passed on that zone's clock, with timeZone: "Asia\/Tokyo"\.$/);
    const asked = await change(record([tokyo], []), THURSDAYS, { occurrence, start: '2027-10-03T01:30:00', timeZone: 'Asia/Tokyo' });
    assert.ok(asked.blocks[1].includes('DTSTART;TZID=Asia/Tokyo:20271003T013000'));
  });
});
