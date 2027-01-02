// Changing a whole repeating event (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { updateCalendarEventContent } from './caldav-write-text.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import {
  accepted, at, BOUNDED, change, changeAll, changed, DEFINITION, definitionOf, EDITED, FOLLOWER,
  inserted, makeServer, OWN, record, refuses, refusesAll, renumbered, SERIES, SINGLE, sorted, swapped,
  SYDNEY, title, UID, vevent,
} from './testing/caldav-whole-series-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

describe('update_calendar_event series: a move', () => {
  it('a time move shifts every exclusion and every edited occurrence\'s name, and the start of one still at the series\' time', async () => {
    const list = swapped(SERIES, { EXDATE: at('EXDATE', '20270121T090000,20270304T090000') });
    const { blocks, data, result } = await changeAll(record([list, FOLLOWER, OWN]), { start: '2027-01-07T11:00:00' });
    assert.deepEqual(sorted(blocks), sorted([
      changed(list, { DTSTART: at('DTSTART', '20270107T110000'), EXDATE: at('EXDATE', '20270121T110000,20270304T110000') }),
      changed(FOLLOWER, { DTSTART: at('DTSTART', '20270128T110000'), RECURRENCE: at('RECURRENCE-ID', '20270128T110000') }),
      changed(OWN, { RECURRENCE: at('RECURRENCE-ID', '20270211T110000') }),
    ]));
    assert.equal(definitionOf(data), definitionOf(EDITED));
    assert.equal(result.start?.time, '2027-01-07T11:00:00');
  });

  it('every occurrence moves on the clock, across a daylight-saving change, whatever form its exclusion is in', async () => {
    // Sydney is UTC+11 in January and UTC+10 in July.
    const list = swapped(SERIES, { EXDATE: 'EXDATE:20270120T220000Z,20270630T230000Z' });
    const tokyo = swapped(FOLLOWER, { RECURRENCE: 'RECURRENCE-ID;TZID=Asia/Tokyo:20270708T080000', DTSTART: at('DTSTART', '20270708T090000') });
    const { blocks } = await changeAll(record([list, tokyo]), { start: '2027-01-07T11:00:00' });
    assert.ok(blocks[0].includes('EXDATE:20270121T000000Z,20270701T010000Z'), blocks[0].join('\n'));
    assert.ok(blocks[1].includes('RECURRENCE-ID;TZID=Asia/Tokyo:20270708T100000') && blocks[1].includes(at('DTSTART', '20270708T110000')), blocks[1].join('\n'));
  });

  it('an end stored as an end moves with its start, and a new length reaches the occurrences that had the old one', async () => {
    const series = swapped(SERIES, { DURATION: at('DTEND', '20270107T100000') });
    const follower = swapped(FOLLOWER, { DURATION: at('DTEND', '20270128T100000') });
    const ownStart = swapped(OWN, { DURATION: 'DURATION:PT1H' });
    const ownLength = swapped(FOLLOWER, { DURATION: at('DTEND', '20270218T093000'), RECURRENCE: at('RECURRENCE-ID', '20270218T090000'), DTSTART: at('DTSTART', '20270218T090000') });
    const { blocks, result } = await changeAll(record([series, follower, ownStart, ownLength]), { start: '2027-01-07T11:00:00', end: '2027-01-07T12:30:00' });
    const times = blocks.map(b => b.filter(l => /^(DTSTART|DTEND|DURATION)/.test(l)));
    assert.deepEqual(times, [
      [at('DTSTART', '20270107T110000'), 'DURATION:PT1H30M'],
      [at('DTSTART', '20270128T110000'), 'DURATION:PT1H30M'],
      [at('DTSTART', '20270211T093000'), 'DURATION:PT1H30M'],
      [at('DTSTART', '20270218T110000'), 'DURATION:PT30M'],
    ]);
    assert.equal(result.end?.time, '2027-01-07T12:30:00');
  });

  it('a new end alone changes the length and moves nothing', async () => {
    const { blocks } = await changeAll(EDITED, { end: '2027-01-07T10:30:00' });
    assert.deepEqual(sorted(blocks), sorted([
      changed(SERIES, { DURATION: 'DURATION:PT1H30M' }), changed(FOLLOWER, { DURATION: 'DURATION:PT1H30M' }), renumbered(OWN),
    ]));
  });

  it('a length is the same by how it is stored, whatever daylight saving makes of it on the day', async () => {
    // 4 April 2027 has 25 hours in Sydney.
    const series = swapped(SERIES, { DURATION: 'DURATION:P1D', RRULE: 'RRULE:FREQ=DAILY', EXDATE: undefined });
    const edited = vevent(at('RECURRENCE-ID', '20270403T090000'), at('DTSTART', '20270403T090000'), 'DURATION:P1D', 'SUMMARY:Handover', 'SEQUENCE:3');
    const { blocks } = await changeAll(record([series, edited]), { end: '2027-01-08T08:00:00' });
    assert.ok(blocks[1].includes('DURATION:PT23H'), blocks[1].join('\n'));
  });

  describe('is stored as a start and a length', () => {
    const lengths = (blocks: string[][]) => blocks.map(b => b.filter(l => /^(DTEND|DURATION)/.test(l)));
    const flight = (block: string[], day: string) => swapped(block, { DURATION: `DTEND;TZID=Asia/Tokyo:${day}T170000` });

    it('only where a time changes, and an unchanged length as it was spelled', async () => {
      const ended = swapped(SERIES, { DURATION: at('DTEND', '20270107T100000') });
      assert.deepEqual(lengths((await changeAll(record([ended]), { start: '2027-01-07T11:00:00' })).blocks), [['DURATION:PT1H']], 'a start alone keeps the length');
      assert.deepEqual(lengths((await changeAll(record([ended]), { title, start: '2027-01-07T09:00:00' })).blocks), [[at('DTEND', '20270107T100000')]]);
      const day = swapped(SERIES, { DURATION: 'DURATION:P1D' });
      assert.deepEqual(lengths((await changeAll(record([day]), { start: '2027-01-07T11:00:00' })).blocks), [['DURATION:P1D']]);
      assert.deepEqual(lengths((await changeAll(record([day]), { start: '2027-01-07T11:00:00', end: '2027-01-08T11:00:00' })).blocks), [['DURATION:P1D']]);
      const bare = swapped(SERIES, { DURATION: undefined });
      assert.deepEqual(lengths((await changeAll(record([bare]), { start: '2027-01-07T11:00:00' })).blocks), [[]], 'a block with neither gains none');
      // Unless its length changes, for an edited one that follows it too.
      const follower = swapped(FOLLOWER, { DURATION: undefined });
      assert.deepEqual(lengths((await changeAll(record([bare, follower]), { end: '2027-01-07T10:00:00' })).blocks), [['DURATION:PT1H'], ['DURATION:PT1H']]);
    });

    it('but not on an edited occurrence whose original start alone moves', async () => {
      for (const kept of [flight(OWN, '20270211'), swapped(OWN, { DURATION: at('DTEND', '20270211T113000') })]) {
        const { blocks } = await changeAll(record([SERIES, kept]), { start: '2027-01-07T11:00:00' });
        assert.deepEqual(lengths(blocks)[1], lengths([kept])[0]);
        assert.ok(blocks[1].includes(at('RECURRENCE-ID', '20270211T110000')));
      }
    });

    it('may run across a daylight-saving change, which is said', async () => {
      // 4 April 2027: Sydney has 02:00 to 03:00 twice.
      const night = record([swapped(SERIES, { DTSTART: at('DTSTART', '20270403T230000'), EXDATE: undefined })]);
      const said = (hours: string) => new RegExp(` Each occurrence lasts ${hours}: the first one runs across a daylight-saving change, so others can end at another clock time\\.`);
      const { blocks, result } = await changeAll(night, { end: '2027-04-04T03:00:00' });
      assert.deepEqual(lengths(blocks), [['DURATION:PT5H']]);
      assert.match(updateCalendarEventContent(result, '')[0].text, said('5 hours'));
      const twice = await changeAll(night, { end: '2027-04-04T02:30:00+10:00' });
      assert.deepEqual(lengths(twice.blocks), [['DURATION:PT4H30M']]);
      assert.equal(twice.result.end?.time, '2027-04-04T02:30:00+10:00');
      const crossing = record([swapped(SERIES, { DTSTART: at('DTSTART', '20270403T230000'), DURATION: 'DURATION:PT5H', EXDATE: undefined })]);
      assert.doesNotMatch(updateCalendarEventContent((await changeAll(crossing, { title })).result, '')[0].text, /Each occurrence lasts/, 'no time was given');
      await refusesAll(night, { end: '2027-04-03T23:00:00' }, /^end must be later than start/);
      await refusesAll(crossing, { end: '2027-04-05T01:00:00' }, /the end passed is on another date/);
    });

    it('is not worked out of a date beside a time', async () => {
      const mixed = (block: string[], day: string) => swapped(block, { DURATION: `DTEND;VALUE=DATE:${day}` });
      const series = (from: string, to: string) => new RegExp(`^This event starts on ${from} and ends on ${to}, so it has no length for a repeating event to keep\\. Pass both start and end, as ${from === 'a date' ? 'dates' : 'times'}\\. Nothing was changed\\.$`);
      const stored = record([mixed(SERIES, '20270108')]);
      const day = record([vevent('DTSTART;VALUE=DATE:20270117', at('DTEND', '20270118T100000'), 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3')]);
      await refusesAll(stored, { start: '2027-01-07T11:00:00' }, series('a time', 'a date'));
      await refusesAll(stored, { end: '2027-01-07T11:00:00' }, series('a time', 'a date'));
      await refusesAll(day, { start: '2027-01-18', moveSeriesTo: true }, series('a date', 'a time'));
      const both = await changeAll(stored, { start: '2027-01-07T11:00:00', end: '2027-01-07T12:00:00' });
      assert.deepEqual(lengths(both.blocks), [['DURATION:PT1H']]);
      assert.deepEqual(both.result.series?.length, { before: 'an unreadable length', after: '1 hour' });
      await changeAll(stored, { title });
      await refusesAll(record([SERIES, mixed(FOLLOWER, '20270129')]), { start: '2027-01-07T11:00:00' },
        /^An edited occurrence of this event starts on a time and ends on a date, so it has no length for a repeating event to keep\. Change that occurrence first, passing both start and end\. Nothing was changed\.$/);
      const once = record([swapped(SINGLE, { DTEND: 'DTEND;VALUE=DATE:20270108' })]);
      await refuses(once, { recurrenceRule: { frequency: 'weekly' } }, series('a time', 'a date'));
      await refuses(once, { recurrenceRule: { frequency: 'weekly' }, start: '2027-01-07T11:00:00' }, series('a time', 'a date'));
    });

    it('takes every stored end away', async () => {
      const twice = inserted(swapped(SERIES, { DURATION: at('DTEND', '20270107T100000') }), at('DTEND', '20270107T113000'));
      assert.deepEqual(lengths((await changeAll(record([twice]), { start: '2027-01-07T11:00:00' })).blocks), [['DURATION:PT1H']]);
    });

    it('is refused where one side of a block with two zones would change, and takes both sides', async () => {
      const zones = /^This event starts in time zone "Australia\/Sydney" and ends in "Asia\/Tokyo", and a repeating event keeps a length, which cannot carry the second zone\. Make this change in Fastmail\. Nothing was changed\.$/;
      const stored = record([flight(SERIES, '20270107')]);
      await refusesAll(stored, { start: '2027-01-07T11:00:00' }, zones);
      await refusesAll(stored, { end: '2027-01-07T19:00:00' }, zones);
      await changeAll(stored, { title });
      const both = { start: '2027-01-07T11:00:00', end: '2027-01-07T12:00:00' };
      for (const fields of [both, { ...both, timeZone: SYDNEY }]) assert.deepEqual(lengths((await changeAll(stored, fields)).blocks), [['DURATION:PT1H']]);
      // An edited occurrence that would move, or take the new length, has only its own block to say it in.
      const moves = record([SERIES, flight(FOLLOWER, '20270128')]);
      await refusesAll(moves, { start: '2027-01-07T11:00:00' }, /^An edited occurrence of this event starts in time zone "Australia\/Sydney" and ends in "Asia\/Tokyo"/);
    });
  });

  it('leaves an occurrence edited into the second pass of a repeated hour where it is', async () => {
    // New York has 1:00 to 2:00 twice on 7 November 2027.
    const ny = (name: string, clock: string) => `${name};TZID=America/New_York:${clock}`;
    const daily = vevent(ny('DTSTART', '20271105T013000'), 'DURATION:PT30M', 'RRULE:FREQ=DAILY', 'SEQUENCE:3');
    const edited = (start: string) => vevent(ny('RECURRENCE-ID', '20271107T013000'), start, 'DURATION:PT30M', 'SEQUENCE:3');
    const startsAt = async (start: string, fields: UpdateEventFields) =>
      (await changeAll(record([daily, edited(start)]), { timeZone: 'America/New_York', ...fields })).blocks[1].find(line => line.startsWith('DTSTART'));
    const later = { start: '2027-11-05T03:00:00' };
    const london = { start: '2027-11-05T01:30:00', end: '2027-11-05T02:00:00', timeZone: 'Europe/London' };
    assert.equal(await startsAt('DTSTART:20271107T063000Z', later), 'DTSTART:20271107T063000Z');
    assert.equal(await startsAt('DTSTART:20271107T063000Z', london), 'DTSTART:20271107T063000Z');
    // The first pass is the series' own moment, but not its digits.
    assert.equal(await startsAt('DTSTART:20271107T053000Z', later), 'DTSTART:20271107T053000Z');
    assert.equal(await startsAt('DTSTART:20271107T053000Z', london), 'DTSTART:20271107T053000Z');
  });

  it('two exclusion lines, one of them folded, both move', async () => {
    const list = 'EXDATE;TZID=Australia/Sydney:20270121T090000,20270304T090000,20270311T09\r\n 0000,20270318T090000';
    const series = swapped(SERIES, { EXDATE: list });
    const { blocks } = await changeAll(record([inserted(series, at('EXDATE', '20270401T090000'))]), { start: '2027-01-07T11:00:00' });
    assert.deepEqual(blocks[0].filter(l => l.startsWith('EXDATE')), [
      at('EXDATE', '20270121T110000,20270304T110000,20270311T110000,20270318T110000'), at('EXDATE', '20270401T110000'),
    ]);
  });

  it('a date move takes moveSeriesTo, and shifts exclusions and names by the days', async () => {
    const follower = swapped(OWN, { SUMMARY: 'SUMMARY:Planning' });
    const { blocks } = await changeAll(record([SERIES, follower]), { start: '2027-01-08T09:00:00', moveSeriesTo: 'true' });
    assert.deepEqual(sorted(blocks), sorted([
      changed(SERIES, { DTSTART: at('DTSTART', '20270108T090000'), EXDATE: at('EXDATE', '20270122T090000') }),
      // It keeps its own date and time.
      changed(follower, { RECURRENCE: at('RECURRENCE-ID', '20270212T090000') }),
    ]));
  });

  it('an all-day series moves by date, with its exclusions, edited occurrences and ends', async () => {
    const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
    const series = vevent(day('DTSTART', '20270117'), day('DTEND', '20270118'), 'RRULE:FREQ=WEEKLY;INTERVAL=2;COUNT=9', day('EXDATE', '20270131'), 'SUMMARY:Camp', 'SEQUENCE:3');
    const edited = vevent(day('RECURRENCE-ID', '20270214'), day('DTSTART', '20270214'), day('DTEND', '20270215'), 'SUMMARY:Big camp', 'SEQUENCE:3');
    const { blocks } = await changeAll(record([series, edited], []), { start: '2027-01-18', end: '2027-01-20', moveSeriesTo: true });
    assert.deepEqual(sorted(blocks), sorted([
      changed(series, { DTSTART: day('DTSTART', '20270118'), DTEND: 'DURATION:P2D', EXDATE: day('EXDATE', '20270201') }),
      changed(edited, { RECURRENCE: day('RECURRENCE-ID', '20270215'), DTSTART: day('DTSTART', '20270215'), DTEND: 'DURATION:P2D' }),
    ]));
  });

  it('an all-day series that stores a length keeps storing one', async () => {
    const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
    const series = vevent(day('DTSTART', '20270117'), 'DURATION:P1D', 'RRULE:FREQ=DAILY', 'SEQUENCE:3');
    const edited = vevent(day('RECURRENCE-ID', '20270120'), day('DTSTART', '20270120'), 'DURATION:P1D', 'SEQUENCE:3');
    const { blocks } = await changeAll(record([series, edited], []), { start: '2027-01-17', end: '2027-01-19' });
    assert.ok(blocks.every(b => b.includes('DURATION:P2D')), blocks.flat().join('\n'));
  });

  it('a UTC series stays in UTC, and a floating one floating', async () => {
    const utc = vevent('DTSTART:20270106T220000Z', 'DTEND:20270106T230000Z', 'RRULE:FREQ=WEEKLY', 'EXDATE:20270113T220000Z', 'SEQUENCE:3');
    const moved = await changeAll(record([utc], []), { start: '2027-01-07T10:00:00', end: '2027-01-07T10:30:00' });
    assert.deepEqual(sorted(moved.blocks), sorted([changed(utc, { DTSTART: 'DTSTART:20270106T230000Z', DTEND: 'DURATION:PT30M', EXDATE: 'EXDATE:20270113T230000Z' })]));
    const floating = vevent('DTSTART:20270107T090000', 'DTEND:20270107T100000', 'RRULE:FREQ=WEEKLY;UNTIL=20270204T090000', 'EXDATE:20270121T090000', 'SEQUENCE:3');
    const edited = vevent('RECURRENCE-ID:20270128T090000', 'DTSTART:20270128T090000', 'DTEND:20270128T100000', 'SEQUENCE:3');
    const float = await changeAll(record([floating, edited], []), { start: '2027-01-07T11:00:00', end: '2027-01-07T13:00:00' });
    assert.deepEqual(sorted(float.blocks), sorted([
      changed(floating, { DTSTART: 'DTSTART:20270107T110000', DTEND: 'DURATION:PT2H', EXDATE: 'EXDATE:20270121T110000', RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270204T235959Z' }),
      changed(edited, { RECURRENCE: 'RECURRENCE-ID:20270128T110000', DTSTART: 'DTSTART:20270128T110000', DTEND: 'DURATION:PT2H' }),
    ]));
  });

  describe('a floating series', () => {
    const floating = (rule: string, ...lines: string[]) => vevent('DTSTART:20270107T090000', 'DURATION:PT1H', `RRULE:${rule}`, ...lines, 'SUMMARY:Planning', 'SEQUENCE:3');
    const own = { start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00' };

    it('keeps an end that is a whole day\'s, and its own values are no change, with timeZone "floating" or without', async () => {
      for (const until of ['20270204T235959Z', '20270204T235959']) {
        const stored = floating(`FREQ=WEEKLY;UNTIL=${until}`);
        const { blocks, result } = await changeAll(record([stored], []), { start: '2027-01-07T11:00:00' });
        assert.ok(blocks[0].includes(`RRULE:FREQ=WEEKLY;UNTIL=${until}`), blocks[0].join('\n'));
        assert.equal(result.series?.ruleEnd, undefined);
        const { client, puts } = makeServer(record([stored], []));
        const { event } = await accepted(client.getCalendarEventById(UID));
        assert.deepEqual(event.recurrenceRule, { frequency: 'weekly', until: '2027-02-04T23:59:59' });
        for (const timeZone of [undefined, 'floating']) {
          const fields: UpdateEventFields = { series: true, ...own, timeZone, recurrenceRule: event.recurrenceRule };
          assert.deepEqual((await accepted(client.updateCalendarEvent(UID, fields))).unchanged, { of: 'series' });
        }
        assert.equal(puts.length, 0);
      }
    });

    it('moves to another date by the clock, its rule following and its end on its day', async () => {
      const stored = floating('FREQ=WEEKLY;BYDAY=TU,TH;UNTIL=20270204T090000Z', 'EXDATE:20270112T090000');
      const { blocks, result, data } = await changeAll(record([stored], []), { start: '2027-01-08T09:00:00', moveSeriesTo: true });
      assert.deepEqual(sorted(blocks), sorted([changed(stored, { DTSTART: 'DTSTART:20270108T090000', EXDATE: 'EXDATE:20270113T090000', RRULE: 'RRULE:FREQ=WEEKLY;BYDAY=MO,WE,FR;UNTIL=20270204T235959Z' })]));
      assert.ok(!data.includes('VTIMEZONE'));
      assert.deepEqual(result.series?.ruleEnd, { before: '2027-02-04T09:00:00', after: '2027-02-04T23:59:59' });
      assert.equal(result.start?.kind, 'floating');
    });

    it('refuses a time with Z or an offset, and an until with one', async () => {
      const stored = record([floating('FREQ=WEEKLY')], []);
      const none = /its times have no time zone, and the (start|end) passed carries Z or an offset, which would give it one\. Pass start and end with no Z or offset; to give the series a time zone, pass both and timeZone\. Nothing was changed\.$/;
      await refusesAll(stored, { start: '2027-01-06T23:00:00Z' }, none);
      await refusesAll(stored, { end: '2027-01-07T11:00:00+11:00' }, none);
      await refusesAll(stored, { recurrenceRule: { frequency: 'weekly', until: '2027-02-04T09:00:00Z' } }, /^recurrenceRule\.until must be a real date, or a date and time with no Z or offset/);
    });
  });

  it('an exclusion in UTC with the digits of the series\' own clock moves as the moment it is', async () => {
    const { blocks } = await changeAll(record([swapped(SERIES, { EXDATE: 'EXDATE:20270121T090000Z' })]), { start: '2027-01-07T10:00:00' });
    assert.ok(blocks[0].some(line => /^EXDATE.*:20270121T(100000Z|210000)$/.test(line)), blocks[0].join('\n'));
  });

  it('a zone change keeps an exclusion and an edited occurrence on a day the old zone skipped on their own date', async () => {
    // Samoa had no 30 December 2011.
    const apia = (name: string, value: string) => `${name};TZID=Pacific/Apia:${value}`;
    const tokyo = (name: string, value: string) => `${name};TZID=Asia/Tokyo:${value}`;
    const both = { start: '2011-12-23T09:00:00', end: '2011-12-23T10:00:00', timeZone: 'Asia/Tokyo' };
    for (const [rule, clock] of [['WEEKLY', 'T090000'], ['DAILY', 'T090000'], ['DAILY', 'T003000']]) {
      const series = (...lines: string[]) => vevent(apia('DTSTART', `20111223${clock}`), 'DURATION:PT1H', `RRULE:FREQ=${rule}`, ...lines, 'SUMMARY:Planning', 'SEQUENCE:3');
      const excluded = await changeAll(record([series(apia('EXDATE', `20111230${clock}`))], []), both);
      assert.ok(excluded.blocks[0].includes(tokyo('EXDATE', '20111230T090000')), `${rule} ${clock} ${excluded.blocks[0].join()}`);
      const edited = vevent(apia('RECURRENCE-ID', `20111230${clock}`), apia('DTSTART', '20120105T140000'), 'DURATION:PT1H', 'SUMMARY:Own', 'SEQUENCE:3');
      const kept = await changeAll(record([series(), edited], []), both);
      assert.ok(kept.blocks[1].includes(tokyo('RECURRENCE-ID', '20111230T090000')), `${rule} ${clock} ${kept.blocks[1].join()}`);
    }
  });

  describe('a series moved, with an edited occurrence of a day its zone skipped', () => {
    // Samoa had no 30 December 2011. Each record, and what the move leaves, is as the web app stores it.
    const apia = (name: string, clock: string) => `${name};TZID=Pacific/Apia:${clock}`;
    async function timesAfter(seriesClock: string, [start, name]: [string, string], to: UpdateEventFields) {
      const alarm = (text: string) => ['BEGIN:VALARM', 'ACTION:DISPLAY', 'TRIGGER:-PT1H', 'UID:alarm-apia', `DESCRIPTION:${text}`, 'END:VALARM'];
      const block = (title: string, startsAt: string, ...lines: string[]) => vevent(apia('DTSTART', startsAt), 'DURATION:PT1H', ...lines,
        'DESCRIPTION:', 'TRANSP:OPAQUE', 'STATUS:CONFIRMED', 'SEQUENCE:3', `SUMMARY:${title}`, ...alarm(title));
      const stored = [block('Planning', `20111223T${seriesClock}`, 'RRULE:FREQ=WEEKLY'), block('Planning edited', start, apia('RECURRENCE-ID', name))];
      const { blocks } = await changeAll(record(stored, []), { ...to, timeZone: 'Pacific/Apia' });
      return blocks.map(lines => lines.filter(line => /^(DTSTART|RECURRENCE-ID)[;:]/.test(line)).sort());
    }

    it('takes one still at its own start along', async () => {
      assert.deepEqual(await timesAfter('090000', ['20111230T090000', '20111230T090000'], { start: '2011-12-23T10:00:00', end: '2011-12-23T11:00:00' }),
        [[apia('DTSTART', '20111223T100000')], [apia('DTSTART', '20111230T100000'), apia('RECURRENCE-ID', '20111230T100000')]]);
    });

    it('leaves one moved to the next day, at the same moment, where it was put', async () => {
      assert.deepEqual(await timesAfter('100000', ['20111231T100000', '20111230T100000'], { start: '2011-12-23T11:00:00', end: '2011-12-23T12:00:00' }),
        [[apia('DTSTART', '20111223T110000')], [apia('DTSTART', '20111231T100000'), apia('RECURRENCE-ID', '20111230T110000')]]);
    });

    const dayEarlier = { start: '2011-12-22T11:00:00', end: '2011-12-22T12:00:00', moveSeriesTo: true };

    it('takes one still at its own start to the day before with it', async () => {
      assert.deepEqual(await timesAfter('110000', ['20111230T110000', '20111230T110000'], dayEarlier),
        [[apia('DTSTART', '20111222T110000')], [apia('DTSTART', '20111229T110000'), apia('RECURRENCE-ID', '20111229T110000')]]);
    });

    it('leaves one at a time of its own where it was put, when the series goes to the day before', async () => {
      assert.deepEqual(await timesAfter('110000', ['20111231T100000', '20111230T110000'], dayEarlier),
        [[apia('DTSTART', '20111222T110000')], [apia('DTSTART', '20111231T100000'), apia('RECURRENCE-ID', '20111229T110000')]]);
    });
  });

  it('timeZone naming the series\' own zone only says how to read the times, and the stored spelling stays', async () => {
    const auckland = (block: string[]) => block.map(l => l.replace(SYDNEY, 'NZ'));
    const { blocks } = await changeAll(record([auckland(SERIES)], []), { start: '2027-01-07T10:00:00', end: '2027-01-07T11:00:00', timeZone: 'Pacific/Auckland' });
    assert.ok(blocks[0].includes('DTSTART;TZID=NZ:20270107T100000') && blocks[0].includes('EXDATE;TZID=NZ:20270121T100000'), blocks[0].join('\n'));
  });

  const until = (value: string) => swapped(SERIES, { RRULE: `RRULE:FREQ=WEEKLY;UNTIL=${value}` });
  const ruleAfter = async (series: string[], fields: UpdateEventFields) =>
    (await changeAll(record([series]), fields)).blocks[0].find(l => l.startsWith('RRULE'));
  it('a time move keeps a rule end that is the end of its day, and makes any other one that', async () => {
    const start = '2027-01-07T11:00:00';
    assert.equal(await ruleAfter(until('20270205T125959Z'), { start }), 'RRULE:FREQ=WEEKLY;UNTIL=20270205T125959Z');
    // Left by a split at 9:00 on 31 January, in Sydney.
    assert.equal(await ruleAfter(until('20270130T220000Z'), { start }), 'RRULE:FREQ=WEEKLY;UNTIL=20270131T125959Z');
    assert.equal(await ruleAfter(until('99991231T235959Z'), { start }), 'RRULE:FREQ=WEEKLY;UNTIL=99991231T235959Z', 'no later second can be written');
    assert.equal(await ruleAfter(until('20270130T220000Z'), { title }), 'RRULE:FREQ=WEEKLY;UNTIL=20270130T220000Z');
    assert.equal(await ruleAfter(until('20270130T220000Z'), { end: '2027-01-07T11:00:00' }), 'RRULE:FREQ=WEEKLY;UNTIL=20270130T220000Z');
    const odd = swapped(SERIES, { RRULE: 'RRULE:UNTIL=20270130T220000Z;FREQ=WEEKLY;WKST=SU' });
    assert.equal(await ruleAfter(odd, { start }), 'RRULE:UNTIL=20270131T125959Z;FREQ=WEEKLY;WKST=SU');
    const spaced = swapped(SERIES, { RRULE: 'RRULE: UNTIL=20270130T220000Z;FREQ=WEEKLY' });
    assert.equal(await ruleAfter(spaced, { start }), 'RRULE: UNTIL=20270131T125959Z;FREQ=WEEKLY');
    // A bare date on a timed series, and a last day whose end falls in the year 10000 in UTC.
    assert.equal(await ruleAfter(until('20270130'), { start }), 'RRULE:FREQ=WEEKLY;UNTIL=20270130T125959Z');
    const newYork = until('99991231T100000Z').map(l => l.replace(SYDNEY, 'America/New_York'));
    assert.equal(await ruleAfter(newYork, { start: '2027-01-08T01:30:00+00:00', moveSeriesTo: undefined }), 'RRULE:FREQ=WEEKLY;UNTIL=99991231T100000Z');
  });

  it('a rule keeps its count on a move of the time or the date, and its end is judged on the series\' clock', async () => {
    const ruleOf = (blocks: string[][]) => blocks[0].find(l => l.startsWith('RRULE'));
    const counted = 'RRULE:FREQ=WEEKLY;COUNT=9';
    for (const fields of [{ start: '2027-01-07T11:00:00' }, { start: '2027-01-09T11:00:00', moveSeriesTo: true }]) {
      assert.equal(ruleOf((await changeAll(record([swapped(SERIES, { RRULE: counted })]), fields)).blocks), counted);
    }
    // The end is judged on the series' clock: 12:59:59 UTC is the last second of a day in Sydney, and 23:59:59 UTC is not.
    const ends = async (until: string) => ruleOf((await changeAll(record([swapped(SERIES, { RRULE: `RRULE:FREQ=WEEKLY;UNTIL=${until}` })]), { start: '2027-01-07T08:00:00' })).blocks);
    assert.equal(await ends('20270228T125959Z'), 'RRULE:FREQ=WEEKLY;UNTIL=20270228T125959Z');
    assert.equal(await ends('20270228T235959Z'), 'RRULE:FREQ=WEEKLY;UNTIL=20270301T125959Z');
  });

  it('a definition that runs out is made again to reach every block, and one nothing uses goes', async () => {
    const counted = swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;COUNT=4' });
    const unused = DEFINITION.map(l => l.replace(SYDNEY, 'Asia/Tokyo'));
    const { data } = await changeAll(record([counted, OWN], [...unused, ...BOUNDED]), { start: '2027-01-07T11:00:00' });
    assert.deepEqual(definitionOf(data).match(/^TZ(ID|UNTIL):.*$/gm), [`TZID:${SYDNEY}`, 'TZUNTIL:20270211T003000Z'].map(l => l));
    assert.equal(definitionOf((await changeAll(record([counted], BOUNDED), { title })).data), definitionOf(record([counted], BOUNDED)));
    assert.equal(definitionOf((await change(record([inserted(SINGLE, 'LOCATION:Here')], BOUNDED), { title, notify: false })).data), definitionOf(record([counted], BOUNDED)));
    // Longer than a new rule may be, but already stored.
    const long = swapped(SERIES, { RRULE: 'RRULE:FREQ=YEARLY;COUNT=200' });
    assert.doesNotMatch(definitionOf((await changeAll(record([long], BOUNDED), { start: '2027-01-07T11:00:00' })).data), /^TZUNTIL/m, 'made again with no end');
  });
});

describe('update_calendar_event series: a new length and an occurrence of the other kind', () => {
  it('a timed series\' length never reaches an all-day occurrence, nor an all-day one\'s a timed occurrence', async () => {
    const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
    const edited = (...end: string[]) => vevent(at('RECURRENCE-ID', '20270114T090000'), day('DTSTART', '20270114'), ...end, 'SEQUENCE:3');
    const timed = swapped(SERIES, { DURATION: 'DURATION:P1D' });
    const ended = swapped(SERIES, { DURATION: at('DTEND', '20270108T090000') });
    const allDay = vevent(day('DTSTART', '20270117'), day('DTEND', '20270118'), 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
    const hours = (...end: string[]) => vevent(day('RECURRENCE-ID', '20270124'), at('DTSTART', '20270124T090000'), ...end, 'SEQUENCE:3');
    const dates = [edited('DURATION:P1D'), edited(), edited(day('DTEND', '20270115'))];
    const cases: Array<[string[], string[][], UpdateEventFields]> = [
      [timed, dates, { end: '2027-01-08T08:00:00' }],
      [timed, dates, { end: '2027-01-08T12:00:00' }],
      [timed, dates, { start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00' }],
      [ended, dates, { start: '2027-01-07T10:00:00' }],
      [allDay, [hours('DURATION:P1D'), hours('DURATION:PT24H'), hours(at('DTEND', '20270125T090000'))], { start: '2027-01-17', end: '2027-01-19' }],
    ];
    for (const [series, others, fields] of cases) {
      for (const other of others) {
        const { blocks } = await changeAll(record([series, other]), fields);
        const times = (b: string[]) => b.filter(l => /^(DTSTART|DTEND|DURATION)/.test(l));
        assert.deepEqual(times(blocks[1]), times(other), JSON.stringify(fields));
      }
    }
  });
});
