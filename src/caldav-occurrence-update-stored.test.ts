// Changing one occurrence of a repeating event (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { updateCalendarEventContent } from './caldav-write-text.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, property, valueOf, without } from './testing/caldav-expansion.js';
import {
  accepted, ALARM, change, DEFINITION, EVENT_URL, FOURTH, LOGIN, makeServer, putCount, putObject, record,
  refuses, SERIES, SHIFTED, SYDNEY, THURSDAYS, UID, vevent,
} from './testing/caldav-occurrence-update-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const sequenced = (block: string[], n: number) => block.map(line => (line.startsWith('SEQUENCE:') ? `SEQUENCE:${n}` : line));
/** `block` as a write that raises the number leaves it, whatever else it changes. */
const raised = (block: string[], n: number) => {
  const at = block.findIndex(l => l === 'BEGIN:VALARM' || l === 'END:VEVENT');
  return [...sequenced(block, n).slice(0, at), 'LAST-MODIFIED:now', ...block.slice(at)].map(l => (l.startsWith('DTSTAMP') ? 'DTSTAMP:now' : l));
};
/** The same series with no deleted occurrence, so that no one occurrence of it was ever changed. */
const UNTOUCHED = SERIES.filter(l => !l.startsWith('EXDATE'));

describe('update_calendar_event occurrence: what is stored', () => {
  it('a title change on an untouched occurrence adds a whole block for it, with the number and stamps the series has', async () => {
    const { blocks, dav, result, windows } = await change(record([SERIES]), THURSDAYS, { occurrence: FOURTH, title: 'Planning, long' });
    assert.deepEqual(blocks, [
      SERIES,
      ['BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20261225T000000Z',
        `RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, 'DURATION:PT1H',
        'SUMMARY:Planning\\, long', 'TRANSP:OPAQUE', 'SEQUENCE:3', ...ALARM, 'END:VEVENT'],
    ]);
    const { calendarObject, headers } = putObject(dav);
    assert.equal(calendarObject.etag, '"v0"');
    assert.equal(calendarObject.url, EVENT_URL);
    assert.equal(headers?.['Scheduling-Enabled'], 'F');
    // A definition that does not run out is the web app's own form, and stays.
    assert.ok((calendarObject.data as string).startsWith(record([SERIES]).split('BEGIN:VEVENT')[0]));
    assert.deepEqual(result, { eventId: UID, start: undefined, end: undefined, brokenCollections: undefined });
    assert.equal(updateCalendarEventContent(result, '').length, 1, 'a success carries no record');
    assert.equal(windows.length, 2, 'one read before the write and one after');
  });

  it('a time move of one occurrence changes that block\'s own start and end', async () => {
    // As create_calendar_event stores one: an end, and a definition with an end of its own.
    const series = vevent(`DTSTART;TZID=${SYDNEY}:20270107T090000`, `DTEND;TZID=${SYDNEY}:20270107T103000`, 'RRULE:FREQ=WEEKLY;COUNT=7', 'SUMMARY:Planning');
    const bounded = [...DEFINITION.slice(0, 2), 'TZUNTIL:20270218T000000Z', ...DEFINITION.slice(2)];
    const { blocks, dav, result, windows } = await change(record([series], bounded), THURSDAYS,
      { occurrence: '2027-01-27T22:00:00Z', start: '2027-05-03T11:00:00', end: '2027-05-03T12:00:00' });
    assert.deepEqual(blocks, [
      [...raised(series, 1).slice(0, -1), 'SEQUENCE:1', 'END:VEVENT'],
      ['BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:now',
        `RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270503T110000`, 'DURATION:PT1H',
        'SUMMARY:Planning', 'LAST-MODIFIED:now', 'SEQUENCE:1', 'END:VEVENT'],
    ]);
    const definitionEnd = /TZUNTIL:(\S+)/.exec(putObject(dav).calendarObject.data as string)?.[1];
    assert.equal(definitionEnd, '20270503T020000Z', 'the definition reaches the moved occurrence');
    assert.equal(result.start?.time, '2027-05-03T11:00:00');
    assert.equal(result.end?.time, '2027-05-03T12:00:00');
    assert.equal(windows.length, 4, 'both places are read before and after');
  });

  describe('a new start or end is stored as a start and a length', () => {
    const times = (block: string[]) => block.filter(l => /^(DTSTART|DTEND|DURATION)/.test(l));
    const at = (name: string, clock: string) => `${name};TZID=${SYDNEY}:${clock}`;
    const ended = vevent(at('DTSTART', '20270107T090000'), at('DTEND', '20270107T103000'), 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning');
    const daily = vevent('DTSTART;VALUE=DATE:20270117', 'DTEND;VALUE=DATE:20270119', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp');
    const days = ['20270117', '20270124', '20270131'];
    const run = async (series: string[], fields: UpdateEventFields) => times((await change(record([series]), THURSDAYS, { occurrence: FOURTH, ...fields })).blocks[1]);
    const lasting = (length?: string) => [...without(ended, 'DTEND', 'END:VEVENT'), ...(length ? [length] : []), 'END:VEVENT'];

    it('a start alone keeps the length, however it is stored', async () => {
      const start = '2027-01-28T11:00:00';
      assert.deepEqual(await run(ended, { start }), [at('DTSTART', '20270128T110000'), 'DURATION:PT1H30M']);
      for (const kept of ['DURATION:P1D', 'DURATION:PT5400S']) assert.deepEqual(await run(lasting(kept), { start }), [at('DTSTART', '20270128T110000'), kept]);
      assert.deepEqual(await run(lasting(), { start }), [at('DTSTART', '20270128T110000')], 'one with no length gains none');
      const { blocks } = await change(record([daily], []), days, { occurrence: '2027-01-24', start: '2027-01-25' });
      assert.deepEqual(times(blocks[1]), ['DTSTART;VALUE=DATE:20270125', 'DURATION:P2D']);
    });

    it('an end alone sets the length from the start it has', async () => {
      assert.deepEqual(await run(ended, { end: '2027-01-28T09:45:00' }), [at('DTSTART', '20270128T090000'), 'DURATION:PT45M']);
      assert.deepEqual(await run(lasting(), { end: '2027-01-28T09:45:00' }), [at('DTSTART', '20270128T090000'), 'DURATION:PT45M']);
      assert.deepEqual(await run(lasting('DURATION:P1D'), { end: '2027-01-29T08:00:00' }), [at('DTSTART', '20270128T090000'), 'DURATION:PT23H']);
      await refuses(record([ended]), THURSDAYS, { occurrence: FOURTH, end: FOURTH }, /^end must be later than start/);
      const utc = vevent('DTSTART:20270107T220000Z', 'DTEND:20270107T230000Z', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Call');
      const inUtc = await change(record([utc], []), ['20270107T220000Z', '20270114T220000Z'], { occurrence: '2027-01-14T22:00:00Z', end: '2027-01-15T11:00:00' });
      assert.deepEqual(times(inUtc.blocks[1]), ['DTSTART:20270114T220000Z', 'DURATION:PT2H'], 'the start stays as it was');
    });

    it('a length across a daylight-saving change is the time that passes', async () => {
      assert.deepEqual(await run(ended, { start: '2027-04-03T23:00:00', end: '2027-04-04T03:00:00' }), [at('DTSTART', '20270403T230000'), 'DURATION:PT5H']);
      const { blocks, result } = await change(record([ended]), THURSDAYS, { occurrence: FOURTH, start: '2027-04-04T02:45:00', end: '2027-04-04T02:15:00+10:00' });
      assert.deepEqual(times(blocks[1]), [at('DTSTART', '20270404T024500'), 'DURATION:PT30M']);
      assert.equal(result.end?.time, '2027-04-04T02:15:00+10:00');
      assert.doesNotMatch(updateCalendarEventContent(result, '')[0].text, /others can end/, 'only one occurrence changed');
    });

    it('a change of no time leaves the form the series has', async () => {
      assert.deepEqual(await run(ended, { title: 'New', start: FOURTH }), [at('DTSTART', '20270128T090000'), at('DTEND', '20270128T103000')]);
    });

    it('a start alone in the other form is refused, whichever way the length is stored', async () => {
      const both = (from: string, to: string) => new RegExp(`^start ".*" is ${from} and the event is ${to}, so its length cannot be kept\\. Pass end as well\\. Nothing was changed\\.$`);
      for (const series of [ended, lasting('DURATION:P1D'), lasting('DURATION:PT1H')]) {
        await refuses(record([series]), THURSDAYS, { occurrence: FOURTH, start: '2027-01-28' }, both('a date', 'timed'));
      }
      for (const series of [daily, [...without(daily, 'DTEND', 'END:VEVENT'), 'DURATION:P2D', 'END:VEVENT']]) {
        await refuses(record([series], []), days, { occurrence: '2027-01-24', start: '2027-01-24T09:00:00' }, both('a time', 'all-day'));
      }
      assert.deepEqual(await run(ended, { start: '2027-01-28', end: '2027-01-30' }), ['DTSTART;VALUE=DATE:20270128', 'DURATION:P2D']);
    });

    it('an end in another zone refuses a change of one side, and takes both', async () => {
      const zones = /starts in time zone "Australia\/Sydney" and ends in "(Asia\/Tokyo|UTC)", and a repeating event keeps a length, which cannot carry the second zone\. Make this change in Fastmail\. Nothing was changed\.$/;
      for (const end of ['DTEND;TZID=Asia/Tokyo:20270107T170000', 'DTEND:20270107T080000Z']) {
        const flight = [...without(ended, 'DTEND', 'END:VEVENT'), end, 'END:VEVENT'];
        await refuses(record([flight]), THURSDAYS, { occurrence: FOURTH, start: '2027-01-28T10:00:00' }, zones);
        await refuses(record([flight]), THURSDAYS, { occurrence: FOURTH, end: '2027-01-28T19:00:00' }, zones);
        const both = { start: '2027-01-28T10:00:00', end: '2027-01-28T12:00:00' };
        assert.deepEqual(await run(flight, { ...both, timeZone: 'Asia/Seoul' }), ['DTSTART;TZID=Asia/Seoul:20270128T100000', 'DURATION:PT2H']);
        assert.deepEqual(await run(flight, both), [at('DTSTART', '20270128T100000'), 'DURATION:PT2H']);
      }
    });
  });

  it('a second change to an edited occurrence patches its block in place', async () => {
    // Moved three days on and renamed; stored before the series block, which stays where it is.
    const edited = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270131T140000`, 'DURATION:PT2H',
      'SUMMARY:Planning offsite', 'X-EXAMPLE-NOTE:kept', 'SEQUENCE:5');
    const { blocks } = await change(record([edited, SERIES]), THURSDAYS, { occurrence: FOURTH, location: 'Room 2', transparency: 'free' });
    assert.deepEqual(blocks, [
      ['BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:now',
        `RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270131T140000`, 'DURATION:PT2H',
        'SUMMARY:Planning offsite', 'X-EXAMPLE-NOTE:kept', 'SEQUENCE:6', 'TRANSP:TRANSPARENT', 'LOCATION:Room 2', 'LAST-MODIFIED:now', 'END:VEVENT'],
      raised(SERIES, 6),
    ]);
  });

  it('an all-day occurrence is named and dated by date', async () => {
    for (const [length, written] of [['DURATION:P2D', 'DURATION:P2D'], ['DTEND;VALUE=DATE:20270119', 'DTEND;VALUE=DATE:20270202']]) {
      const series = vevent('DTSTART;VALUE=DATE:20270117', length, 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp', 'TRANSP:TRANSPARENT', 'SEQUENCE:0');
      const { blocks } = await change(record([series], []), ['20270117', '20270124', '20270131'], { occurrence: '2027-01-31', description: 'Bring boots' });
      assert.deepEqual(blocks, [
        raised(series, 1),
        ['BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:now', 'RECURRENCE-ID;VALUE=DATE:20270131', 'DTSTART;VALUE=DATE:20270131', written,
          'SUMMARY:Camp', 'TRANSP:TRANSPARENT', 'SEQUENCE:1', 'DESCRIPTION:Bring boots', 'LAST-MODIFIED:now', 'END:VEVENT'],
      ]);
    }
  });

  it('the first occurrence, named by its row\'s start, and a later one once the first is edited', async () => {
    const first = await change(record([SERIES]), THURSDAYS, { occurrence: '2027-01-07T09:00:00', start: '2027-01-07T10:00:00' });
    assert.deepEqual(first.blocks[1].slice(3, 6), [`RECURRENCE-ID;TZID=${SYDNEY}:20270107T090000`, `DTSTART;TZID=${SYDNEY}:20270107T100000`, 'DURATION:PT1H']);
    assert.equal(property(first.blocks[0], 'DTSTART'), `DTSTART;TZID=${SYDNEY}:20270107T090000`);

    const later = await change(first.stored(), THURSDAYS, { occurrence: FOURTH, title: 'Later' });
    assert.deepEqual(later.blocks.map(b => property(b, 'SEQUENCE')), ['SEQUENCE:3', 'SEQUENCE:3', 'SEQUENCE:3']);
    assert.equal(property(later.blocks[2], 'SUMMARY'), 'SUMMARY:Later');
    const unnumbered = (block: string[]) => without(block, 'SEQUENCE');
    assert.deepEqual(unnumbered(later.blocks[1]), unnumbered(first.blocks[1]));
  });

  it('a UTC series, and an end in another zone, keep their own forms', async () => {
    const utc = vevent('DTSTART:20270107T220000Z', 'DTEND:20270107T230000Z', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Call');
    const inUtc = await change(record([utc], []), ['20270107T220000Z', '20270114T220000Z'], { occurrence: '2027-01-14T22:00:00Z', title: 'New' });
    assert.deepEqual(inUtc.blocks[1].slice(3, 6), ['RECURRENCE-ID:20270114T220000Z', 'DTSTART:20270114T220000Z', 'DTEND:20270114T230000Z']);

    const flight = vevent(`DTSTART;TZID=${SYDNEY}:20270107T090000`, 'DTEND;TZID=Asia/Tokyo:20270107T170000', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Flight');
    const flown = await change(record([flight]), THURSDAYS, { occurrence: FOURTH, title: 'New' });
    assert.equal(property(flown.blocks[1], 'DTEND'), 'DTEND;TZID=Asia/Tokyo:20270128T170000');
  });

  it('an end no clock in its zone names is written as a length', async () => {
    // 4 April 2027: Sydney's 02:00 to 03:00 happens twice, and two hours from 01:30 end in the second.
    const series = vevent(`DTSTART;TZID=${SYDNEY}:20270328T013000`, `DTEND;TZID=${SYDNEY}:20270328T033000`, 'RRULE:FREQ=WEEKLY', 'SUMMARY:Night');
    const { blocks } = await change(record([series]), ['20270328T013000', '20270404T013000'], { occurrence: '2027-04-04T01:30:00', title: 'New' });
    assert.equal(property(blocks[1], 'DTEND'), undefined);
    assert.equal(property(blocks[1], 'DURATION'), 'DURATION:PT2H');
  });

  it('the number and stamps change as the web app changes them', async () => {
    const edited = (n: number, ...lines: string[]) => vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, 'DURATION:PT1H', 'SUMMARY:Mine', `SEQUENCE:${n}`, ...lines);
    const other = [...edited(3)].map(l => l.replace('20270128', '20270211'));
    const reminders = { reminders: [{ amount: 1, unit: 'hours' }], replaceReminders: true };
    const start = { start: '2027-01-28T10:00:00' };
    const cases: Array<[string, string[][], UpdateEventFields, number]> = [
      // The first change to one occurrence raises it, whatever the change and the number.
      ['first, title', [UNTOUCHED], { title: 'New' }, 4], ['first, move', [UNTOUCHED], start, 4],
      ['first, reminder', [UNTOUCHED], reminders, 4], ['first, free', [UNTOUCHED], { transparency: 'free' }, 4],
      ['first, from none', [without(UNTOUCHED, 'SEQUENCE')], { title: 'New' }, 1],
      // After it, a change to an occurrence not edited before does not.
      ['after a delete, title', [SERIES], { title: 'New' }, 3], ['after an edit, title', [UNTOUCHED, other], { title: 'New' }, 3],
      ['after an edit, move', [UNTOUCHED, other], start, 3], ['after an edit, reminder', [UNTOUCHED, other], reminders, 3],
      // One already edited: any field but these two.
      ['edited, title', [UNTOUCHED, edited(3)], { title: 'New' }, 4], ['edited, location', [UNTOUCHED, edited(3)], { location: 'Room 2' }, 4],
      ['edited, description', [UNTOUCHED, edited(3)], { description: 'x' }, 4], ['edited, move', [UNTOUCHED, edited(3)], start, 4],
      ['edited, length', [UNTOUCHED, edited(3)], { end: '2027-01-28T11:00:00' }, 4],
      ['edited, reminder', [UNTOUCHED, edited(3)], reminders, 3], ['edited, free', [UNTOUCHED, edited(3)], { transparency: 'free' }, 3],
      ['edited, both', [UNTOUCHED, edited(3)], { ...reminders, transparency: 'free' }, 3], ['edited, mixed', [UNTOUCHED, edited(3)], { ...reminders, title: 'New' }, 4],
      // By value, not by what was passed.
      ['edited, its own title beside a reminder', [UNTOUCHED, edited(3)], { ...reminders, title: 'Mine', start: FOURTH, end: '2027-01-28T10:00:00' }, 3],
      ['levelled without a raise', [UNTOUCHED, edited(7)], reminders, 7], ['levelled and raised', [UNTOUCHED, edited(7)], { title: 'New' }, 8],
    ];
    for (const [name, blocks, fields, number] of cases) {
      const written = (await change(record(blocks), THURSDAYS, { occurrence: FOURTH, ...fields })).blocks;
      assert.deepEqual(new Set(written.map(b => property(b, 'SEQUENCE'))), new Set([`SEQUENCE:${number}`]), name);
      const highest = Math.max(...blocks.map(b => Number(property(b, 'SEQUENCE')?.split(':')[1] ?? 0)));
      const stamps = written.flatMap(b => b.filter(l => /^(DTSTAMP|LAST-MODIFIED):/.test(l)));
      assert.deepEqual([...new Set(stamps)].sort(), number > highest ? ['DTSTAMP:now', 'LAST-MODIFIED:now'] : ['DTSTAMP:20261225T000000Z'], name);
    }
  });

  it('the times an occurrence has, in whatever zone they are stored, are no change', async () => {
    const utc = vevent('DTSTART:20270107T220000Z', 'DTEND:20270107T230000Z', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Call');
    const flight = vevent(`DTSTART;TZID=${SYDNEY}:20270107T090000`, 'DTEND;TZID=Asia/Tokyo:20270107T170000', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Flight');
    const cases: Array<[string[], string[], UpdateEventFields & { occurrence: string }]> = [
      [utc, ['20270107T220000Z', '20270114T220000Z'], { occurrence: '2027-01-14T22:00:00Z', start: '2027-01-15T09:00:00', end: '2027-01-15T10:00:00' }],
      [utc, ['20270107T220000Z', '20270114T220000Z'], { occurrence: '2027-01-14T22:00:00Z', start: '2027-01-15T09:00:00' }],
      [flight, THURSDAYS, { occurrence: FOURTH, start: FOURTH, end: '2027-01-28T19:00:00' }],
    ];
    for (const [series, starts, fields] of cases) {
      const { client, dav } = makeServer(record([series]), starts);
      assert.deepEqual((await accepted(client.updateCalendarEvent(UID, fields))).unchanged, { of: 'occurrence' }, JSON.stringify(fields));
      assert.equal(putCount(dav), 0);
    }
    // Another zone named for one side only reads it, so the result says which zone stays.
    for (const [series, starts, zone, fields] of [
      [flight, THURSDAYS, SYDNEY, { occurrence: FOURTH }], [utc, ['20270107T220000Z', '20270114T220000Z'], 'UTC', { occurrence: '2027-01-14T22:00:00Z' }],
    ] as const) {
      const start = zone === 'UTC' ? '2027-01-15T07:00:00' : '2027-01-28T07:00:00';
      const single = series === flight ? without(flight, 'DTEND') : [...series];
      const { client } = makeServer(record([single]), [...starts]);
      const result = await accepted(client.updateCalendarEvent(UID, { ...fields, start, timeZone: 'Asia/Tokyo' }));
      assert.deepEqual(result.unchanged, { of: 'occurrence', keptZone: zone });
      assert.equal(updateCalendarEventContent(result, '')[0].text, `Nothing was written: this occurrence already has every value passed. It is still stored in time zone "${zone}"; to store it in another, pass both start and end with timeZone. Event ID: "${UID}"`);
    }
    // Naming a zone for both puts them in it.
    const moved = await change(record([flight]), THURSDAYS, { occurrence: FOURTH, start: '2027-01-28T07:00:00', end: '2027-01-28T17:00:00', timeZone: 'Asia/Tokyo' });
    assert.equal(property(moved.blocks[1], 'DTSTART'), 'DTSTART;TZID=Asia/Tokyo:20270128T070000');
  });

  it('a new block takes the series\' stamps, not another edited occurrence\'s, where the number stays', async () => {
    const dated = (block: string[], day: string) => block.flatMap(l => (l.startsWith('DTSTAMP') ? [`DTSTAMP:${day}T010000Z`, `LAST-MODIFIED:${day}T020000Z`] : [l]));
    const other = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270211T090000`, `DTSTART;TZID=${SYDNEY}:20270211T090000`, 'DURATION:PT1H', 'SEQUENCE:3');
    const { dav } = await change(record([dated(other, '20261203'), dated(SERIES, '20261201')]), THURSDAYS, { occurrence: FOURTH, title: 'New' });
    const stamps = eventBlocks(putObject(dav).calendarObject.data as string).map(b => b.filter(l => /^(DTSTAMP|LAST-MODIFIED):/.test(l)).map(valueOf));
    assert.deepEqual(stamps, [['20261203T010000Z', '20261203T020000Z'], ['20261201T010000Z', '20261201T020000Z'], ['20261201T010000Z', '20261201T020000Z']]);
  });

  it('a call in which nothing differs writes nothing and says so', async () => {
    const mine = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, `DTEND;TZID=${SYDNEY}:20270128T100000`, 'SUMMARY:Mine', 'LOCATION:Room 2', 'TRANSP:OPAQUE', 'SEQUENCE:3', ...ALARM);
    const same: Array<[string[][], UpdateEventFields]> = [
      [[SERIES], { title: ' Planning ' }], [[SERIES], { transparency: 'busy' }], [[SERIES], { clearFields: ['transparency', 'location', 'description'] }],
      [[SERIES], { reminders: [{ amount: 15, unit: 'minutes' }] }], [[SERIES], { start: FOURTH }], [[SERIES], { end: '2027-01-28T10:00:00' }],
      [[SERIES, mine], { title: 'Mine', location: 'Room 2', start: '2027-01-27T22:00:00Z', end: '2027-01-27T23:00:00Z' }],
      [[SERIES, mine], { start: FOURTH, end: '2027-01-28T10:00:00', timeZone: SYDNEY }], [[SERIES, mine], { clearFields: ['transparency'] }],
    ];
    for (const [blocks, fields] of same) {
      const { client, dav } = makeServer(record(blocks), THURSDAYS);
      const result = await accepted(client.updateCalendarEvent(UID, { occurrence: FOURTH, ...fields }));
      assert.equal(putCount(dav), 0, JSON.stringify(fields));
      assert.deepEqual(result, { eventId: UID, unchanged: { of: 'occurrence' }, brokenCollections: undefined });
      assert.equal(updateCalendarEventContent(result, ' NOTE')[0].text, `Nothing was written: this occurrence already has every value passed. Event ID: "${UID}" NOTE`);
      const plan = await accepted(client.planCalendarUpdate(UID, { occurrence: FOURTH, ...fields }));
      assert.deepEqual(plan.unchanged, { of: 'occurrence' });
      assert.ok(plan.occurrence);
    }
  });

  it('a text stored with a space or a line break at its end, passed back as a read gives it, writes nothing', async () => {
    for (const [field, name, text] of [
      ['title', 'SUMMARY', 'Planning '], ['title', 'SUMMARY', 'Planning\\n'],
      ['description', 'DESCRIPTION', 'Bring notes '], ['description', 'DESCRIPTION', 'Bring notes\\n'],
      ['location', 'LOCATION', 'Level 3 '], ['location', 'LOCATION', 'Level 3\\n'],
    ] as const) {
      const series = [...SERIES.filter(l => !l.startsWith(`${name}:`) || l === 'DESCRIPTION:Reminder').slice(0, -1), `${name}:${text}`, `ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE:mailto:ann@example.com', 'END:VEVENT'];
      const own = [...vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, 'DURATION:PT1H', 'SEQUENCE:3', `${name}:${text}`,
        `ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE:mailto:ann@example.com')];
      for (const blocks of [[series], [series, own]]) {
        const { client, dav } = makeServer(record(blocks), THURSDAYS);
        const shown = (await client.getCalendarEventById(UID, FOURTH)).event[field];
        assert.equal(shown, text.replace('\\n', '\n'));
        const result = await accepted(client.updateCalendarEvent(UID, { occurrence: FOURTH, [field]: shown }));
        assert.deepEqual([result, putCount(dav)], [{ eventId: UID, unchanged: { of: 'occurrence' }, brokenCollections: undefined }, 0], `${name}:${text}`);
      }
    }
  });

  it('a text passed back beside a real change stays as stored, its space included', async () => {
    const { blocks } = await change(record([[...SERIES.slice(0, 2), 'DESCRIPTION:Bring notes ', 'LOCATION:Level 3\\n', ...SERIES.slice(2)]]), THURSDAYS,
      { occurrence: FOURTH, description: 'Bring notes ', location: 'Level 3\n', title: 'New' });
    assert.deepEqual(['SUMMARY', 'DESCRIPTION', 'LOCATION'].map(name => property(blocks[1], name)), ['SUMMARY:New', 'DESCRIPTION:Bring notes ', 'LOCATION:Level 3\\n']);
  });

  describe('a line moved from the end of the description to the start of the location', () => {
    const moved = { occurrence: FOURTH, description: 'Agenda', location: 'Room 2\nLevel 3' };
    /** The series and that occurrence, already edited, so that only a change of its own text raises the number. */
    const stored = (...lines: string[]) => record([UNTOUCHED, vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`,
      'DURATION:PT1H', 'SUMMARY:Mine', 'SEQUENCE:3', ...SHIFTED)].map(block => [...block.slice(0, -1), ...lines, 'END:VEVENT']));

    it('is a change', async () => {
      const { client, dav } = makeServer(stored(), THURSDAYS);
      const { unchanged } = await accepted(client.updateCalendarEvent(UID, moved));
      assert.deepEqual([unchanged, putCount(dav)], [undefined, 1]);
      const [, block] = eventBlocks(putObject(dav).calendarObject.data as string);
      assert.deepEqual(['DESCRIPTION', 'LOCATION', 'SEQUENCE'].map(name => property(block, name)), ['DESCRIPTION:Agenda', 'LOCATION:Room 2\\nLevel 3', 'SEQUENCE:4']);
    });

    it('raises the number and is mailed beside a change of reminders', async () => {
      const { blocks, result, dav } = await change(stored(`ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE:mailto:ann@example.com'), THURSDAYS, { ...moved, reminders: [{ amount: 1, unit: 'hours' }], notify: true });
      assert.deepEqual([result.scheduling, putObject(dav).headers?.['Scheduling-Enabled'], ...blocks.map(b => property(b, 'SEQUENCE'))],
        [{ notify: true, source: 'caller', role: 'organised' }, undefined, 'SEQUENCE:4', 'SEQUENCE:4']);
    });
  });

  it('levels blocks that differ at the highest number on any of them', async () => {
    const other = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270204T090000`, `DTSTART;TZID=${SYDNEY}:20270204T090000`, 'DURATION:PT1H', 'SEQUENCE:9');
    const { blocks } = await change(record([SERIES, other]), THURSDAYS, { occurrence: FOURTH, title: 'New' });
    assert.deepEqual(blocks.map(b => property(b, 'SEQUENCE')), ['SEQUENCE:9', 'SEQUENCE:9', 'SEQUENCE:9']);
  });

  it('a number keeps the parameters on its line, and goes to the highest there is', async () => {
    const series = UNTOUCHED.map(l => (l === 'SEQUENCE:3' ? 'SEQUENCE;X-NOTE="a:b":2147483646' : l));
    const { blocks } = await change(record([series]), THURSDAYS, { occurrence: FOURTH, title: 'New' });
    assert.deepEqual(blocks.map(b => property(b, 'SEQUENCE')), ['SEQUENCE;X-NOTE="a:b":2147483647', 'SEQUENCE;X-NOTE="a:b":2147483647']);
  });

  it('time zone definitions are left alone while no time changes', async () => {
    const bounded = [...DEFINITION.slice(0, 2), 'TZUNTIL:20270218T000000Z', ...DEFINITION.slice(2)];
    const unused = DEFINITION.map(l => l.replace(SYDNEY, 'Asia/Tokyo'));
    const stored = record([SERIES], [...unused, ...bounded]);
    const { dav } = await change(stored, THURSDAYS, { occurrence: FOURTH, title: 'New' });
    assert.equal((putObject(dav).calendarObject.data as string).split('BEGIN:VEVENT')[0], stored.split('BEGIN:VEVENT')[0]);
  });

  it('an all-day end is the date the server gives, across a day the configured zone skipped', async () => {
    // Apia had no 30 December 2011.
    setDefaultTimezone('Pacific/Apia');
    try {
      const series = vevent('DTSTART;VALUE=DATE:20111227', 'DTEND;VALUE=DATE:20111228', 'RRULE:FREQ=DAILY', 'SUMMARY:Camp');
      const days = ['20111227', '20111228', '20111229', '20111230', '20111231'];
      const { blocks } = await change(record([series], []), days, { occurrence: '2011-12-29', title: 'New' });
      assert.equal(property(blocks[1], 'DTEND'), 'DTEND;VALUE=DATE:20111230');
      const longer = (bs: string[][], puts: number) => (puts === 0 ? bs : bs.map(b => b.map(l => l.replace('DTEND;VALUE=DATE:20111230', 'DTEND;VALUE=DATE:20111231'))));
      await assert.rejects(() => makeServer(record([series], []), days, { shows: longer }).client.updateCalendarEvent(UID, { occurrence: '2011-12-29', title: 'New' }),
        /does not show the change on it/);
    } finally { setDefaultTimezone(SYDNEY); }
  });

  const FLAG = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE';
  const DEFAULT_ALARM = ALARM.flatMap(l => (l === 'END:VALARM' ? ['X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE', l] : [l]));
  /** A series that follows its calendar's default reminders, one alarm marked as the default on it. */
  const FOLLOWING = [...SERIES.slice(0, SERIES.indexOf('BEGIN:VALARM')), FLAG, ...DEFAULT_ALARM, 'END:VEVENT'];
  const flagOf = (block: string[]) => property(block, 'X-JMAP-USEDEFAULTALERTS');
  const triggers = (block: string[]) => block.filter(l => l.startsWith('TRIGGER'));

  it('new reminders end the calendar\'s defaults on that occurrence alone, and say so', async () => {
    const edited = [...without(FOLLOWING, 'DTSTART', 'RRULE', 'EXDATE', 'END:VEVENT'),
      `RECURRENCE-ID;TZID=${SYDNEY}:20270211T090000`, `DTSTART;TZID=${SYDNEY}:20270211T090000`, 'END:VEVENT'];
    const reminders = [{ amount: 1, unit: 'hours' as const }];
    const fields = { occurrence: FOURTH, reminders, replaceReminders: true };
    const { blocks, result, dav } = await change(record([FOLLOWING, edited]), THURSDAYS, fields);
    assert.equal(putObject(dav).headers?.['X-Cyrus-rewrite-usedefaultalerts'], 'F');
    assert.deepEqual(blocks.map(flagOf), [FLAG, FLAG, undefined]);
    assert.deepEqual(blocks.map(triggers), [['TRIGGER;RELATED=START:-PT15M'], ['TRIGGER;RELATED=START:-PT15M'], ['TRIGGER;RELATED=START:-PT1H']]);
    assert.match(updateCalendarEventContent(result, '')[0].text, /This occurrence no longer follows its calendar's default reminders: its reminders are now the ones stored on it\./);
    // Only the one it changed was not following them.
    const own = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, 'DURATION:PT1H', 'SEQUENCE:3', ...ALARM);
    assert.doesNotMatch(updateCalendarEventContent((await change(record([FOLLOWING, own]), THURSDAYS, fields)).result, '')[0].text, /default reminders/);
  });

  it('a default reminder the new list keeps stays as stored, its mark included', async () => {
    const { blocks } = await change(record([FOLLOWING]), THURSDAYS, { occurrence: FOURTH, reminders: [{ amount: 15, unit: 'minutes' }, { amount: 1, unit: 'hours' }] });
    assert.deepEqual(blocks[1].slice(blocks[1].indexOf('BEGIN:VALARM')).slice(0, DEFAULT_ALARM.length), DEFAULT_ALARM);
    assert.equal(flagOf(blocks[1]), undefined);
  });

  it('taking its reminders off leaves it with none and no mark for the defaults, as the web app stores it', async () => {
    const { blocks, result } = await change(record([FOLLOWING]), THURSDAYS, { occurrence: FOURTH, reminders: [], replaceReminders: true });
    assert.deepEqual(blocks.map(flagOf), [FLAG, undefined]);
    assert.deepEqual(blocks.map(triggers), [['TRIGGER;RELATED=START:-PT15M'], []]);
    assert.equal(result.unconfirmed, undefined);
    // The mark stored twice, the second of them the one that would put it back on the defaults.
    const twice = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, 'DURATION:PT1H', 'SEQUENCE:3', FLAG.replace('TRUE', 'FALSE'), FLAG, ...ALARM);
    assert.equal(flagOf((await change(record([FOLLOWING, twice]), THURSDAYS, { occurrence: FOURTH, reminders: [], replaceReminders: true })).blocks[1]), undefined);
  });

  it('a change to anything else, or to the reminders it has, leaves it following the defaults', async () => {
    const { blocks, dav } = await change(record([FOLLOWING]), THURSDAYS, { occurrence: FOURTH, title: 'New', reminders: [{ amount: 15, unit: 'minutes' }] });
    assert.deepEqual(blocks.map(flagOf), [FLAG, FLAG]);
    assert.equal(putObject(dav).headers?.['X-Cyrus-rewrite-usedefaultalerts'], 'F');
  });

  it('clearFields and reminders reach that occurrence alone', async () => {
    const series = vevent(...without(SERIES, 'BEGIN:VEVENT', 'UID:series', 'DTSTAMP', 'END:VEVENT').map(l => (l === 'SEQUENCE:3' ? 'DESCRIPTION:Agenda' : l)));
    const { blocks, result } = await change(record([series]), THURSDAYS,
      { occurrence: FOURTH, clearFields: ['description'], reminders: [{ amount: 1, unit: 'hours' }], replaceReminders: true });
    assert.equal(property(blocks[1].slice(0, blocks[1].indexOf('BEGIN:VALARM')), 'DESCRIPTION'), undefined);
    assert.deepEqual(blocks[1].filter(l => l.startsWith('TRIGGER')), ['TRIGGER;RELATED=START:-PT1H']);
    assert.deepEqual(blocks[0], series);
    assert.equal(result.reminders?.removed.length, 1);
  });
});
