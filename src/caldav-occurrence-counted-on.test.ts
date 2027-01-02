// An edited occurrence stored at a time that does not exist, such as 30 February or 25:00: in a
// named time zone but for three names for UTC, the calendar server lists it at the time that counts
// on to, and so do the calls that read, change, delete and answer it (#146). In any other form its
// start cannot be read.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { approvalPreview, type PreviewSources } from './approval-preview.js';
import { type UpdateEventFields } from './caldav-write-results.js';
import { deleteCalendarEventContent, updateCalendarEventContent } from './caldav-write-text.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand, instant, property } from './testing/caldav-expansion.js';
import { EVENT_URL, LOGIN, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent } from './testing/caldav-series-server.js';
import { FOURTH, SERIES, THURSDAYS } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const NAME = at('RECURRENCE-ID', '20270128T090000');
const own = (name: string, start: string, ...lines: string[]) => vevent(name, start, 'DURATION:PT1H', 'SUMMARY:Offsite', 'SEQUENCE:3', ...lines);
const weekly = (start: string, rule = 'FREQ=WEEKLY', ...lines: string[]) => vevent(start, 'DURATION:PT1H', `RRULE:${rule}`, 'SUMMARY:Planning', 'SEQUENCE:3', ...lines);
const from = (first: number, count: number, step: number, clock: string) =>
  Array.from({ length: count }, (_, i) => `${new Date(first + i * step * 86_400_000).toISOString().slice(0, 10).replace(/-/g, '')}${clock}`);
const NINE = weekly(at('DTSTART', '20270107T090000'));
const NINES = from(Date.UTC(2027, 0, 7), 12, 7, 'T090000');
const WEEKDAYS = weekly(at('DTSTART', '20270107T090000'), 'FREQ=WEEKLY;BYDAY=MO,TU,WE,TH,FR');
const EACH_WEEKDAY = from(Date.UTC(2027, 0, 7), 80, 1, 'T090000')
  .filter(day => ![0, 6].includes(new Date(`${day.slice(0, 4)}-${day.slice(4, 6)}-${day.slice(6, 8)}`).getUTCDay()));
const GUEST = [`ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE;PARTSTAT=ACCEPTED:mailto:ann@example.com'];
const INVITED = ['ORGANIZER:mailto:boss@example.com', `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${LOGIN}`];

/** What is stored for the start, and where the server lists it, on the clock of the series. */
const COUNTED: Array<[stored: string, listed: string]> = [
  [at('DTSTART', '20270230T090000'), '2027-03-02T09:00:00'],
  [at('DTSTART', '20270128T250000'), '2027-01-29T01:00:00'],
  [at('DTSTART', '20270128T330000'), '2027-01-29T09:00:00'],
  [at('DTSTART', '20270128T106000'), '2027-01-28T11:00:00'],
  [at('DTSTART', '20270128T095960'), '2027-01-28T10:00:00'],
  [at('DTSTART', '20271307T090000'), '2028-01-07T09:00:00'],
  [at('DTSTART', '20270014T090000'), '2026-12-14T09:00:00'],
  [at('DTSTART', '20270200T090000'), '2027-01-31T09:00:00'],
  [at('DTSTART', '20270114T090060'), '2027-01-14T09:01:00'],
  [at('DTSTART', '20270114T240000'), '2027-01-15T00:00:00'],
  [at('DTSTART', '20271002T263000'), '2027-10-03T03:30:00'],
];

/** Gives the text of the result, where the tool words one from it. */
type Call = (client: ReturnType<typeof makeSeriesServer>['client']) => Promise<string>;
/** Before the first of the times in `COUNTED`, since an event that has ended is not answered. */
const NOW = Date.parse('2026-12-01T00:00:00Z');
const serve = (blocks: string[][], starts = NINES) => makeSeriesServer(record(blocks), { starts, now: NOW });
const messageOf = (call: Promise<unknown>) => call.then(() => assert.fail('the call was not refused'), (err: Error) => err.message);
/** A call that is accepted and confirmed: the text of its result, and the blocks of its one write. */
async function done(blocks: string[][], call: Call, starts?: string[]) {
  const { client, writes } = serve(blocks, starts);
  const text = await call(client);
  assert.equal(writes.length, 1);
  assert.doesNotMatch(text, /Not (confirmed|as asked|removed)/);
  return { text, sent: eventBlocks(writes[0].body!.join('\r\n')) };
}
const remove = (occurrence = FOURTH): Call => async client => deleteCalendarEventContent(await client.deleteCalendarEvent(UID, occurrence), '')[0].text;
const update = (fields: UpdateEventFields): Call => async client => updateCalendarEventContent(await client.updateCalendarEvent(UID, fields), '')[0].text;
/** An answer is given as an object, `unconfirmed` in it where it could not be shown to have gone through. */
const accept: Call = async client => JSON.stringify(await client.respondToCalendarEvent(UID, 'accepted', { occurrence: FOURTH }));
const AT_TWO = { start: '2027-01-28T14:00:00', end: '2027-01-28T15:30:00' };
const HALF_PAST_ONE = [at('DTSTART', '20270128T140000'), 'DURATION:PT1H30M'];
const timesOf = (block: string[]) => [property(block, 'DTSTART'), property(block, 'DURATION')];

describe('an edited occurrence stored at a time that does not exist', () => {
  it('is deleted, changed and planned for as one at the time it is listed at', async () => {
    for (const [stored, listed] of COUNTED) {
      const blocks = [NINE, own(NAME, stored)];
      assert.equal((await serve(blocks).client.planCalendarDelete(UID, undefined, undefined, FOURTH)).occurrence!.now, listed, stored);
      const gone = await done(blocks, remove());
      assert.match(gone.text, /^One occurrence deleted/);
      assert.equal(gone.sent.length, 1);
      assert.ok(gone.sent[0].includes(at('EXDATE', '20270128T090000')));
      const titled = await done(blocks, update({ occurrence: FOURTH, title: 'New' }));
      assert.equal(property(titled.sent[1], 'DTSTART'), stored, 'a change of the title leaves the start as it is stored');
      const moved = await done(blocks, update({ occurrence: FOURTH, ...AT_TWO }));
      assert.deepEqual(timesOf(moved.sent[1]), HALF_PAST_ONE, stored);
      const alone = await done(blocks, update({ occurrence: FOURTH, start: AT_TWO.start }));
      assert.deepEqual(timesOf(alone.sent[1]), [HALF_PAST_ONE[0], 'DURATION:PT1H'], stored);
    }
  });

  it('is read, with its start as stored and its end counted from the time it is listed at', async () => {
    for (const [clock, start, end] of [
      ['20270230T090000', '2027-02-30T09:00:00', '2027-03-02T10:00:00'], ['20270128T250000', '2027-01-28T25:00:00', '2027-01-29T02:00:00'],
      ['20270128T106000', '2027-01-28T10:60:00', '2027-01-28T12:00:00'], ['20271307T090000', '2027-13-07T09:00:00', '2028-01-07T10:00:00'],
      ['20270014T090000', '2027-00-14T09:00:00', '2026-12-14T10:00:00'], ['20270200T090000', '2027-02-00T09:00:00', '2027-01-31T10:00:00'],
      ['20270114T090060', '2027-01-14T09:00:60', '2027-01-14T10:01:00'], ['20270114T240000', '2027-01-14T24:00:00', '2027-01-15T01:00:00'],
      ['20271002T263000', '2027-10-02T26:30:00', '2027-10-03T04:30:00'],
    ]) {
      const { event } = await serve([NINE, own(NAME, at('DTSTART', clock))]).client.getCalendarEventById(UID, FOURTH);
      assert.deepEqual([event.title, event.start, event.end], ['Offsite', start, end]);
    }
  });

  it('is counted on in a zone that is UTC by another name', async () => {
    const answered = [[...NINE.slice(0, -1), ...INVITED, 'END:VEVENT'], INVITED] as const;
    for (const zone of ['Etc/GMT', 'Zulu']) {
      const start = `DTSTART;TZID=${zone}:20270128T250000`;
      const blocks = [NINE, own(NAME, start)];
      const { event } = await serve(blocks).client.getCalendarEventById(UID, FOURTH);
      assert.equal(event.end, '2027-01-29T13:00:00', zone);
      assert.equal((await serve(blocks).client.planCalendarDelete(UID, undefined, undefined, FOURTH)).occurrence!.now, '2027-01-29T12:00:00', zone);
      assert.match((await done(blocks, remove())).text, /^One occurrence deleted/);
      assert.equal(property((await done(blocks, update({ occurrence: FOURTH, title: 'New' }))).sent[1], 'DTSTART'), start);
      await done(blocks, update({ series: true, start: '2027-01-07T10:30:00' }));
      await done([[...answered[0]], own(NAME, start, ...answered[1])], accept);
    }
  });

  it('is deleted and changed where the time it is listed at is another occurrence\'s start', async () => {
    const [february, late] = [at('DTSTART', '20270230T090000'), at('DTSTART', '20270128T330000')];
    const other = own(at('RECURRENCE-ID', '20270211T090000'), at('DTSTART', '20270302T090000'));
    const midnight = weekly(at('DTSTART', '20270107T000000'), 'FREQ=WEEKLY', ...GUEST);
    const cases: Array<[blocks: string[][], starts: string[], occurrence: string]> = [
      [[WEEKDAYS, own(NAME, february)], EACH_WEEKDAY, FOURTH],
      [[WEEKDAYS, own(NAME, late)], EACH_WEEKDAY, FOURTH],
      [[weekly(at('DTSTART', '20270107T090000'), 'FREQ=WEEKLY;BYDAY=MO,TU,WE,TH,FR', ...GUEST), own(NAME, february, ...GUEST)], EACH_WEEKDAY, FOURTH],
      [[NINE, own(NAME, february), other], NINES, FOURTH],
      [[NINE, other, own(NAME, february)], NINES, FOURTH],
      [[midnight, own(at('RECURRENCE-ID', '20270114T000000'), at('DTSTART', '20270120T240000'), ...GUEST)], from(Date.UTC(2027, 0, 7), 8, 7, 'T000000'), '2027-01-14T00:00:00'],
    ];
    for (const [blocks, starts, occurrence] of cases) {
      const label = blocks.slice(1).map(block => property(block, 'DTSTART')).join();
      const gone = await done(blocks, remove(occurrence), starts);
      assert.match(gone.text, /^One occurrence deleted/, label);
      const moved = await done(blocks, update({ occurrence, ...AT_TWO }), starts);
      assert.ok(moved.sent.some(block => timesOf(block).join() === HALF_PAST_ONE.join()), label);
    }
  });

  it('is refused an end that is not after the time it is listed at, in a dry run too', async () => {
    const cases: Array<[clock: string, ends: string[], says: string]> = [
      ['20270230T090000', ['2027-03-01T09:00:00', '2027-03-02T09:00:00'], '"2027-03-02T09:00:00" (stored as 2027-02-30T09:00:00 in time zone "Australia/Sydney")'],
      ['20270128T250000', ['2027-01-29T00:30:00'], '"2027-01-29T01:00:00" (stored as 2027-01-28T25:00:00 in time zone "Australia/Sydney")'],
    ];
    for (const [clock, ends, says] of cases) {
      for (const end of ends) {
        for (const dryRun of [false, true]) {
          const { client, writes } = serve([NINE, own(NAME, at('DTSTART', clock))]);
          const message = await messageOf(client.updateCalendarEvent(UID, { occurrence: FOURTH, end }, { dryRun }));
          assert.ok(message.startsWith(`end must be later than start \u2014 the stored start ${says} is not before end "${end}"`), message);
          assert.equal(writes.length, 0);
        }
      }
    }
  });

  it('is refused a new start alone where its stored end is before the time daylight saving moves it to', async () => {
    // Sydney skips 02:00 to 03:00 on 3 October 2027.
    for (const [stored, named] of [['20271002T263000', '"2027-10-03T02:30:00" (stored as 2027-10-02T26:30:00)'], ['20271003T023000', '"2027-10-03T02:30:00"']]) {
      const skipped = vevent(NAME, at('DTSTART', stored), at('DTEND', '20271003T031500'), 'SUMMARY:Offsite', 'SEQUENCE:3');
      const { client, writes } = serve([NINE, skipped]);
      assert.equal(await messageOf(client.updateCalendarEvent(UID, { occurrence: FOURTH, start: '2027-10-04T09:00:00' })),
        `The stored end "2027-10-03T03:15:00" cannot be kept: daylight saving skips the stored start ${named} that day in time zone "Australia/Sydney", `
        + 'so the event really starts at 2027-10-03T03:30:00 there, and that end is not after it. Pass end too. Nothing was changed.');
      assert.equal(writes.length, 0);
    }
  });

  it('takes the time it is listed at as a new start, which is then stored as that time', async () => {
    for (const [stored, start, end, written] of [
      ['20270128T106000', '2027-01-28T11:00:00', '2027-01-28T13:30:00', '20270128T110000'],
      ['20270128T250000', '2027-01-29T01:00:00', '2027-01-29T03:30:00', '20270129T010000'],
      ['20270128T240000', '2027-01-29T00:00:00', '2027-01-29T02:30:00', '20270129T000000'],
    ]) {
      for (const zone of [{}, { timeZone: SYDNEY }]) {
        const { sent } = await done([NINE, own(NAME, at('DTSTART', stored))], update({ occurrence: FOURTH, start, end, ...zone }));
        assert.deepEqual(timesOf(sent[1]), [at('DTSTART', written), 'DURATION:PT2H30M'], stored);
      }
    }
  });

  it('is answered and declined where the event is an invitation', async () => {
    for (const [stored] of COUNTED) {
      const blocks = [[...NINE.slice(0, -1), ...INVITED, 'END:VEVENT'], own(NAME, stored, ...INVITED)];
      const answerOf = ({ sent }: { sent: string[][] }) => /PARTSTAT=([A-Z]+)/.exec(sent[1].find(line => line.startsWith('ATTENDEE'))!)![1];
      assert.equal(answerOf(await done(blocks, accept)), 'ACCEPTED', stored);
      assert.equal(answerOf(await done(blocks, remove())), 'DECLINED', stored);
    }
  });

  it('does not stop another occurrence moving to a start one already has', async () => {
    const blocks = [NINE, own(NAME, at('DTSTART', '20270230T090000')), own(at('RECURRENCE-ID', '20270211T090000'), at('DTSTART', '20270213T090000'))];
    const { text } = await done(blocks, update({ occurrence: '2027-02-18T09:00:00', start: '2027-02-13T09:00:00', end: '2027-02-13T10:00:00' }));
    assert.match(text, / Another occurrence of the series starts at that time too\./);
  });

  it('does not stop a change of the whole series, or of an occurrence and every later one', async () => {
    for (const [stored] of COUNTED) {
      const blocks = [NINE, own(NAME, stored)];
      const moved = await done(blocks, update({ series: true, start: '2027-01-07T10:30:00' }));
      assert.equal(property(moved.sent[1], 'DTSTART'), stored, 'one with a start of its own keeps it');
      await done(blocks, update({ series: true, end: '2027-01-07T12:00:00' }));
      await done(blocks, update({ series: true, recurrenceRule: { frequency: 'weekly', interval: 2 } }));
      const { client, writes } = serve(blocks);
      const split = await client.updateCalendarEvent(UID, { fromOccurrence: '2027-01-21T09:00:00', title: 'New' });
      assert.match(updateCalendarEventContent(split, '')[0].text, /Moved to the new series: 1 edited occurrence\./);
      assert.equal(writes.length, 2);
    }
  });

  it('goes with a move of the series where the time it is listed at is the series\' own', async () => {
    const blocks = [weekly(at('DTSTART', '20270107T000000')), own(at('RECURRENCE-ID', '20270121T000000'), at('DTSTART', '20270120T240000'))];
    const { sent } = await done(blocks, update({ series: true, start: '2027-01-07T10:30:00' }), from(Date.UTC(2027, 0, 7), 8, 7, 'T000000'));
    assert.equal(property(sent[1], 'DTSTART'), at('DTSTART', '20270121T103000'));
  });

  it('is on the day it is listed on in a series made all-day', async () => {
    const { sent } = await done([NINE, own(NAME, at('DTSTART', '20270230T090000'))], update({ series: true, start: '2027-01-07', end: '2027-01-08' }));
    assert.equal(property(sent[1], 'DTSTART'), 'DTSTART:20270302T090000');
  });
});

describe('an edited occurrence whose own start the calendar server does not count on', () => {
  const CAMP = vevent('DTSTART;VALUE=DATE:20270107', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3');
  const DAYS = THURSDAYS.map(start => start.slice(0, 8));
  const onDay = (start: string, ...lines: string[]) => vevent('RECURRENCE-ID;VALUE=DATE:20270128', start, 'DURATION:P1D', 'SUMMARY:Offsite', 'SEQUENCE:3', ...lines);
  const UNTIMED = 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE';
  const IN_UTC = ['UTC', 'Etc/UTC', 'GMT'];
  const FLOATING = weekly('DTSTART:20270107T090000');
  /** Each with a start the stand-in server can place, to list it at. One in UTC, or with no zone, gets no date, and a length counted from 1970 to its end (measured). */
  const UNREAD: Array<[blocks: string[][], start: string, listed: string, occurrence: string]> = [
    [[CAMP, onDay('DTSTART;VALUE=DATE:20270230')], 'DTSTART;VALUE=DATE:20270230', 'DTSTART;VALUE=DATE:20270128', '2027-01-28'],
    [[CAMP, onDay('DTSTART;VALUE=DATE:20270128T250000')], 'DTSTART;VALUE=DATE:20270128T250000', 'DTSTART;VALUE=DATE:20270128', '2027-01-28'],
    ...['20271330T000000', '20270129T240000', '20271316T090000'].map((clock): [string[][], string, string, string] =>
      [[CAMP, onDay(`DTSTART:${clock}`, UNTIMED)], `DTSTART:${clock}`, 'DTSTART:20270128T000000', '2027-01-28']),
    ...[at('DTSTART', 'SOON'), 'DTSTART:', 'DTSTART;TZID=Nowhere/Land:20270128T093000'].map((start): [string[][], string, string, string] =>
      [[SERIES, own(NAME, start)], start, at('DTSTART', '20270128T093000'), FOURTH]),
    ...[['DTSTART:20270113T350000Z', '20270114T110000Z'], ['DTSTART:20270230T090000Z', '20270302T090000Z'], ['DTSTART:20270128T250000', '20270129T010000Z'],
      ...IN_UTC.map(zone => [`DTSTART;TZID=${zone}:20270128T250000`, '20270129T010000Z'])].flatMap(([start, listed]) =>
      [[SERIES, own(NAME, start)], [FLOATING, own('RECURRENCE-ID:20270128T090000', start)]].map((blocks): [string[][], string, string, string] => [blocks, start, `DTSTART:${listed}`, FOURTH])),
  ];
  const starts = (occurrence: string) => (occurrence.length === 10 ? DAYS : THURSDAYS);
  function listing(blocks: string[][], start: string, listed: string, occurrence: string) {
    const made = serve(blocks, starts(occurrence));
    const dav = (made.client as any).client;
    const plain = dav.fetchCalendarObjects;
    dav.fetchCalendarObjects = async (p: any) => {
      if (!p.expand) return plain(p);
      const [{ data, url, etag }] = await plain({});
      const placed = expand(data.replace(`\r\n${start}\r\n`, `\r\n${listed}\r\n`), starts(occurrence), Date.parse(p.timeRange.start), Date.parse(p.timeRange.end));
      const shown = !listed.endsWith('Z') ? placed : placed.map(block => (!block.includes(listed) ? block
        : block.map(line => (line.startsWith('DTSTART') ? 'DTSTART:00000000T000000' : line.startsWith('DTEND') ? `DURATION:PT${instant(line) / 1000}S` : line))));
      return shown.length === 0 ? [] : [{ data: record(shown, []), url, etag }];
    };
    return made;
  }

  it('is refused for a read, a change, a delete and an answer, saying what is wrong', async () => {
    const WHY = 'that occurrence has been edited, and its own start cannot be read.';
    const [told, expected]: string[][] = [[], []];
    for (const [blocks, start, listed, occurrence] of UNREAD) {
      const calls: Array<[name: string, call: Call, message: string, stored?: string[][]]> = [
        ['read', async client => JSON.stringify(await client.getCalendarEventById(UID, occurrence)), ` cannot be read here: ${WHY}`],
        ['delete', remove(occurrence), ` cannot be deleted here: ${WHY} Nothing was deleted.`],
        ['title', update({ occurrence, title: 'New' }), ` cannot be changed here: ${WHY} Nothing was changed.`],
        ['times', update({ occurrence, ...(occurrence.length === 10 ? { start: '2027-01-29', end: '2027-01-30' } : AT_TWO) }), ` cannot be changed here: ${WHY} Nothing was changed.`],
        ['title from it on', update({ fromOccurrence: occurrence, title: 'New' }), ` and every later one cannot be changed here: ${WHY} Nothing was changed.`],
        ['delete from it on', async client => JSON.stringify(await client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence: occurrence })),
          ` and every later one cannot be deleted here: ${WHY} Nothing was deleted.`],
        ['answer', async client => JSON.stringify(await client.respondToCalendarEvent(UID, 'accepted', { occurrence })), ` cannot be answered here: ${WHY} Nothing was answered.`,
          blocks.map(block => inserted(block, ...INVITED))],
      ];
      for (const [name, call, message, stored = blocks] of calls) {
        const { client, writes } = listing(stored, start, listed, occurrence);
        const answer = await call(client).then(() => 'accepted', (err: Error) => err.message);
        told.push(`${start}, ${name}, ${writes.length} writes: ${answer}`);
        expected.push(`${start}, ${name}, 0 writes: "Planning" is a repeating event, but one occurrence of it${message}`);
      }
    }
    assert.deepEqual(told, expected);
  });

  it('is told by how it is stored, and not by the kind of series alone', async () => {
    const timed = (start: string) => [SERIES, own(NAME, start)];
    const allDay = (start: string) => [CAMP, onDay(start)];
    const DATED: UpdateEventFields = { start: '2027-01-08', moveSeriesTo: true };
    const daily: UpdateEventFields = { recurrenceRule: { frequency: 'daily' } };
    for (const [blocks, start, occurrence, isRead, stops] of [
      [allDay(at('DTSTART', '20270230T090000')), at('DTSTART', '20270230T090000'), '2027-01-28', true, false],
      [allDay('DTSTART:20270230T090000Z'), 'DTSTART:20270230T090000Z', '2027-01-28', false, true],
      ...IN_UTC.map(zone => [allDay(`DTSTART;TZID=${zone}:20270230T090000`), `DTSTART;TZID=${zone}:20270230T090000`, '2027-01-28', false, true]),
      [timed('DTSTART;VALUE=DATE:20270230'), 'DTSTART;VALUE=DATE:20270230', FOURTH, false, true],
      [allDay('DTSTART:20270130T100000'), 'DTSTART:20270130T100000', '2027-01-28', true, false],
      [allDay('DTSTART:20270230T100000'), 'DTSTART:20270230T100000', '2027-01-28', false, true],
      [allDay('DTSTART:20270128T250000'), 'DTSTART:20270128T250000', '2027-01-28', false, true],
    ] as Array<[string[][], string, string, boolean, boolean]>) {
      const server = () => (isRead ? serve(blocks, starts(occurrence)) : listing(blocks, start, occurrence.length === 10 ? 'DTSTART;VALUE=DATE:20270129' : at('DTSTART', '20270128T093000'), occurrence));
      const calls: Call[] = [async client => JSON.stringify(await client.getCalendarEventById(UID, occurrence)), update({ occurrence, title: 'New' }), remove(occurrence)];
      for (const call of calls) {
        if (isRead) await call(server().client);
        else assert.match(await messageOf(call(server().client)), /: that occurrence has been edited, and its own start cannot be read\./, start);
      }
      for (const fields of [occurrence.length === 10 ? DATED : { start: '2027-01-07T10:30:00' }, daily]) {
        const { client, writes } = server();
        const call = update({ series: true, ...fields })(client);
        if (stops) assert.match(await messageOf(call), /: the start of the edited occurrence of 2027-01-28(T09:00:00)? cannot be placed among the series' occurrences, /);
        else await call;
        assert.equal(writes.length, stops ? 0 : 1, start);
      }
    }
  });

  it('stops a new start or rule of the series, and a new length where it has the series\' length', async () => {
    const PLACED = /: the start of the edited occurrence of 2027-01-28(T09:00:00)? cannot be placed among the series' occurrences, so whether the (move|new rule) would leave it and another occurrence on one start cannot be checked\./;
    // One at a clock with no zone can be read, and is placed among the others.
    const FLOATS = 'DTSTART:20270128T093000';
    for (const [blocks, start, listed, occurrence] of [...UNREAD, [[SERIES, own(NAME, FLOATS)], FLOATS, at('DTSTART', '20270128T093000'), FOURTH] as typeof UNREAD[number]]) {
      const allDay = occurrence.length === 10;
      const refused: Array<[UpdateEventFields, RegExp]> = [
        [allDay ? { start: '2027-01-08', moveSeriesTo: true } : { start: '2027-01-07T10:30:00' }, PLACED],
        [{ recurrenceRule: { frequency: 'daily' } }, PLACED],
        [allDay ? { start: '2027-01-07', end: '2027-01-10' } : { start: '2027-01-07T09:00:00', end: '2027-01-07T12:00:00' }, /: the start of the edited occurrence of 2027-01-28(T09:00:00)? cannot be read\. Nothing was changed\.$/],
      ];
      for (const [fields, why] of refused) {
        const { client, writes } = listing(blocks, start, listed, occurrence);
        const call = client.updateCalendarEvent(UID, { series: true, ...fields });
        if (start === FLOATS) await call;
        else assert.match(await messageOf(call), why, start);
        assert.equal(writes.length, start === FLOATS ? 1 : 0, start);
      }
    }
  });

  it('gives no end to an occurrence stored without its series, as an approval shows it', async () => {
    const block = vevent('RECURRENCE-ID;VALUE=DATE:20270128', 'DTSTART;VALUE=DATE:20270128T250000', 'DURATION:P1D', 'SUMMARY:Camp', ...INVITED);
    const [item] = await approvalPreview(
      { tool: 'respond_to_calendar_event', input: JSON.stringify({ eventId: UID, response: 'accepted' }) },
      { calendar: () => serve([block]).client } as unknown as PreviewSources,
    );
    assert.equal(JSON.parse(item.text).hookSpecificOutput.updatedInput['2_when'], '2027-01-28T25:00:00');
  });

  it('has no end in UTC or with no zone, stored without its series, whether the date or the clock does not exist', async () => {
    const read = async (stored: string) => {
      const { event } = await serve([vevent(NAME, `DTSTART${stored}`, 'DURATION:PT1H', 'SUMMARY:Offsite')]).client.getCalendarEventById(UID);
      return [event.start, event.end];
    };
    assert.deepEqual(await Promise.all([':20270230T090000Z', ':20270230T090000', ':20270128T250000Z', ':20270128T250000', ':20270228T090000'].map(read)), [
      ['2027-02-30T09:00:00Z', undefined], ['2027-02-30T09:00:00', undefined], ['2027-01-28T25:00:00Z', undefined], ['2027-01-28T25:00:00', undefined],
      ['2027-02-28T09:00:00', '2027-02-28T10:00:00'],
    ]);
    for (const zone of IN_UTC) assert.deepEqual(await read(`;TZID=${zone}:20270128T250000`), ['2027-01-28T25:00:00', undefined], zone);
    for (const zone of ['Etc/GMT', 'utc']) assert.deepEqual(await read(`;TZID=${zone}:20270128T250000`), ['2027-01-28T25:00:00', '2027-01-29T13:00:00'], zone);
  });

  it('keeps its end where it is a date, stored without its series', async () => {
    const { event } = await serve([vevent('RECURRENCE-ID;VALUE=DATE:20270128', 'DTSTART;VALUE=DATE:20270230', 'DURATION:P1D', 'SUMMARY:Offsite')]).client.getCalendarEventById(UID);
    assert.deepEqual([event.start, event.end], ['2027-02-30', '2027-03-03']);
  });

  it('is told as changed too where a change of another occurrence leaves it listed with another end, in the hour daylight saving repeats', async () => {
    const start = at('DTSTART', 'SOON');
    const night = vevent(at('RECURRENCE-ID', '20270401T090000'), start, at('DTEND', '20270404T023000'), 'SUMMARY:Offsite', 'SEQUENCE:3');
    const nines = from(Date.UTC(2027, 0, 7), 14, 7, 'T090000');
    // With its rule spelled so that the stand-in server lists only what `shows` gives.
    const stored = record([SERIES, night]).replace('RRULE:FREQ=WEEKLY', 'RRULE:INTERVAL=1;FREQ=WEEKLY');
    const changeNext = (after: string) => {
      const made = makeSeriesServer(stored, { starts: nines, now: NOW, shows: (_, writes) => expand(made.held.get(EVENT_URL)!.data.replace(/\r\n[ \t]/g, '').replace('INTERVAL=1;', '')
        .replace(start, at('DTSTART', '20270404T020000')).replace('20270404T023000', writes === 0 ? '20270404T023000' : after), nines, -Infinity, Infinity) });
      return update({ occurrence: '2027-04-08T09:00:00', title: 'New' })(made.client);
    };
    assert.match(await changeNext('20270404T023000'), /^Calendar event updated\./);
    assert.match(await changeNext('20270404T024500').catch((err: Error) => err.message), /the calendar server shows another occurrence of the series changed too/);
  });

  it('has an end where it is in a zone this server cannot resolve and is stored without its series', async () => {
    const block = vevent(NAME, 'DTSTART;TZID=Nowhere/Land:20270128T250000', 'DURATION:PT1H', 'SUMMARY:Offsite');
    const { event } = await serve([block]).client.getCalendarEventById(UID);
    assert.deepEqual([event.start, event.end], ['2027-01-28T25:00:00', '2027-01-29T02:00:00']);
  });

  it('is what a series is refused a switch between all-day and timed for', async () => {
    for (const [blocks, start, listed, occurrence] of UNREAD.filter(([[series], start]) => series !== FLOATING && start !== 'DTSTART:20270128T093000')) {
      const fields = occurrence.length === 10 ? { start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00' } : { start: '2027-01-07', end: '2027-01-08' };
      assert.match(await messageOf(update({ series: true, ...fields })(listing(blocks, start, listed, occurrence).client)),
        /: the start of the edited occurrence of 2027-01-28(T09:00:00)? cannot be read\. Nothing was changed\.$/, start);
    }
  });

  it('is not what one is refused for where it is the end that is in a zone that cannot be resolved', async () => {
    const abroad = vevent(NAME, at('DTSTART', '20270128T090000'), 'DTEND;TZID=Nowhere/Land:20270128T100000', 'SUMMARY:Offsite', 'SEQUENCE:3');
    assert.match(await messageOf(update({ series: true, start: '2027-01-07', end: '2027-01-08' })(serve([SERIES, abroad]).client)),
      /: the stored end of the edited occurrence of 2027-01-28T09:00:00 cannot be read\. Change that occurrence first, passing both start and end\. Nothing was changed\.$/);
  });

  it('is named where it stops another occurrence moving to a start one already has', async () => {
    const moved = vevent('RECURRENCE-ID;VALUE=DATE:20270211', 'DTSTART;VALUE=DATE:20270213', 'DURATION:P1D', 'SUMMARY:Moved', 'SEQUENCE:3');
    const blocks = [CAMP, onDay('DTSTART:20271330T000000', UNTIMED), moved];
    const { client, writes } = listing(blocks, 'DTSTART:20271330T000000', 'DTSTART:20270128T000000', '2027-01-28');
    assert.equal(await messageOf(client.updateCalendarEvent(UID, { occurrence: '2027-02-18', start: '2027-02-13', end: '2027-02-14' })),
      'Occurrence "2027-02-18" of "Planning" cannot be moved to start at "2027-02-13": another occurrence of the series starts then, the calendar server would show only one of them, '
      + 'and the other cannot be worked out beside the edited occurrence of 2027-01-28, whose start cannot be read. Nothing was changed.');
    assert.equal(writes.length, 0);
  });
});
