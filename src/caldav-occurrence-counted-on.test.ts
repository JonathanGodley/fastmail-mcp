// An edited occurrence stored at a time that does not exist, such as 30 February or 25:00: the
// calendar server lists it at the time that counts on to, and so do the calls that read, change,
// delete and answer it (#146). One whose start the server does not count on cannot be read.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { approvalPreview, type PreviewSources } from './approval-preview.js';
import { deleteCalendarEventContent, updateCalendarEventContent, type UpdateEventFields } from './caldav-client.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand, property } from './testing/caldav-expansion.js';
import { LOGIN, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent } from './testing/caldav-series-server.js';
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
  ['DTSTART:20270230T090000Z', '2027-03-02T20:00:00'],
];

/** Gives the text of the result, where the tool words one from it. */
type Call = (client: ReturnType<typeof makeSeriesServer>['client']) => Promise<string>;
const serve = (blocks: string[][], starts = NINES) => makeSeriesServer(record(blocks), { starts });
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
    const floating = weekly('DTSTART:20270107T090000');
    for (const [clock, ends, inUtc] of [
      ['20270230T090000', '2027-03-02T10:00:00', '2027-03-02T21:00:00'], ['20270128T250000', '2027-01-29T02:00:00', '2027-01-29T13:00:00'],
      ['20270128T106000', '2027-01-28T12:00:00', '2027-01-28T23:00:00'], ['20271307T090000', '2028-01-07T10:00:00', '2028-01-07T21:00:00'],
    ]) {
      const start = clock.replace(/^(\d{4})(\d\d)(\d\d)T(\d\d)(\d\d)(\d\d)$/, '$1-$2-$3T$4:$5:$6');
      for (const [blocks, shown, end] of [
        [[NINE, own(NAME, at('DTSTART', clock))], start, ends],
        [[NINE, own(NAME, `DTSTART:${clock}Z`)], `${start}Z`, inUtc],
        [[floating, own('RECURRENCE-ID:20270128T090000', `DTSTART:${clock}`)], start, ends],
      ] as const) {
        const { event } = await serve([...blocks]).client.getCalendarEventById(UID, FOURTH);
        assert.deepEqual([event.title, event.start, event.end], ['Offsite', shown, end]);
      }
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
    const floating = weekly('DTSTART:20270107T090000', 'FREQ=WEEKLY', ...GUEST);
    const name = 'RECURRENCE-ID:20270128T090000';
    const cases: Array<[master: string[], own: string[], ends: string[], says: string]> = [
      [NINE, own(NAME, 'DTSTART:20270127T350000Z'), ['2027-01-28T13:00:00', '2027-01-28T22:00:00'], '"2027-01-28T22:00:00" (stored as 2027-01-27T35:00:00Z)'],
      [NINE, own(NAME, 'DTSTART:20270128T250000Z'), ['2027-01-29T11:30:00'], '"2027-01-29T12:00:00" (stored as 2027-01-28T25:00:00Z)'],
      [floating, own(name, 'DTSTART:20261414T090000'), ['2027-01-28T13:00:00', '2027-02-14T09:00:00'], '"2027-02-14T09:00:00" (stored as 2026-14-14T09:00:00)'],
      [floating, own(name, 'DTSTART:20270128T250000'), ['2027-01-29T00:30:00'], '"2027-01-29T01:00:00" (stored as 2027-01-28T25:00:00)'],
      [floating, own(name, 'DTSTART:20270230T090000'), ['2027-03-01T09:00:00'], '"2027-03-02T09:00:00" (stored as 2027-02-30T09:00:00)'],
      [NINE, own(NAME, at('DTSTART', '20270230T090000')), ['2027-03-01T09:00:00'], '"2027-03-02T09:00:00" (stored as 2027-02-30T09:00:00 in time zone "Australia/Sydney")'],
    ];
    for (const [master, block, ends, says] of cases) {
      for (const end of ends) {
        for (const dryRun of [false, true]) {
          const { client, writes } = serve([master, block]);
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

  it('is counted on in a series with no time zone too', async () => {
    const blocks = [weekly('DTSTART:20270107T090000'), own('RECURRENCE-ID:20270128T090000', 'DTSTART:20270128T250000')];
    assert.equal((await serve(blocks).client.planCalendarDelete(UID, undefined, undefined, FOURTH)).occurrence!.now, '2027-01-29T01:00:00');
    await done(blocks, remove());
    const longer = await done(blocks, update({ occurrence: FOURTH, end: '2027-01-29T04:00:00' }));
    assert.deepEqual(timesOf(longer.sent[1]), ['DTSTART:20270128T250000', 'DURATION:PT3H']);
    const { sent } = await done(blocks, update({ series: true, end: '2027-01-07T12:00:00' }));
    assert.equal(property(sent[1], 'DURATION'), 'DURATION:PT3H');
  });
});

describe('an edited occurrence whose own start the calendar server does not count on', () => {
  const CAMP = vevent('DTSTART;VALUE=DATE:20270107', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3');
  const DAYS = THURSDAYS.map(start => start.slice(0, 8));
  const onDay = (start: string, ...lines: string[]) => vevent('RECURRENCE-ID;VALUE=DATE:20270128', start, 'DURATION:P1D', 'SUMMARY:Offsite', 'SEQUENCE:3', ...lines);
  const UNTIMED = 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE';
  /** Each with a start the stand-in server can place, to list it at. */
  const UNREAD: Array<[blocks: string[][], start: string, listed: string, occurrence: string]> = [
    [[CAMP, onDay('DTSTART;VALUE=DATE:20270230')], 'DTSTART;VALUE=DATE:20270230', 'DTSTART;VALUE=DATE:20270128', '2027-01-28'],
    [[CAMP, onDay('DTSTART;VALUE=DATE:20270128T250000')], 'DTSTART;VALUE=DATE:20270128T250000', 'DTSTART;VALUE=DATE:20270128', '2027-01-28'],
    ...['20271330T000000', '20270129T240000', '20271316T090000'].map((clock): [string[][], string, string, string] =>
      [[CAMP, onDay(`DTSTART:${clock}`, UNTIMED)], `DTSTART:${clock}`, 'DTSTART:20270128T000000', '2027-01-28']),
    ...[at('DTSTART', 'SOON'), 'DTSTART:', 'DTSTART:20270128T093000', 'DTSTART;TZID=Nowhere/Land:20270128T093000'].map((start): [string[][], string, string, string] =>
      [[SERIES, own(NAME, start)], start, at('DTSTART', '20270128T093000'), FOURTH]),
  ];
  const starts = (occurrence: string) => (occurrence.length === 10 ? DAYS : THURSDAYS);
  function listing(blocks: string[][], start: string, listed: string, occurrence: string) {
    const made = serve(blocks, starts(occurrence));
    const dav = (made.client as any).client;
    const plain = dav.fetchCalendarObjects;
    dav.fetchCalendarObjects = async (p: any) => {
      if (!p.expand) return plain(p);
      const [{ data, url, etag }] = await plain({});
      const shown = expand(data.replace(`\r\n${start}\r\n`, `\r\n${listed}\r\n`), starts(occurrence), Date.parse(p.timeRange.start), Date.parse(p.timeRange.end));
      return shown.length === 0 ? [] : [{ data: record(shown, []), url, etag }];
    };
    return made;
  }

  it('is refused for a read, a change, a delete and an answer, saying what is wrong', async () => {
    for (const [blocks, start, listed, occurrence] of UNREAD) {
      const calls: Array<[Call, string]> = [
        [async client => JSON.stringify(await client.getCalendarEventById(UID, occurrence)), 'read here: that occurrence has been edited, and its own start cannot be read.'],
        [remove(occurrence), 'deleted here: that occurrence has been edited, and its own start cannot be read. Nothing was deleted.'],
        [update({ occurrence, title: 'New' }), 'changed here: that occurrence has been edited, and its own start cannot be read. Nothing was changed.'],
        [update({ occurrence, ...(occurrence.length === 10 ? { start: '2027-01-29', end: '2027-01-30' } : AT_TWO) }), 'changed here: that occurrence has been edited, and its own start cannot be read. Nothing was changed.'],
      ];
      for (const [call, message] of calls) {
        const { client, writes } = listing(blocks, start, listed, occurrence);
        assert.equal(await messageOf(call(client)), `"Planning" is a repeating event, but one occurrence of it cannot be ${message}`, start);
        assert.equal(writes.length, 0);
      }
      const invited = listing(blocks.map(block => inserted(block, ...INVITED)), start, listed, occurrence);
      assert.equal(await messageOf(invited.client.respondToCalendarEvent(UID, 'accepted', { occurrence })),
        '"Planning" is a repeating event, but one occurrence of it cannot be answered here: that occurrence has been edited, and its own start cannot be read. Nothing was answered.', start);
    }
  });

  it('is told by how it is stored, and not by the kind of series alone', async () => {
    const timed = (start: string) => [SERIES, own(NAME, start)];
    const allDay = (start: string) => [CAMP, onDay(start)];
    const DATED: UpdateEventFields = { start: '2027-01-08', moveSeriesTo: true };
    const daily: UpdateEventFields = { recurrenceRule: { frequency: 'daily' } };
    for (const [blocks, start, occurrence, isRead, stops] of [
      [allDay(at('DTSTART', '20270230T090000')), at('DTSTART', '20270230T090000'), '2027-01-28', true, false],
      [allDay('DTSTART:20270230T090000Z'), 'DTSTART:20270230T090000Z', '2027-01-28', true, false],
      [timed('DTSTART;VALUE=DATE:20270230'), 'DTSTART;VALUE=DATE:20270230', FOURTH, false, true],
      [allDay('DTSTART:20270130T100000'), 'DTSTART:20270130T100000', '2027-01-28', false, false],
      [allDay('DTSTART:20270230T100000'), 'DTSTART:20270230T100000', '2027-01-28', false, false],
      [allDay('DTSTART:20270128T250000'), 'DTSTART:20270128T250000', '2027-01-28', false, false],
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
        if (stops) assert.match(await messageOf(call), /: the start of the edited occurrence of 2027-01-28T09:00:00 cannot be placed among the series' occurrences, /);
        else await call;
        assert.equal(writes.length, stops ? 0 : 1, start);
      }
    }
  });

  it('stops a new start or rule of the series, and a new length where it has the series\' length', async () => {
    const PLACED = /: the start of the edited occurrence of 2027-01-28(T09:00:00)? cannot be placed among the series' occurrences, so whether the (move|new rule) would leave it and another occurrence on one start cannot be checked\./;
    for (const [blocks, start, listed, occurrence] of UNREAD) {
      const allDay = occurrence.length === 10;
      const refused: Array<[UpdateEventFields, RegExp]> = [
        [allDay ? { start: '2027-01-08', moveSeriesTo: true } : { start: '2027-01-07T10:30:00' }, PLACED],
        [{ recurrenceRule: { frequency: 'daily' } }, PLACED],
        [allDay ? { start: '2027-01-07', end: '2027-01-10' } : { start: '2027-01-07T09:00:00', end: '2027-01-07T12:00:00' }, /: the start of the edited occurrence of 2027-01-28(T09:00:00)? cannot be read\. Nothing was changed\.$/],
      ];
      for (const [fields, why] of refused) {
        const { client, writes } = listing(blocks, start, listed, occurrence);
        const call = client.updateCalendarEvent(UID, { series: true, ...fields });
        if (start === 'DTSTART:20270128T093000') await call;
        else assert.match(await messageOf(call), why, start);
        assert.equal(writes.length, start === 'DTSTART:20270128T093000' ? 1 : 0, start);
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

  it('is what a series is refused a switch between all-day and timed for', async () => {
    for (const [blocks, start, listed, occurrence] of UNREAD.filter(([, start]) => start !== 'DTSTART:20270128T093000')) {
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
