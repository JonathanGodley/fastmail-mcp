// Taking the time zone off an event that has one, as picking "Floating time" in the Fastmail web app does (#328).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { type CalendarRecurrenceRule } from './caldav-types.js';
import { type UpdateEventFields } from './caldav-write-results.js';
import { updateCalendarEventContent } from './caldav-write-text.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, property } from './testing/caldav-expansion.js';
import { lastOccurrence } from './recurrence-step.js';
import { SYDNEY, UID, at, makeSeriesServer, record, vevent } from './testing/caldav-series-server.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const messageOf = (call: Promise<unknown>) => call.then(() => assert.fail('the call was not refused'), (err: Error) => err.message);
const accepted = <T>(call: Promise<T>): Promise<T> => call.catch((err: Error) => assert.fail(`refused: ${err.message}`));
const inZone = (zone: string) => (name: string, clock: string) => `${name};TZID=${zone}:${clock}`;
const [tokyo, newYork] = ['Asia/Tokyo', 'America/New_York'].map(inZone);

/** What a block says of when it is, and its number. */
const timesOf = (block: string[]) => ['RECURRENCE-ID', 'DTSTART', 'DTEND', 'DURATION', 'RRULE', 'EXDATE', 'SEQUENCE'].flatMap(name => property(block, name) ?? []);

/** Makes a change that must be accepted and written once; the blocks sent, and the result in words. */
async function change(blocks: string[][], fields: UpdateEventFields) {
  const { client, writes } = makeSeriesServer(record(blocks), { starts: [] });
  const result = await accepted(client.updateCalendarEvent(UID, { timeZone: 'floating', ...fields }));
  assert.equal(result.unconfirmed, undefined);
  assert.equal(writes.length, 1);
  const body = writes[0].body!.join('\r\n');
  return { result, body, sent: eventBlocks(body), times: eventBlocks(body).map(timesOf), text: updateCalendarEventContent(result, '')[0].text };
}

/** The whole refusal of a change that must write nothing. */
async function refusal(blocks: string[][], fields: UpdateEventFields): Promise<string> {
  const { client, writes } = makeSeriesServer(record(blocks), { starts: [] });
  const message = await messageOf(client.updateCalendarEvent(UID, { timeZone: 'floating', ...fields }));
  assert.deepEqual(writes, []);
  return message;
}

describe('an event that does not repeat, put on floating time', () => {
  const once = (...times: string[]) => vevent(...times, 'SUMMARY:Once', 'SEQUENCE:3');
  const zoned = once(at('DTSTART', '20270107T190000'), at('DTEND', '20270107T200000'));
  const both = { start: '2027-01-07T19:00:00', end: '2027-01-07T20:00:00' };
  const floating = ['DTSTART:20270107T190000', 'DTEND:20270107T200000', 'SEQUENCE:4'];

  it('is stored at the clocks given with no zone, whatever it was stored in', async () => {
    const forms: Array<[string, string[]]> = [
      ['a named zone', zoned],
      ['two zones', once(at('DTSTART', '20270107T190000'), tokyo('DTEND', '20270107T200000'))],
      ['UTC', once('DTSTART:20270107T080000Z', 'DTEND:20270107T090000Z')],
      ['all-day', once('DTSTART;VALUE=DATE:20270107', 'DTEND;VALUE=DATE:20270108')],
      ['a start with no zone and an end in one', once('DTSTART:20270107T190000', at('DTEND', '20270107T200000'))],
      ['a length', once(at('DTSTART', '20270107T190000'), 'DURATION:PT3H')],
    ];
    for (const [name, stored] of forms) {
      const { times, body, result } = await change([stored], both);
      assert.deepEqual(times, [floating], name);
      assert.ok(!body.includes('VTIMEZONE'), name);
      assert.deepEqual([result.start?.kind, result.end?.kind], ['floating', 'floating'], name);
    }
  });

  it('keeps the clocks it has where none are given', async () => {
    const forms: Array<[string, string[], string[]]> = [
      ['a named zone', zoned, floating],
      ['two zones, each at its own clock', once(at('DTSTART', '20270107T130000'), tokyo('DTEND', '20270107T190000')), ['DTSTART:20270107T130000', 'DTEND:20270107T190000', 'SEQUENCE:4']],
      ['UTC, at the clock of the configured zone', once('DTSTART:20270107T080000Z', 'DTEND:20270107T090000Z'), floating],
      ['a zone other than the configured one', once(newYork('DTSTART', '20270107T190000'), newYork('DTEND', '20270107T200000')), floating],
      ['a zone this server does not know', once(inZone('Probe/Unlisted')('DTSTART', '20270107T190000'), inZone('Probe/Unlisted')('DTEND', '20270107T200000')), floating],
      ['a start with no zone and an end in one', once('DTSTART:20270107T190000', at('DTEND', '20270107T200000')), floating],
      ['a length', once(at('DTSTART', '20270107T190000'), 'DURATION:PT1H'), ['DTSTART:20270107T190000', 'DURATION:PT1H', 'SEQUENCE:4']],
      ['no length', once(at('DTSTART', '20270107T190000'), at('DTEND', '20270107T190000')), ['DTSTART:20270107T190000', 'DTEND:20270107T190000', 'SEQUENCE:4']],
    ];
    for (const [name, stored, times] of forms) assert.deepEqual((await change([stored], {})).times, [times], name);
  });

  it('has its guests\' answers reset', async () => {
    const guest = 'ATTENDEE;PARTSTAT=ACCEPTED:mailto:guest@example.com';
    const { result, sent } = await change([[...zoned.slice(0, -1), 'ORGANIZER:mailto:owner@example.com', guest, 'END:VEVENT']], { notify: false });
    assert.equal(result.scheduling?.answersReset, 1);
    assert.match(property(sent[0], 'ATTENDEE')!, /PARTSTAT=NEEDS-ACTION/);
  });

  it('is made to repeat in the same call', async () => {
    const { times } = await change([once(at('DTSTART', '20270107T190000'), at('DTEND', '20270108T110000'))], { recurrenceRule: { frequency: 'weekly' } });
    assert.deepEqual(times, [['DTSTART:20270107T190000', 'DURATION:PT16H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:4']]);
    const utc = await change([once('DTSTART:20270107T080000Z', 'DTEND:20270107T090000Z')], { recurrenceRule: { frequency: 'weekly' } });
    assert.deepEqual(utc.times, [['DTSTART:20270107T190000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:4']]);
  });

  it('is refused with one of the two times, a Z or an offset, dates, or no clock to keep', async () => {
    for (const [passed, other] of [['start', 'end'], ['end', 'start']] as const) {
      assert.equal(await refusal([zoned], { [passed]: both[passed] }),
        `timeZone "floating" takes the time zone off the start and the end together, and ${passed} was passed without ${other}. Pass both, as plain clock times, or neither, to keep the clock times the event has. Nothing was changed.`);
    }
    const mixed = once('DTSTART:20270107T190000', at('DTEND', '20270107T200000'));
    assert.match(await refusal([mixed], { start: both.start }), /start was passed without end/);
    for (const end of ['2027-01-07T20:00:00Z', '2027-01-07T20:00:00+11:00']) {
      assert.equal(await refusal([zoned], { ...both, end }),
        `timeZone "floating" cannot be combined with an end that carries Z or a UTC offset ("${end}"): that is a moment, and a time with no time zone is only a clock time. Pass start and end as plain clock times, with no Z and no offset. Nothing was changed.`);
    }
    assert.match(await refusal([zoned], { start: '2027-01-07', end: '2027-01-08' }), /^timeZone cannot be combined with a date-only start \("2027-01-07"\)/);
    assert.equal(await refusal([once('DTSTART;VALUE=DATE:20270107')], {}),
      'timeZone "floating" was passed with no times, and this event is all-day, so it has no clock times to keep. Pass both start and end, as plain clock times. Nothing was changed.');
    assert.equal(await refusal([once(at('DTSTART', '20270107T250000'))], {}),
      'timeZone "floating" was passed with no times, and the stored start cannot be read, so there is no clock time to keep. Pass both start and end, as plain clock times. Nothing was changed.');
  });

  it('is left as it is where it has no zone already, and takes one time then', async () => {
    const stored = once(...floating.slice(0, 2));
    assert.deepEqual((await change([stored], { title: 'New' })).times, [[...floating.slice(0, 2), 'SEQUENCE:3']]);
    assert.deepEqual((await change([stored], { end: '2027-01-07T21:00:00' })).times, [['DTSTART:20270107T190000', 'DTEND:20270107T210000', 'SEQUENCE:3']]);
    assert.match(await refusal([stored], { start: '2027-01-07T08:00:00Z' }), /cannot be combined with a start that carries Z/);
  });
});

describe('a whole series put on floating time', () => {
  const HOUR = 'DURATION:PT1H';
  const series = (start: string, rule: string, ...lines: string[]) => vevent(start, HOUR, `RRULE:${rule}`, ...lines, 'SUMMARY:Planning', 'SEQUENCE:3');
  const own = (name: string, start: string, ...lines: string[]) => vevent(name, start, ...(lines.length ? lines : [HOUR]), 'SUMMARY:Offsite', 'SEQUENCE:3');
  const all = (blocks: string[][], fields: UpdateEventFields = {}) => change(blocks, { series: true, ...fields });
  const refusesAll = (blocks: string[][], fields: UpdateEventFields = {}) => refusal(blocks, { series: true, ...fields });
  const [brisbane, utc] = [inZone('Australia/Brisbane'), (name: string, clock: string) => `${name}:${clock}Z`];
  const plain = (name: string, clock: string) => `${name}:${clock}`;

  it('is stored at its own clock with no zone, its rule as it was and its number raised (M4)', async () => {
    const { times, body, result } = await all([series(at('DTSTART', '20270107T130000'), 'FREQ=WEEKLY')]);
    assert.deepEqual(times, [['DTSTART:20270107T130000', HOUR, 'RRULE:FREQ=WEEKLY', 'SEQUENCE:4']]);
    assert.ok(!body.includes('VTIMEZONE'));
    assert.deepEqual(result.start, { kind: 'floating', time: '2027-01-07T13:00:00' });
  });

  it('takes the zone off what is in the series\' own, and leaves an occurrence in another where it is (M6, M10)', async () => {
    // Tokyo is an hour behind Brisbane, so 12:00 there is the series' own moment.
    for (const start of [tokyo('DTSTART', '20270128T150000'), tokyo('DTSTART', '20270128T120000'), plain('DTSTART', '20270128T130000'), tokyo('DTSTART', '20270128T130000')]) {
      const { times } = await all([
        series(brisbane('DTSTART', '20270107T130000'), 'FREQ=WEEKLY', brisbane('EXDATE', '20270114T130000')),
        own(brisbane('RECURRENCE-ID', '20270121T130000'), brisbane('DTSTART', '20270121T150000')), own(brisbane('RECURRENCE-ID', '20270128T130000'), start),
      ]);
      assert.deepEqual(times, [
        ['DTSTART:20270107T130000', HOUR, 'RRULE:FREQ=WEEKLY', 'EXDATE:20270114T130000', 'SEQUENCE:4'],
        ['RECURRENCE-ID:20270121T130000', 'DTSTART:20270121T150000', HOUR, 'SEQUENCE:4'], ['RECURRENCE-ID:20270128T130000', start, HOUR, 'SEQUENCE:4'],
      ], start);
    }
  });

  it('has the guests\' answers reset on every block, one left as stored included (M6, M10, M22)', async () => {
    const guests = ['ORGANIZER:mailto:owner@example.com', 'ATTENDEE;PARTSTAT=ACCEPTED:mailto:guest@example.com'];
    const stored = [
      series(at('DTSTART', '20270107T130000'), 'FREQ=WEEKLY', ...guests), own(at('RECURRENCE-ID', '20270121T130000'), at('DTSTART', '20270121T150000'), HOUR, ...guests),
      own(at('RECURRENCE-ID', '20270128T130000'), tokyo('DTSTART', '20270128T150000'), HOUR, ...guests),
    ];
    for (const fields of [{}, { start: '2027-01-07T14:00:00', end: '2027-01-07T15:00:00' }]) {
      const { sent } = await all(stored, { ...fields, notify: false });
      assert.deepEqual(sent.map(block => /PARTSTAT=([A-Z-]+)/.exec(property(block, 'ATTENDEE')!)?.[1]), ['NEEDS-ACTION', 'NEEDS-ACTION', 'NEEDS-ACTION']);
    }
  });

  it('takes along, with a new clock or date, an occurrence at its digits in any zone (M22, M23)', async () => {
    const stored = [
      series(at('DTSTART', '20270107T113000'), 'FREQ=WEEKLY', at('EXDATE', '20270114T113000')),
      own(at('RECURRENCE-ID', '20270121T113000'), at('DTSTART', '20270121T140000')), own(at('RECURRENCE-ID', '20270128T113000'), tokyo('DTSTART', '20270128T113000')),
      own(at('RECURRENCE-ID', '20270204T113000'), plain('DTSTART', '20270204T113000')), own(at('RECURRENCE-ID', '20270211T113000'), at('DTSTART', '20270211T113000')),
      own(at('RECURRENCE-ID', '20270218T113000'), tokyo('DTSTART', '20270218T093000')),
    ];
    const starts = ({ times }: Awaited<ReturnType<typeof all>>) => times.map(lines => lines.filter(line => /^(DTSTART|EXDATE|RECURRENCE)/.test(line)));
    assert.deepEqual(starts(await all(stored, { start: '2027-01-07T13:00:00', end: '2027-01-07T14:00:00' })), [
      ['DTSTART:20270107T130000', 'EXDATE:20270114T130000'],
      ['RECURRENCE-ID:20270121T130000', 'DTSTART:20270121T140000'], ['RECURRENCE-ID:20270128T130000', tokyo('DTSTART', '20270128T130000')],
      ['RECURRENCE-ID:20270204T130000', 'DTSTART:20270204T130000'], ['RECURRENCE-ID:20270211T130000', 'DTSTART:20270211T130000'],
      ['RECURRENCE-ID:20270218T130000', tokyo('DTSTART', '20270218T093000')],
    ]);
    assert.deepEqual(starts(await all(stored, { start: '2027-01-08T11:30:00', end: '2027-01-08T12:30:00', moveSeriesTo: true })), [
      ['DTSTART:20270108T113000', 'EXDATE:20270115T113000'],
      ['RECURRENCE-ID:20270122T113000', 'DTSTART:20270121T140000'], ['RECURRENCE-ID:20270129T113000', tokyo('DTSTART', '20270129T113000')],
      ['RECURRENCE-ID:20270205T113000', 'DTSTART:20270205T113000'], ['RECURRENCE-ID:20270212T113000', 'DTSTART:20270212T113000'],
      ['RECURRENCE-ID:20270219T113000', tokyo('DTSTART', '20270218T093000')],
    ]);
  });

  it('keeps the digits of an occurrence stored at the later clock of an hour its zone skips', async () => {
    // Sydney's clocks go from 2:00 to 3:00 on 3 October 2027.
    for (const name of ['20271003T023000', '20271003T033000']) {
      const { times } = await all([series(at('DTSTART', '20270926T023000'), 'FREQ=WEEKLY'), own(at('RECURRENCE-ID', name), at('DTSTART', '20271003T033000'))]);
      assert.deepEqual(times[1].slice(0, 2), ['RECURRENCE-ID:20271003T023000', 'DTSTART:20271003T033000'], name);
    }
  });

  it('leaves an occurrence in UTC as it is stored, its name in UTC becoming the series\' clock (M33)', async () => {
    // 13:00 in Sydney in January is 02:00 in UTC.
    for (const clock of ['020000', '130000', '050000']) {
      const { times } = await all([series(at('DTSTART', '20270107T130000'), 'FREQ=WEEKLY'), own(utc('RECURRENCE-ID', '20270121T020000'), utc('DTSTART', `20270121T${clock}`))]);
      assert.deepEqual(times[1].slice(0, 2), ['RECURRENCE-ID:20270121T130000', `DTSTART:20270121T${clock}Z`]);
    }
  });

  it('keeps the UTC clock of a series stored in UTC, and of its occurrences in UTC (M9b, M42)', async () => {
    const { times } = await all([
      series(utc('DTSTART', '20270107T020000'), 'FREQ=WEEKLY'), own(utc('RECURRENCE-ID', '20270121T020000'), utc('DTSTART', '20270121T040000')),
      own(utc('RECURRENCE-ID', '20270128T020000'), plain('DTSTART', '20270128T080000')),
    ]);
    assert.deepEqual(times.map(lines => lines.slice(0, 2)), [
      ['DTSTART:20270107T020000', HOUR], ['RECURRENCE-ID:20270121T020000', 'DTSTART:20270121T040000'], ['RECURRENCE-ID:20270128T020000', 'DTSTART:20270128T080000'],
    ]);
  });

  it('says which deleted day of a series stored in UTC comes back with a later date, by its day in UTC', async () => {
    // 20:00 in UTC on 14 January, the last day, is the morning of the 15th in Sydney.
    const { result } = await all([series(utc('DTSTART', '20270107T200000'), 'FREQ=DAILY;UNTIL=20270114T200000Z', utc('EXDATE', '20270114T200000'))],
      { start: '2027-01-08T20:00:00', end: '2027-01-08T21:00:00', moveSeriesTo: true });
    assert.deepEqual(result.series?.move?.undeleted, ['2027-01-15T07:00:00']);
  });

  describe('from a zone this server cannot resolve', () => {
    const probe = inZone('Probe/Unlisted');
    const ended = (start: string, end: string, ...lines: string[]) => vevent(start, end, ...lines, 'SUMMARY:Planning', 'SEQUENCE:3');
    const master = (...lines: string[]) => ended(probe('DTSTART', '20270107T130000'), probe('DTEND', '20270107T140000'), 'RRULE:FREQ=WEEKLY;COUNT=9', ...lines);

    it('is stored by the clocks as they are, each with its length (M34)', async () => {
      const name = (clock: string) => probe('RECURRENCE-ID', clock);
      const { times, result } = await all([
        master(probe('EXDATE', '20270114T130000')), ended(name('20270121T130000'), probe('DTSTART', '20270121T150000'), probe('DTEND', '20270121T173000')),
        ended(name('20270128T130000'), probe('DTSTART', '20270128T130000'), probe('DTEND', '20270128T140000')),
      ], { end: '2027-01-07T13:30:00', start: '2027-01-07T13:00:00' });
      assert.deepEqual(times, [
        ['DTSTART:20270107T130000', 'DURATION:PT30M', 'RRULE:FREQ=WEEKLY;COUNT=9', 'EXDATE:20270114T130000', 'SEQUENCE:4'],
        ['RECURRENCE-ID:20270121T130000', 'DTSTART:20270121T150000', 'DURATION:PT2H30M', 'SEQUENCE:4'],
        ['RECURRENCE-ID:20270128T130000', 'DTSTART:20270128T130000', 'DURATION:PT30M', 'SEQUENCE:4'],
      ]);
      assert.deepEqual(result.series?.length, { before: '1 hour', after: '30 minutes', keepOwn: 1 });
      const plainly = await all([master(probe('EXDATE', '20270114T130000')), ended(name('20270121T130000'), probe('DTSTART', '20270121T150000'), probe('DTEND', '20270121T173000'))]);
      assert.deepEqual(plainly.times, [
        ['DTSTART:20270107T130000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=9', 'EXDATE:20270114T130000', 'SEQUENCE:4'],
        ['RECURRENCE-ID:20270121T130000', 'DTSTART:20270121T150000', 'DURATION:PT2H30M', 'SEQUENCE:4'],
      ]);
      assert.equal(plainly.result.series?.length, undefined);
    });

    it('is refused where an end or a name would have to be converted', async () => {
      const why = /its times are in time zone "Probe\/Unlisted", which this server cannot resolve\. Nothing was changed\.$/;
      const until = master().map(line => line.replace('COUNT=9', 'UNTIL=20270301T080000Z'));
      assert.match(await refusesAll([until]), why);
      assert.match(await refusesAll([master(utc('EXDATE', '20270114T080000'))]), why);
      assert.match(await refusesAll([master(), ended(utc('RECURRENCE-ID', '20270114T080000'), probe('DTSTART', '20270114T150000'), HOUR)]), why);
    });
  });

  it('is made where its rule cannot be stepped, saying nothing of starts it could not check (M35, M45)', async () => {
    for (const rule of ['FREQ=MONTHLY;BYMONTHDAY=1,3', 'FREQ=DAILY;BYHOUR=13,16']) {
      const { times, result } = await all([series(at('DTSTART', '20270101T130000'), rule), own(at('RECURRENCE-ID', '20270103T130000'), at('DTSTART', '20270103T150000'))]);
      assert.deepEqual(times.map(lines => lines.slice(0, 3)), [['DTSTART:20270101T130000', HOUR, `RRULE:${rule}`], ['RECURRENCE-ID:20270103T130000', 'DTSTART:20270103T150000', HOUR]]);
      assert.equal(result.series?.sharedStarts, undefined);
    }
    const hours = series(at('DTSTART', '20270101T130000'), 'FREQ=DAILY;BYHOUR=13,16');
    assert.match(await refusesAll([hours], { start: '2027-01-01T14:00:00', end: '2027-01-01T15:00:00' }), /its repeat rule sets times of day of its own/);
  });

  it('is refused where its rule cannot be stepped and might give one the start an edited occurrence keeps', async () => {
    const [monthly, name] = ['FREQ=MONTHLY;BYMONTHDAY=1,3,14', at('RECURRENCE-ID', '20270103T130000')];
    const sydney = series(at('DTSTART', '20270101T130000'), monthly);
    // On floating time the calendar server places the series' 13:00 on the 14th at 13:00 UTC, which is 22:00 in Tokyo.
    for (const start of [utc('DTSTART', '20270114T130000'), tokyo('DTSTART', '20270114T220000'), plain('DTSTART', '20270114T130000')]) {
      assert.match(await refusesAll([sydney, own(name, start)]), /its repeat rule is not one this server can step through, and the edited occurrence of 2027-01-03T13:00:00 has a start of its own, so whether the move would leave it and another occurrence on one start cannot be checked\. Pass recurrenceRule too/, start);
    }
    const hours = (rule: string, start: string) => [series(at('DTSTART', '20270101T130000'), rule), own(name, start)];
    for (const [rule, start] of [['FREQ=DAILY;BYHOUR=13,16', utc('DTSTART', '20270114T160000')], ['FREQ=HOURLY;INTERVAL=5', utc('DTSTART', '20270114T080000')]]) {
      assert.match(await refusesAll(hours(rule, start)), /cannot be checked/, rule);
    }
    // At another time of day, or before the series, no occurrence of it can start with this one.
    for (const [rule, start] of [[monthly, utc('DTSTART', '20270114T020000')], [monthly, utc('DTSTART', '20261214T130000')], ['FREQ=DAILY;BYHOUR=13,16', utc('DTSTART', '20270114T140000')], ['FREQ=HOURLY;INTERVAL=5', utc('DTSTART', '20270114T083000')]]) {
      assert.equal((await all(hours(rule, start))).times[1][1], start);
    }
    // One in the series' own zone goes on floating time with it, so nothing passes it.
    assert.equal((await all(hours(monthly, at('DTSTART', '20270120T130000')))).times[1][1], 'DTSTART:20270120T130000');
    // From UTC to floating the server places the series where it was.
    assert.equal((await all([series(utc('DTSTART', '20270101T130000'), monthly), own(utc('RECURRENCE-ID', '20270103T130000'), tokyo('DTSTART', '20270114T220000'))])).times.length, 2);
  });

  it('leaves an all-day occurrence as stored under a name that follows (M37, M44)', async () => {
    const stored = [series(at('DTSTART', '20270107T130000'), 'FREQ=WEEKLY'), own(at('RECURRENCE-ID', '20270121T130000'), 'DTSTART;VALUE=DATE:20270121', 'DURATION:P1D')];
    for (const [fields, clock] of [[{}, 'T130000'], [{ start: '2027-01-07T15:00:00', end: '2027-01-07T16:00:00' }, 'T150000']] as const) {
      const { times } = await all(stored, fields);
      assert.deepEqual(times, [[`DTSTART:20270107${clock}`, HOUR, 'RRULE:FREQ=WEEKLY', 'SEQUENCE:4'], [`RECURRENCE-ID:20270121${clock}`, 'DTSTART;VALUE=DATE:20270121', 'DURATION:P1D', 'SEQUENCE:4']]);
    }
    const floating = [series('DTSTART:20270107T130000', 'FREQ=WEEKLY'), own('RECURRENCE-ID:20270121T130000', 'DTSTART;VALUE=DATE:20270121', 'DURATION:P1D')];
    const moved = await all(floating, { start: '2027-01-07T15:00:00', timeZone: undefined });
    assert.deepEqual(moved.times.map(lines => lines.slice(0, 2)), [['DTSTART:20270107T150000', HOUR], ['RECURRENCE-ID:20270121T150000', 'DTSTART;VALUE=DATE:20270121']]);
  });

  describe('from all-day', () => {
    const day = (name: string, date: string) => `${name};VALUE=DATE:${date}`;
    const DAY = 'DURATION:P1D';
    const days = (rule = 'FREQ=DAILY') => vevent(day('DTSTART', '20270107'), DAY, `RRULE:${rule}`, 'SUMMARY:Planning', 'SEQUENCE:3', 'TRANSP:TRANSPARENT');
    const nine = { start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00' };

    it('gives each occurrence the clock it had, or the series\', or midnight, and the new length (M12, M30)', async () => {
      const { times, sent } = await all([
        days(), own(day('RECURRENCE-ID', '20270109'), day('DTSTART', '20270109'), DAY),
        own(day('RECURRENCE-ID', '20270110'), plain('DTSTART', '20270110T140000'), DAY, 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE'),
        own(day('RECURRENCE-ID', '20270111'), day('DTSTART', '20270113'), DAY),
      ], nine);
      assert.deepEqual(times, [
        ['DTSTART:20270107T090000', HOUR, 'RRULE:FREQ=DAILY', 'SEQUENCE:4'], ['RECURRENCE-ID:20270109T090000', 'DTSTART:20270109T090000', HOUR, 'SEQUENCE:4'],
        ['RECURRENCE-ID:20270110T090000', 'DTSTART:20270110T140000', HOUR, 'SEQUENCE:4'], ['RECURRENCE-ID:20270111T090000', 'DTSTART:20270113T000000', HOUR, 'SEQUENCE:4'],
      ]);
      assert.equal(property(sent[1], 'SUMMARY'), 'SUMMARY:Offsite');
    });

    it('leaves an occurrence with a time in a zone as stored, under a name at the new clock (M47)', async () => {
      const alarm = ['BEGIN:VALARM', 'UID:alarm-1', 'TRIGGER;RELATED=START:-PT15M', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
      const timed = own(day('RECURRENCE-ID', '20270109'), at('DTSTART', '20270109T100000'), at('DTEND', '20270109T110000'), 'TRANSP:TRANSPARENT', ...alarm);
      const { sent } = await all([days(), timed], nine);
      const still = (block: string[]) => block.filter(line => !/^(RECURRENCE-ID|SEQUENCE|DTSTAMP|LAST-MODIFIED)/.test(line)).sort();
      assert.deepEqual(still(sent[1]), still(timed));
      assert.equal(property(sent[1], 'RECURRENCE-ID'), 'RECURRENCE-ID:20270109T090000');
      assert.match(await messageOf(makeSeriesServer(record([days(), timed]), { starts: [] }).client.updateCalendarEvent(UID, { series: true, ...nine, timeZone: SYDNEY })),
        /is timed, and this server does not make a series timed that has such an occurrence/);
    });

    it('is refused with no times', async () => assert.match(await refusesAll([days()]), /this event is all-day, so it has no clock times to keep/));
  });

  describe('that has an end', () => {
    const until = (lines: string[]) => lines.find(line => line.startsWith('RRULE'))!.split('UNTIL=')[1];
    const lastListed = async (stored: string[], fields: UpdateEventFields = {}) => {
      const { times, body } = await all([stored], fields);
      const { client } = makeSeriesServer(body, { starts: [] });
      const { event } = await client.getCalendarEventById(UID);
      return [until(times[0]), (event.recurrenceRule as { until?: string }).until];
    };
    /** The end as stored, then the last occurrence that a read then steps to and how many there are. */
    const endsAfter = async (stored: string[], fields: UpdateEventFields) => {
      const { times, body } = await all([stored], fields);
      const { event } = await makeSeriesServer(body, { starts: [] }).client.getCalendarEventById(UID);
      const last = lastOccurrence(event.recurrenceRule as CalendarRecurrenceRule, { start: event.start! });
      return [until(times[0]), ...(last.kind === 'last' ? [last.start, last.position] : [last.kind])];
    };

    it('keeps the end\'s clock in the zone it had, where nothing moves (M13, M28)', async () => {
      const sydney = (end: string) => series(at('DTSTART', '20270107T130000'), `FREQ=WEEKLY;UNTIL=${end}`);
      assert.deepEqual(await lastListed(sydney('20270304T125959Z')), ['20270304T235959Z', '2027-03-04T23:59:59']);
      assert.deepEqual(await lastListed(sydney('20270304T020000Z')), ['20270304T130000Z', '2027-03-04T13:00:00']);
      assert.deepEqual(await lastListed(sydney('20270304')), ['20270304T235959Z', '2027-03-04T23:59:59']);
      assert.deepEqual(await lastListed(series(newYork('DTSTART', '20270107T150000'), 'FREQ=WEEKLY;UNTIL=20270305T045959Z')), ['20270304T235959Z', '2027-03-04T23:59:59']);
      // In UTC the clock is the end's own, 23:59:59 included.
      assert.deepEqual(await lastListed(series(utc('DTSTART', '20270107T020000'), 'FREQ=WEEKLY;UNTIL=20270304T020000Z')), ['20270304T020000Z', '2027-03-04T02:00:00']);
    });

    it('ends with the last second of its date where the clock or the date moves (M17, M18, M22, M23)', async () => {
      const sydney = series(at('DTSTART', '20270107T130000'), 'FREQ=WEEKLY;UNTIL=20270304T020000Z');
      // Nine Thursdays, the last on 4 March; from the Friday after the first there are eight.
      assert.deepEqual(await endsAfter(sydney, { start: '2027-01-07T15:00:00', end: '2027-01-07T16:00:00' }), ['20270304T235959Z', '2027-03-04T15:00:00', 9]);
      assert.deepEqual(await endsAfter(sydney, { start: '2027-01-08T13:00:00', end: '2027-01-08T14:00:00', moveSeriesTo: true }), ['20270304T235959Z', '2027-02-26T13:00:00', 8]);
      // 23:59:59 in UTC is 10:59:59 the next day in Sydney.
      assert.equal((await lastListed(series(at('DTSTART', '20270107T130000'), 'FREQ=WEEKLY;UNTIL=20270303T235959Z'), { start: '2027-01-07T15:00:00', end: '2027-01-07T16:00:00' }))[0], '20270304T235959Z');
    });

    it('ends with the last second of an all-day end\'s date (M29), and keeps a count', async () => {
      const days = vevent('DTSTART;VALUE=DATE:20270107', 'DURATION:P1D', 'RRULE:FREQ=DAILY;UNTIL=20270112', 'SUMMARY:Planning', 'SEQUENCE:3');
      const nine = { start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00' };
      assert.equal((await lastListed(days, nine))[0], '20270112T235959Z');
      assert.equal((await all([series(at('DTSTART', '20270107T130000'), 'FREQ=WEEKLY;COUNT=5')])).times[0][2], 'RRULE:FREQ=WEEKLY;COUNT=5');
    });
  });

  it('refuses an occurrence that ends in another zone than the one it loses, saying what to do first (M15)', async () => {
    const two = own(at('RECURRENCE-ID', '20270121T130000'), at('DTSTART', '20270121T130000'), tokyo('DTEND', '20270121T130000'));
    assert.equal(await refusesAll([series(at('DTSTART', '20270107T130000'), 'FREQ=WEEKLY'), two]),
      'An edited occurrence of this event starts in time zone "Australia/Sydney" and ends in "Asia/Tokyo", and a repeating event keeps a length, which cannot carry the second zone. '
      + 'Put the end of the occurrence of 2027-01-21T13:00:00 in its start\'s time zone first, in a call that passes occurrence with start, end and timeZone. Nothing was changed.');
    const kept = own(at('RECURRENCE-ID', '20270121T130000'), tokyo('DTSTART', '20270121T130000'), newYork('DTEND', '20270121T000000'));
    assert.deepEqual((await all([series(at('DTSTART', '20270107T130000'), 'FREQ=WEEKLY'), kept])).times[1].slice(1, 3), [property(kept, 'DTSTART'), property(kept, 'DTEND')]);
  });

  it('says what became of the zone, of the clock where that moved, and of each edited occurrence', async () => {
    const stored = [
      series(utc('DTSTART', '20270107T020000'), 'FREQ=WEEKLY'), own(utc('RECURRENCE-ID', '20270121T020000'), tokyo('DTSTART', '20270121T020000')),
      own(utc('RECURRENCE-ID', '20270128T020000'), tokyo('DTSTART', '20270128T080000')),
    ];
    const { text } = await all(stored, { start: '2027-01-07T13:00:00', end: '2027-01-07T14:00:00' });
    assert.ok(text.includes('The first start was 2027-01-07T13:00:00. The series\' time zone changed from "UTC" to none (floating time). '
      + 'On the series\' own clock the first start moved from 2027-01-07T02:00:00 to 2027-01-07T13:00:00. '
      + '1 edited occurrence now starts at another time: the one of 2027-01-21T13:00:00 at 2027-01-21T15:00:00. '
      + '1 edited occurrence keeps its own start, which is not in the series\' old time zone: the one of 2027-01-28T13:00:00 at 2027-01-28T10:00:00. '), text);
    const unmoved = await all([series(at('DTSTART', '20270107T130000'), 'FREQ=WEEKLY')]);
    assert.ok(unmoved.text.includes('The series\' time zone changed from "Australia/Sydney" to none (floating time). Start 2027-01-07T13:00:00 (written floating, with no zone)'), unmoved.text);
    const days = vevent('DTSTART;VALUE=DATE:20270107', 'DURATION:P1D', 'RRULE:FREQ=DAILY', 'SUMMARY:Planning', 'SEQUENCE:3');
    const moved = own('RECURRENCE-ID;VALUE=DATE:20270109', 'DTSTART;VALUE=DATE:20270113', 'DURATION:P1D');
    const timed = await all([days, moved], { start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00' });
    assert.match(timed.text, /Every occurrence is now timed, on floating time\./);
    assert.match(timed.text, /1 edited occurrence now starts at midnight: the one of 2027-01-09 at 2027-01-13T00:00:00\./);
  });

  it('refuses another date on the series\' own clock, giving that clock', async () => {
    // 15:00 on 7 January in New York is the next morning in Sydney.
    assert.equal(await refusesAll([series(newYork('DTSTART', '20270107T150000'), 'FREQ=WEEKLY')], { start: '2027-01-08T07:00:00', end: '2027-01-08T08:00:00' }),
      '"Planning" is a repeating event, but all of it cannot be changed here in one call: its first occurrence starts at 2027-01-08T07:00:00, which is 2027-01-07T15:00:00 on the clock of "America/New_York", and the start passed is on another date than that. '
      + 'To put the series on floating time where it is, pass that clock time as start, or neither start nor end; to move every occurrence by those days too, pass moveSeriesTo: true as well; to change one occurrence, pass occurrence instead of series. Nothing was changed.');
    assert.match(await refusesAll([series(utc('DTSTART', '20270107T200000'), 'FREQ=WEEKLY')], { start: '2027-01-08T07:00:00', end: '2027-01-08T08:00:00' }),
      /: its first occurrence starts at 2027-01-08T07:00:00, which is 2027-01-07T20:00:00 on the clock of UTC, and the start passed is on another date than that\. /);
  });

  it('is one event at the same clock where the call stops it repeating (M19)', async () => {
    const { times } = await all([series(at('DTSTART', '20270107T130000'), 'FREQ=WEEKLY')], { clearFields: ['recurrenceRule'] });
    assert.deepEqual(times, [['DTSTART:20270107T130000', HOUR, 'SEQUENCE:4']]);
  });
});

describe('one occurrence and every later one put on floating time', () => {
  const HOUR = 'DURATION:PT1H';
  const starts = Array.from({ length: 12 }, (_, i) => `${new Date(Date.UTC(2027, 0, 7 + 7 * i)).toISOString().slice(0, 10).replace(/-/g, '')}T130000`);
  const own = (name: string, start: string) => vevent(name, start, HOUR, 'SUMMARY:Offsite', 'SEQUENCE:3');
  const series = (rule: string, ...lines: string[]) => vevent(at('DTSTART', '20270107T130000'), HOUR, `RRULE:${rule}`, ...lines, 'SUMMARY:Planning', 'SEQUENCE:3');
  async function split(blocks: string[][], fields: UpdateEventFields = {}) {
    const { client, writes } = makeSeriesServer(record(blocks), { starts });
    const result = await accepted(client.updateCalendarEvent(UID, { fromOccurrence: '2027-01-28T13:00:00', timeZone: 'floating', ...fields }));
    assert.equal(result.unconfirmed, undefined);
    assert.deepEqual(writes.map(({ method }) => method), ['create', 'update']);
    const [later, original] = writes.map(({ body }) => eventBlocks(body!.join('\r\n')));
    return { result, later, original: original.map(timesOf), text: updateCalendarEventContent(result, '')[0].text };
  }

  it('is a new series with no zone and the same rule, the original ending as any cut one does, and guests kept on both (M8)', async () => {
    const guests = ['ORGANIZER:mailto:owner@example.com', 'ATTENDEE:mailto:guest@example.com'];
    const { later, original, result } = await split([series('FREQ=WEEKLY', ...guests)], { notify: false });
    assert.deepEqual(later.map(timesOf), [['DTSTART:20270128T130000', HOUR, 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3']]);
    assert.deepEqual(later[0].filter(line => /^(ORGANIZER|ATTENDEE)/.test(line)).length, 2);
    // The last occurrence but the ones moved is on 21 January, and the original ends the day before the cut, in UTC.
    assert.deepEqual(original, [[at('DTSTART', '20270107T130000'), HOUR, 'RRULE:FREQ=WEEKLY;UNTIL=20270127T020000Z', 'SEQUENCE:4']]);
    assert.deepEqual(result.start, { kind: 'floating', time: '2027-01-28T13:00:00' });
  });

  it('takes the later edited occurrences and the end as a whole series does (M39)', async () => {
    const { later } = await split([
      series('FREQ=WEEKLY;UNTIL=20270318T125959Z', at('EXDATE', '20270304T130000')),
      own(at('RECURRENCE-ID', '20270204T130000'), at('DTSTART', '20270204T150000')), own(at('RECURRENCE-ID', '20270211T130000'), tokyo('DTSTART', '20270211T130000')),
    ]);
    assert.deepEqual(later.map(timesOf), [
      ['DTSTART:20270128T130000', HOUR, 'RRULE:FREQ=WEEKLY;UNTIL=20270318T235959Z', 'EXDATE:20270304T130000', 'SEQUENCE:3'],
      ['RECURRENCE-ID:20270204T130000', 'DTSTART:20270204T150000', HOUR, 'SEQUENCE:3'], ['RECURRENCE-ID:20270211T130000', tokyo('DTSTART', '20270211T130000'), HOUR, 'SEQUENCE:3'],
    ]);
  });

  it('says what became of the zone, and of the occurrence named only once', async () => {
    const { text } = await split([series('FREQ=WEEKLY'), own(at('RECURRENCE-ID', '20270128T130000'), tokyo('DTSTART', '20270128T150000')), own(at('RECURRENCE-ID', '20270204T130000'), tokyo('DTSTART', '20270204T150000'))]);
    assert.match(text, /time zone changed from "Australia\/Sydney" to none \(floating time\)\./);
    assert.equal(text.match(/2027-01-28T17:00:00/g)?.length ?? 0, 0, text);
    assert.match(text, /1 edited occurrence keeps its own start, which is not in the series' old time zone: the one of 2027-02-04T13:00:00 at 2027-02-04T17:00:00\./);
  });

  it('starts at the clock given, on another date too', async () => {
    const { later } = await split([series('FREQ=WEEKLY')], { start: '2027-01-29T15:00:00', end: '2027-01-29T17:00:00' });
    assert.deepEqual(later.map(timesOf), [['DTSTART:20270129T150000', 'DURATION:PT2H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3']]);
  });
});
