// Taking the time zone off an event that has one, as picking "Floating time" in the Fastmail web app does (#328).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { updateCalendarEventContent, type UpdateEventFields } from './caldav-client.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, property } from './testing/caldav-expansion.js';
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
