// Taking the time zone off one occurrence of a series, as picking "Floating time" for "This event
// only" in the Fastmail web app does (#328). The rest of the switch is in caldav-switch-to-floating.test.ts.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { type UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand, property } from './testing/caldav-expansion.js';
import { dataProp, etagProp, makeFakeCalDAVServer, makeFakeServerDAVClient, multistatus, resp } from './testing/caldav-fake-server.js';
import { scheduleAddressStubs } from './testing/caldav-mock.js';
import { CAL_URL, EVENT_URL, LOGIN, SYDNEY, UID, at, record, settledBody, vevent } from './testing/caldav-series-server.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const messageOf = (call: Promise<unknown>) => call.then(() => assert.fail('the call was not refused'), (err: Error) => err.message);
const accepted = <T>(call: Promise<T>): Promise<T> => call.catch((err: Error) => assert.fail(`refused: ${err.message}`));
const newYork = (name: string, clock: string) => `${name};TZID=America/New_York:${clock}`;
/** What a block says of when it is, and its number. */
const timesOf = (block: string[]) => ['RECURRENCE-ID', 'DTSTART', 'DTEND', 'DURATION', 'RRULE', 'SEQUENCE'].flatMap(name => property(block, name) ?? []);

describe('one occurrence put on floating time', () => {
  const HOUR = 'DURATION:PT1H';
  const DATES = Array.from({ length: 8 }, (_, i) => new Date(Date.UTC(2027, 0, 7 + 7 * i)).toISOString().slice(0, 10).replace(/-/g, ''));
  const weekly = (start: string, ...lines: string[]) => vevent(start, HOUR, 'RRULE:FREQ=WEEKLY', ...lines, 'SUMMARY:Planning', 'SEQUENCE:3');
  const own = (name: string, start: string, ...lines: string[]) => vevent(name, start, HOUR, 'SUMMARY:Offsite', 'SEQUENCE:3', ...lines);
  const SERIES = weekly(at('DTSTART', '20270107T130000'));
  const FOURTH = '2027-01-28T13:00:00';

  /** A server over one record, read through the calendar library, that lists the series' own beside an occurrence at its name's digits as Fastmail was measured to (#337). */
  function serve(blocks: string[][], clock: string) {
    const held = { href: EVENT_URL, data: record(blocks), etag: '"v0"' };
    const server = makeFakeCalDAVServer({ [CAL_URL]: [held] }, ({ expand: isExpanded, range }) => {
      if (!isExpanded) return undefined;
      // `expand` cannot place a time in a zone it does not know.
      const known = record(eventBlocks(held.data).filter(block => !block.join().includes('Probe/Unlisted')));
      const shown = expand(known, DATES.map(date => `${date}${clock}`), ...range!);
      const data = ['BEGIN:VCALENDAR', 'VERSION:2.0', ...shown.flat(), 'END:VCALENDAR'].join('\r\n');
      return { body: multistatus(shown.length === 0 ? '' : resp(new URL(EVENT_URL).pathname, etagProp(held.etag) + dataProp(data))) };
    });
    const writes: string[] = [];
    const client = new CalDAVCalendarClient({ username: LOGIN, password: 'x', now: () => Date.UTC(2026, 11, 1) });
    (client as any).client = makeFakeServerDAVClient([{ displayName: 'Personal', url: CAL_URL }], server, {
      ...scheduleAddressStubs([`mailto:${LOGIN}`]),
      updateCalendarObject: async ({ calendarObject: { data } }: { calendarObject: { data: string } }) => {
        writes.push(data);
        Object.assign(held, { data, etag: `"v${writes.length}"` });
        return { ok: true, status: 204, headers: new Headers({ etag: held.etag }) };
      },
    });
    return { client, writes };
  }
  /** Makes a change that must be accepted; the series and the block of the occurrence as sent, and the rows of its day afterwards. */
  async function switchOne(blocks: string[][], fields: UpdateEventFields, clock = 'T130000') {
    const { client, writes } = serve(blocks, clock);
    const result = await accepted(client.updateCalendarEvent(UID, { occurrence: FOURTH, timeZone: 'floating', ...fields }));
    assert.equal(result.unconfirmed, undefined);
    assert.equal(writes.length, 1);
    const sent = eventBlocks(settledBody(writes[0]).join('\r\n'));
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-01-28', '2027-01-28');
    return { result, sent, times: sent.map(timesOf), rows: events.map(e => [e.recurrenceId, e.start, e.floating]) };
  }
  const refuses = async (blocks: string[][], fields: UpdateEventFields, clock = 'T130000') => {
    const { client, writes } = serve(blocks, clock);
    const message = await messageOf(client.updateCalendarEvent(UID, { occurrence: FOURTH, timeZone: 'floating', ...fields }));
    assert.deepEqual(writes, []);
    return message;
  };

  it('is stored at its clock under the name it had, and listed once (M7)', async () => {
    for (const blocks of [[SERIES], [SERIES, own(at('RECURRENCE-ID', '20270128T130000'), at('DTSTART', '20270128T130000'))]]) {
      for (const fields of [{}, { start: FOURTH, end: '2027-01-28T14:00:00' }]) {
        const { times, rows, result } = await switchOne(blocks, fields);
        assert.deepEqual(times[0].slice(0, 3), [at('DTSTART', '20270107T130000'), HOUR, 'RRULE:FREQ=WEEKLY']);
        assert.deepEqual(times[1], [at('RECURRENCE-ID', '20270128T130000'), 'DTSTART:20270128T130000', HOUR, 'SEQUENCE:4']);
        assert.deepEqual(rows, [[FOURTH, FOURTH, true]]);
        assert.deepEqual([result.start, result.sharesStart], [{ kind: 'floating', time: FOURTH }, undefined]);
      }
    }
  });

  it('is stored at another clock, and says where another occurrence starts at that clock', async () => {
    const { times, rows, result } = await switchOne([SERIES], { start: '2027-01-28T15:00:00', end: '2027-01-28T17:00:00' });
    assert.deepEqual(times[1].slice(0, 3), [at('RECURRENCE-ID', '20270128T130000'), 'DTSTART:20270128T150000', 'DURATION:PT2H']);
    assert.deepEqual([rows, result.sharesStart], [[[FOURTH, '2027-01-28T15:00:00', true]], undefined]);
    const shared = await switchOne([SERIES], { start: '2027-02-04T13:00:00', end: '2027-02-04T14:00:00' });
    assert.equal(shared.result.sharesStart, true);
  });

  it('is taken out of its zone in a series on floating time, its name unchanged (M32)', async () => {
    const stored = [weekly('DTSTART:20270107T150000'), own('RECURRENCE-ID:20270128T150000', newYork('DTSTART', '20270128T120000'))];
    const { times, rows } = await switchOne(stored, { occurrence: '2027-01-28T15:00:00' }, 'T150000');
    assert.deepEqual(times[1], ['RECURRENCE-ID:20270128T150000', 'DTSTART:20270128T120000', HOUR, 'SEQUENCE:4']);
    assert.deepEqual(rows, [['2027-01-28T15:00:00', '2027-01-28T12:00:00', true]]);
  });

  it('keeps its UTC clock in a series stored in UTC (M40)', async () => {
    const { times, rows } = await switchOne([weekly('DTSTART:20270107T020000Z')], {}, 'T020000Z');
    assert.deepEqual(times[1], ['RECURRENCE-ID:20270128T020000Z', 'DTSTART:20270128T020000', HOUR, 'SEQUENCE:4']);
    assert.deepEqual(rows, [[FOURTH, '2027-01-28T02:00:00', true]]);
  });

  it('keeps its UTC clock where it is stored in UTC in a series in a zone (M53)', async () => {
    const stored = [
      weekly(at('DTSTART', '20270107T150000')), own(at('RECURRENCE-ID', '20270114T150000'), at('DTSTART', '20270114T160000')),
      own(at('RECURRENCE-ID', '20270128T150000'), 'DTSTART:20270128T030000Z'),
    ];
    const { times, rows } = await switchOne(stored, { occurrence: '2027-01-28T15:00:00' }, 'T150000');
    assert.deepEqual(times.map(lines => lines.at(-1)), ['SEQUENCE:4', 'SEQUENCE:4', 'SEQUENCE:4']);
    assert.deepEqual(times[2], [at('RECURRENCE-ID', '20270128T150000'), 'DTSTART:20270128T030000', HOUR, 'SEQUENCE:4']);
    assert.deepEqual(rows, [['2027-01-28T15:00:00', '2027-01-28T03:00:00', true]]);
  });

  it('has its own guests\' answers reset, and no other occurrence\'s (M7)', async () => {
    const guests = [`ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE;PARTSTAT=ACCEPTED:mailto:guest@example.com'];
    const stored = [weekly(at('DTSTART', '20270107T130000'), ...guests), own(at('RECURRENCE-ID', '20270114T130000'), at('DTSTART', '20270114T150000'), ...guests)];
    const { sent, result } = await switchOne(stored, { notify: false });
    assert.deepEqual(sent.map(block => /PARTSTAT=([A-Z-]+)/.exec(property(block, 'ATTENDEE')!)?.[1]), ['ACCEPTED', 'ACCEPTED', 'NEEDS-ACTION']);
    assert.equal(result.scheduling?.answersReset, 1);
  });

  it('is refused with one time, or with none where it is all-day', async () => {
    assert.match(await refuses([SERIES], { start: FOURTH }), /start was passed without end/);
    const days = vevent('DTSTART;VALUE=DATE:20270107', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3');
    assert.match(await refuses([days], { occurrence: '2027-01-28' }, ''), /this event is all-day, so it has no clock times to keep/);
  });

  it('is given a clock in an all-day series as a named zone gives it one', async () => {
    const days = vevent('DTSTART;VALUE=DATE:20270107', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3');
    const nine = { occurrence: '2027-01-28', start: '2027-01-28T09:00:00', end: '2027-01-28T10:00:00' };
    for (const [timeZone, start] of [['floating', 'DTSTART:20270128T090000'], [SYDNEY, at('DTSTART', '20270128T090000')]]) {
      const { times } = await switchOne([days], { ...nine, timeZone }, '');
      assert.deepEqual(times[1].slice(0, 3), ['RECURRENCE-ID;VALUE=DATE:20270128', start, HOUR], timeZone);
    }
  });

  it('is refused beside an occurrence whose start cannot be read, in a series not on floating time', async () => {
    const unread = (name: string) => own(name, 'DTSTART:20270230T130000');
    const days = vevent('DTSTART;VALUE=DATE:20270107', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3');
    const why = '"Planning" is a repeating event, but one occurrence of it cannot be changed here: it was not put on floating time, because the edited occurrence of 2027-02-11T13:00:00 has a start that cannot be read, '
      + 'and beside that one these tools could not move or delete it afterwards. Nothing was changed.';
    assert.equal(await refuses([SERIES, unread(at('RECURRENCE-ID', '20270211T130000'))], {}), why);
    const unlisted = own(at('RECURRENCE-ID', '20270211T130000'), 'DTSTART;TZID=Probe/Unlisted:20270211T130000');
    assert.equal(await refuses([SERIES, unlisted], {}), why);
    assert.equal(await refuses([weekly('DTSTART:20270107T020000Z'), unread('RECURRENCE-ID:20270211T020000Z')], {}, 'T020000Z'), why);
    assert.match(await refuses([days, unread('RECURRENCE-ID;VALUE=DATE:20270211')], { occurrence: '2027-01-28', start: '2027-01-28T09:00:00', end: '2027-01-28T10:00:00' }, ''), /these tools could not move or delete it afterwards/);
    const floating = weekly('DTSTART:20270107T130000');
    const zoned = own('RECURRENCE-ID:20270128T130000', newYork('DTSTART', '20270128T120000'));
    assert.equal((await switchOne([floating, zoned, unread('RECURRENCE-ID:20270211T130000')], {})).times[1][1], 'DTSTART:20270128T120000');
  });
});
