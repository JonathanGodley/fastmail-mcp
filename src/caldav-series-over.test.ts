// When a repeating event counts as over, to the moment, and what a write's scheduling and plan
// say of it (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { type UpdateEventFields } from './caldav-write-results.js';
import { deleteCalendarEventContent } from './caldav-write-text.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { LOGIN, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent } from './testing/caldav-series-server.js';
import { ANN, FOURTH, ORGANIZER, SERIES, SINGLE, THURSDAYS } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const HOUR = 60 * 60 * 1000;
const ruled = (block: string[], rule: string) => block.map(line => line.replace('RRULE:FREQ=WEEKLY', `RRULE:${rule}`));
const serverAt = (now: number, ...blocks: string[][]) => makeSeriesServer(record(blocks), { starts: THURSDAYS, now });
const GUESTS = inserted(SERIES, ORGANIZER, ANN);
/** Two occurrences, on 7 and 14 January, each from 9 to 10 in Sydney. */
const TWICE = ruled(GUESTS, 'FREQ=WEEKLY;COUNT=2');
const TWICE_ENDS = Date.parse('2027-01-13T23:00:00Z');

describe('a series with guests this account organises', () => {
  const deletion = async (now: number) => (await serverAt(now, TWICE).client.deleteCalendarEvent(UID, undefined, undefined, { series: true })).scheduling!.reason;
  const update = async (now: number, blocks: string[][], fields: UpdateEventFields) => (await serverAt(now, ...blocks).client.updateCalendarEvent(UID, fields)).scheduling;

  it('is over only after the moment its last occurrence ends', async () => {
    assert.equal(await deletion(TWICE_ENDS), 'mailed-guests');
    assert.equal(await deletion(TWICE_ENDS + 1), 'series-ended');
  });

  const EARLIER = { series: true, start: '2027-01-07T08:00:00', end: '2027-01-07T09:00:00' };
  it('was not over at the moment it ends, so a change that puts its end in the past is mailed', async () => {
    assert.deepEqual(await update(TWICE_ENDS, [TWICE], EARLIER), { notify: true, source: 'default', reason: 'was-running', role: 'organised', answersReset: 1 });
    assert.equal((await update(TWICE_ENDS + 1, [TWICE], EARLIER))!.reason, 'series-ended');
  });

  it('with no guest the server mails, such a change says that and not that it was running', async () => {
    const silent = TWICE.map(line => (line === ANN ? 'ATTENDEE;SCHEDULE-AGENT=NONE:mailto:ann@example.com' : line));
    assert.deepEqual(await update(TWICE_ENDS, [silent], EARLIER), { notify: false, source: 'default', reason: 'no-mailed-guests', role: 'organised' });
  });

  it('with no guests, one that a repeat rule leaves in the past says nothing of mail', async () => {
    const now = Date.parse('2027-01-06T22:30:00Z');
    const { writes, client } = serverAt(now, SINGLE);
    const result = await client.updateCalendarEvent(UID, { recurrenceRule: { frequency: 'weekly', count: 1 }, start: '2027-01-07T08:00:00', end: '2027-01-07T09:00:00' });
    assert.equal(writes.length, 1);
    assert.equal(result.scheduling, undefined);
  });

  it('cut in two, is over when the later part is', async () => {
    const now = Date.parse('2027-01-26T00:00:00Z');
    const { scheduling } = await serverAt(now, ruled(GUESTS, 'FREQ=WEEKLY;COUNT=8')).client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, title: 'New' });
    assert.equal(scheduling!.reason, 'mailed-guests');
  });

  it('whose stored start is on a day or at a time that does not exist has no occurrence to delete', async () => {
    for (const start of ['20261307T010000Z', '20270230T010000Z', '20270107T250000Z', '20261307T010000', '20270107T016000', at('', '20261307T010000')]) {
      const line = start.startsWith(';') ? `DTSTART${start}` : `DTSTART:${start}`;
      const block = GUESTS.filter(l => !l.startsWith('EXDATE')).flatMap(l => (l.startsWith('DTSTART') ? [line] : l.startsWith('DURATION') ? ['DTEND:20270107T020000Z'] : [l]));
      const { client, writes } = makeSeriesServer(record([block]), { starts: ['20270107T010000Z', '20270114T010000Z', '20270121T010000Z'] });
      const refused = { message: '"Planning" is a repeating event, but one occurrence of it cannot be deleted here: its start cannot be read. Nothing was deleted.' };
      for (const occurrence of ['2027-01-14T01:00:00Z', '2027-01-14T12:00:00']) {
        await assert.rejects(client.planCalendarDelete(UID, undefined, undefined, occurrence), refused, line);
        await assert.rejects(client.deleteCalendarEvent(UID, occurrence), refused, line);
      }
      assert.deepEqual(writes, []);
    }
  });

  it('with no end, is planned as one that has not ended and has no end known, whole or cut in two', async () => {
    for (const scope of [{ series: true }, { fromOccurrence: FOURTH }]) {
      const { ended, endKnown } = await serverAt(0, GUESTS).client.planCalendarUpdate(UID, { ...scope, title: 'New' });
      assert.deepEqual({ ended, endKnown }, { ended: false, endKnown: false });
    }
  });
});

describe('deleting a repeating invitation that is answered', () => {
  const BOSS = 'ORGANIZER:mailto:boss@example.invalid';
  const OWN = `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${LOGIN}`;
  const invited = (rule: string) => inserted(ruled(SERIES, rule), BOSS, OWN);
  /** A rule whose occurrences this server does not step, on 7 January and up to 4 February, the end first. */
  const UNSTEPPED = 'UNTIL=20270204T000000Z;FREQ=WEEKLY;BYDAY=TH;BYSETPOS=1';
  /** What an end that can only be bounded counts as: two days past the date, the widest offset from UTC, and an occurrence's length. */
  const boundWith = (hours: number) => Date.parse('2027-02-06T14:00:00Z') + hours * HOUR;
  const deletion = async (now: number, ...blocks: string[][]) => (await serverAt(now, ...blocks).client.deleteCalendarEvent(UID, undefined, undefined, { series: true }));
  const reason = async (...args: Parameters<typeof deletion>) => (await deletion(...args)).scheduling!.reason;

  it('goes by the last occurrence where that is known, as soon as it is over', async () => {
    assert.equal(await reason(TWICE_ENDS + HOUR, invited('FREQ=WEEKLY;COUNT=2')), 'series-ended');
  });

  it('with an end that cannot be worked out, says so once the occurrences known are over', async () => {
    const firstEnds = Date.parse('2027-01-06T23:00:00Z');
    assert.equal(await reason(firstEnds, invited(UNSTEPPED)), 'answered');
    const { scheduling, ...result } = await deletion(firstEnds + 1, invited(UNSTEPPED));
    assert.equal(scheduling!.reason, 'answered-end-unknown');
    assert.match(deleteCalendarEventContent({ ...result, scheduling }, '')[0].text,
      /Scheduling was left on, by default, because you have answered this invitation, and whether its last occurrence has ended cannot be told: the calendar server decides/);
  });

  it('is over only after the latest moment that end could be', async () => {
    assert.equal(await reason(boundWith(1), invited(UNSTEPPED)), 'answered-end-unknown');
    assert.equal(await reason(boundWith(1) + 1, invited(UNSTEPPED)), 'series-ended');
  });

  it('counts the longest occurrence towards that moment', async () => {
    const long = vevent(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '20270114T090000'), 'DURATION:PT72H', 'SUMMARY:Planning', 'SEQUENCE:3', BOSS, OWN);
    assert.equal(await reason(boundWith(72), invited(UNSTEPPED), long), 'answered-end-unknown');
    assert.equal(await reason(boundWith(72) + 1, invited(UNSTEPPED), long), 'series-ended');
  });

  it('in a time zone nothing here can read, has an end that is not known', async () => {
    const elsewhere = invited('FREQ=WEEKLY;UNTIL=20270204T000000Z').map(line => line.replace(SYDNEY, 'Nowhere/Zone'));
    assert.equal(await reason(boundWith(1000), elsewhere), 'answered-end-unknown');
  });

  it('is not known where the rule\'s end date has something before it', async () => {
    assert.equal(await reason(boundWith(1000), invited('FREQ=WEEKLY;UNTIL=X20270204T000000Z')), 'answered-end-unknown');
  });

  it('with no end, is planned as one that has not ended', async () => {
    const plan = await serverAt(0, invited('FREQ=WEEKLY')).client.planCalendarDelete(UID, undefined, true);
    assert.deepEqual([plan.ended, plan.endKnown], [false, false]);
    const counted = await serverAt(0, invited('FREQ=WEEKLY;COUNT=2')).client.planCalendarDelete(UID, undefined, true);
    assert.deepEqual([counted.ended, counted.endKnown], [false, true]);
  });
});
