// An edited occurrence an hour long from the first pass of an hour daylight saving repeats (#146).
// The calendar server listed one whose stored start counts on to that hour with no length; one
// stored at the hour's own clock is taken to be listed alike, which is not measured.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { deleteCalendarEventContent, updateCalendarEventContent, type UpdateEventFields } from './caldav-client.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, property } from './testing/caldav-expansion.js';
import { LOGIN, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent, type SeriesServerOptions } from './testing/caldav-series-server.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

// Sydney goes from 3:00 back to 2:00 on Sunday 4 April 2027.
const COUNTED = at('DTSTART', '20270403T263000');
const PLAIN = at('DTSTART', '20270404T023000');
const SECOND_PASS = '2027-04-04T02:30:00+10:00';
const APRIL = '2027-04-01T09:00:00';
const THURSDAYS = ['0318', '0325', '0401', '0408', '0415', '0422', '0429'].map(day => `2027${day}T090000`);
const SERIES = vevent(at('DTSTART', '20270318T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3');
const own = (start: string, length = 'PT1H') => vevent(at('RECURRENCE-ID', '20270401T090000'), start, `DURATION:${length}`, 'SUMMARY:Offsite', 'SEQUENCE:3');
const GUEST = [`ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE;PARTSTAT=ACCEPTED:mailto:ann@example.com'];
const INVITED = ['ORGANIZER:mailto:boss@example.com', `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${LOGIN}`];

/** As measured: from the first 2:30, `DURATION:PT0S` for an hour. */
const shows: SeriesServerOptions['shows'] = blocks => blocks.map(block => (
  !block.includes('DTSTART:20270403T153000Z') ? block : block.map(line => (line === 'DTEND:20270403T163000Z' ? 'DURATION:PT0S' : line))));
const serve = (edited: string[], people: string[] = [], options: Partial<SeriesServerOptions> = {}) =>
  makeSeriesServer(record([SERIES, edited].map(block => inserted(block, ...people))), { starts: THURSDAYS, shows, ...options });
type Call = (client: ReturnType<typeof serve>['client']) => Promise<string>;
const update = (fields: UpdateEventFields): Call => async client => updateCalendarEventContent(await client.updateCalendarEvent(UID, fields), '')[0].text;
const change = (fields: UpdateEventFields) => update({ occurrence: APRIL, ...fields });
const remove: Call = async client => deleteCalendarEventContent(await client.deleteCalendarEvent(UID, APRIL), '')[0].text;
const answer: Call = async client => JSON.stringify(await client.respondToCalendarEvent(UID, 'accepted', { occurrence: APRIL }));
/** The text of the result, and the start and length the one write gives the edited occurrence. */
async function done(edited: string[], call: Call, people?: string[]) {
  const { client, writes } = serve(edited, people);
  const text = await call(client);
  assert.equal(writes.length, 1);
  assert.doesNotMatch(text, /Not (confirmed|as asked|removed)|unconfirmed/);
  const block = eventBlocks(writes[0].body!.join('\r\n')).find(b => property(b, 'RECURRENCE-ID'));
  return { text, times: block && [property(block, 'DTSTART'), property(block, 'DURATION')] };
}

describe('an edited occurrence that starts in the first pass of a repeated hour', () => {
  it('is read with its stored length', async () => {
    for (const [start, shown] of [[COUNTED, '2027-04-03T26:30:00'], [PLAIN, '2027-04-04T02:30:00']]) {
      const { event } = await serve(own(start)).client.getCalendarEventById(UID, APRIL);
      assert.deepEqual([event.start, event.end], [shown, SECOND_PASS]);
    }
  });

  it('is changed, answered and deleted, and stays as it is stored beside a change of the series', async () => {
    const AFTERNOON = [at('DTSTART', '20270405T140000'), 'DURATION:PT1H'];
    const cases: Array<[name: string, call: Call, times: string[] | undefined, people?: string[]]> = [
      ['title', change({ title: 'New' }), [COUNTED, 'DURATION:PT1H']],
      ['title, with guests', change({ title: 'New', notify: true }), [COUNTED, 'DURATION:PT1H'], GUEST],
      ['start and end', change({ start: '2027-04-05T14:00:00', end: '2027-04-05T15:00:00' }), AFTERNOON],
      ['start', change({ start: '2027-04-05T14:00:00' }), AFTERNOON],
      ['end', change({ end: '2027-04-04T04:00:00' }), [COUNTED, 'DURATION:PT2H30M']],
      ['answer', answer, [COUNTED, 'DURATION:PT1H'], INVITED],
      ['delete', remove, undefined],
      ['series, start', update({ series: true, start: '2027-03-18T10:30:00' }), [COUNTED, 'DURATION:PT1H']],
      ['series, length', update({ series: true, start: '2027-03-18T09:00:00', end: '2027-03-18T12:00:00' }), [COUNTED, 'DURATION:PT3H']],
      ['series, rule', update({ series: true, recurrenceRule: { frequency: 'weekly', interval: 2 } }), [COUNTED, 'DURATION:PT1H']],
    ];
    for (const [name, call, times, people] of cases) assert.deepEqual((await done(own(COUNTED), call, people)).times, times, name);
  });

  it('is given an end in the second pass, and the change stands', async () => {
    for (const [edited, fields, times] of [
      [own(COUNTED, 'PT2H'), { end: SECOND_PASS }, [COUNTED, 'DURATION:PT1H']],
      [own(COUNTED, 'PT0S'), { end: SECOND_PASS }, [COUNTED, 'DURATION:PT1H']],
      [own(COUNTED, 'PT2H'), { start: '2027-04-04T02:30:00', end: SECOND_PASS }, [PLAIN, 'DURATION:PT1H']],
      [own(at('DTSTART', '20270401T100000')), { start: '2027-04-04T02:30:00' }, [PLAIN, 'DURATION:PT1H']],
    ] as Array<[string[], UpdateEventFields, string[]]>) {
      for (const people of [[], GUEST]) {
        assert.deepEqual((await done(edited, change({ ...fields, ...(people.length > 0 ? { notify: true } : {}) }), people)).times, times);
      }
    }
  });

  it('is not reported as given that end where the server kept what it had', async () => {
    const drops: SeriesServerOptions['onWrite'] = () => ({ status: 204 });
    for (const length of ['PT2H', 'PT0S']) {
      const { client } = serve(own(COUNTED, length), [], { onWrite: drops });
      await assert.rejects(change({ end: SECOND_PASS })(client), { message: 'Nothing was changed: occurrence "2027-04-01T09:00:00" of "Planning" could not be changed as asked, because after the write the calendar server does not show the change on it. The series is stored as it was.' }, length);
    }
  });
});
