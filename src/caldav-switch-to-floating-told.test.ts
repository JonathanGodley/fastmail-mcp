// What a change to floating time says of itself, in its result and in the approval prompt, and the lengths it
// keeps (#328). What it stores is in caldav-switch-to-floating.test.ts.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { approvalPreview, type PreviewSources } from './approval-preview.js';
import { updateCalendarEventContent, type UpdateEventFields } from './caldav-client.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, property } from './testing/caldav-expansion.js';
import { LOGIN, SYDNEY, UID, at, makeSeriesServer, record, vevent } from './testing/caldav-series-server.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const HOUR = 'DURATION:PT1H';
const inZone = (zone: string) => (name: string, clock: string) => `${name};TZID=${zone}:${clock}`;
const [tokyo, newYork] = ['Asia/Tokyo', 'America/New_York'].map(inZone);
const GUESTS = [`ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE;PARTSTAT=ACCEPTED:mailto:guest@example.com'];

/** Makes a change that must be accepted: what the prompt said first, then the blocks sent, if any, and the result in words. */
async function change(blocks: string[][], fields: UpdateEventFields, starts: string[] = []) {
  const { client, writes } = makeSeriesServer(record(blocks), { starts });
  const given = { timeZone: 'floating', ...fields };
  const sources = { mail: assert.fail, contacts: assert.fail, tasks: assert.fail, calendar: () => client } as unknown as PreviewSources;
  const [item] = await approvalPreview({ tool: 'update_calendar_event', input: JSON.stringify({ eventId: UID, ...given }) }, sources);
  const prompt: Record<string, string> = JSON.parse(item.text).hookSpecificOutput?.updatedInput ?? {};
  assert.equal(writes.length, 0);
  const result = await client.updateCalendarEvent(UID, given).catch((err: Error) => assert.fail(`refused: ${err.message}`));
  assert.equal(result.unconfirmed, undefined);
  return { prompt, result, sent: writes.flatMap(({ body }) => eventBlocks(body!.join('\r\n'))), text: updateCalendarEventContent(result, '')[0].text };
}
const refusal = async (blocks: string[][], fields: UpdateEventFields = {}) => {
  const { client, writes } = makeSeriesServer(record(blocks), { starts: [] });
  const message = await client.updateCalendarEvent(UID, { timeZone: 'floating', ...fields }).then(() => assert.fail('the call was not refused'), (err: Error) => err.message);
  assert.equal(writes.length, 0);
  return message;
};
const once = (...times: string[]) => vevent(...times, ...GUESTS, 'SUMMARY:Once', 'SEQUENCE:3');
const weekly = (...times: string[]) => vevent(...times, 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3');
const own = (...times: string[]) => vevent(...times, 'SUMMARY:Offsite', 'SEQUENCE:3');
const plain = (name: string, clock: string) => `${name}:${clock}`;

describe('a series whose own start and end are in two zones', () => {
  it('keeps the length of an occurrence in one zone, whichever of its two lengths that is the same as (#328)', async () => {
    // From 13:00 in Sydney to 14:00 in Tokyo is three hours in January.
    const series = weekly(at('DTSTART', '20270107T130000'), tokyo('DTEND', '20270107T140000'));
    const long = own(at('RECURRENCE-ID', '20270121T130000'), at('DTSTART', '20270121T150000'), at('DTEND', '20270121T180000'));
    for (const fields of [{}, { start: '2027-01-07T13:00:00', end: '2027-01-07T14:00:00' }]) {
      const { sent, result } = await change([series, long], { series: true, ...fields });
      assert.deepEqual([property(sent[0], 'DTSTART'), property(sent[0], 'DURATION')], ['DTSTART:20270107T130000', HOUR]);
      assert.deepEqual([property(sent[1], 'DTSTART'), property(sent[1], 'DURATION') ?? property(sent[1], 'DTEND')], ['DTSTART:20270121T150000', 'DURATION:PT3H']);
      assert.deepEqual(result.series?.length, { before: '3 hours', after: '1 hour', keepOwn: 1 });
    }
  });

  it('is measured by its clocks where the start has no zone, there being no other length to state', async () => {
    const series = weekly('DTSTART:20270107T130000', at('DTEND', '20270107T140000'));
    const [same, long] = [own('RECURRENCE-ID:20270114T130000', 'DTSTART:20270114T150000', HOUR), own('RECURRENCE-ID:20270121T130000', 'DTSTART:20270121T150000', 'DURATION:PT3H')];
    const { result } = await change([series, same, long], { series: true });
    assert.equal(result.series?.length, undefined);
    const longer = await change([series, same, long], { series: true, start: '2027-01-07T13:00:00', end: '2027-01-07T15:00:00' });
    assert.deepEqual(longer.result.series?.length, { before: '1 hour', after: '2 hours', keepOwn: 1 });
    assert.deepEqual(longer.sent.map(block => property(block, 'DURATION')), ['DURATION:PT2H', 'DURATION:PT2H', 'DURATION:PT3H']);
  });
});

describe('the zone a change to floating time names', () => {
  it('is the one an end was stored in, where the start had none', async () => {
    for (const [line, zone] of [[at('DTEND', '20270107T140000'), '"Australia/Sydney"'], ['DTEND:20270107T140000Z', '"UTC"']]) {
      const { prompt, text, result } = await change([weekly('DTSTART:20270107T130000', line)], { series: true });
      assert.equal(result.series?.zone, undefined);
      assert.ok(text.includes(`The series' end was stored in time zone ${zone}, which was taken off.`), text);
      assert.equal(prompt['3_time_zone'], `the end is stored in ${zone.slice(1, -1)}, which is taken off`);
    }
  });

  it('is told from none by the stored form, also where it is named "floating"', async () => {
    const odd = inZone('floating');
    const { prompt, text } = await change([weekly(odd('DTSTART', '20270107T130000'), odd('DTEND', '20270107T140000'))], { series: true });
    assert.ok(text.includes('The series\' time zone changed from "floating" to none (floating time).'), text);
    assert.equal(prompt['3_time_zone'], 'floating, which becomes none (floating time)');
  });
});
