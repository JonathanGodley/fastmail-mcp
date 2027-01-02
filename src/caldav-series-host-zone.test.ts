// A repeating event whose times have no zone, or are stored in UTC, on a computer whose own clocks
// change: the computer's zone has no part in what is sent or said (#146).

import { after, before, it } from 'node:test';
import assert from 'node:assert/strict';
import { type UpdateEventFields } from './caldav-write-results.js';
import { updateCalendarEventContent } from './caldav-write-text.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, property } from './testing/caldav-expansion.js';
import { SYDNEY, UID, makeSeriesServer, record, vevent } from './testing/caldav-series-server.js';

const hostZone = Intl.DateTimeFormat().resolvedOptions().timeZone;
const hostTz = process.env.TZ;
let zoneBefore: string | undefined;
before(() => {
  // New York, where 2:00 to 3:00 on 14 March 2027 is skipped.
  process.env.TZ = 'America/New_York';
  assert.equal(new Date(2027, 0, 1).getTimezoneOffset(), 300, 'this computer takes the zone set here');
  zoneBefore = getDefaultTimezone();
  setDefaultTimezone(SYDNEY);
});
after(() => {
  // Deleting TZ alone leaves the process on the zone last set.
  process.env.TZ = hostZone;
  if (hostTz === undefined) delete process.env.TZ;
  else process.env.TZ = hostTz;
  setDefaultTimezone(zoneBefore);
});

const camp = (start: string, rule: string, ...lines: string[]) => vevent(`DTSTART:${start}`, 'DURATION:PT1H', `RRULE:${rule}`, 'SUMMARY:Camp', ...lines);
async function change(block: string[], fields: UpdateEventFields) {
  const { client, writes } = makeSeriesServer(record([block]), { starts: [] });
  const result = await client.updateCalendarEvent(UID, { series: true, ...fields }).catch((err: Error) => assert.fail(`refused: ${err.message}`));
  return { result, sent: eventBlocks(writes[0].body!.join('\r\n'))[0], text: updateCalendarEventContent(result, '')[0].text };
}

it('an exclusion in a zone moves with a series stored in UTC', async () => {
  const { sent } = await change(camp('20270106T220000Z', 'FREQ=WEEKLY', 'EXDATE;TZID=Asia/Tokyo:20270121T070000'), { start: '2027-01-06T23:00:00Z' });
  assert.equal(property(sent, 'EXDATE'), 'EXDATE;TZID=Asia/Tokyo:20270121T080000');
});

it('nothing is said of daylight saving for times with no zone', async () => {
  const across = await change(camp('20270313T120000', 'FREQ=WEEKLY'), { start: '2027-03-13T13:00:00', end: '2027-03-14T13:00:00' });
  assert.doesNotMatch(across.text, /daylight/);
  const [stored, start] = [camp('20270314T120000', 'FREQ=WEEKLY'), '2027-03-14T02:30:00'];
  const skipped = await change(stored, { start });
  assert.equal(property(skipped.sent, 'DTSTART'), 'DTSTART:20270314T023000');
  assert.doesNotMatch(skipped.text, /daylight|skip/);
  const plan = await makeSeriesServer(record([stored]), { starts: [] }).client.planCalendarUpdate(UID, { series: true, start });
  assert.equal(plan.skippedStart, undefined);
});

it('a deleted last occurrence whose date a moved series still has is told', async () => {
  for (const clock of ['023000', '200000']) {
    const time = `${clock.slice(0, 2)}:${clock.slice(2, 4)}:00`;
    const { result } = await change(camp(`20270107T${clock}`, 'FREQ=WEEKLY;UNTIL=20270128T235959Z', `EXDATE:20270128T${clock}`), { start: `2027-01-14T${time}`, moveSeriesTo: true });
    assert.deepEqual(result.series?.move?.undeleted, [`2027-01-28T${time}`]);
  }
});
