// A floating series with edited occurrences made all-day, whole and from one occurrence on, against
// what the Fastmail web app stored for the same change (docs/fastmail-action-availability.md,
// "Floating time"; #327).

import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { fetchCalendarObjects, type DAVClient } from 'tsdav';
import { CalDAVCalendarClient, updateCalendarEventContent } from './caldav-client.js';
import type { UpdateEventFields } from './caldav-client.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand } from './testing/caldav-expansion.js';
import { makeFakeCalDAVServer } from './testing/caldav-fake-server.js';
import { makeMockDAVClient, scheduleAddressStubs } from './testing/caldav-mock.js';

type FetchParams = Parameters<DAVClient['fetchCalendarObjects']>[0];
type PutParams = Parameters<DAVClient['updateCalendarObject']>[0];
type CreateParams = Parameters<DAVClient['createCalendarObject']>[0];

const UID = 'series-327@example.com';
const CAL_URL = 'https://caldav.example.invalid/dav/calendars/user/probe/personal/';
const EVENT_URL = `${CAL_URL}series.ics`;

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone('Australia/Sydney'); });
after(() => setDefaultTimezone(zoneBefore));

const DEFAULTS = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE';
const MARK = 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE';
const TIMED_DEFAULT = ['BEGIN:VALARM', 'UID:default-1', 'TRIGGER:-PT1H', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE', 'END:VALARM'];
const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
const vevent = (...lines: string[]) => ['BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20261225T000000Z', ...lines, 'DURATION:PT1H', 'TRANSP:OPAQUE', 'SEQUENCE:3', DEFAULTS, ...TIMED_DEFAULT, 'END:VEVENT'];
const record = (blocks: string[][]) => ['BEGIN:VCALENDAR', 'VERSION:2.0', ...blocks.flat(), 'END:VCALENDAR'].join('\r\n');

const daily = (rule: string) => vevent('DTSTART:20120305T090000', `RRULE:${rule}`, 'SUMMARY:Watering');
const edited = (named: string, start: string, title: string) => vevent(`RECURRENCE-ID:${named}`, `DTSTART:${start}`, `SUMMARY:${title}`);
const EDITED = [
  edited('20120307T090000', '20120306T140000', 'Moved'),
  // At the start the one above has.
  edited('20120308T090000', '20120306T140000', 'Moved too'),
  edited('20120310T090000', '20120310T090000', 'Own title'),
  edited('20120314T090000', '20120316T090000', 'Another day'),
];
const STARTS = Array.from({ length: 130 }, (_, i) => `${new Date(Date.UTC(2012, 2, 5 + i)).toISOString().slice(0, 10).replaceAll('-', '')}T090000`);

/** Make the change and give the records sent, by url. */
async function change(stored: string, fields: UpdateEventFields) {
  const held = new Map([[EVENT_URL, { data: stored, etag: '"v0"' }]]);
  const store = (url: string, data: string) => { held.set(url, { data, etag: `"v${held.size}-${data.length}"` }); return { status: 204 }; };
  const sent: { created?: string; updated?: string } = {};
  const client = new CalDAVCalendarClient({ username: 'owner@example.com', password: 'x' });
  (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: CAL_URL }], {
    ...scheduleAddressStubs(['mailto:owner@example.com']),
    fetchOverride: ((...request) => makeFakeCalDAVServer({ [CAL_URL]: [...held].map(([href, item]) => ({ href, ...item })) }).fetch(...request)) as typeof globalThis.fetch,
    fetchCalendarObjects: mock.fn(async (p: FetchParams) => {
      if (p.objectUrls) return fetchCalendarObjects(p as Parameters<typeof fetchCalendarObjects>[0]);
      const { data, etag } = held.get(EVENT_URL)!;
      if (!p.expand) return [{ data, url: EVENT_URL, etag }];
      const blocks = expand(data, STARTS, Date.parse(p.timeRange!.start), Date.parse(p.timeRange!.end));
      return blocks.length === 0 ? [] : [{ data: record(blocks), url: EVENT_URL, etag }];
    }),
    createCalendarObject: mock.fn(async (p: CreateParams) => store(`${CAL_URL}${p.filename}`, sent.created = p.iCalString)),
    updateCalendarObject: mock.fn(async (p: PutParams) => store(p.calendarObject.url, sent.updated = p.calendarObject.data as string)),
  });
  const result = await client.updateCalendarEvent(UID, fields);
  assert.equal(result.unconfirmed, undefined);
  return { result, created: sent.created, updated: sent.updated! };
}

/** The lines the measurement compared: times, rule, free/busy, number, and all there is of the reminders. */
const measured = (data: string) => eventBlocks(data).map(block => block
  .filter(l => /^(DTSTART|DTEND|DURATION|RECURRENCE-ID|RRULE|SHOW-WITHOUT-TIME|TRANSP|SEQUENCE|X-JMAP-USEDEFAULTALERTS|BEGIN:VALARM|TRIGGER)/.test(l)).sort());

describe('a floating series made all-day, as the web app stores it', () => {
  it('from one occurrence on: a new all-day series, and the original floating up to the last start it keeps', async () => {
    const { created, updated, result } = await change(record([daily('FREQ=DAILY'), ...EDITED]), { fromOccurrence: '2012-06-27T09:00:00', start: '2012-06-27' });
    assert.deepEqual(measured(created!), [[day('DTSTART', '20120627'), 'DURATION:P1D', 'RRULE:FREQ=DAILY', 'SEQUENCE:3', 'TRANSP:TRANSPARENT', DEFAULTS]]);
    const was = measured(record([daily('FREQ=DAILY;UNTIL=20120626T090000Z'), ...EDITED]));
    assert.deepEqual(measured(updated), was.map(block => block.map(l => l.replace('SEQUENCE:3', 'SEQUENCE:4'))));
    assert.deepEqual(result.split?.ends, { until: '2012-06-26T09:00:00' });
  });

  // No alarm is sent: the server supplies the default to a block with this line, the timed one where the start is a time (read from the Cyrus source).
  it('as a whole: each edited occurrence at the series\' start is a day, and one with a start of its own keeps that clock', async () => {
    const { updated, result } = await change(record([daily('FREQ=DAILY;UNTIL=20120626T090000Z'), ...EDITED]), { series: true, start: '2012-03-05' });
    const rest = ['SEQUENCE:4', 'TRANSP:TRANSPARENT', DEFAULTS];
    const own = (named: string, start: string) => [`DTSTART:${start}`, 'DURATION:P1D', day('RECURRENCE-ID', named), 'SEQUENCE:4', MARK, 'TRANSP:TRANSPARENT', DEFAULTS];
    assert.deepEqual(measured(updated), [
      [day('DTSTART', '20120305'), 'DURATION:P1D', 'RRULE:FREQ=DAILY;UNTIL=20120626T000000Z', ...rest],
      own('20120307', '20120306T140000'),
      own('20120308', '20120306T140000'),
      [day('DTSTART', '20120310'), 'DURATION:P1D', day('RECURRENCE-ID', '20120310'), ...rest],
      own('20120314', '20120316T090000'),
    ]);
    const defaults = 'the calendar\'s default reminders for all-day events (for timed events on 3 edited occurrences stored with a time)';
    assert.ok(updateCalendarEventContent(result, '')[0].text.endsWith(` Every occurrence now has ${defaults}.`), updateCalendarEventContent(result, '')[0].text);
    assert.deepEqual(result.series?.ruleEnd, { before: '2012-06-26T09:00:00', after: '2012-06-26' });
  });
});
