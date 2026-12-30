// An occurrence in a time zone in a series on floating time, read and written through the calendar
// library's own reads (#343). The answers Fastmail was measured to give are in caldav-wire.test.ts.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand, property } from './testing/caldav-expansion.js';
import { dataProp, etagProp, makeFakeCalDAVServer, makeFakeServerDAVClient, multistatus, resp } from './testing/caldav-fake-server.js';
import { scheduleAddressStubs } from './testing/caldav-mock.js';
import { CAL_URL, EVENT_URL, LOGIN, SYDNEY, UID, record, vevent } from './testing/caldav-series-server.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const HOUR = 'DURATION:PT1H';
const DAYS = Array.from({ length: 60 }, (_, i) => `${new Date(Date.UTC(2027, 0, 7 + i)).toISOString().slice(0, 10).replace(/-/g, '')}T090000`);
const daily = (start: string) => vevent(start, HOUR, 'RRULE:FREQ=DAILY', 'SUMMARY:Planning', 'SEQUENCE:3');
const DAILY = daily('DTSTART:20270107T090000');
/** The occurrence of a January day at 9:00, edited to `start`; `zone` is the series'. */
const on = (day: number, start: string, title = 'Offsite', zone = '') =>
  vevent(`RECURRENCE-ID${zone}:202701${day}T090000`, start, HOUR, `SUMMARY:${title}`, 'SEQUENCE:3');
const TARGET = '2027-01-28T09:00:00';

/** A server over one record, which writes land in, that lists what `expands` gives of it. */
function serve(blocks: string[][], expands = (data: string, from: number, to: number) => expand(data, DAYS, from, to)) {
  const held = { href: EVENT_URL, data: record(blocks), etag: '"v0"' };
  const server = makeFakeCalDAVServer({ [CAL_URL]: [held] }, ({ expand: isExpanded, range }) => {
    if (!isExpanded) return undefined;
    const shown = expands(held.data, ...range!);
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
type Server = ReturnType<typeof serve>;
/** What a write ended as: `done`, or what the caller is told. */
const told = (call: Promise<{ unconfirmed?: { failure: string }; occurrence?: { failure?: string } }>) =>
  call.then(({ unconfirmed, occurrence }) => unconfirmed?.failure ?? occurrence?.failure ?? 'done', (err: Error) => err.message);
async function listed({ client }: Server, day: string) {
  const { events } = await client.getCalendarEvents(undefined, 50, day, day);
  return events.map(e => [e.recurrenceId, e.start, e.title, e.floating]);
}

describe('one block alone for an occurrence, in an answer whose range holds the moment it is stored at', () => {
  const NEW_YORK = on(28, 'DTSTART;TZID=America/New_York:20270128T090000');
  const alone = (title: string) => (data: string, from: number, to: number) => {
    const blocks = eventBlocks(data);
    const rest = expand(record([blocks[0]]), DAYS, from, to);
    if (!blocks.some(block => property(block, 'RECURRENCE-ID'))) return rest;
    const stored = property(blocks[1], 'SUMMARY')!;
    return rest.map(block => (property(block, 'DTSTART') === 'DTSTART:20270128T090000Z' && title === 'Offsite' ? block.map(line => (line.startsWith('SUMMARY') ? stored : line)) : block));
  };

  it('is the edited one, where the server reads its zone as UTC: read, retitled and deleted', async () => {
    const calls: Array<[string, (client: Server['client']) => Promise<any>]> = [
      ['a new title', c => c.updateCalendarEvent(UID, { occurrence: TARGET, title: 'New' })],
      ['a delete', c => c.deleteCalendarEvent(UID, TARGET)],
    ];
    for (const [what, call] of calls) {
      const { client, writes } = serve([DAILY, NEW_YORK], alone('Offsite'));
      assert.equal(await told(call(client)), 'done', what);
      assert.equal(writes.length, 1, what);
    }
    const { event } = await serve([DAILY, NEW_YORK], alone('Offsite')).client.getCalendarEventById(UID, TARGET);
    assert.equal(event.title, 'Offsite');
  });

  it('has one row, at the time the server gives', async () => {
    for (const title of ['Offsite', 'Planning']) {
      assert.deepEqual(await listed(serve([DAILY, NEW_YORK], alone(title)), '2027-01-28'), [[TARGET, '2027-01-28T20:00:00', title, undefined]]);
    }
  });
});
