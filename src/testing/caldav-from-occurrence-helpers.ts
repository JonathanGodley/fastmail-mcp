// Shared by the caldav-from-occurrence-*.test.ts files. Test-only, and in src/testing/ for the
// reasons given in mock-calls.ts.

import { mock } from 'node:test';
import assert from 'node:assert/strict';
import { fetchCalendarObjects, type DAVClient } from 'tsdav';
import { CalDAVCalendarClient } from '../caldav-client.js';
import { deleteCalendarEventContent, updateCalendarEventContent } from '../caldav-write-text.js';
import type { UpdateEventFields } from '../caldav-write-results.js';
import { InvalidInputError } from '../coerce.js';
import { eventBlocks as blocksOf, expand } from './caldav-expansion.js';
import { makeFakeCalDAVServer, type FakeOverride } from './caldav-fake-server.js';
import { makeMockDAVClient, scheduleAddressStubs } from './caldav-mock.js';

type FetchParams = Parameters<DAVClient['fetchCalendarObjects']>[0];
type PutParams = Parameters<DAVClient['updateCalendarObject']>[0];
type CreateParams = Parameters<DAVClient['createCalendarObject']>[0];
type DeleteParams = Parameters<DAVClient['deleteCalendarObject']>[0];

export const LOGIN = 'owner@example.com';
export const UID = 'series-146@example.com';
const CAL_URL = 'https://caldav.example.invalid/dav/calendars/user/probe/personal/';
export const EVENT_URL = `${CAL_URL}series.ics`;
export const SYDNEY = 'Australia/Sydney';

export const vevent = (...lines: string[]) => ['BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20261225T000000Z', ...lines, 'END:VEVENT'];
const DEFINITION = [
  'BEGIN:VTIMEZONE', `TZID:${SYDNEY}`,
  'BEGIN:STANDARD', 'DTSTART:19700405T030000', 'RRULE:FREQ=YEARLY;BYMONTH=4;BYDAY=1SU', 'TZOFFSETFROM:+1100', 'TZOFFSETTO:+1000', 'END:STANDARD',
  'BEGIN:DAYLIGHT', 'DTSTART:19701004T020000', 'RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=1SU', 'TZOFFSETFROM:+1000', 'TZOFFSETTO:+1100', 'END:DAYLIGHT',
  'END:VTIMEZONE',
];
export const record = (blocks: string[][], definition: string[] = DEFINITION) =>
  ['BEGIN:VCALENDAR', 'VERSION:2.0', ...definition, ...blocks.flat(), 'END:VCALENDAR'].join('\r\n');
export const at = (name: string, clock: string) => `${name};TZID=${SYDNEY}:${clock}`;
export const inserted = (block: string[], ...lines: string[]) => [...block.slice(0, -1), ...lines, 'END:VEVENT'];
/** `block` with each line starting as a key does replaced by that key's value; undefined takes it out. */
export const swapped = (block: string[], changes: Record<string, string | undefined>) => block.flatMap((line) => {
  const key = Object.keys(changes).find(k => line.startsWith(k));
  return key === undefined ? [line] : changes[key] === undefined ? [] : [changes[key]!];
});

export const ALARM = ['BEGIN:VALARM', 'UID:alarm-1', 'TRIGGER;RELATED=START:-PT15M', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
// Weekly on Thursdays from 7 January 2027; the third and the sixth are deleted.
export const SERIES = vevent(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', at('EXDATE', '20270121T090000'), at('EXDATE', '20270211T090000'),
  'SUMMARY:Planning', 'TRANSP:OPAQUE', 'CREATED:20261201T000000Z', 'SEQUENCE:3', ...ALARM);
const clocks = (...days: string[]) => days.map(d => `${d}T090000`);
export const THURSDAYS = clocks('20270107', '20270114', '20270121', '20270128', '20270204', '20270211', '20270218', '20270225');
/** The second one, renamed. */
export const EARLIER = vevent(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '20270114T090000'), 'DURATION:PT1H', 'SUMMARY:Kick-off', 'SEQUENCE:3');
/** The seventh, renamed and moved half an hour on. */
export const LATER = vevent(at('RECURRENCE-ID', '20270218T090000'), at('DTSTART', '20270218T093000'), 'DURATION:PT2H', 'SUMMARY:Offsite', 'SEQUENCE:3');
export const EDITED = record([SERIES, EARLIER, LATER]);
export const FOURTH = '2027-01-28T09:00:00';
export const title = 'Planning, long';

/** How the server answers one write: `land` stores it, and what is returned (or thrown) is the answer. */
export type OnWrite = (land: (as?: string) => void, sent: string) => unknown;
export const lands: OnWrite = (land) => { land(); return { status: 204 }; };
export const answers = (status: number): OnWrite => () => ({ status });
export const lost = (isStored: boolean): OnWrite => (land) => { if (isStored) land(); throw new Error('socket hang up'); };

export interface ServerOptions {
  onCreate?: OnWrite;
  onUpdate?: OnWrite;
  onDelete?: OnWrite;
  /** Replaces the answer to a read by url; `log` is what was written before it. */
  onRead?: (log: string[], urls: string[]) => FakeOverride | undefined;
  addresses?: string[];
  /** The record the server lists occurrences from, where the stored one holds a line the stub cannot place. */
  expands?: string;
}

export function makeServer(stored: string, starts: string[], { onCreate = lands, onUpdate = lands, onDelete = lands, onRead, addresses = [`mailto:${LOGIN}`], expands }: ServerOptions = {}) {
  const held = new Map<string, { data: string; etag: string }>([[EVENT_URL, { data: stored, etag: '"v0"' }]]);
  let version = 0;
  const log: string[] = [];
  const creates: CreateParams[] = [];
  const puts: PutParams[] = [];
  const deletes: DeleteParams[] = [];
  const store = (url: string, data: string) => { version += 1; held.set(url, { data, etag: `"v${version}"` }); };
  const client = new CalDAVCalendarClient({ username: LOGIN, password: 'x' });
  (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: CAL_URL }], {
    ...scheduleAddressStubs(addresses),
    // A read of one record by its url goes through the library's own code.
    fetchOverride: ((...request) => makeFakeCalDAVServer(
      { [CAL_URL]: [...held].map(([href, { data, etag }]) => ({ href, data, etag })) }, onRead && (() => onRead(log, [...held.keys()])),
    ).fetch(...request)) as typeof globalThis.fetch,
    fetchCalendarObjects: mock.fn(async (p: FetchParams) => {
      if (p.objectUrls) return fetchCalendarObjects(p as Parameters<typeof fetchCalendarObjects>[0]);
      const { data, etag } = held.get(EVENT_URL)!;
      if (!p.expand) return [{ data, url: EVENT_URL, etag }];
      const blocks = expand(expands ?? data, starts, Date.parse(p.timeRange!.start), Date.parse(p.timeRange!.end));
      return blocks.length === 0 ? [] : [{ data: ['BEGIN:VCALENDAR', ...blocks.flat(), 'END:VCALENDAR'].join('\r\n'), url: EVENT_URL, etag }];
    }),
    createCalendarObject: mock.fn(async (p: CreateParams) => {
      log.push('create'); creates.push(p);
      return onCreate((as = p.iCalString) => store(`${CAL_URL}${p.filename}`, as), p.iCalString);
    }),
    updateCalendarObject: mock.fn(async (p: PutParams) => {
      log.push('update'); puts.push(p);
      const sent = p.calendarObject.data as string;
      return onUpdate((as = sent) => store(p.calendarObject.url, as), sent);
    }),
    deleteCalendarObject: mock.fn(async (p: DeleteParams) => {
      log.push('delete'); deletes.push(p);
      if (held.get(p.calendarObject.url)?.etag !== p.calendarObject.etag) return { status: 412 };
      return onDelete(() => { held.delete(p.calendarObject.url); }, '');
    }),
  });
  return { client, held, log, creates, puts, deletes };
}

/** The result of a call that must be accepted; a refusal fails here, with its own words. */
export const accepted = <T>(call: Promise<T>): Promise<T> => call.catch((err: Error) => assert.fail(`refused: ${err.message}`));

/** A record's event blocks, with the write's own timestamps and the new event id replaced. */
export const eventBlocks = (data: string, newId?: string) => blocksOf((newId === undefined ? data : data.replace(/\r\n[ \t]/g, '').replaceAll(newId, 'NEW'))
  .replace(/^(DTSTAMP|LAST-MODIFIED):(?!20261225T000000Z)\d{8}T\d{6}Z/gm, '$1:now'));
/** Blocks with their lines in one order, since where a new line lands says nothing about the event. */
export const sorted = (blocks: string[][]) => blocks.map(b => [...b].sort());
/** `block` as the original keeps it: numbered, stamped and linked to the new series. */
export const kept = (block: string[], changes: Record<string, string | undefined> = {}) =>
  inserted(swapped(block, { 'DTSTAMP': 'DTSTAMP:now', 'SEQUENCE:': 'SEQUENCE:4', ...changes }), 'LAST-MODIFIED:now', 'RELATED-TO;RELTYPE=NEXT:NEW');

/** Make the change and give both records as sent. */
export async function split(stored: string, starts: string[], fields: UpdateEventFields, options: ServerOptions = {}) {
  const server = makeServer(stored, starts, options);
  const result = await accepted(server.client.updateCalendarEvent(UID, fields));
  assert.deepEqual(server.log, ['create', 'update'], JSON.stringify(result));
  const newId = result.split!.newEventId;
  const [original, created] = [server.puts[0].calendarObject.data as string, server.creates[0].iCalString];
  return { ...server, result, newId, original, created, earlier: eventBlocks(original, newId), later: eventBlocks(created, newId), text: updateCalendarEventContent(result, '')[0].text };
}
/** Delete from an occurrence on, and give the record as sent, its generated link id replaced. */
export async function cut(stored: string, starts: string[], fromOccurrence: string, options: ServerOptions = {}) {
  const server = makeServer(stored, starts, options);
  const result = await accepted(server.client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence }));
  assert.deepEqual(server.log, ['update']);
  const data = server.puts[0].calendarObject.data as string;
  const id = /RELTYPE=NEXT:(\S+)/.exec(data.replace(/\r\n[ \t]/g, ''))![1];
  return { ...server, result, data, blocks: eventBlocks(data, id), content: deleteCalendarEventContent(result, '') };
}
export const recordIn = (text: string) => (JSON.parse(text).previousICalendar as string).replace(/\r?\n/g, '\n').trim();
export const ruleOf = (block: string[]) => block.find(l => l.startsWith('RRULE:'))!.slice(6);

/** Both calls refuse, or the one `only` names, with nothing written. */
export async function refuses(stored: string, starts: string[], fromOccurrence: unknown, pattern: RegExp, only?: 'update' | 'delete', options: ServerOptions = {}) {
  for (const action of only ? [only] : ['update', 'delete'] as const) {
    const { client, log } = makeServer(stored, starts, options);
    await assert.rejects(() => (action === 'update' ? client.updateCalendarEvent(UID, { fromOccurrence, title }) : client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence })), (err: unknown) => {
      assert.ok(err instanceof InvalidInputError, `expected InvalidInputError, got ${err}`);
      assert.match(err.message, pattern);
      assert.match(err.message, action === 'update' ? /Nothing was changed/ : /Nothing was deleted/);
      return true;
    });
    assert.deepEqual(log, []);
  }
}
