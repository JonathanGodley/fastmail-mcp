// Shared by caldav-occurrence-delete-stored.test.ts and caldav-occurrence-delete-refused.test.ts.
// Test-only, and in src/testing/ for the reasons given in mock-calls.ts.

import { mock } from 'node:test';
import assert from 'node:assert/strict';
import { fetchCalendarObjects, type DAVClient } from 'tsdav';
import { CalDAVCalendarClient } from '../caldav-client.js';
import { deleteCalendarEventContent } from '../caldav-write-text.js';
import { InvalidInputError } from '../coerce.js';
import { eventBlocks, expand } from './caldav-expansion.js';
import { makeFakeCalDAVServer } from './caldav-fake-server.js';
import { makeMockDAVClient, scheduleAddressStubs } from './caldav-mock.js';

type FetchParams = Parameters<DAVClient['fetchCalendarObjects']>[0];
type PutParams = Parameters<DAVClient['updateCalendarObject']>[0];

export const LOGIN = 'owner@example.com';
export const UID = 'series-146@example.com';
const CAL_URL = 'https://caldav.example.invalid/dav/calendars/user/probe/personal/';
const EVENT_URL = `${CAL_URL}series.ics`;
export const SYDNEY = 'Australia/Sydney';

export const vevent = (...lines: string[]) => ['BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20261225T000000Z', ...lines, 'END:VEVENT'];
export const record = (...blocks: string[][]) => ['BEGIN:VCALENDAR', 'VERSION:2.0', ...blocks.flat(), 'END:VCALENDAR'].join('\r\n');
export const at = (name: string, clock: string) => `${name};TZID=${SYDNEY}:${clock}`;

export const SERIES = vevent(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Planning', 'SEQUENCE:0');
export const THURSDAYS = ['20270107', '20270114', '20270121', '20270128'].map(day => `${day}T090000`);
/** The fourth, moved to 14:00 on its own. */
export const FOURTH_EDITED = vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T140000'), 'DURATION:PT1H', 'SUMMARY:Planning', 'SEQUENCE:1');

export type OnPut = (land: (as?: string) => void, sent: string, attempt: number) => unknown;
export const lands: OnPut = (land) => { land(); return { status: 204 }; };

/** `shows` replaces what the server lists, `puts` being how many writes it has had; `addresses` are this account's own. */
export interface ServerOptions {
  onPut?: OnPut;
  shows?: (blocks: string[][], puts: number) => string[][] | undefined;
  addresses?: string[];
}

export function makeServer(stored: string, starts: string[], { onPut = lands, shows = blocks => blocks, addresses = [`mailto:${LOGIN}`] }: ServerOptions = {}) {
  const held = { data: stored, etag: '"v0"' };
  const puts: PutParams[] = [];
  const windows: Array<{ start: string; end: string }> = [];
  const client = new CalDAVCalendarClient({ username: LOGIN, password: 'x' });
  (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: CAL_URL }], {
    ...scheduleAddressStubs(addresses),
    fetchOverride: ((...request) => makeFakeCalDAVServer({ [CAL_URL]: [{ href: EVENT_URL, ...held }] }).fetch(...request)) as typeof globalThis.fetch,
    fetchCalendarObjects: mock.fn(async (p: FetchParams) => {
      if (p.objectUrls) return fetchCalendarObjects(p as Parameters<typeof fetchCalendarObjects>[0]);
      if (!p.expand) return [{ ...held, url: EVENT_URL }];
      windows.push(p.timeRange!);
      const blocks = shows(expand(held.data, starts, Date.parse(p.timeRange!.start), Date.parse(p.timeRange!.end)), puts.length);
      if (blocks === undefined) throw new Error('socket hang up');
      return blocks.length === 0 ? [] : [{ data: ['BEGIN:VCALENDAR', ...blocks.flat(), 'END:VCALENDAR'].join('\r\n'), url: EVENT_URL, etag: held.etag }];
    }),
    updateCalendarObject: mock.fn(async (p: PutParams) => {
      puts.push(p);
      const sent = p.calendarObject.data as string;
      return onPut((as = sent) => { held.data = as; held.etag = `"v${puts.length}"`; }, sent, puts.length);
    }),
  });
  return { client, held, puts, windows };
}

/** Delete one that must be accepted, and give the blocks as sent, the write's own stamps replaced. */
export async function deletes(stored: string, starts: string[], occurrence: string, options: ServerOptions = {}) {
  const server = makeServer(stored, starts, options);
  const result = await server.client.deleteCalendarEvent(UID, occurrence).catch((err: Error) => assert.fail(`refused: ${err.message}`));
  assert.equal(result.occurrence?.failure, undefined);
  assert.equal(server.puts.length, 1);
  const sent = server.puts[0].calendarObject.data as string;
  const blocks = eventBlocks(sent.replace(/^(DTSTAMP|LAST-MODIFIED):(?!20261225T000000Z)\d{8}T\d{6}Z/gm, '$1:now'));
  return { ...server, result, sent, blocks, text: deleteCalendarEventContent(result, '')[0].text };
}

export async function refuses(stored: string, starts: string[], occurrence: string, message: RegExp | string, options: ServerOptions = {}) {
  const server = makeServer(stored, starts, options);
  await assert.rejects(() => server.client.deleteCalendarEvent(UID, occurrence), (err: unknown) => {
    assert.ok(err instanceof InvalidInputError, `expected InvalidInputError, got ${err}`);
    if (typeof message === 'string') assert.equal(err.message, message);
    else assert.match(err.message, message);
    assert.match(err.message, /Nothing was deleted\./);
    return true;
  });
  assert.equal(server.puts.length, 0);
  return server;
}
export const inserted = (block: string[], ...lines: string[]) => [...block.slice(0, -1), ...lines, 'END:VEVENT'];
export const swapped = (block: string[], from: string, to: string) => {
  assert.ok(block.some(l => l.includes(from)), `the fixture holds ${from}`);
  return block.map(l => l.replace(from, to));
};

export const FOURTH = '2027-01-28T09:00:00';
export const instant = (iso: string) => new Date(iso).toISOString().replace(/[-:]|\.\d{3}/g, '');
