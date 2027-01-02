// Shared by the caldav-stored-times-*.test.ts files. Test-only, and in src/testing/ for the
// reasons given in mock-calls.ts.

import { mock } from 'node:test';
import assert from 'node:assert/strict';
import type { DAVClient } from 'tsdav';
import { CalDAVCalendarClient } from '../caldav-client.js';
import type { UpdateEventFields } from '../caldav-write-results.js';
import { InvalidInputError } from '../coerce.js';
import { eventBlocks, expand } from './caldav-expansion.js';
import { makeMockDAVClient } from './caldav-mock.js';
import { CAL_URL, EVENT_URL, LOGIN, UID, makeSeriesServer, record, vevent } from './caldav-series-server.js';
import { THURSDAYS } from './series-calls.js';

export const NEW_YORK = 'America/New_York';

export const with_ = (block: string[], start: string, ...lines: string[]) => block.flatMap(line => (line.startsWith(start) ? lines : [line]));
export const refusal = (pattern: RegExp) => (err: unknown) => {
  assert.ok(err instanceof InvalidInputError, `expected InvalidInputError, got ${(err as Error).stack}`);
  assert.match(err.message, pattern);
  return true;
};
/** The lines of a sent record's `index`th event that hold its times. */
export const timesOf = (data: string, index = 0) => eventBlocks(data)[index].filter(line => /^(DTSTART|DTEND|DURATION)/.test(line));

/** Change one event that does not repeat, and give the record sent. */
export async function change(lines: string[], fields: UpdateEventFields): Promise<string> {
  const puts: string[] = [];
  const client = new CalDAVCalendarClient({ username: LOGIN, password: 'x' });
  (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: CAL_URL }], {
    fetchCalendarObjects: mock.fn(async () => [{ data: record([vevent(...lines, 'SUMMARY:Once')], []), url: EVENT_URL, etag: '"v0"' }]),
    updateCalendarObject: mock.fn(async (p: Parameters<DAVClient['updateCalendarObject']>[0]) => { puts.push(p.calendarObject.data as string); return { status: 204 }; }),
  });
  await client.updateCalendarEvent(UID, fields);
  assert.equal(puts.length, 1);
  return puts[0];
}

export interface Stored { starts?: string[]; lists?: string; unread?: string }
/** Lists the occurrences of `lists`, and after a write those of the record then held, a line `unread` taken for an hour. */
export function serverOf(stored: string, { starts = THURSDAYS, lists = stored, unread }: Stored = {}) {
  const readable = (data: string) => (unread === undefined ? data : data.replaceAll(`\r\n${unread}\r\n`, '\r\nDURATION:PT1H\r\n'));
  const server = makeSeriesServer(stored, {
    starts,
    shows: (_, writes) => expand(readable(writes === 0 ? lists : server.held.get(EVENT_URL)!.data.replace(/\r?\n[ \t]/g, '').replace(/\r?\n/g, '\r\n')), starts, -Infinity, Infinity),
  });
  return server;
}
