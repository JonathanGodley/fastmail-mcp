// Shared by the caldav-floating-occurrence-*.test.ts files. Test-only, and in src/testing/ for the
// reasons given in mock-calls.ts.

import assert from 'node:assert/strict';
import { type UpdateEventFields } from '../caldav-write-results.js';
import { eventBlocks, expand, property } from './caldav-expansion.js';
import {
  EVENT_URL, UID, at, makeSeriesServer, record, vevent, type SeriesServerOptions,
} from './caldav-series-server.js';

export const clocks = (first: number, count: number, step: number, clock: string) =>
  Array.from({ length: count }, (_, i) => `${new Date(first + i * step * 86_400_000).toISOString().slice(0, 10).replace(/-/g, '')}${clock}`);
export const FIRST = Date.UTC(2027, 0, 7);
const THURSDAYS = clocks(FIRST, 8, 7, 'T130000');
export const HOUR = 'DURATION:PT1H';
export const SERIES = vevent(at('DTSTART', '20270107T130000'), HOUR, 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3');
export const NAME = at('RECURRENCE-ID', '20270128T130000');
export const FOURTH = '2027-01-28T13:00:00';
export const FIFTH = '2027-02-04T13:00:00';
export const edited = (name: string, start: string, title = 'Offsite', ...lines: string[]) => vevent(name, start, HOUR, `SUMMARY:${title}`, 'SEQUENCE:3', ...lines);
/** The fourth, at the same clock with no zone, which the server lists beside the series' own; and at another, which it lists alone. */
export const SAME = edited(NAME, 'DTSTART:20270128T130000');
export const OTHER = edited(NAME, 'DTSTART:20270128T150000');

export const DAILY = SERIES.map(line => line.replace('FREQ=WEEKLY', 'FREQ=DAILY'));
export const DAYS = clocks(FIRST, 60, 1, 'T130000');

export type Options = Partial<SeriesServerOptions>;
/** A server that lists any rule's occurrences, given as `starts`, and hands a listing the stored record. */
export function serve(blocks: string[][], { starts = THURSDAYS, shows = all => all, ...options }: Options = {}) {
  const made = makeSeriesServer(record(blocks), { starts, now: Date.parse('2026-12-01T00:00:00Z'), ...options });
  const dav = (made.client as any).client;
  const read = dav.fetchCalendarObjects;
  dav.fetchCalendarObjects = async (p: any) => {
    if (!p.expand || p.objectUrls) return read(p);
    const shown = shows(expand(made.held.get(EVENT_URL)!.data, starts, Date.parse(p.timeRange.start), Date.parse(p.timeRange.end)), made.writes.length);
    return shown.length === 0 ? [] : [{ data: ['BEGIN:VCALENDAR', ...shown.flat(), 'END:VCALENDAR'].join('\r\n'), url: EVENT_URL, etag: '"v0"' }];
  };
  dav.calendarMultiGet = async (p: { objectUrls: string[] }) =>
    p.objectUrls.map(href => ({ href, props: { getetag: '"v0"', calendarData: { _cdata: made.held.get(EVENT_URL)!.data } } }));
  return made;
}
export type Server = ReturnType<typeof serve>;

export async function listed({ client }: Server, from: string, to = from) {
  const { events } = await client.getCalendarEvents(undefined, 50, from, to);
  return events.map(e => [e.recurrenceId, e.start, e.title, e.floating]);
}
export const messageOf = (call: Promise<unknown>) => call.then(() => assert.fail('the call was not refused'), (err: Error) => err.message);
export const accepted = <T>(call: Promise<T>): Promise<T> => call.catch((err: Error) => assert.fail(`refused: ${err.message}`));
export const sentBlocks = ({ writes }: Server, at = 0) => eventBlocks(writes[at].body!.join('\r\n'));
export const linesOf = (block: string[]) => ['RECURRENCE-ID', 'DTSTART', 'DURATION', 'SUMMARY'].map(name => property(block, name));

export async function change(blocks: string[][], fields: UpdateEventFields, options?: Options) {
  const server = serve(blocks, options);
  const result = await accepted(server.client.updateCalendarEvent(UID, fields));
  assert.equal(result.unconfirmed, undefined);
  assert.equal(server.writes.length, 1);
  return { result, server, sent: sentBlocks(server).slice(1) };
}
