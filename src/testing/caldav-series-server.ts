// A stand-in calendar server holding whole records of repeating events, which lists what it holds
// and records every request in order. Test-only, and in src/testing/ for the reasons given in
// mock-calls.ts.

import { fetchCalendarObjects, type DAVClient } from 'tsdav';
import { CalDAVCalendarClient } from '../caldav-client.js';
import { expand, property } from './caldav-expansion.js';
import { makeFakeCalDAVServer, type FakeOverride } from './caldav-fake-server.js';
import { makeMockDAVClient, scheduleAddressStubs } from './caldav-mock.js';

type FetchParams = Parameters<DAVClient['fetchCalendarObjects']>[0];

export const LOGIN = 'owner@example.com';
export const UID = 'series-146@example.com';
export const CAL_URL = 'https://caldav.example.invalid/dav/calendars/user/probe/personal/';
export const EVENT_URL = `${CAL_URL}series.ics`;
export const SYDNEY = 'Australia/Sydney';

export const vevent = (...lines: string[]) => ['BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20261225T000000Z', ...lines, 'END:VEVENT'];
export const at = (name: string, clock: string) => `${name};TZID=${SYDNEY}:${clock}`;
const DEFINITION = [
  'BEGIN:VTIMEZONE', `TZID:${SYDNEY}`,
  'BEGIN:STANDARD', 'DTSTART:19700405T030000', 'RRULE:FREQ=YEARLY;BYMONTH=4;BYDAY=1SU', 'TZOFFSETFROM:+1100', 'TZOFFSETTO:+1000', 'END:STANDARD',
  'BEGIN:DAYLIGHT', 'DTSTART:19701004T020000', 'RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=1SU', 'TZOFFSETFROM:+1000', 'TZOFFSETTO:+1100', 'END:DAYLIGHT',
  'END:VTIMEZONE',
];
export const record = (blocks: string[][], definition: string[] = DEFINITION) =>
  ['BEGIN:VCALENDAR', 'VERSION:2.0', ...definition, ...blocks.flat(), 'END:VCALENDAR'].join('\r\n');
export const inserted = (block: string[], ...lines: string[]) => [...block.slice(0, -1), ...lines, 'END:VEVENT'];

/** A write as the calendar library was asked to send it. */
export interface SentWrite {
  method: 'create' | 'update' | 'delete';
  url: string;
  etag?: string;
  headers: Record<string, string>;
  /** Unfolded, with the write's own stamps and generated ids replaced. */
  body?: string[];
}

/** How the server answers one write: `land` stores it, and what is returned (or thrown) is the answer. */
export type OnWrite = (land: (as?: string) => void, sent: string, write: SentWrite) => unknown;
export const lands: OnWrite = (land) => { land(); return { status: 204 }; };

export interface SeriesServerOptions {
  /** The clocks the rule gives, `YYYYMMDDTHHMMSS`. */
  starts: string[];
  onWrite?: OnWrite;
  /** Replaces what the server lists, `writes` being how many it has had. */
  shows?: (blocks: string[][], writes: number) => string[][];
  /** Replaces the answer to a read by url. */
  onRead?: (writes: SentWrite[], urls: string[]) => FakeOverride | undefined;
  now?: number;
  /** This account's scheduling addresses. */
  addresses?: string[];
}

/** A body with what differs from run to run replaced: stamps, event ids and alarm ids. */
export const settledBody = (body: string): string[] => body.replace(/\r\n[ \t]/g, '')
  .replace(/^(DTSTAMP|LAST-MODIFIED):(?!20261225T000000Z)\d{8}T\d{6}Z/gm, '$1:now')
  .replace(/\d{10,}-[a-z0-9]+@fastmail-mcp/g, 'NEW').replace(/^UID:[0-9a-f-]{36}/gm, 'UID:alarm').split('\r\n');
const settledUrl = (url: string) => url.replace(/\d{10,}-[a-z0-9]+(@|%40)fastmail-mcp/g, 'NEW');

export function makeSeriesServer(stored: string, { starts, onWrite = lands, shows = blocks => blocks, onRead, now = Date.parse('2026-12-26T00:00:00Z'), addresses = [LOGIN] }: SeriesServerOptions) {
  const held = new Map<string, { data: string; etag: string }>([[EVENT_URL, { data: stored, etag: '"v0"' }]]);
  const writes: SentWrite[] = [];
  /** Every request in order, the reads as a word. */
  const requests: Array<SentWrite | string> = [];
  const store = (url: string, data: string) => { held.set(url, { data, etag: `"v${writes.length}"` }); };
  const write = (sent: SentWrite) => { writes.push(sent); requests.push(sent); return sent; };
  const stubs = scheduleAddressStubs(addresses.map(address => `mailto:${address}`));
  const client = new CalDAVCalendarClient({ username: LOGIN, password: 'x', now: () => now });
  (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: CAL_URL }], {
    ...stubs,
    propfind: async (p: any) => { requests.push('read this account\'s addresses'); return stubs.propfind(p); },
    // A read of one record by its url goes through the library's own code.
    fetchOverride: ((...request) => makeFakeCalDAVServer(
      { [CAL_URL]: [...held].map(([href, { data, etag }]) => ({ href, data, etag })) }, onRead && (() => onRead(writes, [...held.keys()])),
    ).fetch(...request)) as typeof globalThis.fetch,
    fetchCalendarObjects: async (p: FetchParams) => {
      if (p.objectUrls) {
        requests.push(`read ${p.objectUrls.map(settledUrl).join()}`);
        return fetchCalendarObjects(p as Parameters<typeof fetchCalendarObjects>[0]);
      }
      requests.push(p.expand ? `list ${p.timeRange!.start} to ${p.timeRange!.end}` : 'find the event');
      const own = held.get(EVENT_URL);
      if (!own) return [];
      const answer = (data: string) => [{ data, url: EVENT_URL, etag: own.etag }];
      if (!p.expand) return answer(own.data);
      const repeats = own.data.includes('RRULE:FREQ=WEEKLY');
      const blocks = shows(repeats ? expand(own.data, starts, Date.parse(p.timeRange!.start), Date.parse(p.timeRange!.end)) : [], writes.length);
      return blocks.length === 0 ? [] : answer(['BEGIN:VCALENDAR', ...blocks.flat(), 'END:VCALENDAR'].join('\r\n'));
    },
    createCalendarObject: async (p: any) => {
      const sent = write({ method: 'create', url: settledUrl(`${p.calendar.url}${p.filename}`), headers: { ...p.headers }, body: settledBody(p.iCalString) });
      return onWrite((as = p.iCalString) => store(`${p.calendar.url}${p.filename}`, as), p.iCalString, sent);
    },
    updateCalendarObject: async (p: any) => {
      const { url, data, etag } = p.calendarObject;
      const sent = write({ method: 'update', url: settledUrl(url), etag, headers: { ...p.headers }, body: settledBody(data) });
      return onWrite((as = data) => store(url, as), data, sent);
    },
    deleteCalendarObject: async (p: any) => {
      const { url, etag } = p.calendarObject;
      const sent = write({ method: 'delete', url: settledUrl(url), etag, headers: { ...p.headers } });
      return onWrite(() => { held.delete(url); }, '', sent);
    },
  });
  return { client, held, writes, requests };
}

export const peopleOf = (block: string[]) => block.filter(line => /^(ORGANIZER|ATTENDEE)[;:]/.test(line));
export const isSeriesBlock = (block: string[]) => property(block, 'RECURRENCE-ID') === undefined;
