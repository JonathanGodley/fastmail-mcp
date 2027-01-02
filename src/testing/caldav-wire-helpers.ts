// Shared by the caldav-wire-*.test.ts files. Test-only, and in src/testing/ for the
// reasons given in mock-calls.ts.

import { mock } from 'node:test';
import { CalDAVCalendarClient } from '../caldav-client.js';
import {
  dataProp, etagProp, makeFakeCalDAVServer, makeFakeServerDAVClient, multistatus, resp,
  type FakeOverride, type FakeRequest, type FakeResource,
} from './caldav-fake-server.js';

export const ORIGIN = 'https://caldav.example.invalid';
export const PERSONAL = `${ORIGIN}/dav/calendars/user/probe/personal/`;
export const WORK = `${ORIGIN}/dav/calendars/user/probe/work/`;
export const CALENDARS = [{ displayName: 'Personal', url: PERSONAL }, { displayName: 'Work', url: WORK }];

export function ical(uid: string, summary = 'Meeting', extra: string[] = []): string {
  return ['BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', `UID:${uid}`, 'DTSTART:20260401T100000Z',
    'DTEND:20260401T110000Z', `SUMMARY:${summary}`, ...extra, 'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
}

export function setup(
  store: Record<string, FakeResource[]>,
  override?: (request: FakeRequest, n: number) => FakeOverride | undefined,
  calendars: Array<{ displayName?: string; url: string }> = CALENDARS,
) {
  const server = makeFakeCalDAVServer(store, override);
  const dav = makeFakeServerDAVClient(calendars, server, {
    updateCalendarObject: mock.fn(async (_p: unknown) => ({ ok: true, status: 204, headers: new Headers() })),
    deleteCalendarObject: mock.fn(async (_p: unknown) => ({ ok: true, status: 204, headers: new Headers() })),
  });
  const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
  (client as any).client = dav;
  return { client, dav, server };
}

export const listWindow = (client: CalDAVCalendarClient) => client.getCalendarEvents(undefined, 50, '2026-03-01', '2026-05-30');

export const XML = 'application/xml; charset=utf-8';

export const HOME = `${ORIGIN}/dav/calendars/user/probe/`;
export const sentBy = (requests: FakeRequest[]) => requests.filter(r => r.kind === 'put' || r.kind === 'delete').map(r => `${r.kind} ${r.url}`);
export const outcomeOf = <T>(call: Promise<T>) => call.then(value => ({ value, message: undefined }), (error: Error) => ({ value: undefined, message: `${error.name}: ${error.message}` }));

/** A server with a calendar home, which does the writes it is sent. */
export function homeSetup(store: Record<string, FakeResource[]>, collections: Array<[url: string, displayName: string]>, override?: (request: FakeRequest, n: number) => FakeOverride | undefined) {
  const home = { href: HOME, collections: collections.map(([href, displayName]) => ({ href, displayName, components: ['VEVENT'] })) };
  const server = makeFakeCalDAVServer(store, override, home);
  const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
  (client as any).client = makeFakeServerDAVClient([], server, {});
  return { client, server, store };
}

/** Three daily occurrences, from the 1st of `month` 2036 (April) at 10:00 UTC. */
export const daily = (uid: string, month = '04') => ['BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', `UID:${uid}`, `DTSTART:2036${month}01T100000Z`, `DTEND:2036${month}01T110000Z`,
  'RRULE:FREQ=DAILY;COUNT=3', 'SUMMARY:Daily', 'END:VEVENT', 'END:VCALENDAR'].join('\r\n');

/** A `daily` record expanded over `range`: the occurrences its exception dates leave. */
export function expandedDaily(data: string, [from, to]: [number, number]): string {
  const uid = /^UID:(.*)$/m.exec(data)![1].trim();
  const month = /^DTSTART:2036(\d\d)/m.exec(data)![1];
  const blocks = [1, 2, 3].flatMap((day) => {
    const start = Date.UTC(2036, Number(month) - 1, day, 10);
    const [at, end] = [`2036${month}0${day}T100000Z`, `2036${month}0${day}T110000Z`];
    if (start >= to || start + 3_600_000 <= from || new RegExp(`^EXDATE.*${at}`, 'm').test(data)) return [];
    return ['BEGIN:VEVENT', `UID:${uid}`, `RECURRENCE-ID:${at}`, `DTSTART:${at}`, `DTEND:${end}`, 'SUMMARY:Daily', 'END:VEVENT'];
  });
  return ['BEGIN:VCALENDAR', 'VERSION:2.0', ...blocks, 'END:VCALENDAR'].join('\r\n');
}

/** The expansion of the one stored record, answered as `href`. */
export const expandedAs = (href: string, record: FakeResource, { range }: FakeRequest): FakeOverride =>
  ({ body: multistatus(resp(new URL(href).pathname, etagProp(record.etag!) + dataProp(expandedDaily(record.data, range!)))) });
