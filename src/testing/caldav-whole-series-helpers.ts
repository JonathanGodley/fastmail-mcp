// Shared by the caldav-whole-series-*.test.ts files other than caldav-whole-series-edges.test.ts.
// Test-only, and in src/testing/ for the reasons given in mock-calls.ts.

import { mock } from 'node:test';
import assert from 'node:assert/strict';
import { fetchCalendarObjects, type DAVClient } from 'tsdav';
import { CalDAVCalendarClient } from '../caldav-client.js';
import type { UpdateEventFields } from '../caldav-write-results.js';
import { InvalidInputError } from '../coerce.js';
import { makeFakeCalDAVServer, type FakeOverride } from './caldav-fake-server.js';
import { makeMockDAVClient, scheduleAddressStubs } from './caldav-mock.js';

type PutParams = Parameters<DAVClient['updateCalendarObject']>[0];
type DeleteParams = Parameters<DAVClient['deleteCalendarObject']>[0];

export const LOGIN = 'owner@example.com';
export const UID = 'series-146@example.com';
const CAL_URL = 'https://caldav.example.invalid/dav/calendars/user/probe/personal/';
export const EVENT_URL = `${CAL_URL}series.ics`;
export const SYDNEY = 'Australia/Sydney';

export const vevent = (...lines: string[]) => ['BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20261225T000000Z', ...lines, 'END:VEVENT'];
export const DEFINITION = [
  'BEGIN:VTIMEZONE', `TZID:${SYDNEY}`,
  'BEGIN:STANDARD', 'DTSTART:19700405T030000', 'RRULE:FREQ=YEARLY;BYMONTH=4;BYDAY=1SU', 'TZOFFSETFROM:+1100', 'TZOFFSETTO:+1000', 'END:STANDARD',
  'BEGIN:DAYLIGHT', 'DTSTART:19701004T020000', 'RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=1SU', 'TZOFFSETFROM:+1000', 'TZOFFSETTO:+1100', 'END:DAYLIGHT',
  'END:VTIMEZONE',
];
export const BOUNDED = [...DEFINITION.slice(0, 2), 'TZUNTIL:20270218T000000Z', ...DEFINITION.slice(2)];
export const record = (blocks: string[][], definition: string[] = DEFINITION) =>
  ['BEGIN:VCALENDAR', 'VERSION:2.0', ...definition, ...blocks.flat(), 'END:VCALENDAR'].join('\r\n');

export const at = (name: string, clock: string) => `${name};TZID=${SYDNEY}:${clock}`;
export const ALARM = ['BEGIN:VALARM', 'UID:alarm-1', 'TRIGGER;RELATED=START:-PT15M', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
// Weekly on Thursdays from 7 January 2027, as the web app stores one; the third is deleted.
export const SERIES = vevent(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', at('EXDATE', '20270121T090000'),
  'SUMMARY:Planning', 'TRANSP:OPAQUE', 'SEQUENCE:3', ...ALARM);
/** Edited in its location alone, so it still has the series' title and time. */
export const FOLLOWER = vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T090000'), 'DURATION:PT1H', 'SUMMARY:Planning', 'LOCATION:Room 2', 'SEQUENCE:3', ...ALARM);
/** Edited in its title, its time and its length. */
export const OWN = vevent(at('RECURRENCE-ID', '20270211T090000'), at('DTSTART', '20270211T093000'), 'DURATION:PT2H', 'SUMMARY:Planning offsite', 'SEQUENCE:3');
export const EDITED = record([SERIES, FOLLOWER, OWN]);
export const GUEST = 'ATTENDEE:mailto:guest@example.com';
export const OURS = `ORGANIZER:mailto:${LOGIN}`;
export const inserted = (block: string[], ...lines: string[]) => [...block.slice(0, -1), ...lines, 'END:VEVENT'];
/** `block` with each line starting as a key does replaced by that key's value; undefined takes it out. */
export const swapped = (block: string[], changes: Record<string, string | undefined>) => block.flatMap((line) => {
  const key = Object.keys(changes).find(k => line.startsWith(k));
  return key === undefined ? [line] : changes[key] === undefined ? [] : [changes[key]!];
});

/** The record's event blocks, unfolded, with the write's own timestamps and generated ids replaced. */
export function eventBlocks(data: string): string[][] {
  const lines = data.replace(/\r\n[ \t]/g, '')
    .replace(/^(DTSTAMP|LAST-MODIFIED):(?!20261225T000000Z)\d{8}T\d{6}Z/gm, '$1:now').replace(/^UID:[0-9a-f-]{36}/gm, 'UID:new').split('\r\n');
  return lines.flatMap((line, i) => (line === 'BEGIN:VEVENT' ? [lines.slice(i, lines.indexOf('END:VEVENT', i) + 1)] : []));
}
/** A block's lines in one order, since where a new line lands says nothing about the event. */
export const sorted = (blocks: string[][]) => blocks.map(b => [...b].sort());
/** `block` as a write that changed it leaves it: its number raised and stamped. */
export const changed = (block: string[], changes: Record<string, string | undefined> = {}, ...lines: string[]) =>
  inserted(swapped(block, { DTSTAMP: 'DTSTAMP:now', 'SEQUENCE:': 'SEQUENCE:4', ...changes }), 'LAST-MODIFIED:now', ...lines);
/** `block` as a write that raised the number leaves it where it changed nothing else on it. */
export const renumbered = (block: string[]) => changed(block);
export const definitionOf = (data: string) => data.split('BEGIN:VEVENT')[0];

/** How a stub server answers a write: `land` stores it, and what is returned (or thrown) is the answer. */
export type OnWrite = (land: (as?: string) => void, sent: string | undefined) => unknown;
const lands: OnWrite = (land) => { land(); return { status: 204 }; };

export function makeServer(stored: string, addresses: string[] | Error = [`mailto:${LOGIN}`], onWrite: OnWrite = lands, onReadBack?: () => FakeOverride) {
  let held: string | undefined = stored;
  const puts: PutParams[] = [];
  const deletes: DeleteParams[] = [];
  const client = new CalDAVCalendarClient({ username: LOGIN, password: 'x' });
  (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: CAL_URL }], {
    ...scheduleAddressStubs(addresses instanceof Error ? [] : addresses),
    ...(addresses instanceof Error ? { propfind: mock.fn(async () => { throw addresses; }) } : {}),
    // The read after a write names the record's url, and goes through the library's own code.
    fetchOverride: ((...request) => makeFakeCalDAVServer(
      { [CAL_URL]: held == null ? [] : [{ href: EVENT_URL, data: held, etag: '"v0"' }] }, onReadBack,
    ).fetch(...request)) as typeof globalThis.fetch,
    fetchCalendarObjects: mock.fn(async (p: Parameters<typeof fetchCalendarObjects>[0]) =>
      (p.objectUrls ? fetchCalendarObjects(p) : [{ data: held!, url: EVENT_URL, etag: '"v0"' }])),
    updateCalendarObject: mock.fn(async (p: PutParams) => {
      puts.push(p);
      const sent = p.calendarObject.data as string;
      return onWrite((as = sent) => { held = as; }, sent);
    }),
    deleteCalendarObject: mock.fn(async (p: DeleteParams) => { deletes.push(p); return onWrite((as) => { held = as; }, undefined); }),
  });
  return { client, puts, deletes };
}

/** The result of a call that must be accepted; a refusal fails here, with its own words. */
export const accepted = <T>(call: Promise<T>): Promise<T> => call.catch((err: Error) => assert.fail(`refused: ${err.message}`));

/** Make the change and give what was sent. Every write here is conditional on the record read, and mails nobody. */
export async function change(stored: string, fields: UpdateEventFields) {
  const { client, puts } = makeServer(stored);
  const result = await accepted(client.updateCalendarEvent(UID, fields));
  assert.equal(result.unconfirmed, undefined);
  assert.equal(puts.length, 1);
  assert.equal(puts[0].calendarObject.etag, '"v0"');
  assert.equal(puts[0].headers?.['Scheduling-Enabled'], 'F');
  const data = puts[0].calendarObject.data as string;
  return { result, data, blocks: eventBlocks(data) };
}
export const changeAll = (stored: string, fields: UpdateEventFields) => change(stored, { series: true, ...fields });

const isRefusal = (pattern: RegExp) => (err: unknown) => {
  assert.ok(err instanceof InvalidInputError, `expected InvalidInputError, got ${err}`);
  assert.match(err.message, pattern);
  return true;
};
export async function refuses(stored: string, fields: UpdateEventFields, pattern: RegExp) {
  const { client, puts } = makeServer(stored);
  await assert.rejects(() => client.updateCalendarEvent(UID, fields), isRefusal(pattern));
  assert.equal(puts.length, 0);
}
export const refusesAll = (stored: string, fields: UpdateEventFields, pattern: RegExp) => refuses(stored, { series: true, ...fields }, pattern);
export async function refusesDelete(stored: string, scope: { occurrence?: unknown; series?: unknown }, pattern: RegExp) {
  const { client, puts, deletes } = makeServer(stored);
  await assert.rejects(() => client.deleteCalendarEvent(UID, scope.occurrence, undefined, { series: scope.series }), isRefusal(pattern));
  assert.equal(puts.length + deletes.length, 0);
}

export const SINGLE = vevent(at('DTSTART', '20270107T090000'), at('DTEND', '20270107T100000'), 'SUMMARY:Once', 'SEQUENCE:3');
export const title = 'New';

export const series = (clock: string, rule: string, ...lines: string[]) => vevent(at('DTSTART', clock), 'DURATION:PT1H', `RRULE:${rule}`, ...lines, 'SUMMARY:Planning', 'SEQUENCE:3');
