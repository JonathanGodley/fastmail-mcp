// Shared by the caldav-occurrence-update-*.test.ts files. Test-only, and in src/testing/ for the
// reasons given in mock-calls.ts.

import { mock } from 'node:test';
import assert from 'node:assert/strict';
import type { DAVClient } from 'tsdav';
import { CalDAVCalendarClient } from '../caldav-client.js';
import type { UpdateEventFields } from '../caldav-write-results.js';
import { InvalidInputError } from '../coerce.js';
import { eventBlocks, expand } from './caldav-expansion.js';
import { makeMockDAVClient, scheduleAddressStubs } from './caldav-mock.js';
import { callArguments } from './mock-calls.js';

export type FetchParams = Parameters<DAVClient['fetchCalendarObjects']>[0];
type PutParams = Parameters<DAVClient['updateCalendarObject']>[0];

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
export const record = (blocks: string[][], definition: string[] = DEFINITION) =>
  ['BEGIN:VCALENDAR', 'VERSION:2.0', ...definition, ...blocks.flat(), 'END:VCALENDAR'].join('\r\n');

export const ALARM = ['BEGIN:VALARM', 'UID:alarm-1', 'TRIGGER;RELATED=START:-PT15M', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
// Weekly on Thursdays from 7 January 2027, as the web app stores one; the third is deleted.
export const SERIES = vevent(
  `DTSTART;TZID=${SYDNEY}:20270107T090000`, 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', `EXDATE;TZID=${SYDNEY}:20270121T090000`,
  'SUMMARY:Planning', 'TRANSP:OPAQUE', 'SEQUENCE:3', ...ALARM,
);
export const THURSDAYS = ['20270107', '20270114', '20270121', '20270128', '20270204', '20270211', '20270218'].map(d => `${d}T090000`);

export interface ServerOptions {
  /** Alters what the first PUT stores, as a server that did something else would. */
  stores?: (written: string, previous: string) => string;
  /** What another client makes of the record between the first PUT and the next read. */
  other?: (stored: string) => string;
  /** Replaces the answer to an expand query made after the first PUT. */
  answers?: () => Array<{ data?: string; url: string; etag?: string }>;
  /** Alters every expansion; `puts` is how many PUTs came before it. */
  shows?: (blocks: string[][], puts: number) => string[][];
  /** The status of each PUT in turn, or 'lost' for one with no answer; 204 where it runs out. */
  statuses?: Array<number | 'lost'>;
  /** Whether a PUT that fails is stored all the same. */
  storesFailed?: boolean;
  /** The first PUT's answer carries no etag, as Fastmail's sometimes does not. */
  noPutEtag?: boolean;
  /** The status given to a second PUT that is not stored. */
  dropsRestore?: number;
  /** After the first PUT a plain read of the record fails, or gives no etag. */
  reread?: 'fails' | 'no etag';
  addresses?: string[] | Error;
}

/** A server that stores what it is sent, and answers 412 to a PUT conditional on anything but what it holds now. */
export function makeServer(stored: string, starts: string[], options: ServerOptions = {}) {
  let current = stored;
  let version = 0;
  let puts = 0;
  const windows: Array<{ start: string; end: string }> = [];
  const etag = () => `"v${version}"`;
  const store = (data: string) => { current = data; version += 1; };
  const client = new CalDAVCalendarClient({ username: LOGIN, password: 'x' });
  const { addresses = [`mailto:${LOGIN}`] } = options;
  const dav = makeMockDAVClient([{ displayName: 'Personal', url: CAL_URL }], {
    ...scheduleAddressStubs(addresses instanceof Error ? [] : addresses),
    ...(addresses instanceof Error ? { propfind: mock.fn(async () => { throw addresses; }) } : {}),
    fetchCalendarObjects: mock.fn(async (p: FetchParams) => {
      if (!p.expand) {
        if (puts > 0 && options.reread === 'fails') throw new Error('offline');
        return [{ data: current, url: EVENT_URL, etag: puts > 0 && options.reread === 'no etag' ? undefined : etag() }];
      }
      if (puts > 0 && options.answers) return options.answers();
      windows.push(p.timeRange!);
      let blocks = expand(current, starts, Date.parse(p.timeRange!.start), Date.parse(p.timeRange!.end));
      if (options.shows) blocks = options.shows(blocks, puts);
      return blocks.length === 0 ? [] : [{ data: ['BEGIN:VCALENDAR', ...blocks.flat(), 'END:VCALENDAR'].join('\r\n'), url: EVENT_URL, etag: etag() }];
    }),
    updateCalendarObject: mock.fn(async (p: PutParams) => {
      const status = options.statuses?.[puts] ?? ([undefined, etag()].includes(p.calendarObject.etag) ? 204 : 412);
      const first = puts === 0;
      puts += 1;
      if (!first && options.dropsRestore) return { status: options.dropsRestore, headers: new Headers() };
      const data = p.calendarObject.data as string;
      if (status === 204 || options.storesFailed) store(first && options.stores ? options.stores(data, current) : data);
      const headers = new Headers(status !== 204 || (first && options.noPutEtag) ? {} : { etag: etag() });
      if (first && options.other) store(options.other(current));
      if (status === 'lost') throw new Error('socket hang up');
      return { status, headers };
    }),
  });
  (client as any).client = dav;
  return { client, dav, windows, stored: () => current };
}

export const putCount = (dav: ReturnType<typeof makeServer>['dav']) => dav.updateCalendarObject.mock.calls.length;
export const putObject = (dav: ReturnType<typeof makeServer>['dav'], n = 0) => callArguments(dav.updateCalendarObject, n)[0];
const settled = (data: string) => data.replace(/^(DTSTAMP|LAST-MODIFIED):(?!20261225T000000Z)\d{8}T\d{6}Z/gm, '$1:now');

/** The result of a call that must be accepted; a refusal fails here, with its own words. */
export const accepted = <T>(call: Promise<T>): Promise<T> => call.catch((err: Error) => assert.fail(`refused: ${err.message}`));

/** Make the change and give what was stored, with the write's own timestamps replaced. */
export async function change(stored: string, starts: string[], fields: UpdateEventFields, options: ServerOptions = {}) {
  const server = makeServer(stored, starts, options);
  const result = await accepted(server.client.updateCalendarEvent(UID, fields));
  assert.equal(putCount(server.dav), 1);
  return { ...server, result, blocks: eventBlocks(settled(putObject(server.dav).calendarObject.data as string)) };
}

export async function refuses(stored: string, starts: string[], fields: UpdateEventFields, pattern: RegExp, options: ServerOptions = {}) {
  const { client, dav } = makeServer(stored, starts, options);
  await assert.rejects(() => client.updateCalendarEvent(UID, fields), (err: unknown) => {
    assert.ok(err instanceof InvalidInputError, `expected InvalidInputError, got ${err}`);
    assert.match(err.message, pattern);
    return true;
  });
  assert.equal(putCount(dav), 0);
}
export const FOURTH = '2027-01-28T09:00:00';
/** Texts that, run on a line each, read the same with "Room 2" moved to the start of the location. */
export const SHIFTED = ['DESCRIPTION:Agenda\\nRoom 2', 'LOCATION:Level 3'];
