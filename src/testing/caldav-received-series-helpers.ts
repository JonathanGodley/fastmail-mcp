// Shared by the caldav-received-series-*.test.ts files. Test-only, and in src/testing/ for the
// reasons given in mock-calls.ts.

import { eventBlocks, property } from './caldav-expansion.js';
import {
  LOGIN, at, inserted, makeSeriesServer, record, vevent, type OnWrite, type SeriesServerOptions,
} from './caldav-series-server.js';
import { THURSDAYS } from './series-calls.js';

const BOSS = 'ORGANIZER;CN=Boss:mailto:boss@example.invalid';
const own = (answer: string) => `ATTENDEE;CN=Me;PARTSTAT=${answer};RSVP=TRUE:mailto:${LOGIN}`;
export const alarm = (minutes: number, uid = 'a') => ['BEGIN:VALARM', `UID:${uid}`, `TRIGGER;RELATED=START:-PT${minutes}M`, 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
export const SERIES = vevent(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', at('EXDATE', '20270121T090000'), 'SUMMARY:Planning', 'SEQUENCE:3', BOSS);
export const invited = (answer = 'NEEDS-ACTION', ...more: string[]) => inserted(SERIES, own(answer), ...more);
/** An occurrence the organizer moved an hour later, on 4 February. */
export const moved = (answer = 'NEEDS-ACTION', ...more: string[]) => vevent(at('RECURRENCE-ID', '20270204T090000'), at('DTSTART', '20270204T100000'), 'DURATION:PT1H', 'SUMMARY:Planning', 'SEQUENCE:3', BOSS, own(answer), ...more);
export const FIFTH = '2027-02-04T09:00:00';

export const server = (blocks: string[][], options: Partial<SeriesServerOptions> = {}) => makeSeriesServer(record(blocks), { starts: THURSDAYS, ...options });
export type Server = ReturnType<typeof server>;
export const written = ({ writes }: Server, n = 0) => eventBlocks(writes[n].body!.join('\r\n'));
export const isMailing = ({ writes }: Server, n = 0) => writes[n].headers['Scheduling-Enabled'] === undefined;
export const answerOf = (block: string[]) => /PARTSTAT=([A-Z-]+)/.exec(block.find(line => line.startsWith('ATTENDEE') && line.includes(LOGIN)) ?? '')?.[1];
export const stampOf = (block: string[]) => property(block, 'DTSTAMP');
export const STORED_STAMP = 'DTSTAMP:20261225T000000Z';
/** A record as a failure hands it back. */
export const asRead = (blocks: string[][]) => `${record(blocks)}\r\n`;

export const ignores: OnWrite = () => ({ status: 204 });
/** Stores the first write as `as` makes it, giving its etag, and any later one as sent. */
export const firstStoredAs = (as: (sent: string) => string): OnWrite => {
  let n = 0;
  return (land, sent) => { n++; land(n === 1 ? as(sent) : undefined); return { status: 204, headers: new Headers({ etag: `"v${n}"` }) }; };
};
export const unreadable: SeriesServerOptions['onRead'] = writes => (writes.length === 0 ? undefined : { status: 500 } as any);
/** Stores the write as another client leaves it: other parameters, and the lines in another order. */
export const rewrites: OnWrite = (land, sent) => {
  land(sent.replace(/\r\n[ \t]/g, '').replace(/;RSVP=FALSE/g, '').replace(/;X-(SEQUENCE|DTSTAMP)=[^;:]+/g, '').replace(/(SUMMARY:[^\r]*)\r\n(SEQUENCE:\d+)/g, '$2\r\n$1'));
  return { status: 204 };
};
