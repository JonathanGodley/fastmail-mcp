// Shared by the caldav-series-guests-*.test.ts files. Test-only, and in src/testing/ for the
// reasons given in mock-calls.ts.

import { type UpdateEventFields } from '../caldav-write-results.js';
import { updateCalendarEventContent } from '../caldav-write-text.js';
import { eventBlocks } from './caldav-expansion.js';
import {
  UID, inserted, makeSeriesServer, peopleOf, record, type SentWrite, type SeriesServerOptions,
} from './caldav-series-server.js';
import { ANN, ORGANIZER, SERIES, THURSDAYS } from './series-calls.js';

export const PEOPLE = [ORGANIZER, ANN];
export const [ann, bob] = [{ email: 'ann@example.com' }, { email: 'bob@example.com' }];
export const title = 'New';

export const isMailing = ({ headers }: SentWrite) => !('Scheduling-Enabled' in headers) && !('Schedule-Reply' in headers);
/** The people on each block of a body, in one order. */
export const people = (write: SentWrite) => eventBlocks(write.body!.join('\r\n')).map(block => peopleOf(block).sort());
export const sorted = (...lines: string[]) => [...lines].sort();

export function server(blocks: string[][], options: Partial<SeriesServerOptions> = {}) {
  return makeSeriesServer(record(blocks), { starts: THURSDAYS, ...options });
}
export async function update(blocks: string[][], fields: UpdateEventFields, options: Partial<SeriesServerOptions> = {}) {
  const made = server(blocks, options);
  const result = await made.client.updateCalendarEvent(UID, fields);
  return { ...made, result, text: updateCalendarEventContent(result, '')[0].text };
}
export const WITH_ANN = inserted(SERIES, ...PEOPLE);
