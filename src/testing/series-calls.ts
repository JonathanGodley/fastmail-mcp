// One call for each scope of a write to a repeating event, and one for each way a write is taken
// back, with the requests each makes. Test-only, and in src/testing/ for the reasons given in
// mock-calls.ts.

import type { UpdateEventFields } from '../caldav-write-results.js';
import {
  CAL_URL, EVENT_URL, LOGIN, UID, at, inserted, lands, makeSeriesServer, record, vevent,
  type SentWrite, type SeriesServerOptions,
} from './caldav-series-server.js';

export const THURSDAYS = ['0107', '0114', '0121', '0128', '0204', '0211', '0218', '0225'].map(day => `2027${day}T090000`);
/** Weekly on Thursdays from 7 January 2027; the third is deleted. */
export const SERIES = vevent(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', at('EXDATE', '20270121T090000'), 'SUMMARY:Planning', 'SEQUENCE:3');
/** The sixth, renamed and moved half an hour on. */
export const OWN = vevent(at('RECURRENCE-ID', '20270211T090000'), at('DTSTART', '20270211T093000'), 'DURATION:PT2H', 'SUMMARY:Offsite', 'SEQUENCE:3');
export const SINGLE = vevent(at('DTSTART', '20270107T090000'), at('DTEND', '20270107T100000'), 'SUMMARY:Once', 'SEQUENCE:3');
export const FOURTH = '2027-01-28T09:00:00';
export const SIXTH = '2027-02-11T09:00:00';
const recurrenceRule = { frequency: 'weekly', count: 4 };

type Call = { update: UpdateEventFields } | { remove: { occurrence?: string; series?: boolean; fromOccurrence?: string } } | { create: Record<string, unknown> };
interface SeriesCall {
  call: Call;
  /** `SERIES` and `OWN` where absent. */
  stored?: string[][];
  server?: Partial<SeriesServerOptions>;
}

/** After a write the server lists one occurrence under another title. */
const garbled: SeriesServerOptions['shows'] = (blocks, writes) => (writes === 1 ? blocks.map(b => b.map(l => l.replace(/^SUMMARY:.*/, 'SUMMARY:Garbled'))) : blocks);

/** The calls that take effect, by the scope each is for. */
export const CALLS: Record<string, SeriesCall> = {
  'create': { call: { create: { calendarId: CAL_URL, title: 'Planning', start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00', recurrenceRule } } },
  'repeat on': { stored: [SINGLE], call: { update: { recurrenceRule } } },
  'repeat off': { call: { update: { series: true, clearFields: ['recurrenceRule'] } } },
  'whole series, title': { call: { update: { series: true, title: 'New' } } },
  'whole series, time': { call: { update: { series: true, start: '2027-01-07T11:00:00', end: '2027-01-07T12:30:00' } } },
  'whole series, reminders': { call: { update: { series: true, reminders: [{ amount: 1, unit: 'hours' }] } } },
  'whole series, delete': { call: { remove: { series: true } } },
  'one occurrence, title': { call: { update: { occurrence: FOURTH, title: 'New' } } },
  'one occurrence, edited already': { call: { update: { occurrence: SIXTH, title: 'New' } } },
  'one occurrence, time': { call: { update: { occurrence: FOURTH, start: '2027-01-28T13:00:00', end: '2027-01-28T14:00:00' } } },
  'one occurrence, delete': { call: { remove: { occurrence: FOURTH } } },
  'one occurrence, edited already, delete': { call: { remove: { occurrence: SIXTH } } },
  'from an occurrence, title': { call: { update: { fromOccurrence: FOURTH, title: 'New' } } },
  'from an occurrence, delete': { call: { remove: { fromOccurrence: FOURTH } } },
};

/** The calls whose write is judged wrong, or refused, and then taken back. */
export const RECOVERIES: Record<string, SeriesCall> = {
  'one occurrence, the listing disagrees': { call: { update: { occurrence: FOURTH, location: 'Room 2' } }, server: { shows: garbled } },
  'one occurrence, delete, the listing disagrees': { call: { remove: { occurrence: FOURTH } }, server: { shows: garbled } },
  'from an occurrence, the new series is not stored as sent': {
    call: { update: { fromOccurrence: FOURTH, title: 'New' } },
    server: { onWrite: (land, sent, write) => { land(write.method === 'create' ? sent.replace('SUMMARY:New', 'SUMMARY:Garbled') : undefined); return { status: 204 }; } },
  },
  'from an occurrence, the original is not ended': {
    call: { update: { fromOccurrence: FOURTH, title: 'New' } },
    server: { onWrite: (land, sent, write) => (write.method === 'update' ? { status: 412 } : lands(land, sent, write)) },
  },
};

export const ORGANIZER = `ORGANIZER:mailto:${LOGIN}`;
export const ANN = 'ATTENDEE;PARTSTAT=ACCEPTED:mailto:ann@example.com';

/** Make the call; `people` are added to every stored block, and `notify` passed where it is given. */
export async function makeCall({ call, stored = [SERIES, OWN], server }: SeriesCall, { people = [], notify }: { people?: string[]; notify?: boolean } = {}) {
  const made = makeSeriesServer(record(stored.map(block => inserted(block, ...people))), { starts: THURSDAYS, ...server });
  const { client } = made;
  const says = notify === undefined ? {} : { notify };
  const outcome = 'create' in call ? client.createCalendarEvent({ ...call.create, ...says, ...(people.length ? { participants: [{ email: 'ann@example.com' }] } : {}) } as any)
    : 'update' in call ? client.updateCalendarEvent(UID, { ...call.update, ...says })
      : client.deleteCalendarEvent(UID, call.remove.occurrence, notify, { series: call.remove.series, fromOccurrence: call.remove.fromOccurrence });
  const settled = await (outcome as Promise<any>).then(result => ({ result, error: undefined }), (error: Error) => ({ result: undefined as any, error }));
  return { ...made, ...settled };
}

export { EVENT_URL, type SentWrite };
