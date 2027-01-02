// Shared by the caldav-notify-*.test.ts files. Test-only, and in src/testing/ for the
// reasons given in mock-calls.ts.

import { mock } from 'node:test';
import type { DAVClient } from 'tsdav';
import { CalDAVCalendarClient } from '../caldav-client.js';
import { callArguments } from './mock-calls.js';
import { makeMockDAVClient, scheduleAddressStubs } from './caldav-mock.js';
import { approvalPreview } from '../approval-preview.js';
import type { PreviewSources } from '../approval-preview.js';

type FetchObjectsParams = Parameters<DAVClient['fetchCalendarObjects']>[0];
type UpdateObjectParams = Parameters<DAVClient['updateCalendarObject']>[0];
type CreateObjectParams = Parameters<DAVClient['createCalendarObject']>[0];
type DeleteObjectParams = Parameters<DAVClient['deleteCalendarObject']>[0];

export const ME = 'me@example.com';
export const IS_ME = (key: string) => key === ME;
// The fixed clock: 2026-12-18T00:00:00Z.
export const NOW = Date.UTC(2026, 11, 18);
export const FUTURE_END = 'DTEND:20270110T100000Z';
export const PAST_END = 'DTEND:20261217T100000Z';
export const SUPPRESS = { 'Scheduling-Enabled': 'F' };
export const SUPPRESS_DELETE = { 'Scheduling-Enabled': 'F', 'Schedule-Reply': 'F' };

export function ical(uid: string, lines: string[]): string {
  return [
    'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//test//EN', 'BEGIN:VEVENT',
    `UID:${uid}`, 'DTSTAMP:20261201T000000Z', 'SUMMARY:Planning', ...lines,
    'END:VEVENT', 'END:VCALENDAR',
  ].join('\r\n');
}

// An event ending at `end`, starting an hour before it.
export const startFor = (end: string) => (end === PAST_END ? 'DTSTART:20261217T090000Z' : 'DTSTART:20270110T090000Z');
export const organised = (guests: string[], end = FUTURE_END) =>
  [startFor(end), end, `ORGANIZER;CN=Me:mailto:${ME}`, ...guests];
export const received = (end = FUTURE_END) =>
  [startFor(end), end, 'ORGANIZER;CN=Boss:mailto:boss@example.com',
    'ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:me@example.com'];
export const MAILED_ALICE = 'ATTENDEE;CN=Alice;PARTSTAT=NEEDS-ACTION:mailto:alice@example.com';
export const SILENT_BOB = 'ATTENDEE;CN=Bob;SCHEDULE-AGENT=NONE:mailto:bob@example.com';

// The account's scheduling address set: its login and one alias.
export const ADDRESSES = [`mailto:${ME}`, 'mailto:alias@example.com'];

export function makeClient(stored?: string, addresses = ADDRESSES, username = ME) {
  const client = new CalDAVCalendarClient({ username, password: 'x', now: () => NOW });
  const dav = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
    ...scheduleAddressStubs(addresses),
    fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) =>
      stored === undefined ? [] : [{ data: stored, url: '/cal/personal/e.ics', etag: '"e"' }]),
    createCalendarObject: mock.fn(async (_p: CreateObjectParams) => ({ status: 201 })),
    updateCalendarObject: mock.fn(async (_p: UpdateObjectParams) => ({ status: 204 })),
    deleteCalendarObject: mock.fn(async (_p: DeleteObjectParams) => ({ status: 204 })),
  });
  (client as any).client = dav;
  return { client, dav };
}

export const attendeeLines = (data: string) =>
  data.replace(/\r\n[ \t]/g, '').split(/\r?\n/).filter(l => l.startsWith('ATTENDEE'));

export async function create(participants: Array<{ email: string; name?: string }> | undefined, notify?: boolean) {
  const { client, dav } = makeClient();
  const result = await client.createCalendarEvent({
    calendarId: 'Personal', title: 'T', start: '2027-01-10T09:00:00Z', end: '2027-01-10T10:00:00Z',
    participants, notify,
  });
  const params = callArguments(dav.createCalendarObject)[0];
  return { result, params, lines: attendeeLines(params.iCalString) };
}

export async function update(stored: string, fields: Parameters<CalDAVCalendarClient['updateCalendarEvent']>[1], addresses = ADDRESSES) {
  const { client, dav } = makeClient(stored, addresses);
  const result = await client.updateCalendarEvent('e1', fields);
  const params = callArguments(dav.updateCalendarObject)[0];
  return { result, params, lines: attendeeLines(params.calendarObject.data!) };
}

export async function remove(stored: string, notify?: unknown) {
  const { client, dav } = makeClient(stored);
  const result = await client.deleteCalendarEvent('e1', undefined, notify);
  return { result, params: callArguments(dav.deleteCalendarObject)[0] };
}

// The organizer's own attendee line create writes beside invited guests, as the Fastmail web app does.
export const ORGANIZER_ACCEPTED = `ATTENDEE;CN=${ME};PARTSTAT=ACCEPTED:mailto:${ME}`;

/** The approval preview of a call, through a real client on the mocked server. */
export async function previewOf(stored: string, tool: string, input: Record<string, unknown>, setup?: (c: ReturnType<typeof makeClient>) => void) {
  const made = makeClient(stored);
  setup?.(made);
  const offline = () => { throw new Error('not used'); };
  const sources = { mail: offline, contacts: offline, calendar: () => made.client } as unknown as PreviewSources;
  const [item] = await approvalPreview({ tool: `mcp__fastmail__${tool}`, input: JSON.stringify({ eventId: 'e1', ...input }) }, sources);
  const out = JSON.parse(item.text).hookSpecificOutput;
  return { fields: out.updatedInput as Record<string, string>, asks: out.permissionDecision === 'ask', sources, made };
}
