// Shared by the caldav-respond-*.test.ts files. Test-only, and in src/testing/ for the
// reasons given in mock-calls.ts.

import { mock } from 'node:test';
import assert from 'node:assert/strict';
import { propfind as tsdavPropfind } from 'tsdav';
import type { DAVClient } from 'tsdav';
import { CalDAVCalendarClient } from '../caldav-client.js';
import { makeMockDAVClient } from './caldav-mock.js';

export type FetchObjectsParams = Parameters<DAVClient['fetchCalendarObjects']>[0];
export type UpdateObjectParams = Parameters<DAVClient['updateCalendarObject']>[0];

export const ME = 'me@example.com';
export const ALIAS = 'alias@example.com';
export const ORGANISER = 'olive@example.invalid';
export const ETAG = '"etag-1"';
export const URL = '/cal/personal/inv1.ics';

export function invite(overrides: { attendees?: string[]; organizer?: string | null; start?: string; end?: string; extra?: string[] } = {}): string {
  const organizer = overrides.organizer === undefined ? `ORGANIZER;CN=Olive:mailto:${ORGANISER}` : overrides.organizer;
  return [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//Example//Invite//EN',
    'BEGIN:VEVENT',
    'UID:inv1@example.invalid',
    'DTSTAMP:20261201T000000Z',
    `DTSTART:${overrides.start ?? '20990101T100000Z'}`,
    `DTEND:${overrides.end ?? '20990101T110000Z'}`,
    'SUMMARY:Planning',
    'SEQUENCE:2',
    ...(organizer === null ? [] : [organizer]),
    `ATTENDEE;CN=Olive;PARTSTAT=ACCEPTED:mailto:${ORGANISER}`,
    ...(overrides.attendees ?? [`ATTENDEE;CN=Me;PARTSTAT=NEEDS-ACTION;RSVP=TRUE:mailto:${ME}`]),
    ...(overrides.extra ?? []),
    'END:VEVENT',
    'END:VCALENDAR',
  ].join('\r\n');
}

export interface Setup {
  objects?: Array<{ data: string; url: string; etag?: string }>;
  addresses?: string[] | Error;
  username?: string;
  /** How the event's collection answers the Depth-0 PROPFIND; a 404 for the property (no set of its own) by default. */
  collection?: CollectionAnswer | Error;
  /** What tsdav's propfind resolves to, in place of a parse of `collection`: a shape no XML gives. */
  collectionResult?: unknown;
  calendarUrl?: string;
  /** The account tsdav keeps; absent here means a client that never logged in. */
  noAccount?: true;
  update?: { status: number; ok: boolean; statusText?: string };
  /** Answer a fetch by url with only the objects at those urls, as the server does. */
  byUrl?: true;
}

export interface CollectionAnswer { body: string; status?: number; contentType?: string }

export const MULTISTATUS = (inner: string) => '<?xml version="1.0" encoding="utf-8"?>'
  + `<d:multistatus xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav">${inner}</d:multistatus>`;

/** One response for `href` whose propstat holds the address set under `status`. */
export const setResponse = (status: string, hrefs: string[] = [], href = '/cal/personal/') =>
  `<d:response><d:href>${href}</d:href><d:propstat><d:prop><c:calendar-user-address-set>`
  + hrefs.map(h => `<d:href>${h}</d:href>`).join('')
  + `</c:calendar-user-address-set></d:prop><d:status>HTTP/1.1 ${status}</d:status></d:propstat></d:response>`;

export const collectionSet = (...hrefs: string[]): CollectionAnswer => ({ body: MULTISTATUS(setResponse('200 OK', hrefs)) });
export const NO_COLLECTION_SET: CollectionAnswer = { body: MULTISTATUS(setResponse('404 Not Found')) };

export function clientFor(setup: Setup = {}) {
  const client = new CalDAVCalendarClient({ username: setup.username ?? 'login@example.com', password: 'x' });
  const objects = setup.objects ?? [{ data: invite(), url: URL, etag: ETAG }];
  const dav = makeMockDAVClient([{ displayName: 'Personal', url: setup.calendarUrl ?? '/cal/personal/' }], {
    account: setup.noAccount ? undefined : { principalUrl: 'https://caldav.example.invalid/principals/me/', rootUrl: 'https://caldav.example.invalid/' },
    fetchCalendarObjects: mock.fn(async (p: FetchObjectsParams) => {
      const urls = (p as { objectUrls?: string[] }).objectUrls;
      return setup.byUrl && urls ? objects.filter(o => urls.includes(o.url)) : objects;
    }),
    updateCalendarObject: mock.fn(async (_p: UpdateObjectParams) => setup.update ?? { status: 204, ok: true }),
    fetchCalendarUserAddresses: mock.fn(async (_p: unknown) => {
      const a = setup.addresses ?? [`mailto:${ME}`, `mailto:${ALIAS}`, '/principals/me/'];
      if (a instanceof Error) throw a;
      return a;
    }),
    // tsdav's real propfind, so what reaches the code is the library's own parse of these bytes.
    propfind: mock.fn(async (p: Parameters<typeof tsdavPropfind>[0]) => {
      if ('collectionResult' in setup) return setup.collectionResult as any;
      const answer = setup.collection ?? NO_COLLECTION_SET;
      if (answer instanceof Error) throw answer;
      const fetch = (async () => new Response(answer.body, {
        status: answer.status ?? 207,
        headers: { 'content-type': answer.contentType ?? 'application/xml; charset=utf-8' },
      })) as typeof globalThis.fetch;
      return tsdavPropfind({ ...p, fetch });
    }),
  });
  (client as any).client = dav;
  return { client, dav };
}

export const answeredBy = async (setup: Setup, response = 'accepted') =>
  (await clientFor(setup).client.respondToCalendarEvent('inv1@example.invalid', response)).answered;

export const one = (data: string) => ({ objects: [{ data, url: URL, etag: ETAG }] });

export async function refused(setup: Setup, pattern: RegExp, response: unknown = 'accepted', eventId = 'inv1@example.invalid') {
  const { client, dav } = clientFor(setup);
  await assert.rejects(() => client.respondToCalendarEvent(eventId, response), pattern);
  assert.equal(dav.updateCalendarObject.mock.calls.length, 0, 'nothing is written');
  return dav;
}
