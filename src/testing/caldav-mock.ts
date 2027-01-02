// The DAVClient stand-in shared by the CalDAV client's test files.
//
// This module is test-only, and lives in src/testing/ for the reasons given in
// mock-calls.ts: outside the build, and outside the top level of src/.

import { mock } from 'node:test';
import { propfind as tsdavPropfind } from 'tsdav';

// A stand-in for tsdav's DAVClient with discovery already stubbed, for every test that
// reaches calendar discovery.
//
// The collection set is a required argument and is deliberately NEVER defaulted. A default
// would let a test that never said what its account holds start exercising some other
// discovery outcome the day discovery changes, and then pass or fail for a reason it does
// not name anywhere in its own text. Each caller states its own collections.
//
// Everything else the test needs from the client is passed in `rest` and returned untouched,
// so an assertion about what the client was asked to do — a call count, a recorded argument —
// reads the very mock function the test handed in.

// The stored master a mocked server hands back for a resource the expanded listing could not
// decide about (#155): a VEVENT with no RRULE, no RDATE and no RECURRENCE-ID, which is what a
// genuine one-off event's stored form looks like. Supplied by makeMockDAVClient below and by
// caldav-client-home-listing.ts's makeHomeListingDAVClient because every listing row gets this
// question asked of it, so a fixture that omits it describes a server that does not exist. A
// test that is ABOUT the follow-up read passes its own `calendarMultiGet` and overrides this.
const STORED_NON_RECURRING = [
  'BEGIN:VCALENDAR', 'BEGIN:VEVENT', 'UID:stub@fixture.invalid',
  'DTSTART:20260101T000000Z', 'SUMMARY:Stub', 'END:VEVENT', 'END:VCALENDAR',
].join('\r\n');

export function defaultCalendarMultiGet() {
  return mock.fn(async (params: { objectUrls?: string[] }) =>
    (params.objectUrls ?? []).map(href => ({
      href,
      props: { getetag: '"fixture-etag"', calendarData: { _cdata: STORED_NON_RECURRING } },
    })));
}

// The account's scheduling address set (#271): a write to an event with an ORGANIZER asks for it
// to tell an organised event from a received one, so every such fixture meets this question too.
// The collection carries no set of its own and the principal's holds FIXTURE_OWNER_ADDRESS, so
// an ORGANIZER reads as this account to the scheduling role only when it is that address or the
// test passes its own set. An update also treats the configured login as this account.
export const FIXTURE_OWNER_ADDRESS = 'fixture-owner@fixture.invalid';

export function scheduleAddressStubs(addresses: string[] = [`mailto:${FIXTURE_OWNER_ADDRESS}`]) {
  const absent = '<?xml version="1.0" encoding="utf-8"?><d:multistatus xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav">'
    + '<d:response><d:href>{url}</d:href><d:propstat><d:prop><c:calendar-user-address-set/></d:prop>'
    + '<d:status>HTTP/1.1 404 Not Found</d:status></d:propstat></d:response></d:multistatus>';
  return {
    account: { principalUrl: 'https://caldav.example.invalid/principals/owner/', rootUrl: 'https://caldav.example.invalid/' },
    // tsdav's real propfind, so the client reads the library's own parse of these bytes.
    propfind: mock.fn(async (p: Parameters<typeof tsdavPropfind>[0]) => tsdavPropfind({
      ...p,
      fetch: (async () => new Response(absent.replace('{url}', p.url), {
        status: 207, headers: { 'content-type': 'application/xml; charset=utf-8' },
      })) as typeof globalThis.fetch,
    })),
    fetchCalendarUserAddresses: mock.fn(async (_p: unknown) => addresses),
  };
}

export function makeMockDAVClient<Calendar, Rest extends object & { login?: never; fetchCalendars?: never }>(calendars: Calendar[], rest: Rest) {
  return {
    login: mock.fn(async () => {}),
    fetchCalendars: mock.fn(async () => calendars),
    calendarMultiGet: defaultCalendarMultiGet(),
    ...scheduleAddressStubs(),
    ...rest,
  };
}
