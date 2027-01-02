// A calendar home's listing, for the caldav-client-*.test.ts files that need one. Test-only, and in
// src/testing/ for the reasons given in mock-calls.ts.

import { mock } from 'node:test';
import { fetchCalendars as tsdavFetchCalendars, propfind as tsdavPropfind } from 'tsdav';
import type { DAVAccount } from 'tsdav';
import { defaultCalendarMultiGet } from './caldav-mock.js';

// ---- discovery driven by a RAW multistatus, through tsdav's own parser (#136) ----
//
// The sibling of makeMockDAVClient (src/testing/caldav-mock.ts), for the one thing a list of
// hand-shaped DAVCalendar objects cannot exercise: the broken-entry detection reads the RAW PROPFIND
// body tsdav parsed, and an entry that failed never becomes a DAVCalendar at all — tsdav
// drops it on `resourcetype`, which is exactly how the failure used to vanish. So these
// fixtures are XML, fed to the library's REAL `fetchCalendars` through a fake fetch, and the
// detection under test reads the same answer the list was built from.
//
// Invented host and paths throughout: no account value belongs in a fixture.
export const HOME_LISTING_HOME_URL = 'https://caldav.example.invalid/dav/calendars/user/probe/';
export const HOME_LISTING_ROOT_URL = 'https://caldav.example.invalid/';

// What the per-calendar `supported-report-set` PROPFIND that tsdav's fetchCalendars fires
// after the home listing gets back. It reads the answer tolerantly (no reports = an empty
// array), so an empty multistatus is a complete, honest reply rather than a stub.
const EMPTY_MULTISTATUS = '<?xml version="1.0" encoding="utf-8"?><D:multistatus xmlns:D="DAV:"></D:multistatus>';

export function davXmlResponse(body: string, status = 207): Response {
  return new Response(body, {
    status,
    statusText: status === 207 ? 'Multi-Status' : 'OK',
    headers: { 'content-type': 'application/xml; charset=utf-8' },
  });
}

/**
 * A stand-in DAVClient whose `fetchCalendars` is tsdav's REAL one, driven by a fake fetch
 * that answers the calendar-home PROPFIND with `homeListingXml`.
 *
 * `fetchOverride` is the client's own published fetch seam (the same field the redirect test in
 * caldav-client-login.test.ts uses), and it is what discovery's capturing wrapper
 * delegates to — so the capture, the
 * parse and the library's own list all come off these bytes and nothing reaches a network.
 */
export function makeHomeListingDAVClient<Rest extends object & { login?: never; fetchCalendars?: never; account?: never }>(
  homeListingXml: string,
  rest: Rest,
  options?: { homeResponse?: () => Response },
) {
  // The two fields tsdav's fetchCalendars actually requires, plus the two its DAVAccount type
  // demands. `serverUrl`/`accountType` are never read on this path — the fake fetch below
  // answers every request — so they are named for the type and nothing else.
  const account: DAVAccount = {
    homeUrl: HOME_LISTING_HOME_URL,
    rootUrl: HOME_LISTING_ROOT_URL,
    serverUrl: HOME_LISTING_ROOT_URL,
    accountType: 'caldav',
  };
  const requestedUrls: string[] = [];
  const fetchOverride = (async (input: unknown) => {
    const url = typeof input === 'string' ? input : String((input as { url?: string })?.url ?? input);
    requestedUrls.push(url);
    if (url === HOME_LISTING_HOME_URL) {
      return options?.homeResponse ? options.homeResponse() : davXmlResponse(homeListingXml);
    }
    return davXmlResponse(EMPTY_MULTISTATUS);
  }) as typeof globalThis.fetch;

  return {
    login: mock.fn(async () => {}),
    account,
    fetchOverride,
    requestedUrls,
    fetchCalendars: mock.fn(async (params?: { fetch?: typeof globalThis.fetch }) =>
      tsdavFetchCalendars({ account, headers: {}, fetch: params?.fetch ?? fetchOverride })),
    // The status-checked re-ask discovery makes when the list came back empty. tsdav's real
    // propfind, so a failing home answer reaches assertDavOk exactly as it does in production.
    propfind: mock.fn(async (params: { url: string; props: Record<string, unknown>; depth?: '0' | '1' | 'infinity' }) =>
      tsdavPropfind({ ...params, fetch: fetchOverride })),
    calendarMultiGet: defaultCalendarMultiGet(),
    ...rest,
  };
}

/** A `<D:response>` element for one collection in the home listing. */
export function homeListingEntry(href: string, body: string): string {
  return `<D:response><D:href>${href}</D:href>${body}</D:response>`;
}

/** A healthy collection: a 200 propstat carrying resourcetype and a display name. */
export function healthyCalendarEntry(href: string, displayName: string): string {
  return homeListingEntry(
    href,
    '<D:propstat><D:prop>' +
      '<D:resourcetype><D:collection/><C:calendar/></D:resourcetype>' +
      `<D:displayname>${displayName}</D:displayname>` +
      '</D:prop><D:status>HTTP/1.1 200 OK</D:status></D:propstat>',
  );
}

export function homeListing(...entries: string[]): string {
  return (
    '<?xml version="1.0" encoding="utf-8"?>' +
    '<D:multistatus xmlns:D="DAV:" xmlns:C="urn:ietf:params:xml:ns:caldav" xmlns:CS="http://calendarserver.org/ns/">' +
    homeListingEntry(
      '/dav/calendars/user/probe/',
      '<D:propstat><D:prop><D:resourcetype><D:collection/></D:resourcetype>' +
        '<D:displayname>Calendars</D:displayname></D:prop><D:status>HTTP/1.1 200 OK</D:status></D:propstat>',
    ) +
    entries.join('') +
    '</D:multistatus>'
  );
}

/** The failure form where the whole response element failed: an href and a status, nothing else. */
export const FAILED_RESPONSE_ENTRY = homeListingEntry(
  '/dav/calendars/user/probe/wobbly/',
  '<D:status>HTTP/1.1 507 Insufficient Storage</D:status>',
);

export const BROKEN_COLLECTION_URL = 'https://caldav.example.invalid/dav/calendars/user/probe/wobbly/';
