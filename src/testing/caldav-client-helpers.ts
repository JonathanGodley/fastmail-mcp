// Shared by most of the caldav-client-*.test.ts files. Test-only, and in src/testing/ for the
// reasons given in mock-calls.ts.

import { DAVClient } from 'tsdav';
import { setDefaultTimezone } from '../email-formatter.js';

// Runs `fn` with `zone` as the configured zone, then puts the host default back: a write reads a
// plain time on that clock and stores a Z time as that clock (#257), so its output names the zone.
export async function inConfiguredZone<T>(zone: string, fn: () => Promise<T>): Promise<T> {
  setDefaultTimezone(zone);
  try {
    return await fn();
  } finally {
    setDefaultTimezone(undefined);
  }
}

// The fold guard's own message names no component: the scan that throws it runs over the
// whole payload before any VTIMEZONE has been located, so it must stay true of a payload
// holding no VTIMEZONE at all, not just a VTIMEZONE-nested case.
export const FOLD_GUARD_MESSAGE = /Stored calendar resource has a component boundary hidden behind a folded line\./;

// The mocked DAVClient methods in those files declare these parameter lists rather than
// taking no arguments. A `mock.fn(async () => …)` stub records its arguments as an
// empty tuple, so every assertion about what the client sent tsdav would be reading
// an element the type system knows cannot exist; taking the shapes from tsdav's own
// signatures also means a tsdav upgrade that changes a request shape shows up here
// instead of in a passing test asserting against the old one.
export type FetchObjectsParams = Parameters<DAVClient['fetchCalendarObjects']>[0];
export type UpdateObjectParams = Parameters<DAVClient['updateCalendarObject']>[0];
export type CreateObjectParams = Parameters<DAVClient['createCalendarObject']>[0];
export type DeleteObjectParams = Parameters<DAVClient['deleteCalendarObject']>[0];

// A lookup resolves a copy only when the resource came back whole - url, payload AND etag -
// because the etag is the write path's `If-Match` and tsdav sends a delete with no `If-Match` at
// all when it is missing (#137). A real CalDAV server returns `getetag` on every resource, so
// `withEtags` supplies one. Tests that are ABOUT the missing-etag case build their objects
// without it.
export const FIXTURE_ETAG = '"fixture-etag"';

export function withEtags<T extends object>(objects: T[]): Array<T & { etag: string }> {
  // Spread LAST, so a fixture that states its own etag keeps it.
  return objects.map(o => ({ etag: FIXTURE_ETAG, ...o }) as T & { etag: string });
}
