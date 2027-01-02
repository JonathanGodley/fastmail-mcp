import type { DAVCalendar, DAVResponse } from 'tsdav';
import { comparisonState } from './caldav-comparison.js';

/**
 * Is this entry of the calendar-home listing BROKEN — i.e. did the server fail to describe it?
 *
 * Covers both forms in tsdav's output: a failed RESPONSE (non-2xx status, no props) and a
 * failed PROPSTAT (2xx element, but tsdav keeps props from 2xx propstats only, so
 * `resourcetype` is gone).
 *
 * A MISSING resourcetype is the test, NOT an empty one: `<resourcetype/>` parses to `{}`, an
 * ordinary resource. A non-number `status` is unconfirmed, as in assertDavOk.
 */
export function isBrokenCalendarHomeEntry(entry: DAVResponse): boolean {
  const status = entry?.status;
  if (typeof status !== 'number' || status < 200 || status >= 300) return true;
  return (entry?.props as Record<string, unknown> | undefined)?.resourcetype === undefined;
}

/** An href resolved against the calendar home, or undefined when it cannot be resolved at all. */
export function resolveCollectionUrl(url: string, base: string): URL | undefined {
  try {
    return new URL(url, base);
  } catch {
    return undefined;
  }
}

/**
 * The comparable form of a collection path: its SEGMENTS, each decoded on its own. Decoded
 * because the two sides may spell the address's `@` differently (`%40`); per segment because a
 * decoded `%2F` would otherwise become a separator, making `/dav/.../probe%2Fwobbly/` read as a
 * child of `/dav/.../probe/`. The decoded text is encoded again, one way, so that a segment that
 * does not decode, kept as written, never equals one whose decoded text is spelled like it:
 * `x%FF.ics` and `x%25FF.ics` are two addresses.
 */
export function collectionPathSegments(pathname: string): string[] {
  return pathname
    .split('/')
    .filter(segment => segment.length > 0)
    .map(segment => {
      try {
        return encodeURIComponent(decodeURIComponent(segment));
      } catch {
        // Compare the raw text rather than losing the entry.
        return segment;
      }
    });
}

/**
 * Is `entry` a path strictly BELOW `container`? Segment arrays, never a string prefix, which
 * would put `/dav/.../personal-archive/x.ics` under `/dav/.../personal` (#136, #137).
 */
export function isPathStrictlyInside(container: string[], entry: string[]): boolean {
  if (entry.length <= container.length) return false;
  return container.every((segment, i) => entry[i] === segment);
}

/**
 * Where a new record goes: `home` is the collection's address with a last slash on its path, without
 * which the file name would take the place of the collection's own, and `url` the record's. Neither
 * keeps a query or fragment of the collection's.
 */
export function newRecordAddress(collectionUrl: string, filename: string, base?: string): { home: string; url: string } {
  const home = collectionUrl.replace(/[?#].*/s, '').replace(/\/?$/, '/');
  return { home, url: new URL(filename, new URL(home, base)).href };
}

export const newEventUid = () => `${Date.now()}-${Math.random().toString(36).slice(2)}@fastmail-mcp`;

/**
 * The base a relative CalDAV url is resolved against for the confinement test below. NEVER a
 * request target: it puts both sides on one origin, and makes a bare `meeting.ics` resolve
 * outside every calendar. `.invalid` is RFC 2606 reserved.
 */
export const CALDAV_URL_MATCH_BASE = 'https://caldav.invalid/';

/**
 * The calendars a caller-supplied URL-shaped event id sits inside, and the resource url to ask
 * each of them for (#137).
 *
 * THE CALLER'S STRING IS NEVER ITSELF A REQUEST TARGET. Every request carries the app password,
 * so a url-shaped id is MATCHED against discovered collections (origin, then path segments) and
 * only a match produces a fetch against that known collection; anything else is not-found.
 *
 * A list because nothing forbids two discovered collections from nesting.
 */
export function resolveEventUrlTargets(
  eventId: string,
  calendars: DAVCalendar[],
): Array<{ calendar: DAVCalendar; objectUrl: string }> {
  const candidate = resolveCollectionUrl(eventId, CALDAV_URL_MATCH_BASE);
  if (candidate === undefined) return [];
  const candidateSegments = collectionPathSegments(candidate.pathname);
  const targets: Array<{ calendar: DAVCalendar; objectUrl: string }> = [];
  for (const calendar of calendars) {
    const collectionUrl = typeof calendar.url === 'string' ? calendar.url.trim() : '';
    if (collectionUrl.length === 0) continue;
    const collection = resolveCollectionUrl(collectionUrl, CALDAV_URL_MATCH_BASE);
    if (collection === undefined) continue;
    if (collection.origin !== candidate.origin) continue;
    if (!isPathStrictlyInside(collectionPathSegments(collection.pathname), candidateSegments)) continue;
    targets.push({ calendar, objectUrl: candidate.href });
  }
  return targets;
}

/**
 * A record's place, however its address spells it: its origin, then each path segment decoded on
 * its own, for the reasons at `collectionPathSegments`. An empty segment counts, so a last slash
 * makes another place. The rest of the address is left to `isAnswerFor`.
 */
export function addressComparisonKey(url: string): string {
  const parsed = resolveCollectionUrl(url, CALDAV_URL_MATCH_BASE);
  if (parsed === undefined) return url;
  return comparisonState([parsed.origin, ...parsed.pathname.split('/').map(segment => collectionPathSegments(segment)[0] ?? '')]);
}

/**
 * Whether an answer at the address `answered` is the one asked for at `asked`, which is what a caller
 * passed; two addresses the server gave are compared by `writtenAddress`. The spelling may differ,
 * and a server may answer a query with the resource's own href; but a query or user name the answer
 * adds makes another address, since a write would carry it. A fragment is never sent.
 */
export function isAnswerFor(asked: string, answered: string): boolean {
  if (addressComparisonKey(asked) !== addressComparisonKey(answered)) return false;
  const [from, to] = [asked, answered].map(url => resolveCollectionUrl(url, CALDAV_URL_MATCH_BASE));
  return (['search', 'username', 'password'] as const).every(part => !to?.[part] || to[part] === from?.[part]);
}

/**
 * A record's address as the server wrote it, less the fragment, which is never sent. Two records are
 * the same one only where these are equal: the server may hold one at each of two spellings.
 */
export function writtenAddress(url: string): string {
  const parsed = resolveCollectionUrl(url, CALDAV_URL_MATCH_BASE);
  if (parsed === undefined) return url;
  parsed.hash = '';
  return parsed.href;
}

/**
 * Whether an answer under `href` is of the record at `url`, an address the server gave or this server
 * made. Only as written (see `writtenAddress`): an expansion leaves out a record with nothing in its
 * window, so a record at another spelling can be the only one listed.
 */
export function isSameRecord(url: string, href: unknown, collectionUrl: string | undefined): boolean {
  return typeof href === 'string' && writtenAddress(resolveResponseHref(href, collectionUrl)) === writtenAddress(resolveResponseHref(url, collectionUrl));
}

/**
 * A resource url in one comparable form, resolved against the collection since a DAV server may
 * write a bare path. An unresolvable href is returned as it came: its counterpart was built from
 * the same base.
 */
export function resolveResponseHref(href: string, collectionUrl: string | undefined): string {
  try {
    return new URL(href, collectionUrl).href;
  } catch {
    return href;
  }
}

/**
 * A resource url as a multiget `<D:href>`: path and query, no origin, as tsdav writes its own.
 */
export function toRequestHref(url: string, collectionUrl: string | undefined): string {
  try {
    const resolved = new URL(url, collectionUrl);
    return resolved.pathname + resolved.search;
  } catch {
    return url;
  }
}
