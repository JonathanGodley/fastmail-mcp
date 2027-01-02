import { davRequest } from 'tsdav';
import type { DAVCalendar, DAVResponse } from 'tsdav';
import { BROKEN_COLLECTION_LIST_CAP, BROKEN_COLLECTION_PATH_ECHO_LIMIT } from './caldav-limits.js';
import type { BrokenCollections } from './caldav-types.js';
import { collectionPathSegments, isBrokenCalendarHomeEntry, isPathStrictlyInside, resolveCollectionUrl } from './caldav-urls.js';
import { echoCallerText } from './coerce.js';

/**
 * The collections inside `homeUrl`'s own PROPFIND answer that failed to list (#136).
 *
 * An entry qualifies when its href is strictly UNDER the home (origin and path) and
 * `isBrokenCalendarHomeEntry` says so. The positional test keeps a REQUEST-level failure, whose
 * pseudo-entry carries the request URL or no href, out of this list: that is a whole-discovery
 * failure (#100), reported by `discoverCalendars`. The origin test stops a foreign absolute href
 * being echoed as the caller's.
 */
export function findBrokenCalendarHomeCollections(entries: DAVResponse[], homeUrl: string): BrokenCollections {
  const home = resolveCollectionUrl(homeUrl, homeUrl);
  // Silence is the safe direction: a missed disclosure, never a healthy collection reported.
  if (home === undefined) return [];
  const homeSegments = collectionPathSegments(home.pathname);
  const broken: string[] = [];
  const seen = new Set<string>();
  for (const entry of entries) {
    const href = typeof entry?.href === 'string' ? entry.href.trim() : '';
    if (href.length === 0) continue;
    const resolved = resolveCollectionUrl(href, homeUrl);
    if (resolved === undefined) continue;
    if (resolved.origin !== home.origin) continue;
    if (!isPathStrictlyInside(homeSegments, collectionPathSegments(resolved.pathname))) continue;
    if (!isBrokenCalendarHomeEntry(entry)) continue;
    if (seen.has(resolved.href)) continue;
    seen.add(resolved.href);
    broken.push(resolved.href);
  }
  return broken;
}

/**
 * The result field, ABSENT when nothing broke, as the window clamp is.
 */
export function asBrokenCollectionsField(broken: BrokenCollections): BrokenCollections | undefined {
  return broken.length > 0 ? broken : undefined;
}

/** What discovery hands back internally: the library's list, plus what failed beside it. */
export interface DiscoveredCalendars {
  calendars: DAVCalendar[];
  brokenCollections: BrokenCollections;
}

/**
 * The bytes of one DAV answer, kept so the detection can re-read exactly what tsdav parsed.
 * No `statusText`: nothing reads it, and the `Response` constructor throws on a malformed one.
 */
export interface CapturedDavAnswer {
  body: string;
  status: number;
  contentType: string | null;
}

/**
 * Re-parse a captured calendar-home answer and report its broken collections (#136).
 *
 * TSDAV'S OWN parse, via a `fetch` override that replays the captured bytes, so the detection
 * sees exactly what `fetchCalendars` saw. A parse that fails reports nothing broken rather than
 * throwing: most likely it was never a multistatus, which `discoverCalendars` already reports.
 */
export async function brokenCollectionsInAnswer(captured: CapturedDavAnswer, homeUrl: string): Promise<BrokenCollections> {
  let entries: DAVResponse[];
  try {
    entries = await davRequest({
      url: homeUrl,
      // Nothing is sent; `convertIncoming: false` stops the builder serialising an absent body.
      init: { method: 'PROPFIND', body: undefined },
      convertIncoming: false,
      fetch: async () => new Response(captured.body, {
        status: captured.status,
        headers: captured.contentType === null ? {} : { 'content-type': captured.contentType },
      }),
    });
  } catch {
    return [];
  }
  return findBrokenCalendarHomeCollections(entries, homeUrl);
}

/**
 * The part of the broken-collection disclosure TRUE OF EVERY COUNT (#136), exported so the tool
 * descriptions quote a string that always prints; the subject before it varies with the count.
 */
export const BROKEN_COLLECTION_PHRASE = 'in the calendar list failed to list';

/** The count-dependent pieces of the disclosure, built once for both places that write it. */
export interface BrokenCollectionSummary {
  /** "a collection in the calendar list failed to list" / "3 collections in the calendar …". */
  subject: string;
  /** The capped, echoed path list: `"a", "b", …and 2 more`. */
  paths: string;
  /** The sentence bounding what the disclosure may claim, agreeing in number with `subject`. */
  disclaimer: string;
  /** Whether more than one collection is named — every pronoun beside this follows it. */
  plural: boolean;
}

/**
 * The shared half of the broken-collection disclosure: the subject, the capped path list, and
 * the sentence bounding what may be claimed (#136).
 *
 * ONE BUILDER for both surfaces, the returned note (response-formatters.ts) and a THROWN clause,
 * so the count-dependent wording cannot drift. Neither may upgrade "collection" to "calendar"
 * (see `BrokenCollections`). Each path is echoed as a value, never the finished sentence
 * (docs/conventions.md).
 */
export function summariseBrokenCollections(broken: BrokenCollections, noun: 'calendar' | 'task list' = 'calendar'): BrokenCollectionSummary {
  const shown = broken
    .slice(0, BROKEN_COLLECTION_LIST_CAP)
    .map(p => `"${echoCallerText(p, BROKEN_COLLECTION_PATH_ECHO_LIMIT)}"`)
    .join(', ');
  const more = broken.length > BROKEN_COLLECTION_LIST_CAP
    ? `, …and ${broken.length - BROKEN_COLLECTION_LIST_CAP} more`
    : '';
  const plural = broken.length !== 1;
  const phrase = noun === 'calendar' ? BROKEN_COLLECTION_PHRASE : 'in the account failed to list';
  return {
    subject: plural
      ? `${broken.length} collections ${phrase}`
      : `a collection ${phrase}`,
    paths: `${shown}${more}`,
    disclaimer: plural
      ? `The failure destroyed their names and their types, so it cannot be said whether they were ${noun}s.`
      : `The failure destroyed its name and its type, so it cannot be said whether it was a ${noun}.`,
    plural,
  };
}

/**
 * The clause naming broken collections inside a THROWN message (#136), worded as an aside: the
 * caller's own problem in front of it may well be the real one.
 */
export function describeBrokenCollections(broken: BrokenCollections | undefined, noun?: 'task list'): string {
  if (!broken || broken.length === 0) return '';
  const s = summariseBrokenCollections(broken, noun);
  return ` Separately, ${s.subject}, so nothing in ${s.plural ? 'them' : 'it'} could be read: `
    + `${s.paths}. ${s.disclaimer}`;
}
