import { McpError } from '@modelcontextprotocol/sdk/types.js';
import { inspect } from 'node:util';
import { davRequest, urlEquals } from 'tsdav';
import type { DAVCalendar, DAVCalendarObject, DAVClient, DAVResponse } from 'tsdav';
import { unwrapDisplayName } from './caldav-calendar-target.js';
import { AMBIGUOUS_COPY_URL_ECHO_LIMIT, DAV_REJECTION_ECHO_LIMIT } from './caldav-limits.js';
import type { BrokenCollections, CalendarEventCopy } from './caldav-types.js';
import { resolveResponseHref } from './caldav-urls.js';
import { describeUntrustedAt, echoCallerText, InvalidInputError, PathAccessError } from './coerce.js';

/**
 * Taken from tsdav's own signature so an upgrade that changes the shape surfaces here.
 */
export type CalendarQueryFilters = NonNullable<Parameters<DAVClient['fetchCalendarObjects']>[0]['filters']>;

/**
 * Which hrefs a calendar-object fetch will request. Passed by EVERY `fetchCalendarObjects`
 * call in this file, so that no read reaches a record another read reports as absent (#191).
 *
 * Replaces tsdav's default `url.includes('.ics')`, which judges KIND by NAME and so cannot reach
 * a `.ICS` or extensionless resource. The VEVENT comp-filter keeps other resources out of a
 * calendar-query. The url-form multiget sends none, so there `isResolvedCalendarObject`'s
 * VEVENT test is the only guard. The collection's own url must be excluded HERE: tsdav's
 * calendar branch does not.
 */
function calendarResourceUrlFilter(collectionUrl: string | undefined): (url: string) => boolean {
  return (url: string) => Boolean(url) && !urlEquals(url, collectionUrl);
}

/**
 * The CalDAV `calendar-query` filter that asks one collection for the resources whose VEVENT
 * carries exactly this UID (#137).
 *
 * MEASURED against the live account (scripts/probes/calendar-uid-query.probe.mjs): Cyrus
 * honours the CardDAV `match-type` attribute (RFC 6352 §10.5.1) on CalDAV, and with no
 * `collation` RFC 4791's default `i;ascii-casemap` makes `equals` case-INSENSITIVE. So the
 * caller's exact-equality check on the PARSED UID is LOAD-BEARING: a loose match would invent
 * an ambiguity and freeze the writes (#101).
 *
 * xml-js escapes only `<`, `>` and `&` in `_text`, so a UID cannot inject markup; characters
 * XML cannot carry are refused before this, see XML_UNSENDABLE_CHARS.
 */
export function uidEqualsFilter(uid: string, component: 'VEVENT' | 'VTODO' = 'VEVENT'): CalendarQueryFilters {
  return componentFilter(component, {
    'prop-filter': {
      _attributes: { name: 'UID' },
      'text-match': { _attributes: { 'match-type': 'equals' }, _text: uid },
    },
  });
}

/** The filter that asks for the resources holding a component. A task read must pass one: tsdav's default asks for events. */
export function componentFilter(component: 'VEVENT' | 'VTODO', conditions: object = {}): CalendarQueryFilters {
  return [{
    'comp-filter': {
      _attributes: { name: 'VCALENDAR' },
      'comp-filter': { _attributes: { name: component }, ...conditions },
    },
  }] as unknown as CalendarQueryFilters;
}

/**
 * One copy of an event that a lookup RESOLVED, and the label of the calendar it was found in.
 */
export interface CalendarObjectMatch {
  object: DAVCalendarObject;
  /** The record as the server holds it, where `object.data` is `onSeriesClock`'s reading of it. */
  asHeld?: string;
  calendarLabel: string;
  calendar: DAVCalendar;
}

/** One object a lookup's read answered with, and the calendar read. */
export interface LookupHit {
  calendar: DAVCalendar;
  obj: DAVCalendarObject;
}

/**
 * What a lookup hands back: every copy the id resolved to, whether the caller ADDRESSED one of
 * them, and what discovery could not search.
 *
 * `matches` IS ORDERED, and the order is contract: the ADDRESSED copy first, then UID matches.
 * `get_calendar_event` returns `matches[0]`. Every match came under an address its read asked for,
 * inside the calendar read; the writes go to that address with no check of their own.
 *
 * `addressed` means the caller's string was the resource url of `matches[0]`, not merely a UID.
 * It DECIDES AMBIGUITY: an invitation sender can mint a decoy whose UID is another event's url,
 * but addressing cannot be imitated, so an addressed record is the one the reads answer with.
 * At most one copy can be addressed.
 *
 * `collision` is set when another match's UID is the string: the listing shows that record's id
 * as this url, so the writes refuse rather than act on the addressed one. `addressedUid` is the
 * addressed record's UID only where that UID reaches it alone; otherwise no id does.
 *
 * `unreadable` (#239) is every hit for the id that `isReadableHit` rejects, and every misdirected
 * one (see `UnreadableHit`): the writes refuse on any, and `getCalendarEventById` discloses those
 * that may be copies and every misdirected one. `addressedUid` is set beside it on the url path, by the same
 * reach rule as `collision`.
 */
export interface CalendarObjectLookup {
  matches: CalendarObjectMatch[];
  addressed: boolean;
  collision?: { addressedUid: string | undefined };
  unreadable: UnreadableHit[];
  /** The read of the url passed as the id gave a record of any kind, usable or not. */
  isUrlAnswered?: boolean;
  addressedUid?: string;
  brokenCollections: BrokenCollections;
}

/** Only a dry run may take a lookup already made (`found`): a write always reads its event afresh. */
export type DryRunOptions = { dryRun?: false; found?: undefined } | { dryRun: true; found?: CalendarObjectLookup };

/**
 * Every character XML 1.0's `Char` excludes that SURVIVES TO THE WIRE: C0 except tab, LF and
 * CR, plus the noncharacters U+FFFE and U+FFFF. xml-js copies them raw, the server answers 400,
 * and a plain Error would read as InternalError for a value only the caller can fix, so the
 * argument is refused instead.
 *
 * DELIBERATELY NOT HERE, because each is sendable: tab, CR and LF (legal `Char`: trimmed off the
 * ends of either form, inside a UID they come back not-found, and the url form's URL parser
 * strips them); U+FDD0-U+FDEF (admitted by XML 1.0); lone surrogates (MEASURED:
 * `TextEncoder` repairs them to U+FFFD).
 */
export const XML_UNSENDABLE_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/u;

/**
 * Did this throw from an addressed multiget mean "there is no resource at that href"?
 *
 * tsdav collapses every failure into `Collection query failed: <status> <statusText>. ...`, so
 * the status is the ONLY signal: 404 and 410 name an absent resource, anything else rethrows.
 * A non-Error throw is not stringified into a match. See the call site for why a whole
 * collection answering 404 is still safe.
 */
export function isAddressedResourceMissing(err: unknown): boolean {
  const message = err instanceof Error ? err.message : '';
  return /^Collection query failed: 4(?:04|10)\b/.test(message);
}

/**
 * A tsdav rejection as one redacted, neutralised, bounded line inside `"…"` (#235): tsdav builds
 * its text out of the server's answer, with the reason phrase mid-sentence, so bare it could end
 * a sentence and write the next. The server's own error classes pass through by class; anything
 * else it throws is kept out of reach by position, since `davCall` encloses only the tsdav call.
 */
export function renderDavRejection(err: unknown): unknown {
  if (err instanceof InvalidInputError || err instanceof PathAccessError || err instanceof McpError) return err;
  if (err instanceof UnreadableDavAnswerError) return err;
  const said = typeof err === 'string' ? err : (err as { message?: unknown } | null | undefined)?.message;
  // Inspecting an Error would print its stack, with this machine's file paths.
  const text = err instanceof Error || typeof said === 'string' ? said : inspect(err, { depth: 0 });
  return new Error(`CalDAV request failed: "${describeUntrustedAt(text, DAV_REJECTION_ECHO_LIMIT)}"`);
}

/** Await one tsdav call, rendering its rejection. Wrap the call expression and nothing else. */
export async function davCall<T>(call: () => Promise<T>): Promise<T> {
  try {
    return await call();
  } catch (err) {
    throw renderDavRejection(err);
  }
}

/** The calendar name a message shows, with the url as the handle that always exists. */
export function calendarLabel(calendar: DAVCalendar): string {
  return unwrapDisplayName(calendar.displayName)
    ?? (typeof calendar.url === 'string' ? calendar.url.trim() : '');
}

/**
 * A calendar-object read answered 2xx with a body that is not a complete multistatus (#239).
 * Its text must never match `isAddressedResourceMissing`, or the url fetch would swallow it.
 */
export class UnreadableDavAnswerError extends Error {
  constructor(calendar: DAVCalendar) {
    super(
      // At the url bound: a nameless calendar is labelled by its url (see describeEventCopies).
      `Calendar "${echoCallerText(calendarLabel(calendar), AMBIGUOUS_COPY_URL_ECHO_LIMIT)}": the calendar server answered a read with a success `
      + 'status but a body that is not a complete WebDAV multistatus, or was not sent as XML, so what this '
      + 'calendar holds is unknown. This call fails rather than read that answer as an empty calendar. '
      + 'Nothing was changed. Retry the call; a failure that persists is the calendar server, not this request.',
    );
    this.name = 'UnreadableDavAnswerError';
  }
}

/**
 * The `fetch` EVERY calendar-object read passes (#239): tsdav reads a 2xx answer it cannot parse,
 * or one cut short, as an empty calendar, so this throws `UnreadableDavAnswerError` on one. RFC
 * 4791 sections 7.8 and 7.9 require a multistatus, so an empty body fails too. A non-2xx answer
 * passes untouched, for tsdav's own throw and `isAddressedResourceMissing`. Always a function: an
 * explicit `undefined` would override the client's `fetchOverride`. `onAnswer` gets the parsed entries of each answer passed on.
 */
export function checkedReadFetch(
  client: DAVClient, calendar: DAVCalendar, onAnswer?: (entries: DAVResponse[]) => void,
): typeof globalThis.fetch {
  const baseFetch = client.fetchOverride ?? globalThis.fetch;
  return async (input, init) => {
    const response = await baseFetch(input, init);
    if (response.status < 200 || response.status > 299) return response;
    // The original goes back to tsdav: a clone loses a `url` defined on it (see discovery).
    const body = await response.clone().text();
    const entries = await readMultistatus(body, response.status, response.headers.get('content-type'), calendar.url);
    if (entries === undefined || !multistatusClosesWhole(body)) throw new UnreadableDavAnswerError(calendar);
    onAnswer?.(entries);
    return response;
  };
}

/**
 * An answer already received, as tsdav's own `davRequest` reads it; undefined when it does not read
 * as a multistatus. `davRequest` returns one stand-in entry, with `raw` and no `props`, for a parse
 * that throws, no `multistatus`, an empty body or a content type without "xml". An empty
 * multistatus gives an entry with neither, and passes.
 */
export async function readMultistatus(body: string, status: number, contentType: string | null, url: string): Promise<DAVResponse[] | undefined> {
  let entries: DAVResponse[];
  try {
    entries = await davRequest({
      url,
      init: { method: 'REPORT', body: undefined },
      convertIncoming: false,
      // The `Response` constructor throws on a body for a null-body status.
      fetch: async () => new Response(status === 204 || status === 205 ? null : body, {
        status,
        headers: contentType === null ? {} : { 'content-type': contentType },
      }),
    });
  } catch {
    return undefined;
  }
  return entries.some(entry => 'raw' in entry && !('props' in entry)) ? undefined : entries;
}

/**
 * The etag of a fetched object, given its parsed `getetag` (#274). tsdav makes it with `String()`,
 * so an element it parsed as an object (an empty one, or one whose text is in CDATA) arrives as
 * "[object Object]", which a write would send as `If-Match`. Any other value stays as tsdav gave it.
 */
function readEtag(raw: unknown, etag: string | undefined): string | undefined {
  if (![raw].flat().some(value => typeof value === 'object')) return etag;
  const text = (raw as { _cdata?: unknown })._cdata;
  return typeof text === 'string' ? text : undefined;
}

/**
 * EVERY `fetchCalendarObjects` read goes through here, for `checkedReadFetch` and `readEtag`.
 *
 * tsdav makes the objects from its last answer, one per entry in order. Only an expanded query
 * drops entries first, by the url filter on an absolute href as sent and on a relative one
 * resolved, so the same filter here leaves entry and object at the same index. Where the counts
 * differ, or an object's url is not its entry's, another tsdav has paired them some other way and
 * the object gets no etag, which the writes refuse. Exported for tests.
 */
export async function readCalendarObjects(
  client: DAVClient, calendar: DAVCalendar, options: Omit<Parameters<DAVClient['fetchCalendarObjects']>[0], 'calendar' | 'urlFilter' | 'fetch'>,
  onAnswer?: (entries: DAVResponse[]) => void,
): Promise<DAVCalendarObject[]> {
  const urlFilter = calendarResourceUrlFilter(calendar.url);
  // Stays undefined only for a stubbed client that never calls the fetch.
  let entries: DAVResponse[] | undefined;
  const objects = await client.fetchCalendarObjects({
    ...options,
    calendar,
    urlFilter,
    fetch: checkedReadFetch(client, calendar, (read) => { entries = read; onAnswer?.(read); }),
  });
  if (entries === undefined) return objects;
  const kept = options.expand && !options.objectUrls
    ? entries.filter(({ href = '' }) => urlFilter(href.startsWith('http') ? href : new URL(href, calendar.url).href))
    : entries;
  return objects.map((obj, i) => {
    const isPaired = kept.length === objects.length && resolveResponseHref(kept[i].href ?? '', calendar.url) === obj.url;
    return { ...obj, etag: isPaired ? readEtag((kept[i].props as { getetag?: unknown } | undefined)?.getetag, obj.etag) : undefined };
  });
}

/**
 * Whether the root element is a `multistatus` that closes, followed only by whitespace, comments
 * and processing instructions. xml-js recovers a body cut short as if it were whole, which the
 * parse cannot show. A depth-tracking scan, not a suffix match: CDATA (event text is
 * outside-authored), comments, processing instructions and quoted attribute values are skipped,
 * so nothing inside them passes for the root's end tag.
 */
export function multistatusClosesWhole(body: string): boolean {
  let i = 0;
  let depth = 0;
  let root: string | undefined;
  let closed = false;
  const skipPast = (marker: string, from: number): boolean => {
    const at = body.indexOf(marker, from);
    if (at === -1) return false;
    i = at + marker.length;
    return true;
  };
  while (i < body.length) {
    if (body[i] !== '<') {
      if (closed && !/\s/.test(body[i])) return false;
      i++;
      continue;
    }
    if (body.startsWith('<!--', i)) {
      if (!skipPast('-->', i + 4)) return false;
      continue;
    }
    if (body.startsWith('<?', i)) {
      if (!skipPast('?>', i + 2)) return false;
      continue;
    }
    if (closed) return false;
    if (body.startsWith('<![CDATA[', i)) {
      if (!skipPast(']]>', i + 9)) return false;
      continue;
    }
    const isEnd = body.startsWith('</', i);
    let j = i + (isEnd ? 2 : 1);
    const nameStart = j;
    while (j < body.length && !/[\s/>]/.test(body[j])) j++;
    const name = body.slice(nameStart, j);
    let quote: string | undefined;
    for (; j < body.length; j++) {
      const c = body[j];
      if (quote !== undefined) {
        if (c === quote) quote = undefined;
      } else if (c === '"' || c === '\'') {
        quote = c;
      } else if (c === '>') {
        break;
      }
    }
    if (j >= body.length) return false;
    const selfClosed = !isEnd && body[j - 1] === '/';
    i = j + 1;
    // A DOCTYPE before the root has no end tag and nests nothing.
    if (name.startsWith('!')) {
      if (root !== undefined) return false;
      continue;
    }
    if (isEnd) {
      depth--;
      if (depth < 0) return false;
      if (depth === 0) {
        if (name !== root) return false;
        closed = true;
      }
      continue;
    }
    if (root === undefined) {
      if (name.slice(name.indexOf(':') + 1) !== 'multistatus') return false;
      root = name;
    }
    if (selfClosed) {
      if (depth === 0) closed = true;
    } else {
      depth++;
    }
  }
  return closed;
}

/** A hit a lookup could not use, as the refusal names it. */
export interface UnreadableHit extends CalendarEventCopy {
  /**
   * It would be a match, or is any record from the read of the caller's url, but came under an
   * address that was not asked for or is not strictly inside the calendar read (#347): an answer
   * that names a wrong address cannot be trusted about what the calendar holds, so it stands even
   * where another read returned that address whole. It is not the record at the url the caller
   * passed, so never `addressed`.
   */
  misdirected: boolean;
  /** The url the caller passed, fetched and not returned whole. */
  addressed: boolean;
  /** The hit sits at its calendar's own url, which names the collection, so it is not a record. */
  wholeAnswer: boolean;
  /** The UID its data holds, where that parses. */
  ownUid: string | undefined;
  /**
   * Its url lies under the calendar it was read from. The server chooses a response's href, so the
   * read names no url outside it, nor does the refusal of a misdirected record.
   */
  insideCalendar: boolean;
}

/**
 * Assert a tsdav write actually succeeded: tsdav returns raw Responses without throwing on
 * 4xx/5xx. Fails on any status outside 2xx, on a missing numeric status (even `{ ok: true }`),
 * and on an empty array: an outcome nothing confirmed is not a success.
 */
export function assertDavOk(resp: unknown, action: string): void {
  const responses = Array.isArray(resp) ? resp : [resp];
  if (responses.length === 0) {
    throw new Error(`Failed to ${action}: server returned no status`);
  }
  for (const r of responses) {
    const status = (r as any)?.status;
    const ok = (r as any)?.ok;
    if (typeof status !== 'number') {
      throw new Error(`Failed to ${action}: server returned no status`);
    }
    if (status < 200 || status >= 300) {
      // Remote-authored, so quoted: bare, a full stop in it ends this sentence and writes the
      // next. The default bound, since nobody pastes a reason phrase back.
      const reason = (r as any)?.statusText;
      const phrase = typeof reason === 'string' && reason.trim().length > 0
        ? ` "${echoCallerText(reason)}"`
        : '';
      throw new Error(`Failed to ${action}: server returned ${status}${phrase}`);
    }
    if (ok === false) {
      throw new Error(`Failed to ${action}: server rejected the request`);
    }
  }
}
