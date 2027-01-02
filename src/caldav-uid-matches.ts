import type { DAVCalendar, DAVCalendarObject } from 'tsdav';
import { comparisonState } from './caldav-comparison.js';
import { calendarLabel } from './caldav-dav-answers.js';
import type { CalendarObjectMatch, LookupHit, UnreadableHit } from './caldav-dav-answers.js';
import { AMBIGUOUS_COPY_LIST_CAP, AMBIGUOUS_COPY_URL_ECHO_LIMIT } from './caldav-limits.js';
import type { AskedRead } from './caldav-stored-reads.js';
import type { CalendarEventCopy, UnusableCopy } from './caldav-types.js';
import { addressComparisonKey, CALDAV_URL_MATCH_BASE, collectionPathSegments, isPathStrictlyInside, resolveCollectionUrl, writtenAddress } from './caldav-urls.js';
import { echoCallerText } from './coerce.js';
import { extractVEvent, extractVEventBlocks } from './ical-components.js';
import { parseICalValue } from './ical-properties.js';

/** A resource's own UID, trimmed as the lookup compares it; undefined when it has none. */
export function ownUid(obj: DAVCalendarObject): string | undefined {
  return parseICalValue(extractVEvent(obj.data || '') ?? '', 'UID')?.trim();
}

/**
 * The resolved copies as a caller sees them (#101). `object.url` is safe here because
 * `isResolvedCalendarObject` admitted only matches that carry one.
 */
export function matchesToCopies(matches: CalendarObjectMatch[]): CalendarEventCopy[] {
  return matches.map(m => ({ calendar: m.calendarLabel, url: m.object.url }));
}

/**
 * Did this resource come back COMPLETE enough to be acted on?
 *
 * One rule for every tool and both resolution paths: a url (the write's address), a parseable
 * VEVENT (what the recurrence refusal reads; without it a series passes as "not recurring"),
 * and an etag (tsdav's `cleanupFalsy` drops an empty `If-Match`, so the delete would be
 * unconditional). Measured present on every live match
 * (`scripts/probes/calendar-uid-query.probe.mjs`, step 2). The VEVENT requirement is also what
 * keeps non-event resources out of the url-form path (see `calendarResourceUrlFilter`), so it
 * must not be relaxed for a read-only caller.
 */
export function isResolvedCalendarObject(obj: DAVCalendarObject): boolean {
  if (typeof obj.url !== 'string' || obj.url.trim().length === 0) return false;
  if (typeof obj.etag !== 'string' || obj.etag.trim().length === 0) return false;
  if (typeof obj.data !== 'string') return false;
  return extractVEventBlocks(obj.data).length > 0;
}

/**
 * The writes' rule for a hit the server matched to the id (#239): READABLE only with its data
 * as a string (tsdav leaves it undefined for a failed `calendar-data` propstat and makes it `{}`
 * for an empty element), a VEVENT in it with a UID, its url and its etag. Update, delete
 * and respond refuse on any other hit.
 */
export function isReadableHit(obj: DAVCalendarObject): boolean {
  const uid = isResolvedCalendarObject(obj) ? ownUid(obj) : undefined;
  return uid !== undefined && uid !== '';
}

/**
 * Whether a non-blank `url` lies strictly under the collection `calendarUrl`. Nothing is under a blank
 * one: the library never gives one, but where a write goes does not rest on that.
 */
export function isInsideCalendar(url: string, calendarUrl: unknown): boolean {
  if (typeof calendarUrl !== 'string' || calendarUrl.trim() === '') return false;
  const collection = resolveCollectionUrl(calendarUrl.trim(), CALDAV_URL_MATCH_BASE);
  if (collection === undefined) return false;
  const entry = resolveCollectionUrl(url, collection.href);
  return entry?.origin === collection.origin
    && isPathStrictlyInside(collectionPathSegments(collection.pathname), collectionPathSegments(entry.pathname));
}

/** See `UnreadableHit.wholeAnswer`. */
export function isCalendarsOwnAddress(url: string, calendar: DAVCalendar): boolean {
  return addressComparisonKey(url) === addressComparisonKey(calendar.url);
}

/**
 * See `UnreadableHit.misdirected`. Asked only of an object that has a url, and of each answer by
 * itself, before any is dropped as already read.
 */
export function isMisdirected(calendar: DAVCalendar, { wasAsked }: AskedRead, obj: DAVCalendarObject): boolean {
  return !wasAsked(obj) || !isInsideCalendar(obj.url, calendar.url);
}

export function sortUidAnswers(answers: Array<{ calendar: DAVCalendar; read: AskedRead }>, uid: string) {
  const holders: LookupHit[] = [];
  // Matched by the server, but the exact check below cannot dismiss what it cannot read (#239).
  const unreadableHolders: LookupHit[] = [];
  const misdirectedHolders: LookupHit[] = [];
  for (const { calendar, read } of answers) {
    for (const obj of read.objects) {
      if (!isReadableHit(obj)) unreadableHolders.push({ calendar, obj });
      // LOAD-BEARING: the server matches case-insensitively; see `uidEqualsFilter`.
      else if (ownUid(obj) === uid) (isMisdirected(calendar, read, obj) ? misdirectedHolders : holders).push({ calendar, obj });
    }
  }
  return { holders, unreadableHolders, misdirectedHolders };
}

/** The misdirected records of a lookup's reads, one entry per calendar and address as written. */
export function misdirectedHits(found: LookupHit[]): UnreadableHit[] {
  const hits = new Map<string, UnreadableHit>();
  for (const { calendar, obj } of found) {
    const entry = comparisonState([calendar.url, writtenAddress(obj.url)]);
    if (hits.has(entry)) continue;
    hits.set(entry, {
      calendar: calendarLabel(calendar),
      url: obj.url,
      misdirected: true,
      addressed: false,
      // Neither is read of a misdirected record.
      wholeAnswer: false,
      ownUid: undefined,
      insideCalendar: isInsideCalendar(obj.url, calendar.url),
    });
  }
  return [...hits.values()];
}

export function toUnusableCopy({ calendar, url, insideCalendar, misdirected }: UnreadableHit): UnusableCopy {
  return { calendar, ...(insideCalendar ? { url } : {}), ...(misdirected ? { misdirected } : {}) };
}

/** The disclosed copies as `describeEventCopies` writes them, at the same bounds. */
export function describeUnusableCopies(copies: UnusableCopy[]): string {
  const unnamed = (c: UnusableCopy) => `(at an address ${c.misdirected ? 'not inside' : 'outside'} that calendar)`;
  const listed = copies
    .slice(0, AMBIGUOUS_COPY_LIST_CAP)
    .map(c => `"${echoCallerText(c.calendar, AMBIGUOUS_COPY_URL_ECHO_LIMIT)}" `
      + (c.url === undefined
        ? unnamed(c)
        : `("${echoCallerText(c.url, AMBIGUOUS_COPY_URL_ECHO_LIMIT)}")`))
    .join(', ');
  const more = copies.length > AMBIGUOUS_COPY_LIST_CAP ? `, …and ${copies.length - AMBIGUOUS_COPY_LIST_CAP} more` : '';
  return `${listed}${more}`;
}

/** What is true of every misdirected record, after "the" and before a full stop. */
export function describeMisdirected(copies: UnusableCopy[]): string {
  const what = copies.length === 1
    ? 'server answered the read of a calendar with a record at an address that was not asked for or is not inside that calendar'
    : `server answered the reads of its calendars with ${copies.length} records, each at an address that was not asked for or is not inside the calendar read`;
  return `${what}: ${describeUnusableCopies(copies)}`;
}
