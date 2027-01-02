import type { DAVCalendarObject } from 'tsdav';
import { selectableCalendars } from './caldav-calendar-target.js';
import type { CalendarClientMembers } from './caldav-client-members.js';
import { calendarLabel, davCall, isAddressedResourceMissing, renderDavRejection, uidEqualsFilter, XML_UNSENDABLE_CHARS } from './caldav-dav-answers.js';
import type { CalendarObjectLookup, CalendarObjectMatch, LookupHit, UnreadableHit } from './caldav-dav-answers.js';
import { readAskedObjects } from './caldav-stored-reads.js';
import type { AskedRead } from './caldav-stored-reads.js';
import { isCalendarsOwnAddress, isInsideCalendar, isMisdirected, isReadableHit, isResolvedCalendarObject, misdirectedHits, ownUid, sortUidAnswers } from './caldav-uid-matches.js';
import { isAnswerFor, resolveEventUrlTargets, writtenAddress } from './caldav-urls.js';
import { InvalidInputError, requireNonEmpty } from './coerce.js';

export type EventLookupClient = Pick<CalendarClientMembers, 'getClient' | 'discoverCalendars'>;

/**
 * Find every stored copy of the event this id names, by UID or by URL (#137).
 *
 * ONE TARGETED QUERY PER CALENDAR (`uidEqualsFilter`), then an exact-equality check. There is
 * deliberately NO FALLBACK to a full scan when the server refuses the filter: the caller sees
 * a failed call, not one that searched something other than it says.
 *
 * BOTH FORMS OF THE ID ARE TRIED AND UNIONED, never branched on the string's shape: a UID can
 * be url-shaped, and dispatching would make that event unfindable by its own id.
 */
export async function findCalendarObjectByUID(caldav: EventLookupClient, eventId: string): Promise<CalendarObjectLookup> {
  // Here, not in the handler, whose guard tests presence only; all four tools inherit it.
  if (eventId != null && typeof eventId !== 'string') {
    throw new InvalidInputError(
      `eventId must be a string; received ${Array.isArray(eventId) ? 'array' : typeof eventId}. `
      + 'Pass an event id or url from list_calendar_events.',
    );
  }
  const wanted = requireNonEmpty(eventId, 'eventId', 'pass an event id or url from list_calendar_events');
  if (XML_UNSENDABLE_CHARS.test(wanted)) {
    throw new InvalidInputError(
      'eventId contains a character that no XML request can carry. '
      + 'Pass an event id or url from list_calendar_events.',
    );
  }
  const client = await caldav.getClient();
  // Via discovery, so a discovery failure throws rather than reading as a wrong id (#100).
  const { calendars, brokenCollections } = await caldav.discoverCalendars();

  // SELECTABLE only: this server must not destroy a record no read tool would show.
  const selectable = selectableCalendars(calendars);

  const matches: CalendarObjectMatch[] = [];
  const seen = new Set<string>();
  const collect = ({ calendar, obj }: LookupHit) => {
    // An id can resolve the same resource by UID and by url.
    const written = writtenAddress(obj.url);
    if (seen.has(written)) return;
    seen.add(written);
    matches.push({ object: obj, calendarLabel: calendarLabel(calendar), calendar });
  };

  const urlTargets = resolveEventUrlTargets(wanted, selectable);

  // No early exit: a UID is unique per collection, not per account (#101).
  const uidHolders = async (uid: string) => {
    // Asked at once, since each answer is a round trip or more (#316); read in calendar order.
    // Where several fail, the first to fail is reported, so a failing call need not wait for all.
    const answers = await Promise.all(selectable.map(async calendar => ({
      calendar,
      read: await davCall(() => readAskedObjects(client, calendar, { filters: uidEqualsFilter(uid) })),
    })));
    return sortUidAnswers(answers, uid);
  };

  const unreadable: Array<LookupHit & { fromUrlFetch: boolean }> = [];
  const misdirectedAtUrl: LookupHit[] = [];
  let isUrlAnswered = false;
  const byUid = await uidHolders(wanted);
  byUid.holders.forEach(collect);
  for (const hit of byUid.unreadableHolders) unreadable.push({ ...hit, fromUrlFetch: false });

  // The URL form; see resolveEventUrlTargets.
  for (const { calendar, objectUrl } of urlTargets) {
    let read: AskedRead;
    try {
      read = await readAskedObjects(client, calendar, { objectUrls: [objectUrl] });
    } catch (err) {
      // NOT-FOUND ONLY IS SWALLOWED. Any other failure is about the collection, and swallowing
      // it would drop a copy from the ambiguity count so a write that should be refused goes
      // through. A collection-level 404 is safe to swallow: this collection answered the UID
      // query just above, so what is left is a race meaning the same thing.
      // Classified raw, THEN rendered: through `davCall`, a non-Error throw would become an
      // Error carrying its text and be swallowed here as not-found.
      if (!isAddressedResourceMissing(err)) throw renderDavRejection(err);
      continue;
    }
    if (read.objects.length > 0) isUrlAnswered = true;
    for (const obj of read.objects) {
      const isResolved = isResolvedCalendarObject(obj);
      // Whatever it lacks, a record at an address not asked for is not the one at the caller's url.
      const isRecord = isResolved
        || (typeof obj.url === 'string' && obj.url.trim() !== '' && !isCalendarsOwnAddress(obj.url, calendar));
      if (isRecord && isMisdirected(calendar, read, obj)) {
        misdirectedAtUrl.push({ calendar, obj });
        continue;
      }
      // Resolved is enough for the read. Every object goes to the writes' list too, where one
      // that is readable is dropped as already read.
      if (isResolved) collect({ calendar, obj });
      unreadable.push({ calendar, obj, fromUrlFetch: true });
    }
  }

  // One entry per resource, and one that a path read whole is not a second copy. A blank url
  // names no resource, so each such entry counts on its own.
  const byKey = new Map<string, UnreadableHit | null>(
    matches.filter(m => isReadableHit(m.object)).map(m => [writtenAddress(m.object.url), null]),
  );
  const unreadableHits: UnreadableHit[] = [];
  for (const [index, { calendar, obj, fromUrlFetch }] of unreadable.entries()) {
    const url = typeof obj.url === 'string' ? obj.url : '';
    // NUL cannot occur in a url, so a blank one's key matches nothing else.
    const key = url.trim() === '' ? `\u0000${index}` : writtenAddress(url);
    if (byKey.has(key)) {
      const met = byKey.get(key);
      if (met && fromUrlFetch) met.addressed = true;
      continue;
    }
    const hit: UnreadableHit = {
      calendar: calendarLabel(calendar),
      url,
      addressed: fromUrlFetch,
      wholeAnswer: isCalendarsOwnAddress(url, calendar),
      ownUid: typeof obj.data === 'string' ? ownUid(obj) : undefined,
      misdirected: false,
      // A blank url names no address, inside or out, and is shown as the blank it is.
      insideCalendar: url.trim() === '' || isInsideCalendar(url, calendar.url),
    };
    byKey.set(key, hit);
    unreadableHits.push(hit);
  }
  unreadableHits.push(...misdirectedHits([...byUid.misdirectedHolders, ...misdirectedAtUrl]));

  // The addressed copy LEADS (see CalendarObjectLookup); every other order is untouched.
  // An answer at the url as the caller wrote it is the one asked for, whole or not, and no other is;
  // where there is none, the answer at another spelling is, if there is only one. Every target has
  // the same url.
  const passedUrl = urlTargets[0]?.objectUrl;
  const answersUrl = new Set([...matches.map(m => m.object), ...unreadable.map(h => h.obj)]
    .filter(obj => passedUrl !== undefined && isAnswerFor(passedUrl, obj.url))
    .map(obj => writtenAddress(obj.url)));
  const isTheOne = (address: string) => answersUrl.has(address) && (answersUrl.size === 1 || address === writtenAddress(passedUrl));
  const addressedIndex = matches.findIndex(m => isTheOne(writtenAddress(m.object.url)));
  if (addressedIndex > 0) matches.unshift(...matches.splice(addressedIndex, 1));
  const addressed = addressedIndex !== -1;

  // The addressed record's UID, only where it reaches that record alone: not absent, not one a
  // lookup refuses to send, not another resource's url, read whole by its own query, held by no
  // other record, read or unreadable, and answered with no misdirected one. A UID that is this same
  // string meets again whatever caused the refusal, and one that spells this url another way can
  // meet a record at that spelling.
  const uidReachingAddressed = async (): Promise<string | undefined> => {
    const uid = ownUid(matches[0].object);
    if (uid === undefined || uid === '' || XML_UNSENDABLE_CHARS.test(uid)) return undefined;
    const address = writtenAddress(matches[0].object.url);
    const targets = resolveEventUrlTargets(uid, selectable);
    if (!targets.every(t => writtenAddress(t.objectUrl) === address)) return undefined;
    if (targets.length > 0 && misdirectedAtUrl.length > 0) return undefined;
    // A missing url compares as the text "undefined", which is elsewhere.
    const elsewhere = (obj: DAVCalendarObject) => writtenAddress(`${obj.url}`) !== address;
    const others = await uidHolders(uid);
    const alone = others.holders.some(h => !elsewhere(h.obj))
      && !others.holders.some(h => elsewhere(h.obj))
      && !others.unreadableHolders.some(h => elsewhere(h.obj))
      && others.misdirectedHolders.length === 0;
    return alone ? uid : undefined;
  };

  const collides = addressed && matches.slice(1).some(m => ownUid(m.object) === wanted);
  // Wanted beside an unreadable hit only where the addressed record itself was read whole.
  const offersUid = addressed && unreadableHits.length > 0 && !unreadableHits.some(h => h.addressed);
  const reachingUid = collides || offersUid ? await uidReachingAddressed() : undefined;
  const collision = collides ? { addressedUid: reachingUid } : undefined;
  const addressedUid = offersUid ? reachingUid : undefined;

  return {
    matches,
    addressed,
    collision,
    unreadable: unreadableHits,
    isUrlAnswered,
    addressedUid,
    brokenCollections,
  };
}
