import { describeBrokenCollections } from './caldav-collections.js';
import type { CalendarObjectLookup, UnreadableHit } from './caldav-dav-answers.js';
import { AMBIGUOUS_COPY_LIST_CAP, AMBIGUOUS_COPY_URL_ECHO_LIMIT, CALENDAR_UID_ECHO_LIMIT, CALENDAR_URL_ECHO_LIMIT, cutOrAltered, unshownReason } from './caldav-limits.js';
import type { BrokenCollections, CalendarEventCopy, UnusableCopy } from './caldav-types.js';
import { describeMisdirected, describeUnusableCopies, matchesToCopies, toUnusableCopy } from './caldav-uid-matches.js';
import { actionVerb } from './caldav-write-scope.js';
import type { EventWriteAction } from './caldav-write-scope.js';
import { echoCallerText, InvalidInputError } from './coerce.js';

/**
 * The one "no event matched that id" error, raised by get/update/delete/respond alike.
 *
 * Carries the broken-collection clause (#136): an unsearched collection may hold the record.
 *
 * `eventId` is echoed so it cannot forge a " Separately, a collection ..." clause of its own:
 * the echo, not the quotes, keeps it inside the one quote pair. At the URL bound because the
 * id is often a resource url.
 */
export function eventNotFoundError(eventId: string, broken?: BrokenCollections): InvalidInputError {
  return new InvalidInputError(
    `Calendar event not found: "${echoCallerText(eventId, CALENDAR_URL_ECHO_LIMIT)}"${describeBrokenCollections(broken)}`,
  );
}

/**
 * `get_calendar_event`'s answer where the id matched only records it could not use (#239): a
 * record is there, so "not found" would be false. "Could not use as this event" because the hits
 * include records read whole but unusable, a task among them. Misdirected records are told apart,
 * since their fault is the address, whatever else they lack.
 */
export function unusableMatchError(eventId: string, hits: UnusableCopy[], broken?: BrokenCollections): Error {
  const lead = `The event id "${echoCallerText(eventId, CALENDAR_URL_ECHO_LIMIT)}"`;
  const misdirected = hits.filter(h => h.misdirected);
  const unusable = hits.filter(h => !h.misdirected);
  const elsewhere = misdirected.length > 0 && `${describeMisdirected(misdirected)}. A retry helps only if the server then answers otherwise.`;
  const matched = unusable.length > 0 && `${lead} matched `
    + `${unusable.length === 1 ? 'a record' : `${unusable.length} records`} this server could not use as this event: `
    + `${describeUnusableCopies(unusable)}. A retry helps only if the server failed to send the record whole.`;
  const alone = matched || `${lead} found no record this server could use as this event: the ${elsewhere}`;
  const text = matched && elsewhere ? `${matched} Also, the ${elsewhere}` : alone;
  return new Error(text + describeBrokenCollections(broken));
}

/**
 * The copies an id resolved to, for the write refusal and the read disclosure alike. Every
 * value is untrusted, so each is echoed inside DOUBLE quotes (#190).
 */
export function describeEventCopies(copies: CalendarEventCopy[]): string {
  const listed = copies
    .slice(0, AMBIGUOUS_COPY_LIST_CAP)
    // BOTH fields at the url bound: `calendar` may be a nameless collection's url, and at 60
    // characters every such calendar would render identically.
    .map(c => `"${echoCallerText(c.calendar, AMBIGUOUS_COPY_URL_ECHO_LIMIT)}" ("${echoCallerText(c.url, AMBIGUOUS_COPY_URL_ECHO_LIMIT)}")`)
    .join(', ');
  const more = copies.length > AMBIGUOUS_COPY_LIST_CAP
    ? `, …and ${copies.length - AMBIGUOUS_COPY_LIST_CAP} more`
    : '';
  return `${listed}${more}`;
}

/** What `cutOrAltered` adds for the copies `describeEventCopies` lists. */
export function cutCopyUrls(copies: CalendarEventCopy[], instead: string): string {
  return cutOrAltered(copies.slice(0, AMBIGUOUS_COPY_LIST_CAP).map(c => ({ text: c.url, limit: AMBIGUOUS_COPY_URL_ECHO_LIMIT })), 'url', instead);
}

// get_calendar_event answers every id these refusals are raised for: the addressed record first
// where there is one, and every other match in `otherCopies`.
const EVENT_READ = 'call get_calendar_event with this same eventId and pass';
const COPY_URL_READ = `${EVENT_READ} the whole url from the event's \`url\` or from \`otherCopies\` as eventId`;
// Where the url passed is the event's own, passing that again meets the same refusal.
const OTHER_COPY_URL_READ = `${EVENT_READ} the whole url from \`otherCopies\` as eventId`;
const OWN_ID_READ = `${EVENT_READ} the \`id\` it returns as eventId`;

/**
 * The refusal the calendar write tools raise when an id names more than one record (#101),
 * written once so they read as a single rule.
 *
 * A UID is unique per COLLECTION, not per account; acting on the first copy found would patch or
 * destroy a record the caller did not choose.
 *
 * RAISED BEFORE THE REPEATING-SERIES REFUSAL, so the caller learns a second record exists.
 *
 * ACCEPTED: an invitation sender can mint a duplicate UID to freeze writes, which is why the
 * url, which ADDRESSES one record, is the offered way out; where another record's UID spells
 * that url, `addressCollisionError` names the addressed record's UID instead. Word it
 * "addresses", not "names": the copies listed beside it may all name the url-shaped id.
 */
export function ambiguousEventIdError(
  eventId: string,
  action: EventWriteAction,
  copies: CalendarEventCopy[],
  broken?: BrokenCollections,
): InvalidInputError {
  return new InvalidInputError(
    // Bounded as eventNotFoundError bounds the same value.
    `The event id "${echoCallerText(eventId, CALENDAR_URL_ECHO_LIMIT)}" names ${copies.length} records `
    + `in this account, and this server will not ${actionVerb(action)} one of them without being told which. `
    + `The copies are: ${describeEventCopies(copies)}. `
    + 'Pass the `url` of the copy you mean as eventId instead — a resource url addresses exactly '
    + 'one record, and this tool accepts it wherever it accepts an id, unless another record\'s id is that same url. '
    + 'get_calendar_event still works on this id: it returns the first copy and lists the others.'
    + cutCopyUrls(copies, COPY_URL_READ)
    // The count is account-wide; an unsearched collection may hold another copy (#136).
    + describeBrokenCollections(broken),
  );
}

/**
 * The refusal update, delete and respond raise on `CalendarObjectLookup.unreadable` (#239): the first
 * check each makes on the lookup's result, so the handlers' argument checks, the eventId's own
 * checks and any failed request come first. An InvalidInputError where it offers a handle that
 * reaches a readable record; a plain Error, asking for a retry, otherwise.
 *
 * The handle is a readable copy's url only where no record came back for the id's url form (a url
 * as eventId makes the UID query ask for that url, so the unreadable hit is not met again), and
 * the addressed record's own UID only where that record was read whole and the UID reaches it
 * alone. A record the caller's url addresses that did not come back whole gets no handle: no other
 * record is a way to it. Any record at all from the url read holds back the copy's url, since a copy
 * matched to a url by its id alone can be one whose id an inviter chose; a misdirected one does not
 * hold back the addressed record's own UID.
 */
export function refuseUnreadableMatches(eventId: string, action: EventWriteAction, lookup: CalendarObjectLookup): void {
  const { unreadable, matches, addressed, isUrlAnswered, addressedUid, brokenCollections } = lookup;
  if (unreadable.length === 0) return;
  const records = (hits: UnreadableHit[]) => hits.filter(h => !h.wholeAnswer);
  const answers = (hits: UnreadableHit[]) => hits.filter(h => h.wholeAnswer);
  const misdirected = unreadable.filter(h => h.misdirected);
  const unusable = unreadable.filter(h => !h.misdirected);
  const atUrl = unusable.filter(h => h.addressed);
  const byUid = unusable.filter(h => !h.addressed);
  const parts: string[] = [];
  if (records(atUrl).length > 0) {
    parts.push('The record at that url came back missing its event data, an event with an id, '
      + `or its entity tag: ${describeEventCopies(records(atUrl))}.`);
  }
  if (answers(atUrl).length > 0) {
    parts.push(`The answer from ${describeCalendars(answers(atUrl))} for that url could not be read.`);
  }
  const matched = records(byUid);
  if (matched.length > 0) {
    parts.push((matched.length === 1
      ? 'It matched a record that came back missing its url, '
      : `It matched ${matched.length} records, each of which came back missing its url, `)
      + `its event data, an event with an id, or its entity tag: ${describeEventCopies(matched)}.`);
  }
  if (answers(byUid).length > 0) {
    parts.push(`The answer from ${describeCalendars(answers(byUid))} to the search for it could not be read.`);
  }
  if (misdirected.length > 0) parts.push(`The ${describeMisdirected(misdirected.map(toUnusableCopy))}.`);
  const lead = `This server will not ${actionVerb(action)} anything for the event id `
    + `"${echoCallerText(eventId, CALENDAR_URL_ECHO_LIMIT)}". Nothing was changed. ${parts.join(' ')}`;
  const broken = describeBrokenCollections(brokenCollections);
  if (!isUrlAnswered && !addressed && matches.length > 0) {
    const copies = matchesToCopies(matches);
    throw new InvalidInputError(
      `${lead} To act on a copy this server could read, pass its url as eventId, unless another record's id is that same url: `
      + `${describeEventCopies(copies)}.${cutCopyUrls(copies, COPY_URL_READ)}${broken}`,
    );
  }
  if (addressedUid !== undefined) {
    const unshown = unshownReason(addressedUid, CALENDAR_UID_ECHO_LIMIT);
    throw new InvalidInputError(
      `${lead} To act on the record at that url, ${describeEventCopies(matchesToCopies(matches.slice(0, 1)))}, `
      + (unshown === undefined
        ? `pass its own id "${echoCallerText(addressedUid, CALENDAR_UID_ECHO_LIMIT)}" as eventId; it reaches that record alone.`
        : `${OWN_ID_READ}; that id reaches that record alone but ${unshown}.`)
      + broken,
    );
  }
  const answersRight = 'the server answers with no record at such an address';
  if (unusable.length === 0) throw new Error(`${lead} Retry the call: this refusal lifts if ${answersRight}.${broken}`);
  throw new Error(`${lead} Retry the call: this refusal lifts ${misdirected.length > 0
    ? `only if what was missing comes back and ${answersRight}. A record stored without what was missing`
    : 'if what was missing comes back. A record stored without it'} `
    + `cannot be ${action === 'respond' ? 'answered' : 'updated or deleted'} through this server.${broken}`);
}

/** The calendars whose answer is described, each echoed as `describeEventCopies` echoes one. */
function describeCalendars(hits: UnreadableHit[]): string {
  const names = hits.slice(0, AMBIGUOUS_COPY_LIST_CAP)
    .map(h => `"${echoCallerText(h.calendar, AMBIGUOUS_COPY_URL_ECHO_LIMIT)}"`)
    .join(', ');
  const more = hits.length > AMBIGUOUS_COPY_LIST_CAP ? `, …and ${hits.length - AMBIGUOUS_COPY_LIST_CAP} more` : '';
  return `${hits.length === 1 ? 'the calendar' : 'the calendars'} ${names}${more}`;
}

/**
 * The refusal update, delete and respond raise on `CalendarObjectLookup.collision`. The url cannot be the
 * way out here, so each record is named with the handle that reaches it alone, if any.
 */
export function addressCollisionError(
  eventId: string,
  action: EventWriteAction,
  copies: CalendarEventCopy[],
  addressedUid: string | undefined,
  broken?: BrokenCollections,
): InvalidInputError {
  const [addressed, ...others] = copies;
  const unshown = addressedUid && unshownReason(addressedUid, CALENDAR_UID_ECHO_LIMIT);
  const offer = unshown
    ? `its own id reaches it alone but ${unshown}, so to act on it ${OWN_ID_READ}`
    : `pass its own id "${echoCallerText(addressedUid, CALENDAR_UID_ECHO_LIMIT)}" as eventId to act on it`;
  const reach = addressedUid ? offer : 'no event id reaches that record alone through this server';
  return new InvalidInputError(
    `The event id "${echoCallerText(eventId, CALENDAR_URL_ECHO_LIMIT)}" is the url of one record and the id of `
    + `another, and this server will not ${actionVerb(action)} either without being told which. `
    + `The record at that url is ${describeEventCopies([addressed])}; ${reach}. `
    + `Other records it names: ${describeEventCopies(others)}; pass the url of the one you mean as eventId, unless another record's id is that same url.`
    + cutCopyUrls(others, OTHER_COPY_URL_READ)
    + describeBrokenCollections(broken),
  );
}
