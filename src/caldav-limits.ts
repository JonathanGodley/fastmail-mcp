import { describeUntrustedAt, echoCallerText } from './coerce.js';

// Calendar display names are server/user data of unbounded length, so a listing of them is
// capped the way every other echoed list in this server is.
export const CALENDAR_NAME_LIST_CAP = 20;

// A calendar URL in the not-found error is offered as a `calendarId` to paste back, so the bound
// leaves room for a real one: Fastmail's prefix alone is 47 characters before the address. A longer
// one is cut, and the message says so (`cutOrAltered`). Names keep the 60-char default.
export const CALENDAR_URL_ECHO_LIMIT = 200;

/**
 * The bound on ONE broken collection's path wherever it is echoed (#136). Not a share of
 * CALENDAR_URL_ECHO_LIMIT: that is a handle to pass back, this is a path the caller can
 * only recognise, not act on.
 */
export const BROKEN_COLLECTION_PATH_ECHO_LIMIT = 160;

/**
 * How many broken collections one message names before the rest are counted. A home listing
 * that failed wholesale would otherwise put every path it holds into the note.
 */
export const BROKEN_COLLECTION_LIST_CAP = 5;

/**
 * How many copies the ambiguity messages name before the rest are counted (#101). Higher than
 * `BROKEN_COLLECTION_LIST_CAP`: a copy that is not named cannot be chosen.
 */
export const AMBIGUOUS_COPY_LIST_CAP = 12;

/**
 * The bound on ONE copy's calendar and resource URL in the ambiguity report (#101). A resource
 * url is a collection url plus a UID-derived name (120 characters allowed here), and it is the
 * handle the caller must pass back; one that is cut is read whole elsewhere (`cutOrAltered`).
 */
export const AMBIGUOUS_COPY_URL_ECHO_LIMIT = 320;

/**
 * The bound on a stored UID echoed as an id to pass back. Nothing caps a UID's length, and
 * Exchange-generated ones run past 100 hex characters, so 320 keeps every real UID whole while
 * a hostile one still cannot fill the reply.
 */
export const CALENDAR_UID_ECHO_LIMIT = 320;

/**
 * Why `echoCallerText(value, limit)` is not `value` itself, or undefined where it is. A message
 * offers a value to pass back only where it is, since the caller pastes what it is shown; otherwise
 * it names the read that gives the value whole (#357).
 */
export function unshownReason(value: string, limit?: number) {
  const clean = echoCallerText(value, Infinity);
  if (echoCallerText(value, limit) !== clean) return 'is longer than an error message shows';
  return clean === value ? undefined : 'holds a character an error message does not show';
}

/**
 * An event's id or url quoted in a result, with a note after it where `describeUntrustedAt` does not
 * show the value whole (#368). `read` names where to get it.
 */
export function quotedHandle(what: 'id' | 'url', value: string, limit: number, read = ''): string {
  const shown = describeUntrustedAt(value, limit);
  if (shown === value) return `"${shown}"`;
  const reason = shown === describeUntrustedAt(value, Infinity) ? 'holds a character a result does not show' : 'is longer than a result shows';
  return `"${shown}" (not whole: the ${what} ${reason}${read})`;
}

/** What a message that lists values to choose from adds where one of `listed` is not shown whole; '' where all are. */
export function cutOrAltered(listed: Array<{ text: string; limit?: number }>, what: string, instead: string): string {
  return listed.some(({ text, limit }) => unshownReason(text, limit) !== undefined)
    ? ` At least one ${what} listed here is cut or altered, so do not pass it as shown: ${instead}.` : '';
}

/**
 * The bound on tsdav's own text inside the login refusal (#182).
 *
 * Wider than `describeUntrusted`'s 64 default because the status code sits at the END of
 * `Invalid credentials: PROPFIND <url> returned 401 Unauthorized`.
 */
export const LOGIN_FAILURE_ECHO_LIMIT = 200;

/**
 * The bound on a tsdav call's rejection (#235). With the longest standard reason phrase, tsdav's
 * text up to the body, `Collection query failed: 511 Network Authentication Required. Raw response: `,
 * is 76 characters, so a standard phrase leaves 124 for the start of the body. The phrase is
 * the server's choice; a longer one leaves less.
 */
export const DAV_REJECTION_ECHO_LIMIT = 200;

/**
 * The bound on the zone a calendar write's success sentence names (#182). Outlook writes Windows
 * display names such as "(UTC+01:00) Belgrade, Bratislava, Budapest, Ljubljana, Prague" as TZIDs.
 * The success sentence is the only place the caller learns what was written, so it gets the wider
 * bound; the refusals that name a stored zone only explain a conflict, so they keep
 * `ZONE_ECHO_LIMIT`.
 */
export const WRITTEN_ZONE_ECHO_LIMIT = 100;

export const counted = (n: number, one: string) => `${n} ${n === 1 ? one : `${one}s`}`;
