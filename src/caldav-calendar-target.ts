import type { DAVCalendar } from 'tsdav';
import { describeBrokenCollections } from './caldav-collections.js';
import { CALENDAR_NAME_LIST_CAP, CALENDAR_URL_ECHO_LIMIT, cutOrAltered } from './caldav-limits.js';
import type { BrokenCollections } from './caldav-types.js';
import { echoCallerText, InvalidInputError } from './coerce.js';

/**
 * The display name of Fastmail's hidden task collection, which `list_calendars` and the
 * not-found error both hide.
 */
const HIDDEN_TASK_CALENDAR_NAME = 'DEFAULT_TASK_CALENDAR_NAME';

/**
 * The one place a DAV `displayName` is turned into a name: tsdav types it `string`, but hands
 * through whatever xml-js produced (`fetchCalendars`, tsdav 2.3.1). MEASURED shapes:
 *
 *   <displayname>Work</displayname>                 "Work"          a plain string
 *   <displayname>2026</displayname>                 2026            a NUMBER
 *   <displayname>true</displayname>                 true            a BOOLEAN
 *   <displayname><![CDATA[2026]]></displayname>     "2026"          a STRING, not a number
 *   <displayname/>  or  <displayname></displayname> {}              an EMPTY OBJECT
 *   <D:displayname xml:lang="en"/>                  {_attributes:…} an OBJECT
 *   <displayname>A</displayname> twice              ['A','B']       an ARRAY
 *   (property absent)                               undefined
 *
 * `{_cdata}` and `{_text}` are DEFENSIVE only: tsdav flattens both today, so do not build a
 * fixture believing them reachable.
 *
 * tsdav's `nativeType` coerces numeric or boolean TEXT (not CDATA), lossily: `1e3` arrives as
 * 1000. The invariant kept is that the returned name resolves when passed back as `calendarId`,
 * since both sides come through here. `String({})` is a truthy "[object Object]", which is why
 * this exists. An ARRAY (duplicate elements) is deliberately undefined, not "A,B". No fallback
 * lives here: each call site degrades differently.
 */
export function unwrapDisplayName(raw: unknown): string | undefined {
  const scalar =
    typeof raw === 'object' && raw !== null
      ? (raw as { _cdata?: unknown; _text?: unknown })._cdata ??
        (raw as { _text?: unknown })._text
      : raw;
  if (typeof scalar === 'string') {
    const trimmed = scalar.trim();
    return trimmed.length > 0 ? trimmed : undefined;
  }
  // A parser-typed name is still the user's name for the calendar.
  if (typeof scalar === 'number' && Number.isFinite(scalar)) return String(scalar);
  if (typeof scalar === 'boolean') return String(scalar);
  return undefined;
}

/**
 * The collections the event tools read, write and name: not one that declares a component set
 * without events (a task list), nor the one hidden by name. A collection that declares no set is
 * kept, since CalDAV lets it hold any component, events included.
 */
export function selectableCalendars(calendars: DAVCalendar[]): DAVCalendar[] {
  return calendars.filter(({ displayName, components }) =>
    unwrapDisplayName(displayName) !== HIDDEN_TASK_CALENDAR_NAME && (!components?.length || components.includes('VEVENT')));
}

/**
 * The task lists: the collections that declare they hold tasks (#197). One that declares no set is
 * not one, though CalDAV lets it hold any component; the event tools offer it.
 */
export function taskLists(collections: DAVCalendar[]): DAVCalendar[] {
  return collections.filter(({ components }) => components?.includes('VTODO'));
}

const CALENDAR_ID_READ = 'call list_calendars and pass that calendar\'s `id` as calendarId';
export const TASK_LIST_URL_READ = 'call list_task_lists and pass that list\'s `url` as listId';

/** Collections as a refusal offers them, quoted and capped, '' for none; `unshown` is what `cutOrAltered` adds. */
export function namedCollections(collections: DAVCalendar[], instead: string): { names: string; unshown: string } {
  // A nameless collection is listed by its URL, an id that works, at the URL bound.
  const entries = collections
    .map(c => {
      const name = unwrapDisplayName(c.displayName);
      if (name !== undefined) return { text: name, limit: undefined };
      const url = typeof c.url === 'string' ? c.url.trim() : '';
      return url.length > 0 ? { text: url, limit: CALENDAR_URL_ECHO_LIMIT } : undefined;
    })
    .filter((e): e is { text: string; limit: number | undefined } => e !== undefined);
  const listed = entries.slice(0, CALENDAR_NAME_LIST_CAP);
  const shown = listed
    .map(e => `"${echoCallerText(e.text, e.limit)}"`)
    .join(', ');
  const more = entries.length > CALENDAR_NAME_LIST_CAP ? `, …and ${entries.length - CALENDAR_NAME_LIST_CAP} more` : '';
  return { names: `${shown}${more}`, unshown: cutOrAltered(listed, 'name or url', instead) };
}

/**
 * The one "no calendar matched that id" error, raised by BOTH the read and the write path.
 *
 * Names are matched CASE-SENSITIVELY, so the available names are listed for the caller to fix
 * the spelling. The listing is filtered HERE so neither path can advertise the hidden task
 * collection.
 *
 * `broken` (#136): a collection that failed to list has no name and no calendar entry, so any
 * id aimed at it lands here; naming the broken paths stops the miss reading as proof the
 * calendar does not exist.
 */
function calendarNotFoundError(
  calendarId: unknown,
  available: DAVCalendar[],
  broken?: BrokenCollections,
): InvalidInputError {
  const { names, unshown } = namedCollections(selectableCalendars(available), CALENDAR_ID_READ);
  const listing = names === '' ? '' : ` Available calendars: ${names}.${unshown}`;
  // Quoted so an empty or blank value is visible; at the URL bound because the rejected value is
  // often a mistyped URL, which 60 characters would not distinguish.
  return new InvalidInputError(
    `Calendar not found: "${echoCallerText(calendarId, CALENDAR_URL_ECHO_LIMIT)}". calendarId takes either a calendar's URL ` +
    '(its `id` from list_calendars) or its display name, and the name is matched case-sensitively; ' +
    'surrounding whitespace is ignored on both sides, and list_calendars reports the trimmed name.' +
    `${listing}${describeBrokenCollections(broken)}`,
  );
}

/**
 * The refusal BOTH calendar paths raise when a `calendarId` NAMES more than one calendar
 * (#173), written once so a read and a write state a single rule.
 *
 * A display name is not unique per account (a shared calendar is named by its owner), and
 * neither a union nor a first pick says which calendar was meant.
 *
 * THE WAY OUT IS THE URL, which cannot be made ambiguous: the resolver tries the url form FIRST,
 * so a decoy calendar whose NAME spells another's url cannot make the remedy circular. Same
 * rule as `ambiguousEventIdError` (#101); see docs/conventions.md.
 */
function ambiguousCalendarNameError(
  calendarId: unknown,
  matches: DAVCalendar[],
  broken?: BrokenCollections,
): InvalidInputError {
  // The same caps and bounds as `calendarNotFoundError`. Deliberately NOT
  // `AMBIGUOUS_COPY_URL_ECHO_LIMIT`: these are COLLECTION urls, which `list_calendars` always
  // hands back whole. A name is not checked by `cutOrAltered`: its url is offered beside it.
  const listed = matches.slice(0, CALENDAR_NAME_LIST_CAP);
  const shown = listed
    .map(c => `"${echoCallerText(unwrapDisplayName(c.displayName), undefined)}" ("${echoCallerText(c.url, CALENDAR_URL_ECHO_LIMIT)}")`)
    .join(', ');
  const more = matches.length > CALENDAR_NAME_LIST_CAP
    ? `, …and ${matches.length - CALENDAR_NAME_LIST_CAP} more`
    : '';
  // Double-quoted because the echo's neutralisation protects only double-quoted spans.
  //
  // THE BROKEN-COLLECTION CLAUSE IS NOT OPTIONAL (#136): an unsearched collection may hold one
  // more calendar of that name, so the account-wide count would read as complete.
  return new InvalidInputError(
    `The calendarId "${echoCallerText(calendarId, CALENDAR_URL_ECHO_LIMIT)}" names ${matches.length} calendars ` +
    'in this account, and this server will not guess which one you mean. ' +
    `The calendars are: ${shown}${more}. ` +
    "Pass that calendar's URL (its `id` from list_calendars) as calendarId instead — a calendar URL " +
    'addresses exactly one collection, whatever else carries that display name, and this parameter ' +
    `accepts a URL wherever it accepts a name.${cutOrAltered(listed.map(c => ({ text: c.url, limit: CALENDAR_URL_ECHO_LIMIT })), 'url', CALENDAR_ID_READ)}`
    + describeBrokenCollections(broken),
  );
}

/**
 * Resolve a `calendarId` to EXACTLY ONE calendar, or refuse: the one rule for the read and
 * write paths (#173). The read path's read-everything branch is deliberately outside it.
 *
 * FAIL-CLOSED ON AN EMPTY VALUE. The name arm cannot match a blank, but the URL comparison is
 * raw, so it is GUARDED: a calendar with an empty url would otherwise be addressed by an empty
 * `calendarId`. The read path's presence test must also stop an empty value reaching here.
 */
export function resolveCalendarTarget(
  calendarId: unknown,
  selectable: DAVCalendar[],
  broken?: BrokenCollections,
): DAVCalendar {
  const matched = matchCollections(calendarId, selectable);
  // A miss must throw: an empty read would answer "you are free" because of a typo.
  if (matched.length === 0) throw calendarNotFoundError(calendarId, selectable, broken);
  if (matched.length > 1) throw ambiguousCalendarNameError(calendarId, matched, broken);
  return matched[0]!;
}

/** `resolveCalendarTarget`'s match, for a task list too: the one collection the id is the url of, else every one it names. */
export function matchCollections(id: unknown, selectable: DAVCalendar[]): DAVCalendar[] {
  const requested = typeof id === 'string' ? id.trim() : id;
  // BOTH SIDES through the same normaliser: tsdav delivers a calendar called "2026" as a number.
  const requestedName = unwrapDisplayName(requested);

  // ADDRESSED BEATS NAMED, in a SEPARATE PASS (see ambiguousCalendarNameError).
  const addressed = selectable.find(
    c => typeof c.url === 'string' && c.url.length > 0 && c.url === requested,
  );
  if (addressed) return [addressed];
  return requestedName === undefined
    ? []
    : selectable.filter(c => unwrapDisplayName(c.displayName) === requestedName);
}
