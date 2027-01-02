import type { DAVClient } from 'tsdav';
import type { CalendarClientMembers } from './caldav-client-members.js';
import { CALDAV_URL_MATCH_BASE, collectionPathSegments, resolveCollectionUrl } from './caldav-urls.js';
import { addressText, calendarAddress, hasMailto } from './ical-attendees.js';
import { extractVEvent, normalizeMasterVEventFirst } from './ical-components.js';
import { asciiLower, hasICalProperty } from './ical-properties.js';

export type AddressesClient = Pick<CalendarClientMembers, 'schedulingAddresses'>;

/** `planCalendarCreate` could not read this account's calendar addresses, so cannot tell who is a guest. */
export class AddressSetUnreadableError extends Error {}

const asList = (value: unknown): any[] => (Array.isArray(value) ? value : value === undefined || value === null ? [] : [value]);

/**
 * An href as compared with the collection's url: resolved against it, each path segment decoded on
 * its own, for the reasons at `collectionPathSegments`, and trailing slashes dropped. An empty
 * segment inside the path counts.
 */
function collectionHrefKey(href: string, collectionUrl: string): string {
  const base = resolveCollectionUrl(collectionUrl, CALDAV_URL_MATCH_BASE)?.href ?? CALDAV_URL_MATCH_BASE;
  const url = resolveCollectionUrl(href, base);
  if (url === undefined) return href;
  const path = url.pathname.split('/').map(segment => collectionPathSegments(segment)[0] ?? '').join('/');
  return `${url.origin}${path.replace(/\/+$/, '')}`;
}

/**
 * The collection's own calendar-user-address-set from a Depth-0 PROPFIND answer: its hrefs when
 * the collection's response holds the property in a 200 propstat, 'absent' when it holds it in a
 * 404 propstat, and undefined for any other answer, which the caller refuses. Read off the parse
 * tsdav keeps in `raw`, because its `props` drop a failed propstat whatever its status, and its
 * `ok` reflects the HTTP status, so a 2xx it could not parse still reads as ok.
 */
function collectionAddressSet(responses: unknown, collectionUrl: string): string[] | 'absent' | undefined {
  const list = asList(responses);
  if (list.length === 0 || list.some(r => !r?.ok)) return undefined;
  const wanted = collectionHrefKey(collectionUrl, collectionUrl);
  const ours = asList(list[0]?.raw?.multistatus?.response)
    .filter(r => typeof r?.href === 'string' && collectionHrefKey(r.href, collectionUrl) === wanted);
  if (ours.length !== 1) return undefined;
  const holding = asList(ours[0].propstat)
    .filter(ps => ps?.prop !== null && typeof ps?.prop === 'object' && 'calendarUserAddressSet' in ps.prop);
  if (holding.length !== 1) return undefined;
  const status = /^\S+\s+(\d{3})/.exec(String(holding[0].status ?? ''))?.[1];
  if (status === '404') return 'absent';
  if (status !== '200') return undefined;
  // An href element tsdav did not keep as text (a number, an empty one) stays as '', so a set of
  // only those is refused as holding no mail address rather than read as absent.
  return asList(holding[0].prop.calendarUserAddressSet?.href).map(h => (typeof h === 'string' ? h : ''));
}

/**
 * This account's scheduling addresses, keyed by `calendarAddressKey`: the event collection's
 * own calendar-user-address-set when it carries one, the principal's otherwise, which is the
 * order upstream Cyrus takes them in. Cyrus schedules only for this set when it is non-empty
 * (derived from upstream Cyrus, calsched_support.c), so the login name is never added: an
 * answer under an address outside the set would write a status and mail nobody. Fails closed.
 */
export async function schedulingAddresses(client: DAVClient, collectionUrl: string, action = 'answer'): Promise<Map<string, string>> {
  const loginTest = 'so it cannot tell whether the CalDAV login is one of them. Nothing was changed.';
  const unreadable = () => new Error(action === 'create'
    ? `Cannot create: this server could not read this account's calendar addresses, ${loginTest} Retry the call.`
    : `Cannot ${action}: this server could not read this account's calendar addresses (the CalDAV `
    + `calendar-user-address-set), so it cannot tell ${action === 'answer' ? 'which attendee is you' : action === 'update' ? 'how the server schedules this event' : 'whether you organise this event'}. Nothing was changed. Retry the call.`,
  );
  let hrefs: string[] | undefined;
  try {
    const collection = collectionAddressSet(
      await client.propfind({ url: collectionUrl, props: { 'c:calendar-user-address-set': {} }, depth: '0' }),
      collectionUrl,
    );
    if (collection === undefined) throw unreadable();
    hrefs = collection === 'absent' || collection.length === 0 ? undefined : collection;
    if (hrefs === undefined) {
      if (!client.account) throw unreadable();
      // tsdav throws by itself on a non-ok answer here.
      hrefs = await client.fetchCalendarUserAddresses({ account: client.account });
    }
  } catch {
    throw unreadable();
  }
  const addresses = new Map<string, string>();
  for (const href of hrefs.filter(hasMailto)) {
    const address = calendarAddress(href);
    if (address && !addresses.has(asciiLower(address))) addresses.set(asciiLower(address), addressText(address));
  }
  if (addresses.size === 0) {
    throw new Error(action === 'create'
      ? `Cannot create: this account's calendar address set holds no mail address, ${loginTest}`
      : `Cannot ${action}: this account's calendar address set holds no mail address, so ${action === 'update' ? 'it cannot tell how the server schedules this event' : `no ${action === 'answer' ? 'attendee' : 'organizer'} line can be yours`}. Nothing was changed.`,
    );
  }
  return addresses;
}

/**
 * The test `eventSchedulingFacts` matches an ORGANIZER against (#271), or undefined for an event
 * with no ORGANIZER, which needs none. A write refuses when the set cannot be read; a read
 * (`action` omitted) gets undefined and reports the role as unknown.
 */
export async function ownAddressTest(
  caldav: AddressesClient, client: DAVClient, collectionUrl: string, data: string, action?: string,
): Promise<((key: string) => boolean) | undefined> {
  if (!hasICalProperty(extractVEvent(normalizeMasterVEventFirst(data)) ?? '', 'ORGANIZER')) return undefined;
  try {
    const addresses = await caldav.schedulingAddresses(client, collectionUrl, action);
    return key => addresses.has(key);
  } catch (err) {
    if (action !== undefined) throw err;
    return undefined;
  }
}
