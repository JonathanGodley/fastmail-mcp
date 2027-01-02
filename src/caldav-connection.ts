import { DAVClient } from 'tsdav';
import { selectableCalendars, unwrapDisplayName } from './caldav-calendar-target.js';
import type { CalendarClientMembers } from './caldav-client-members.js';
import { asBrokenCollectionsField, brokenCollectionsInAnswer, describeBrokenCollections } from './caldav-collections.js';
import type { CapturedDavAnswer, DiscoveredCalendars } from './caldav-collections.js';
import { assertDavOk, davCall } from './caldav-dav-answers.js';
import { LOGIN_FAILURE_ECHO_LIMIT } from './caldav-limits.js';
import type { CalendarListResult } from './caldav-types.js';
import { describeUntrustedAt } from './coerce.js';

export type ConnectionClient = Pick<CalendarClientMembers,
  'client' | 'serverUrl' | 'config' | 'getClient' | 'calendars' | 'listCalendarHome' | 'assertCalendarHomeReachable'
  | 'discoverCalendars'
>;

export async function getClient(caldav: ConnectionClient): Promise<DAVClient> {
  if (caldav.client) return caldav.client;

  const client = new DAVClient({
    serverUrl: caldav.serverUrl(),
    credentials: {
      username: caldav.config.username,
      password: caldav.config.password,
    },
    authMethod: 'Basic',
    defaultAccountType: 'caldav',
    // Following a redirect would replay the Basic credential at whatever host it names.
    // tsdav merges this into every underlying fetch. See docs/security-model.md.
    fetchOptions: { redirect: 'error' },
  });

  // Assigned to `caldav.client` only after login() resolves, so a failed login is retried
  // next call instead of a dead client being cached (#143).
  try {
    await client.login();
  } catch (e) {
    const detail = e instanceof Error ? e.message : String(e);
    // A plain Error: configuration, not caller input. `detail` is remote-authored, so it takes
    // `describeUntrustedAt`, which also redacts an echoed credential (#182).
    throw new Error(
      `CalDAV login failed: "${describeUntrustedAt(detail, LOGIN_FAILURE_ECHO_LIMIT)}". Check the configured CalDAV app password ` +
      `(a separate credential from the Fastmail JMAP API token).`,
    );
  }

  caldav.client = client;
  return caldav.client;
}

/**
 * Discover the account's calendars, failing loudly instead of returning an empty list.
 *
 * tsdav's `fetchCalendars` never checks `response.ok`, so a failed PROPFIND returns `[]`,
 * which read as "no events" (#100). Only a non-empty result is cached.
 *
 * An empty-BUT-SUCCESSFUL discovery is a failure too; do not "tidy" it into `[]`. A Fastmail
 * account always has a calendar, and an empty answer to an availability question reads as
 * free time. Revisit if that account-shape assumption stops holding.
 */
export async function discoverCalendars(caldav: ConnectionClient): Promise<DiscoveredCalendars> {
  const client = await caldav.getClient();
  if (caldav.calendars && caldav.calendars.length > 0) {
    return { calendars: caldav.calendars, brokenCollections: [] };
  }

  const { calendars, brokenCollections } = await caldav.listCalendarHome(client);
  // A home that holds only what these tools do not offer is as empty to them as one that lists nothing.
  if (selectableCalendars(calendars).length > 0) {
    // NEVER CACHED WHILE A COLLECTION IS BROKEN, or a transient failure would become permanent
    // and its note would vanish on the next call.
    if (brokenCollections.length === 0) caldav.calendars = calendars;
    return { calendars, brokenCollections };
  }

  // Empty: re-ask with a status-checked PROPFIND, since the status is what fetchCalendars
  // discarded. Only on the already-broken path.
  await caldav.assertCalendarHomeReachable();
  throw new Error(
    'Calendar discovery returned no calendars. The CalDAV server answered successfully but listed ' +
    'no calendar these tools can use, so no calendar could be read — this is reported as an error rather ' +
    `than an empty result, because an empty result would read as "there are no events".${describeBrokenCollections(brokenCollections)}`,
  );
}

/** Every collection in the calendar home, asked for afresh, with what failed beside it and the answer it was read from. */
export async function listCalendarHome(client: DAVClient): Promise<DiscoveredCalendars & { answer: CapturedDavAnswer | undefined }> {
  // THE SAME ANSWER TSDAV PARSED, NEVER A SECOND REQUEST (#136), which could disagree. The
  // wrapper delegates to the client's own fetch, so `redirect: 'error'` still applies. The
  // FIRST request is the home PROPFIND; if a future tsdav reorders, nothing sits under the home
  // and nothing is flagged, the safe direction.
  const baseFetch = client.fetchOverride ?? globalThis.fetch;
  let capturedHomeListing: CapturedDavAnswer | undefined;
  const capturingFetch: typeof globalThis.fetch = async (input, init) => {
    const response = await baseFetch(input, init);
    if (capturedHomeListing === undefined) {
      // CLONED, because tsdav reads the body itself and a body can only be read once.
      capturedHomeListing = {
        body: await response.clone().text(),
        status: response.status,
        contentType: response.headers.get('content-type'),
      };
    }
    return response;
  };

  const calendars = await davCall(() => client.fetchCalendars({ fetch: capturingFetch }));
  // An empty home URL needs no case: `findBrokenCalendarHomeCollections` reports nothing for it.
  const homeUrl = (client as any).account?.homeUrl;
  const brokenCollections = typeof homeUrl === 'string' && capturedHomeListing !== undefined
    ? await brokenCollectionsInAnswer(capturedHomeListing, homeUrl)
    : [];
  return { calendars, brokenCollections, answer: capturedHomeListing };
}

/** Status-check the calendar-home PROPFIND that discovery runs, and throw on any non-2xx. */
export async function assertCalendarHomeReachable(caldav: ConnectionClient): Promise<void> {
  const client = await caldav.getClient();
  const homeUrl = (client as any).account?.homeUrl;
  if (!homeUrl) {
    throw new Error('Calendar discovery failed: the CalDAV account has no calendar home URL.');
  }
  const responses = await davCall(() => client.propfind({
    url: homeUrl,
    props: { 'd:resourcetype': {} },
    depth: '1',
  }));
  assertDavOk(responses, 'discover calendars');
}

export async function getCalendars(caldav: ConnectionClient): Promise<CalendarListResult> {
  const { calendars, brokenCollections } = await caldav.discoverCalendars();

  const listed = selectableCalendars(calendars)
    .map(c => ({
      id: c.url || '',
      displayName: unwrapDisplayName(c.displayName) ?? 'Unnamed',
      url: c.url || '',
      description: c.description || undefined,
      // tsdav passes `calendarColor` through raw, so `<calendar-color/>` arrives as `{}`. Not
      // `unwrapDisplayName`: its number/boolean coercions would make a bad colour plausible.
      color: typeof (c as any).calendarColor === 'string' && (c as any).calendarColor.trim().length > 0
        ? (c as any).calendarColor.trim()
        : undefined,
    }));
  return { calendars: listed, brokenCollections: asBrokenCollectionsField(brokenCollections) };
}
