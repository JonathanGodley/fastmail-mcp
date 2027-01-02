import type { DAVClient } from 'tsdav';
import type { CalendarClientMembers } from './caldav-client-members.js';
import type { CalendarObjectMatch } from './caldav-dav-answers.js';
import { isOneOrganizers, isWhollyOrganisedBy } from './caldav-invitation.js';
import { seriesPeople } from './caldav-occurrence-edit.js';
import { assessOccurrenceSeries, hiddenLayoutRefusal, wholeSeries } from './caldav-occurrence-series.js';
import { assertLoginIn } from './caldav-scheduling.js';
import { NOT_STEPPED } from './caldav-series-cut.js';
import { NAMED_OUTSIDE, NOT_ONE_ORGANIZER, RECEIVED_WRITES, SERIES_PEOPLE_REFUSALS } from './caldav-series-people.js';
import type { SeriesWrite } from './caldav-series-people.js';
import { withoutRepeatedDates } from './caldav-series-shift.js';
import { seriesSteps } from './caldav-series-steps.js';
import type { PeopleGate, SeriesPeopleRequest } from './caldav-series-types.js';
import { resolveDisplayName } from './caldav-types.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { resolveUsableTimezone } from './coerce.js';
import { getDefaultTimezone } from './email-formatter.js';
import { validateAttendeeEmail, validateOrganizerUsername } from './ical-attendees.js';
import { calendarObjectTitle, extractVEventBlocks, hasRecurrenceId } from './ical-components.js';
import { parseICalValue } from './ical-properties.js';
import { quoteParamValue } from './ical-text.js';

export type SeriesGatesClient = Pick<CalendarClientMembers,
  'cutGate' | 'wholeSeriesGate' | 'seriesPeopleGate' | 'schedulingAddresses' | 'datesReading' | 'config'
>;

/** Why this server will not cut this stored series in two, whichever occurrence is named, or undefined. */
export async function cutFault(caldav: SeriesGatesClient, ...args: Parameters<CalendarClientMembers['cutGate']>): Promise<string | undefined> {
  const gate = await caldav.cutGate(...args);
  return 'reason' in gate ? gate.reason : undefined;
}

/** `cutFault`, with this account's addresses for a series that can be cut. */
export async function cutGate(caldav: SeriesGatesClient, client: DAVClient, collectionUrl: string, data: string, action: 'update-from' | 'delete-from'): Promise<PeopleGate> {
  const gate = await caldav.wholeSeriesGate(client, collectionUrl, data, action);
  if ('reason' in gate) return gate;
  const assessed = assessOccurrenceSeries(data);
  if ('reason' in assessed) return assessed;
  const blocks = extractVEventBlocks(data);
  const { steppable, isEnded } = seriesSteps(blocks, resolveUsableTimezone(getDefaultTimezone()));
  if (isEnded) return { reason: 'its repeat rule ends before its first occurrence' };
  if (!steppable) return { reason: NOT_STEPPED };
  return parseICalValue(blocks.find(b => !hasRecurrenceId(b)) ?? '', 'UID')?.trim() ? gate : { reason: 'it is stored without an id' };
}

/**
 * Why `write` may not be made to this record because of the people on it, or undefined (#146):
 * only to a series this account organises, one with no organizer, or, for `RECEIVED_WRITES`, an
 * invitation. This is each write's only gate on people, and its case is one entry of `SERIES_PEOPLE_REFUSALS`.
 */
export async function seriesPeopleRefusal(caldav: SeriesGatesClient, ...args: Parameters<CalendarClientMembers['seriesPeopleGate']>): Promise<string | undefined> {
  const gate = await caldav.seriesPeopleGate(...args);
  return 'reason' in gate ? gate.reason : undefined;
}

/** `seriesPeopleRefusal`, with this account's addresses for a series that names an organizer. */
export async function seriesPeopleGate(caldav: SeriesGatesClient, client: DAVClient, collectionUrl: string, data: string, write: SeriesWrite, action?: string): Promise<PeopleGate> {
  const people = seriesPeople(data, false);
  if ('reason' in people) return people;
  const { organizers } = people;
  const own = organizers.length === 0 ? undefined : await caldav.schedulingAddresses(client, collectionUrl, action ?? (write === 'delete' ? 'delete' : 'update'));
  if (organizers.some(address => !own!.has(address))) {
    if (!isWhollyOrganisedBy(data, organizers)) return { reason: isOneOrganizers(data, organizers) ? NAMED_OUTSIDE : NOT_ONE_ORGANIZER };
    return RECEIVED_WRITES.has(write) ? { own, isReceived: true } : { reason: SERIES_PEOPLE_REFUSALS[write as keyof typeof SERIES_PEOPLE_REFUSALS] };
  }
  // An invitation's number is its organizer's, and no write here raises it.
  const numbered = seriesPeople(data, write !== 'delete');
  return 'reason' in numbered ? numbered : own ? { own } : {};
}

/**
 * The record as what judges its dates reads it: an invitation without the extra dates that only
 * repeat the rule's, or that nothing here can tell from those (`withoutRepeatedDates`). Every
 * write keeps them as stored.
 */
export async function datesReading(caldav: SeriesGatesClient, client: DAVClient, collectionUrl: string, data: string): Promise<string> {
  const without = withoutRepeatedDates(data, resolveUsableTimezone(getDefaultTimezone()));
  if (!without) return data;
  const gate = await caldav.seriesPeopleGate(client, collectionUrl, data, 'delete').catch(() => undefined);
  return gate && 'isReceived' in gate ? without.data : data;
}

/** Why this server will not make `write` to the whole of this stored series, or undefined. */
export async function wholeSeriesFault(caldav: SeriesGatesClient, ...args: Parameters<CalendarClientMembers['wholeSeriesGate']>): Promise<string | undefined> {
  const gate = await caldav.wholeSeriesGate(...args);
  return 'reason' in gate ? gate.reason : undefined;
}

/** `wholeSeriesFault`, with this account's addresses for a series that names an organizer. */
export async function wholeSeriesGate(caldav: SeriesGatesClient, client: DAVClient, collectionUrl: string, data: string, write: SeriesWrite, action?: string): Promise<PeopleGate> {
  const series = wholeSeries(await caldav.datesReading(client, collectionUrl, data));
  return 'reason' in series ? series : caldav.seriesPeopleGate(client, collectionUrl, data, write, action);
}

/** What a call asks of a series' guests, once `own` has come out of its gate; checks the new ones as on a single event. */
export async function seriesPeopleRequest(
  caldav: SeriesGatesClient, client: DAVClient, { calendar, object }: CalendarObjectMatch, eventId: string, own: Map<string, string> | undefined, notifyArg: boolean | undefined, participants?: UpdateEventFields['participants'],
): Promise<SeriesPeopleRequest> {
  const { username } = caldav.config;
  for (const p of participants ?? []) validateAttendeeEmail(p.email);
  let addresses = own;
  if (own === undefined && participants?.length) {
    addresses = await caldav.schedulingAddresses(client, calendar.url, 'update');
    validateOrganizerUsername(username);
    assertLoginIn(addresses, username);
  }
  return {
    own: addresses, isOrganised: own !== undefined, participants, notifyArg,
    organizer: { cn: `;CN=${quoteParamValue(resolveDisplayName(caldav.config.displayName, username))}`, login: username },
    unreadable: () => hiddenLayoutRefusal('update', calendarObjectTitle(object.data, eventId)),
  };
}
