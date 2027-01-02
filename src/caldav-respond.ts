import type { DAVClient } from 'tsdav';
import type { CalendarClientMembers } from './caldav-client-members.js';
import { asBrokenCollectionsField } from './caldav-collections.js';
import { assertDavOk, davCall } from './caldav-dav-answers.js';
import type { CalendarObjectMatch, DryRunOptions } from './caldav-dav-answers.js';
import { addressCollisionError, ambiguousEventIdError, eventNotFoundError, refuseUnreadableMatches } from './caldav-event-errors.js';
import { parseCalendarObject } from './caldav-event-parse.js';
import { answeredBlock, answersOn, isCancelled, receivedPlan, withBlock } from './caldav-invitation.js';
import { invitationOver } from './caldav-new-times.js';
import type { ScopeEnd } from './caldav-new-times.js';
import { occurrenceSeriesRefusal } from './caldav-occurrence-resolve.js';
import { assessOccurrenceSeries, hiddenLayoutRefusal, wholeSeries } from './caldav-occurrence-series.js';
import { recordAsHeld } from './caldav-series-clock.js';
import { eventEndMs } from './caldav-series-end.js';
import { withItsDates } from './caldav-series-length.js';
import { movedTo, shownStart } from './caldav-series-request.js';
import { veventEnd } from './caldav-series-steps.js';
import type { PeopleGate } from './caldav-series-types.js';
import { wholeRecord } from './caldav-stored-state.js';
import { matchesToCopies } from './caldav-uid-matches.js';
import type { RespondToCalendarEventResult, SchedulingOutcome, SeriesMail } from './caldav-write-results.js';
import { notASeries, recurringSeriesRefusal, wholeSeriesRefusal, writeScope } from './caldav-write-scope.js';
import { refuseContradictedZone } from './caldav-zone-offset.js';
import { echoCallerText, InvalidInputError, resolveUsableTimezone } from './coerce.js';
import { getDefaultTimezone } from './email-formatter.js';
import { nonServerAgent, organizerAddress, ownAttendeeLines, setAttendeePartstat } from './ical-attendees.js';
import { calendarObjectTitle, editVEvents, extractVEventBlocks, hasRecurrenceId, isRecurringSeriesResource, walkICalComponents } from './ical-components.js';
import { splitPropertyLine } from './ical-line.js';
import { asciiLower, calendarTitleOf, veventProperties } from './ical-properties.js';
import { icalNow, stamped } from './ical-revision.js';

export type RespondClient = Pick<CalendarClientMembers,
  'datesReading' | 'seriesPeopleGate' | 'wholeSeriesGate' | 'proveOccurrence' | 'nowMs' | 'settleReceivedOccurrence'
  | 'settleReceivedSeries' | 'getClient' | 'findCalendarObjectByUID' | 'schedulingAddresses' | 'refuseUnscopedAnswer'
  | 'answerSeries'
>;

const RESPONSE_PARTSTATS: Record<string, string> ={ accepted: 'ACCEPTED', declined: 'DECLINED', tentative: 'TENTATIVE' };

const CANCELLED_UNANSWERED = 'has been cancelled by its organizer, and the calendar server sends no reply to a cancelled event, so an answer written here would email nobody.';
const ENDED_UNANSWERED = 'has already ended, and this server does not answer an event that has ended.';

function respondPartstat(response: unknown): string {
  const key = typeof response === 'string' ? response.trim().toLowerCase() : undefined;
  if (key === undefined || !Object.hasOwn(RESPONSE_PARTSTATS, key)) {
    const received = typeof response === 'string' ? `"${echoCallerText(response)}"` : response === null ? 'null' : typeof response;
    throw new InvalidInputError(`response must be one of accepted, declined or tentative; received ${received}. Nothing was changed.`);
  }
  return RESPONSE_PARTSTATS[key];
}

/** Refuse an answer that does not say which part of a repeating invitation it is for. */
export async function refuseUnscopedAnswer(caldav: RespondClient, client: DAVClient, match: CalendarObjectMatch, title: string): Promise<never> {
  const data = match.object.data!;
  const assessed = assessOccurrenceSeries(await caldav.datesReading(client, match.calendar.url, data));
  const fault = async (gate: Promise<PeopleGate>) => { const found = await gate.catch(() => ({})); return 'reason' in found ? found.reason as string : undefined; };
  throw recurringSeriesRefusal('respond', title, {
    occurrence: 'reason' in assessed ? assessed.reason : await fault(caldav.seriesPeopleGate(client, match.calendar.url, data, 'occurrence', 'answer')),
    series: await fault(caldav.wholeSeriesGate(client, match.calendar.url, data, 'series', 'answer')),
  });
}

/**
 * Answer one occurrence of an invitation, or all of it, as the web app does (#146; measured,
 * docs/fastmail-action-availability.md, "A repeating invitation"): an answer to all leaves an
 * occurrence answered by itself as it was, and either stamps every block and raises no number.
 */
export async function answerSeries(
  caldav: RespondClient, client: DAVClient, match: CalendarObjectMatch, eventId: string, title: string, partstat: string, of: 'series' | { occurrence: unknown }, own: Map<string, string>, dryRun: boolean,
): Promise<Omit<RespondToCalendarEventResult, 'brokenCollections'>> {
  const stored = match.object.data!;
  const { url } = match.calendar;
  const configuredZone = resolveUsableTimezone(getDefaultTimezone());
  const isOwn = (key: string) => own.has(key);
  const reading = await caldav.datesReading(client, url, stored);
  const assessed = of === 'series' ? wholeSeries(reading) : assessOccurrenceSeries(reading);
  const gate = 'reason' in assessed ? assessed : await caldav.seriesPeopleGate(client, url, stored, of === 'series' ? 'series' : 'occurrence', 'answer');
  if ('reason' in gate) throw (of === 'series' ? wholeSeriesRefusal : occurrenceSeriesRefusal)('respond', title, gate.reason);
  const refuse = (why: string, what = '') => new InvalidInputError(`${what}"${echoCallerText(title)}" ${why} Nothing was changed.`);
  const blocks = extractVEventBlocks(stored);
  const master = blocks.find(block => !hasRecurrenceId(block))!;
  if (isCancelled(master)) throw refuse(CANCELLED_UNANSWERED);
  const now = icalNow();
  const answer = (block: string) => answeredBlock(block, isOwn, partstat, now);
  const outcome: SchedulingOutcome = { notify: true, source: 'caller', role: 'received' };
  const mailOf = (reached: string[], end: ScopeEnd): SeriesMail => ({ isOn: true, outcome, isReceived: true, plan: receivedPlan(reached, isOwn, outcome, end) });
  const result = (failure: string | undefined, answered: string[], keptAnswers = 0) => ({
    ...(failure === undefined ? { answered } : { unconfirmed: { failure, previousICalendar: wholeRecord(recordAsHeld(match)) } }), ...(keptAnswers > 0 ? { keptAnswers } : {}),
  });

  if (of !== 'series') {
    const proven = await caldav.proveOccurrence(client, match, of.occurrence, 'respond', eventId, configuredZone);
    const what = `occurrence "${echoCallerText(proven.named)}" of `;
    if (answersOn(proven.block, isOwn).size === 0) throw refuse('does not list this account among its attendees, so there is nothing to answer.', what);
    if (isCancelled(proven.block)) throw refuse(CANCELLED_UNANSWERED, what);
    const end = veventEnd(withItsDates(proven.block), configuredZone, caldav.nowMs());
    if (end.ended) throw refuse(ENDED_UNANSWERED, what);
    const { data: block, answered } = answer(proven.block);
    const mail = mailOf([proven.block], end);
    const data = withBlock(stored, proven, stamped(block, now), other => stamped(other, now));
    if (answered.length > 0) refuseContradictedZone(data, proven, 'respond', title, 'its organizer');
    if (dryRun) {
      return { plan: { ...mail.plan, ...(answered.length === 0 ? { unchanged: { of: 'occurrence' as const } } : {}), occurrence: { on: proven.resolved.display, title: calendarTitleOf(proven.block), ...movedTo(proven, configuredZone) } } };
    }
    if (answered.length === 0) return { unchanged: true };
    return result(await caldav.settleReceivedOccurrence(client, match, title, proven, block, data, mail, isOwn, 'respond', configuredZone), answered);
  }

  const series = answersOn(master, isOwn);
  if (series.size === 0) {
    throw refuse('lists this account among the attendees of some of its occurrences only, so it has no answer for all of them. Answer those with occurrence.');
  }
  const end = invitationOver(stored, reading, configuredZone, caldav.nowMs());
  if (end.ended) throw refuse(ENDED_UNANSWERED);
  const isAnsweredAlone = (block: string) => [...answersOn(block, isOwn)].some(([address, is]) => is !== 'needs-action' && is !== series.get(address));
  const answered = new Set<string>();
  let keptAnswers = 0;
  const next = blocks.map((block) => {
    if (block !== master && isCancelled(block)) return block;
    if (block !== master && isAnsweredAlone(block)) {
      if ([...answersOn(block, isOwn).values()].some(is => is !== asciiLower(partstat))) keptAnswers++;
      return block;
    }
    const given = answer(block);
    given.answered.forEach(address => answered.add(address));
    return given.data;
  });
  const mail = mailOf(blocks, end);
  if (dryRun) {
    const start = shownStart(master, configuredZone);
    return { plan: { ...mail.plan, ...(answered.size === 0 ? { unchanged: { of: 'series' as const } } : {}), ...(keptAnswers > 0 ? { keptAnswers } : {}), series: { firstStart: { before: start, after: start } } } };
  }
  if (answered.size === 0) return { unchanged: true, ...(keptAnswers > 0 ? { keptAnswers } : {}) };
  const data = editVEvents(stored, (_, i) => stamped(next[i], now));
  return result(await caldav.settleReceivedSeries(client, match, title, data, mail, isOwn, 'answer'), [...answered], keptAnswers);
}

/**
 * Answer an invitation (#198): set PARTSTAT on this account's own ATTENDEE lines and PUT the
 * resource back otherwise as stored, which makes Fastmail's calendar server mail the organiser
 * an iTIP REPLY (measured, docs/fastmail-action-availability.md). An attendee may change only
 * its own PARTSTAT, so nothing else is touched: no SEQUENCE, DTSTAMP or LAST-MODIFIED. A repeating
 * one is answered by the part `options` names (`answerSeries`).
 *
 * An answer always sends mail (JG's ruling), so every case in which the server would mail
 * nobody is refused (derived from upstream Cyrus): an address outside the scheduling address
 * set, no usable ORGANIZER, a SCHEDULE-AGENT other than SERVER on our line or the ORGANIZER,
 * and a cancelled event. An event that has ended, or cannot be placed in time, is refused too,
 * by JG's ruling; that is stricter than Cyrus, which by default replies until 7 days after the end.
 */
export async function respondToCalendarEvent(
  caldav: RespondClient, eventId: string, response: unknown, options: { occurrence?: unknown; series?: unknown } & DryRunOptions = {},
): Promise<RespondToCalendarEventResult> {
  const partstat = respondPartstat(response);
  const scope = writeScope('respond', options);
  const client = await caldav.getClient();
  const lookup = options.found ?? await caldav.findCalendarObjectByUID(eventId);
  // First: it is what guarantees the PUT carries If-Match, since tsdav drops a falsy etag.
  refuseUnreadableMatches(eventId, 'respond', lookup);
  const { matches, addressed, collision, brokenCollections } = lookup;
  const match = matches[0];
  const obj = match?.object;
  if (!obj) {
    throw eventNotFoundError(eventId, brokenCollections);
  }
  const copies = matchesToCopies(matches);
  if (!addressed && copies.length > 1) {
    throw ambiguousEventIdError(eventId, 'respond', copies, brokenCollections);
  }
  if (collision) {
    throw addressCollisionError(eventId, 'respond', copies, collision.addressedUid, brokenCollections);
  }
  // UNREACHABLE DEFENCE, as on update.
  if (!obj.data || extractVEventBlocks(obj.data).length === 0) {
    throw new Error('Cannot answer event: no iCal data found');
  }
  const title = calendarObjectTitle(obj.data, eventId);
  if (!walkICalComponents(obj.data)) {
    throw hiddenLayoutRefusal('respond', title);
  }
  const isSeries = isRecurringSeriesResource(obj.data);
  if (scope === 'series' && !isSeries) throw notASeries('respond', title);
  if (scope !== undefined && !isSeries) {
    throw new InvalidInputError(
      `${scope} was passed, but "${echoCallerText(title)}" is not a repeating event, so it has no occurrences to answer. Nothing was answered. To answer this event, call again without ${scope}.`,
    );
  }

  const addresses = await caldav.schedulingAddresses(client, match.calendar.url);
  const isOwn = (address: string) => addresses.has(address);
  const name = `"${echoCallerText(title)}"`;
  const refuse = (why: string) => new InvalidInputError(`${name} ${why} Nothing was changed.`);
  const organizers = veventProperties(obj.data, 'ORGANIZER').map((property) => {
    const split = splitPropertyLine(property.text);
    const address = split && organizerAddress(split.value);
    return { params: split?.head.slice(1) ?? [], key: address === undefined ? undefined : asciiLower(address) };
  });
  // The first ORGANIZER is the one Cyrus reads; an own address on any of them is refused below.
  if (organizers[0]?.key === undefined) {
    throw refuse('has no organizer, so it is not an invitation and there is nobody to send an answer to.');
  }
  if (organizers.some(o => o.key !== undefined && isOwn(o.key))) {
    throw refuse('is your own event: its organizer is one of this account\'s addresses, so there is no invitation to answer.');
  }
  const own = ownAttendeeLines(obj.data, isOwn);
  if (own.length === 0) {
    throw new InvalidInputError(
      `This account is not invited on this copy of ${name}: none of its attendees is one of this account's calendar addresses, `
      + 'so there is nothing to answer. Nothing was changed.',
    );
  }
  for (const line of own) {
    const agent = nonServerAgent(line.head.slice(1));
    if (agent !== undefined) {
      throw refuse(`lists you with a scheduling agent of "${echoCallerText(agent)}", which tells the calendar server to leave your replies `
        + 'to another client, so an answer written here would email nobody.');
    }
  }
  for (const organizer of organizers) {
    const agent = nonServerAgent(organizer.params);
    if (agent !== undefined) {
      throw refuse(`has an organizer with a scheduling agent of "${echoCallerText(agent)}", which tells the calendar server to leave replies `
        + 'to the organizer to another client, so an answer written here would email nobody.');
    }
  }
  if (isSeries) {
    const { answered, ...answer } = scope === undefined ? await caldav.refuseUnscopedAnswer(client, match, title)
      : await caldav.answerSeries(client, match, eventId, title, partstat, scope === 'occurrence' ? { occurrence: options.occurrence } : 'series', addresses, options.dryRun ?? false);
    return { ...(answered && { answered: answered.map(address => addresses.get(address)!) }), ...answer, brokenCollections: asBrokenCollectionsField(brokenCollections) };
  }
  if (veventProperties(obj.data, 'STATUS').some(p => asciiLower((splitPropertyLine(p.text)?.value ?? '').trim()) === 'cancelled')) {
    throw refuse(CANCELLED_UNANSWERED);
  }
  const configuredZone = resolveUsableTimezone(getDefaultTimezone());
  const endMs = eventEndMs(parseCalendarObject(obj, { configuredZone }), configuredZone);
  if (endMs === undefined) {
    throw refuse('cannot be placed in time: its start or its end cannot be read, so this server cannot tell whether it has ended.');
  }
  if (endMs <= Date.now()) {
    throw refuse(ENDED_UNANSWERED);
  }

  const { data, answered } = setAttendeePartstat(obj.data, isOwn, partstat);
  if (answered.length === 0) {
    return { unchanged: true, brokenCollections: asBrokenCollectionsField(brokenCollections) };
  }
  const resp = await davCall(() => client.updateCalendarObject({ calendarObject: { ...obj, data } }));
  assertDavOk(resp, 'answer calendar event');
  return {
    answered: answered.map(address => addresses.get(address)!),
    brokenCollections: asBrokenCollectionsField(brokenCollections),
  };
}
