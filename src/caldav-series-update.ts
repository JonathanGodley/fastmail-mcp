import type { DAVClient } from 'tsdav';
import type { CalendarClientMembers } from './caldav-client-members.js';
import { asBrokenCollectionsField } from './caldav-collections.js';
import type { CalendarObjectMatch } from './caldav-dav-answers.js';
import { KEEP_DEFAULT_REMINDERS } from './caldav-event-reminders.js';
import { invitesSilent } from './caldav-guest-lines.js';
import { NOTIFY_ALONE, receivedDeleteMail } from './caldav-invitation.js';
import { invitationOver, seriesOver, toldSkippedStart, withClocksKept } from './caldav-new-times.js';
import { withoutReset } from './caldav-notify.js';
import { ruledSeries, wholeSeries } from './caldav-occurrence-series.js';
import type { RuledSeries } from './caldav-occurrence-series.js';
import { recordAsHeld } from './caldav-series-clock.js';
import { isRemakeable, toldChange } from './caldav-series-cut.js';
import { withItsDates } from './caldav-series-length.js';
import { seriesDeleteHeaders, seriesDeleteMail, seriesHeaders } from './caldav-series-people.js';
import { planWholeSeries } from './caldav-series-plan.js';
import { droppedParts, shownStart } from './caldav-series-request.js';
import { veventEnd } from './caldav-series-steps.js';
import type { AskedOfSeries, WholeSeriesRequest } from './caldav-series-types.js';
import { wholeRecord } from './caldav-stored-state.js';
import type { BrokenCollections } from './caldav-types.js';
import { ownUid } from './caldav-uid-matches.js';
import type { DeleteCalendarEventResult, UpdateCalendarEventResult, UpdateEventFields } from './caldav-write-results.js';
import { wholeSeriesRefusal } from './caldav-write-scope.js';
import { InvalidInputError, resolveUsableTimezone } from './coerce.js';
import { getDefaultTimezone } from './email-formatter.js';
import { calendarObjectTitle, extractVEventBlocks } from './ical-components.js';

export type SeriesUpdateClient = Pick<CalendarClientMembers,
  'wholeSeriesGate' | 'updateReceivedSeries' | 'seriesPeopleRequest' | 'config' | 'nowMs' | 'settleSeriesWrite' | 'datesReading'
>;

/**
 * Change every occurrence of a repeating event (#146). The whole end state is this server's own
 * (`planWholeSeries`); the write is conditional on the record it was worked out from.
 */
export async function updateWholeSeries(
  caldav: SeriesUpdateClient, client: DAVClient, match: CalendarObjectMatch, eventId: string, given: UpdateEventFields, asked: AskedOfSeries,
  dryRun: boolean, brokenCollections: BrokenCollections,
): Promise<UpdateCalendarEventResult> {
  const obj = match.object;
  const previousICalendar = obj.data!;
  const refuse = (reason: string) => wholeSeriesRefusal('update', calendarObjectTitle(previousICalendar, eventId), reason);
  const { endsRepeat } = asked;
  const gate = await caldav.wholeSeriesGate(client, match.calendar.url, previousICalendar, endsRepeat ? 'end-repeat' : 'series');
  if ('reason' in gate) throw refuse(gate.reason);
  if (gate.isReceived) return caldav.updateReceivedSeries(client, match, eventId, given, asked, gate.own!, dryRun, brokenCollections);
  const people = await caldav.seriesPeopleRequest(client, match, eventId, gate.own, asked.notify, given.participants);
  const changes = [given.title, given.description, given.location, given.start, given.end, given.timeZone, given.transparency, given.participants, asked.reminders, asked.rule];
  if (changes.every(value => value === undefined) && !given.clearFields?.length && !invitesSilent(people, extractVEventBlocks(previousICalendar))) {
    throw new InvalidInputError('Nothing to change on that series: pass title, description, location, start, end, participants, transparency, reminders, recurrenceRule or clearFields '
      + `(with recurrenceRule in it to stop the event repeating). ${NOTIFY_ALONE}`);
  }
  const request: WholeSeriesRequest = { ...asked, login: caldav.config.username, nowMs: caldav.nowMs(), people };

  const configuredZone = resolveUsableTimezone(getDefaultTimezone());
  const series = wholeSeries(previousICalendar) as RuledSeries;
  const fields = withClocksKept(given, series.master);
  const change = planWholeSeries(previousICalendar, series, fields, request, configuredZone, refuse);
  const { data, firstStart, dropped, reminderChanges, shift, mail } = change;
  const eventUid = ownUid(obj) || eventId;
  const told = toldChange(change, series.master, configuredZone);
  if (dryRun) {
    return {
      eventId: eventUid,
      plan: {
        ...mail.plan,
        ...(change.unchanged ? { unchanged: { of: 'series' as const } } : {}),
        ...(endsRepeat ? {} : toldSkippedStart(told.startLine, configuredZone)),
        series: { firstStart, ...(endsRepeat ? { stopsRepeating: true as const } : {}), ...(dropped ? { dropped } : {}), ...shift },
        ...(told.repeats ? { repeats: told.repeats } : {}),
        ...(reminderChanges ? { reminders: reminderChanges } : {}),
      },
    };
  }

  if (change.unchanged) return { eventId: eventUid, unchanged: { of: 'series' }, brokenCollections: asBrokenCollectionsField(brokenCollections) };

  const failure = await caldav.settleSeriesWrite(client, match, calendarObjectTitle(previousICalendar, eventId), data,
    () => client.updateCalendarObject({ calendarObject: { ...obj, data }, headers: { ...seriesHeaders(mail), ...KEEP_DEFAULT_REMINDERS } }), mail);
  if (failure !== undefined) {
    return { eventId: eventUid, ...(mail.outcome && { scheduling: withoutReset(mail.outcome) }), unconfirmed: { failure, previousICalendar: wholeRecord(recordAsHeld(match)) }, brokenCollections: asBrokenCollectionsField(brokenCollections) };
  }
  return {
    eventId: eventUid,
    ...told.result,
    ...(mail.outcome && { scheduling: mail.outcome }),
    ...(dropped ? { stoppedRepeating: { start: firstStart.after, dropped, previousICalendar: wholeRecord(recordAsHeld(match)) } } : {}),
    brokenCollections: asBrokenCollectionsField(brokenCollections),
  };
}

export async function deleteWholeSeries(
  caldav: SeriesUpdateClient, client: DAVClient, match: CalendarObjectMatch, eventId: string, notify: boolean | undefined, dryRun: boolean, brokenCollections: BrokenCollections,
): Promise<DeleteCalendarEventResult> {
  const obj = match.object;
  const previousICalendar = obj.data!;
  const gate = await caldav.wholeSeriesGate(client, match.calendar.url, previousICalendar, 'delete');
  if ('reason' in gate) throw wholeSeriesRefusal('delete', calendarObjectTitle(previousICalendar, eventId), gate.reason);
  const series = ruledSeries(previousICalendar) as RuledSeries;
  const configuredZone = resolveUsableTimezone(getDefaultTimezone());
  const stored = extractVEventBlocks(previousICalendar);
  const end = () => seriesOver(previousICalendar, [previousICalendar], configuredZone, caldav.nowMs());
  const hasEnded = (block: string) => veventEnd(withItsDates(block), configuredZone, caldav.nowMs()).ended;
  const mail = gate.isReceived ? receivedDeleteMail('series', stored, series.master, key => gate.own!.has(key), notify, invitationOver(previousICalendar, await caldav.datesReading(client, match.calendar.url, previousICalendar), configuredZone, caldav.nowMs()), hasEnded)
    : seriesDeleteMail(await caldav.seriesPeopleRequest(client, match, eventId, gate.own, notify), { of: 'series', stored, end });
  const ids = { eventId: ownUid(obj) || eventId, url: obj.url };
  const remakeable = isRemakeable(series.master, configuredZone);
  if (dryRun) {
    const start = shownStart(series.master, configuredZone);
    const planned = { firstStart: { before: start, after: start }, dropped: droppedParts(series), ...(remakeable ? {} : { notRemakeable: true as const }) };
    return { ...ids, plan: { ...mail.plan, series: planned } };
  }
  const failure = await caldav.settleSeriesWrite(client, match, calendarObjectTitle(previousICalendar, eventId), undefined,
    () => client.deleteCalendarObject({ calendarObject: obj, headers: { ...seriesDeleteHeaders(mail) } }), mail);
  return { ...ids, ...(mail.outcome && { scheduling: mail.outcome }), series: { previousICalendar: wholeRecord(recordAsHeld(match)), remakeable, ...(failure === undefined ? {} : { failure }) }, brokenCollections: asBrokenCollectionsField(brokenCollections) };
}
