import type { DAVCalendarObject, DAVClient } from 'tsdav';
import type { CalendarClientMembers } from './caldav-client-members.js';
import { asBrokenCollectionsField } from './caldav-collections.js';
import { asksFloating } from './caldav-date-frames.js';
import { davCall } from './caldav-dav-answers.js';
import type { CalendarObjectMatch } from './caldav-dav-answers.js';
import { KEEP_DEFAULT_REMINDERS, recordText } from './caldav-event-reminders.js';
import { seriesOver, toldSkippedStart, withClocksKept } from './caldav-new-times.js';
import { SUPPRESS_SCHEDULING_DELETE } from './caldav-notify.js';
import { occurrenceSeriesRefusal } from './caldav-occurrence-resolve.js';
import { wholeSeries } from './caldav-occurrence-series.js';
import type { RuledSeries } from './caldav-occurrence-series.js';
import { SeriesWriteError } from './caldav-record-write.js';
import { organisedBlocks } from './caldav-scheduling.js';
import { recordAsHeld } from './caldav-series-clock.js';
import { asNewSeries, cutSeries, datesOnBoth, newEventUid, toldChange, toldOfFirst } from './caldav-series-cut.js';
import { refuseUnreadableLength, unreadableSide } from './caldav-series-length.js';
import { mayHaveMailed, seriesDeleteMail, seriesHeaders } from './caldav-series-people.js';
import { planWholeSeries } from './caldav-series-plan.js';
import { isStoredRule, movedTo, switchesKind } from './caldav-series-request.js';
import type { AskedOfSeries, FromOccurrence, WholeSeriesRequest } from './caldav-series-types.js';
import { wholeRecord } from './caldav-stored-state.js';
import type { BrokenCollections } from './caldav-types.js';
import { ownUid } from './caldav-uid-matches.js';
import { newRecordAddress } from './caldav-urls.js';
import type { DeleteCalendarEventResult, UpdateCalendarEventResult, UpdateEventFields } from './caldav-write-results.js';
import { echoCallerText, InvalidInputError, resolveUsableTimezone } from './coerce.js';
import { getDefaultTimezone } from './email-formatter.js';
import { calendarObjectTitle, extractVEventBlocks } from './ical-components.js';

export type FromOccurrenceClient = Pick<CalendarClientMembers,
  'cutGate' | 'proveOccurrence' | 'cutAtOccurrence' | 'config' | 'nowMs' | 'seriesPeopleRequest' | 'readRecord' | 'judgeWrite'
  | 'removeNewSeries' | 'settleSeriesWrite'
>;

/** The series cut before the occurrence a call names as `fromOccurrence`, which the server's expansion must list. */
export async function cutAtOccurrence(
  caldav: FromOccurrenceClient, client: DAVClient, match: CalendarObjectMatch, eventId: string, named: unknown, action: 'update-from' | 'delete-from', configuredZone: string,
) {
  const stored = match.object.data!;
  const refuse = (reason: string) => occurrenceSeriesRefusal(action, calendarObjectTitle(stored, eventId), reason);
  const gate = await caldav.cutGate(client, match.calendar.url, stored, action);
  if ('reason' in gate) throw refuse(gate.reason);
  const proven = await caldav.proveOccurrence(client, match, named, action, eventId, configuredZone);
  const { resolved, currentStart, block } = proven;
  const series = wholeSeries(stored) as RuledSeries;
  const cut = cutSeries(stored, series, proven, configuredZone, refuse, action === 'update-from' ? 'change' : 'delete');
  const { ends, parts, remaining } = cut;
  return {
    cut, series, refuse, own: gate.own,
    told: { at: resolved.display, ends, parts, ...(remaining === undefined ? {} : { remaining }) } satisfies FromOccurrence,
    now: movedTo(proven, configuredZone),
  };
}

/**
 * Change one occurrence and every later one (#146): they become a series of their own, with the
 * change, and the original ends before them, as in the web app.
 *
 * THE NEW SERIES IS WRITTEN FIRST, and the original is cut only once a read has shown it stored, so
 * that no failure leaves the later occurrences nowhere. When the new one is taken back, and why not
 * after a lost answer, is in docs/conventions.md ("A change from one occurrence on").
 */
export async function updateFromOccurrence(
  caldav: FromOccurrenceClient, client: DAVClient, match: CalendarObjectMatch, eventId: string, given: UpdateEventFields, asked: AskedOfSeries,
  dryRun: boolean, brokenCollections: BrokenCollections,
): Promise<UpdateCalendarEventResult> {
  if (asked.endsRepeat) {
    throw new InvalidInputError('recurrenceRule cannot be cleared with fromOccurrence. To end the series before that occurrence, call delete_calendar_event with the same fromOccurrence. Nothing was changed.');
  }
  const changes = [given.title, given.description, given.location, given.start, given.end, given.timeZone, given.transparency, given.participants, asked.reminders, asked.rule];
  if (changes.every(value => value === undefined) && !given.clearFields?.length) {
    throw new InvalidInputError('Nothing to change from that occurrence on: pass title, description, location, start, end, participants, transparency, reminders, recurrenceRule or clearFields. '
      + 'notify by itself changes nothing here.');
  }

  const obj = match.object;
  const previousICalendar = obj.data!;
  const configuredZone = resolveUsableTimezone(getDefaultTimezone());
  const { cut, series, refuse, own, told: whole, now } = await caldav.cutAtOccurrence(client, match, eventId, given.fromOccurrence, 'update-from', configuredZone);
  const ids = { eventId: ownUid(obj) || eventId };
  const broken = { brokenCollections: asBrokenCollectionsField(brokenCollections) };

  const passesStoredRule = asked.rule !== undefined && isStoredRule(series.master, asked.rule, configuredZone);
  // The rule a read shows, passed back, is no change: its count is the whole series', and the rest of it goes on.
  const rule = passesStoredRule && cut.remaining !== undefined ? { ...asked.rule!, count: cut.remaining } : asked.rule;
  // A new rule says itself how many there are.
  const { remaining, ...cutAt } = whole;
  const newEventId = newEventUid();
  let earlier = cut.earlierWith(newEventId);
  const request: WholeSeriesRequest = {
    ...asked, rule, moveSeriesTo: true, login: caldav.config.username, nowMs: caldav.nowMs(), fromOccurrence: { stored: previousICalendar, earlier },
    people: await caldav.seriesPeopleRequest(client, match, eventId, own, asked.notify, given.participants),
  };
  const tail = cut.later(asksFloating(given.timeZone));
  const later = wholeSeries(tail);
  if ('reason' in later) throw refuse(later.reason);
  const fields = withClocksKept(given, later.master);
  if (fields.end === undefined && !switchesKind(series.master, fields.start) && unreadableSide(series.master) === 'end') refuseUnreadableLength(series.master, fields.start === undefined ? 'start and end' : 'end');
  const change = planWholeSeries(tail, later, fields, request, configuredZone, refuse);
  const { reminderChanges, firstStart, mail } = change;
  earlier = organisedBlocks(earlier, mail);
  const { keeps, shift } = toldOfFirst(tail, change.data, fields, request, change.shift, configuredZone);
  const told = toldChange({ ...change, shift }, later.master, configuredZone);
  const bothOn = datesOnBoth(earlier, change.data, configuredZone);
  const from: FromOccurrence = {
    ...cutAt,
    ...(remaining === undefined || (rule !== undefined && !passesStoredRule) ? {} : { remaining }),
    ...(keeps ? { keeps: { ...keeps, under: firstStart.after } } : {}),
    ...(bothOn ? { bothOn } : {}),
  };
  if (dryRun) {
    return {
      ...ids,
      plan: {
        ...mail.plan,
        ...(change.unchanged ? { unchanged: { of: 'series' as const } } : {}),
        ...toldSkippedStart(told.startLine, configuredZone),
        series: { firstStart, from: { ...from, ...now }, ...shift },
        ...(told.repeats ? { repeats: told.repeats } : {}),
        ...(reminderChanges ? { reminders: reminderChanges } : {}),
      },
    };
  }
  if (change.unchanged) return { ...ids, unchanged: { of: 'series' }, ...broken };

  const data = asNewSeries(change.data, previousICalendar, newEventId, configuredZone);
  const filename = `${newEventId}.ics`;
  const { home, url } = newRecordAddress(match.calendar.url, filename);
  const created = { calendar: match.calendar, object: { url, data } };
  const title = echoCallerText(calendarObjectTitle(previousICalendar, eventId));
  const newSeries = `the new series for the occurrence of ${from.at} and every later one of "${title}"`;
  const scheduling = mail.outcome && { scheduling: mail.outcome };
  const unfinished = (failure: string): UpdateCalendarEventResult => ({ ...ids, ...scheduling, unconfirmed: { failure: `${failure}${mayHaveMailed(mail)}`, previousICalendar: wholeRecord(recordAsHeld(match)) }, ...broken });
  const nothingChanged = (what: string) => new SeriesWriteError(`Nothing was changed: ${what}`, wholeRecord(recordAsHeld(match)));

  if (mail.isOn) {
    // The new series could not be taken back if the original then turned out to have been changed meanwhile.
    const held = (await caldav.readRecord(client, match).catch(() => undefined))?.held;
    if (held === undefined) throw nothingChanged(`"${title}" could not be read again just before the change, so nothing was sent.`);
    if (recordText(held.data) !== recordText(recordAsHeld(match))) throw nothingChanged(`"${title}" was changed by someone else while this call was made, so nothing was sent. Make the call again.`);
  }
  const made = await caldav.judgeWrite(client, created, undefined, data, () => client.createCalendarObject({
    calendar: { ...match.calendar, url: home }, filename, iCalString: data, headers: { ...seriesHeaders(mail), ...KEEP_DEFAULT_REMINDERS },
  }), { readsRefusal: true });
  if (made.state === 'refused') throw nothingChanged(`${newSeries} could not be stored. ${made.message}.`);
  if (made.state !== 'done') {
    const why = made.state === 'unchanged' ? 'it read as not stored just afterwards, though it may still be stored' : made.why;
    if (made.state === 'unknown' && !mail.isOn && await caldav.removeNewSeries(client, created, made.held)) {
      throw nothingChanged(`${newSeries} was sent, but ${why}, so it was removed again and the original series was left as it is.`);
    }
    return unfinished(`Not confirmed: ${newSeries} ${made.sendError ? `gave an error (${made.sendError.message})` : 'was sent'}, and ${why}. The original series was not changed. `
      + `Look for event ID "${newEventId}" with get_calendar_event before trying again: if it is there, those occurrences are listed twice until it is deleted with delete_calendar_event and series: true.`);
  }

  const ended = await caldav.judgeWrite(client, match, recordAsHeld(match), earlier,
    () => client.updateCalendarObject({ calendarObject: { ...obj, data: earlier }, headers: { ...seriesHeaders(mail), ...KEEP_DEFAULT_REMINDERS } }), { readsRefusal: true });
  if (ended.state === 'done') return { ...ids, split: { ...from, newEventId }, ...told.result, ...scheduling, ...broken };
  const twice = `listed twice: to finish the change, call delete_calendar_event on the original with fromOccurrence "${from.at}"; `
    + 'to go back, delete the new series with series: true.';
  if (ended.state === 'refused') {
    if (mail.isOn) {
      return unfinished(`Not as asked: ${newSeries} is stored, event ID "${newEventId}", but the original series was not ended before the occurrence of ${from.at} (${ended.message}) and is stored as it was. `
        + `The new series was not removed again, because that would mail its guests too. The occurrences from ${from.at} on are ${twice}`);
    }
    if (await caldav.removeNewSeries(client, created, made.held)) {
      throw nothingChanged(`the original series could not be ended before the occurrence of ${from.at}, so ${newSeries} was removed again. ${ended.message}.`);
    }
    return unfinished(`Not as asked: the original series was not ended before the occurrence of ${from.at} (${ended.message}), so ${newSeries}, event ID "${newEventId}", was to be removed again, `
      + `and whether it is still there is unknown. Look for that ID with get_calendar_event: if it is not there, nothing was changed. If it is, the occurrences from ${from.at} on are ${twice}`);
  }
  const error = ended.sendError ? `the write gave an error (${ended.sendError.message}), and ` : '';
  const state = ended.state === 'unchanged' ? `${error}the original read as unchanged just afterwards, though the write may still land` : `${error}${ended.why}`;
  return unfinished(`Not confirmed: ${newSeries} is stored, event ID "${newEventId}", but whether the original series now ends before it is unknown: ${state}. Check both with list_calendar_events. `
    + `If the original does end before it, the change is done, and the new series must stay. If both are stored in full, the occurrences from ${from.at} on are ${twice}`);
}

/** Take back a series this call has just made, only as the read that showed it had it; whether a read then shows it gone. */
export async function removeNewSeries(caldav: FromOccurrenceClient, client: DAVClient, created: Pick<CalendarObjectMatch, 'calendar' | 'object'>, held?: DAVCalendarObject): Promise<boolean> {
  try {
    const etag = (held ?? (await caldav.readRecord(client, created)).held)?.etag;
    if (!etag) return false;
    // Neither its answer nor its failure says what is stored; the read does.
    await davCall(() => client.deleteCalendarObject({ calendarObject: { ...created.object, etag }, headers: { ...SUPPRESS_SCHEDULING_DELETE } })).catch(() => undefined);
    return (await caldav.readRecord(client, created)).gone === true;
  } catch {
    return false;
  }
}

/** Delete one occurrence and every later one (#146): the series ends before them, and the record from before is handed back. */
export async function deleteFromOccurrence(
  caldav: FromOccurrenceClient, client: DAVClient, match: CalendarObjectMatch, eventId: string, named: unknown, notify: boolean | undefined, dryRun: boolean, brokenCollections: BrokenCollections,
): Promise<DeleteCalendarEventResult> {
  const obj = match.object;
  const previousICalendar = obj.data!;
  const configuredZone = resolveUsableTimezone(getDefaultTimezone());
  const { cut, own, told: from, now } = await caldav.cutAtOccurrence(client, match, eventId, named, 'delete-from', configuredZone);
  const ids = { eventId: ownUid(obj) || eventId, url: obj.url };
  // The web app links the series to a next one here too, under an id no record has (measured).
  let data = cut.earlierWith(newEventUid());
  const mail = seriesDeleteMail(await caldav.seriesPeopleRequest(client, match, eventId, own, notify), {
    of: 'series', stored: extractVEventBlocks(previousICalendar), end: () => seriesOver(previousICalendar, [previousICalendar], configuredZone, caldav.nowMs()),
  }, extractVEventBlocks(data));
  data = organisedBlocks(data, mail);
  if (dryRun) {
    return { ...ids, plan: { ...mail.plan, series: { firstStart: { before: from.at, after: from.at }, dropped: from.parts, from: { ...from, ...now } } } };
  }
  const failure = await caldav.settleSeriesWrite(client, match, calendarObjectTitle(previousICalendar, eventId), data,
    () => client.updateCalendarObject({ calendarObject: { ...obj, data }, headers: { ...seriesHeaders(mail), ...KEEP_DEFAULT_REMINDERS } }), mail,
    { verb: 'delete', reach: `the occurrence of ${from.at} and every later one` });
  return { ...ids, ...(mail.outcome && { scheduling: mail.outcome }), from: { ...from, previousICalendar: wholeRecord(recordAsHeld(match)), ...(failure === undefined ? {} : { failure }) }, brokenCollections: asBrokenCollectionsField(brokenCollections) };
}
