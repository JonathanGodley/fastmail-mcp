import type { DAVClient } from 'tsdav';
import type { CalendarClientMembers } from './caldav-client-members.js';
import { asBrokenCollectionsField } from './caldav-collections.js';
import { comparisonState } from './caldav-comparison.js';
import type { CalendarObjectMatch } from './caldav-dav-answers.js';
import { patchBlockReminders, patchOccurrence } from './caldav-event-patch.js';
import { KEEP_DEFAULT_REMINDERS, textAsStored } from './caldav-event-reminders.js';
import { answeredBlock, answersOn, changeOwnCopy, CHECK_OCCURRENCE, holdsInvitation, LEFT_AS_ANSWERED, OWN_COPY_OUTCOME, receivedDeleteMail, receivedPlan, withBlock, withoutReminders } from './caldav-invitation.js';
import type { IsOwn } from './caldav-invitation.js';
import { invitationOver } from './caldav-new-times.js';
import { isSameListing, occurrenceMismatch } from './caldav-occurrence-check.js';
import type { OccurrenceCheck } from './caldav-occurrence-check.js';
import { occurrenceBlock, occurrenceContent } from './caldav-occurrence-edit.js';
import { occurrenceSeriesRefusal } from './caldav-occurrence-resolve.js';
import type { ProvenOccurrence } from './caldav-occurrence-resolve.js';
import { SeriesWriteError } from './caldav-record-write.js';
import { changesOwnCopyOfPart, notYoursToChange } from './caldav-scheduling.js';
import { occurrenceMapKey, recordAsHeld } from './caldav-series-clock.js';
import { withItsDates } from './caldav-series-length.js';
import { mayHaveMailed, seriesHeaders } from './caldav-series-people.js';
import { movedTo, shownStart } from './caldav-series-request.js';
import { veventEnd } from './caldav-series-steps.js';
import type { AskedOfSeries, WholeSeriesRequest } from './caldav-series-types.js';
import { quietState, wholeRecord } from './caldav-stored-state.js';
import type { BrokenCollections } from './caldav-types.js';
import { ownUid } from './caldav-uid-matches.js';
import type { DeleteCalendarEventResult, SeriesMail, UpdateCalendarEventResult, UpdateEventFields } from './caldav-write-results.js';
import type { EventWriteAction } from './caldav-write-scope.js';
import { refuseContradictedZone } from './caldav-zone-offset.js';
import { echoCallerText, InvalidInputError, resolveUsableTimezone } from './coerce.js';
import { getDefaultTimezone } from './email-formatter.js';
import { calendarObjectTitle, editVEvents, extractVEventBlocks, hasRecurrenceId } from './ical-components.js';
import { calendarTitleOf } from './ical-properties.js';
import { icalNow } from './ical-revision.js';

export type ReceivedWriteClient = Pick<CalendarClientMembers,
  'config' | 'proveOccurrence' | 'nowMs' | 'settleReceivedOccurrence' | 'datesReading' | 'settleReceivedSeries'
  | 'settleSeriesWrite' | 'readRecord' | 'expandAround' | 'settleOccurrenceWrite'
>;

/** Change this account's own copy of one occurrence of an invitation (#146), which mails no one and moves no stamp: a new block has the series'. */
export async function updateReceivedOccurrence(
  caldav: ReceivedWriteClient, client: DAVClient, match: CalendarObjectMatch, eventId: string, fields: UpdateEventFields, asked: Pick<AskedOfSeries, 'reminders'> & { replaceReminders: boolean | undefined },
  own: Map<string, string>, dryRun: boolean, brokenCollections: BrokenCollections,
): Promise<UpdateCalendarEventResult> {
  const stored = match.object.data!;
  const title = calendarObjectTitle(stored, eventId);
  if (!changesOwnCopyOfPart(fields)) throw notYoursToChange(`"${echoCallerText(title)}"`);
  const configuredZone = resolveUsableTimezone(getDefaultTimezone());
  const { username } = caldav.config;
  const isOwn = (key: string) => own.has(key);
  const proven = await caldav.proveOccurrence(client, match, fields.occurrence, 'update', eventId, configuredZone);
  const { data: patched, lineEnding } = patchOccurrence(proven.block, fields, configuredZone);
  const withReminders = asked.reminders && patchBlockReminders(proven.block, patched, asked.reminders, asked.replaceReminders ?? false, username, lineEnding);
  const outcome = withReminders?.outcome;
  if (outcome) outcome.of = 'occurrence';
  const block = withReminders?.data ?? patched;
  const ids = { eventId: ownUid(match.object) || eventId };
  const isNoChange = quietState(proven.block, username) === quietState(block, username);
  const end = veventEnd(withItsDates(block), configuredZone, caldav.nowMs());
  const mail: SeriesMail = { isOn: false, outcome: OWN_COPY_OUTCOME, isReceived: true, plan: receivedPlan([block], isOwn, OWN_COPY_OUTCOME, end) };
  if (dryRun) {
    return { ...ids, plan: {
      ...mail.plan, ...(isNoChange ? { unchanged: { of: 'occurrence' as const } } : {}), ...(withReminders?.changes ? { reminders: withReminders.changes } : {}),
      occurrence: { on: proven.resolved.display, title: calendarTitleOf(block), ...movedTo(proven, configuredZone) },
    } };
  }
  if (isNoChange) return { ...ids, unchanged: { of: 'occurrence' }, brokenCollections: asBrokenCollectionsField(brokenCollections) };

  const failure = await caldav.settleReceivedOccurrence(client, match, title, proven, block, withBlock(stored, proven, block), mail, isOwn, 'update', configuredZone);
  return {
    ...ids,
    ...(outcome && failure === undefined ? { reminders: outcome } : {}),
    scheduling: OWN_COPY_OUTCOME,
    ...(failure === undefined ? {} : { unconfirmed: { failure, previousICalendar: wholeRecord(recordAsHeld(match)) } }),
    brokenCollections: asBrokenCollectionsField(brokenCollections),
  };
}

/** Change this account's own copy of every occurrence of an invitation (#146), which mails no one. */
export async function updateReceivedSeries(
  caldav: ReceivedWriteClient, client: DAVClient, match: CalendarObjectMatch, eventId: string, fields: UpdateEventFields, asked: Pick<WholeSeriesRequest, 'reminders' | 'replaceReminders'>,
  own: Map<string, string>, dryRun: boolean, brokenCollections: BrokenCollections,
): Promise<UpdateCalendarEventResult> {
  const obj = match.object;
  const before = obj.data!;
  const title = calendarObjectTitle(before, eventId);
  if (!changesOwnCopyOfPart(fields)) throw notYoursToChange(`"${echoCallerText(title)}"`);
  const configuredZone = resolveUsableTimezone(getDefaultTimezone());
  const { username } = caldav.config;
  const isOwn = (key: string) => own.has(key);
  const stored = extractVEventBlocks(before);
  const { next, outcome, changes } = changeOwnCopy(stored, fields, asked, username, configuredZone);
  const isNoChange = stored.every((block, i) => quietState(block, username) === quietState(next[i], username));
  const ids = { eventId: ownUid(obj) || eventId };
  const mail: SeriesMail = { isOn: false, outcome: OWN_COPY_OUTCOME, isReceived: true, plan: receivedPlan(stored, isOwn, OWN_COPY_OUTCOME, invitationOver(before, await caldav.datesReading(client, match.calendar.url, before), configuredZone, caldav.nowMs())) };
  if (dryRun) {
    const start = shownStart(stored.find(block => !hasRecurrenceId(block))!, configuredZone);
    return { ...ids, plan: { ...mail.plan, ...(isNoChange ? { unchanged: { of: 'series' as const } } : {}), series: { firstStart: { before: start, after: start } }, ...(changes ? { reminders: changes } : {}) } };
  }
  if (isNoChange) return { ...ids, unchanged: { of: 'series' }, brokenCollections: asBrokenCollectionsField(brokenCollections) };
  const data = editVEvents(before, (block, i) => (next[i] === stored[i] ? block : next[i]));
  const failure = await caldav.settleReceivedSeries(client, match, title, data, mail, isOwn, 'update');
  return {
    ...ids,
    ...(outcome && failure === undefined ? { reminders: outcome } : {}),
    scheduling: OWN_COPY_OUTCOME,
    ...(failure === undefined ? {} : { unconfirmed: { failure, previousICalendar: wholeRecord(recordAsHeld(match)) } }),
    brokenCollections: asBrokenCollectionsField(brokenCollections),
  };
}

/**
 * Delete one occurrence of an invitation as the web app does (#146): it is stored as declined, in
 * a block of its own with no reminder, and nothing is excluded (measured,
 * docs/fastmail-action-availability.md, "A repeating invitation").
 */
export async function declineOccurrence(
  caldav: ReceivedWriteClient, client: DAVClient, match: CalendarObjectMatch, eventId: string, occurrence: unknown, notify: boolean | undefined, own: Map<string, string>, dryRun: boolean, brokenCollections: BrokenCollections,
): Promise<DeleteCalendarEventResult> {
  const obj = match.object;
  const stored = obj.data!;
  const title = calendarObjectTitle(stored, eventId);
  const configuredZone = resolveUsableTimezone(getDefaultTimezone());
  const isOwn = (key: string) => own.has(key);
  const proven = await caldav.proveOccurrence(client, match, occurrence, 'delete', eventId, configuredZone);
  const { resolved, editedAt, master } = proven;
  const was = editedAt === undefined ? occurrenceBlock(master, resolved, proven.shown.get(occurrenceMapKey(resolved.target))!, configuredZone) : proven.block;
  if (answersOn(was, isOwn).size === 0) throw occurrenceSeriesRefusal('delete', title, 'this account is not among the attendees of that occurrence, so there is no answer to decline it with');
  const block = withoutReminders(answeredBlock(was, isOwn, 'DECLINED', icalNow()).data);
  if (editedAt !== undefined && block === was) {
    throw new InvalidInputError(
      `occurrence "${echoCallerText(proven.named)}" of "${echoCallerText(title)}" is already declined, which is how one occurrence of an invitation is deleted. Nothing was deleted. It stays listed by list_calendar_events.`,
    );
  }
  const end = veventEnd(withItsDates(was), configuredZone, caldav.nowMs());
  const mail = receivedDeleteMail('occurrence', [was], master, isOwn, notify, end, () => end.ended);
  const data = withBlock(stored, proven, block);
  if (mail.isOn) refuseContradictedZone(data, proven, 'delete', title, 'its organizer');
  const ids = { eventId: ownUid(obj) || eventId, url: obj.url };
  if (dryRun) {
    return { ...ids, plan: { ...mail.plan, occurrence: { on: resolved.display, title: calendarTitleOf(was), ...movedTo(proven, configuredZone), isDeclined: true } } };
  }
  const failure = await caldav.settleReceivedOccurrence(client, match, title, { ...proven, block: was }, block, data, mail, isOwn, 'delete', configuredZone);
  return {
    ...ids,
    scheduling: mail.outcome,
    occurrence: { excluded: resolved.display, written: resolved.written, isDeclined: true, previousICalendar: wholeRecord(recordAsHeld(match)), ...(failure === undefined ? {} : { failure }) },
    brokenCollections: asBrokenCollectionsField(brokenCollections),
  };
}

/** `settleSeriesWrite` for a write that changes every occurrence of an invitation. */
export function settleReceivedSeries(caldav: ReceivedWriteClient, client: DAVClient, match: CalendarObjectMatch, title: string, data: string, mail: SeriesMail, isOwn: IsOwn, verb: 'update' | 'answer'): Promise<string | undefined> {
  const { object } = match;
  return caldav.settleSeriesWrite(client, match, title, data,
    () => client.updateCalendarObject({ calendarObject: { ...object, data }, headers: { ...seriesHeaders(mail), ...KEEP_DEFAULT_REMINDERS } }), mail,
    { verb, reach: 'every occurrence', holds: holdsInvitation(isOwn), look: 'check it with get_calendar_event' });
}

/**
 * Write one occurrence of an invitation, whose block goes from `proven.block` to `block`, and
 * judge it by both the stored record and the expansion. The record can hold an answer that the
 * server puts on another occurrence, where the stored zone definition is not the one read here,
 * so the expansion must show the answer on this one and newly on no other. Undefined when it is as asked, else the sentence that
 * leads the result; throws where nothing was changed.
 */
export async function settleReceivedOccurrence(
  caldav: ReceivedWriteClient, client: DAVClient, match: CalendarObjectMatch, title: string, proven: ProvenOccurrence, block: string, data: string, mail: SeriesMail, isOwn: IsOwn, action: EventWriteAction, configuredZone: string,
): Promise<string | undefined> {
  const { username } = caldav.config;
  const isFloating = proven.series.frame === 'floating';
  const contentOf = (shown: string) => occurrenceContent(shown, configuredZone, username, isFloating);
  const targetKey = occurrenceMapKey(proven.resolved.target);
  const [was, given, asked] = [proven.shown.get(targetKey)!, proven.block, block].map(contentOf);
  // Only what this call changed: an expansion need not say the rest as the record does.
  const wanted = { ...was, transparency: asked.transparency, ...(asked.reminders === given.reminders ? {} : { reminders: asked.reminders }) };
  const words = {
    delete: { done: 'declined', does: 'declines', lead: 'Not declined', missing: 'does not hold it as declined', unlisted: 'does not list it as declined', elsewhere: 'lists another occurrence as declined too' },
    update: { done: 'changed', does: 'changes', lead: 'Not as asked', missing: 'does not hold the change', unlisted: '', elsewhere: '' },
    respond: { done: 'answered', does: 'answers', lead: 'Not as asked', missing: 'does not hold the answer', unlisted: 'does not list that answer on it', elsewhere: 'lists that answer on another occurrence too' },
  }[action];
  const check = async (): Promise<OccurrenceCheck> => {
    const held = (await caldav.readRecord(client, match)).held?.data;
    if (typeof held !== 'string') return { unusable: 'the read that would show it did not return the event' };
    const isUnchanged = textAsStored(held) === textAsStored(recordAsHeld(match));
    const isHeld = holdsInvitation(isOwn)(held, data, username);
    if (!isHeld && isUnchanged) return { mismatch: words.missing, isUnchanged };
    const listing = caldav.expandAround(client, match, [proven.resolved.target, proven.currentStart], proven.series.start, configuredZone, held, targetKey);
    if (!isHeld) {
      // The record has shown the mismatch, so a listing that cannot be read does not hide it.
      const isAsBefore = await listing.then(after => 'shown' in after && isSameListing(proven.shown, after.shown), () => false);
      return { mismatch: words.missing, isUnchanged: isAsBefore };
    }
    const after = await listing;
    if ('unusable' in after) return after;
    return { mismatch: (action === 'update' ? undefined : answerMismatch(after.shown)) ?? occurrenceMismatch(proven.shown, after.shown, targetKey, undefined, wanted, contentOf), isUnchanged };
  };
  const answerOf = (shown: string | undefined) => shown && comparisonState([...answersOn(shown, isOwn)].map(comparisonState).sort());
  const answerMismatch = (shown: Map<string, string>) => {
    const given = answerOf(block);
    if (answerOf(shown.get(targetKey)) !== given) return words.unlisted;
    return [...shown].some(([key, other]) => key !== targetKey && answerOf(other) === given && answerOf(proven.shown.get(key)) !== given) ? words.elsewhere : undefined;
  };
  const settled = await caldav.settleOccurrenceWrite(client, match, data, ({ delete: 'delete', update: 'change', respond: 'answer' } as const)[action], mail, check, CHECK_OCCURRENCE);
  const text = `occurrence "${echoCallerText(proven.named)}" of "${echoCallerText(title)}"`;
  const failed = (message: string) => new SeriesWriteError(message, wholeRecord(recordAsHeld(match)));
  switch (settled.state) {
    case 'done': return undefined;
    case 'unchanged': throw failed(settled.message);
    case 'undone': throw failed(`Nothing was changed: ${text} could not be ${words.done}, because after the write the calendar server ${settled.mismatch}. The series ${settled.now}.`);
    case 'not-undone': return `${settled.mismatch === words.missing ? words.lead : 'Not as asked'}: after the write that ${words.does} ${text} the calendar server ${settled.mismatch}`
      + (settled.isMailed ? `. ${LEFT_AS_ANSWERED}${mayHaveMailed(mail)}` : `, and the series was not shown to be put back as it was; ${CHECK_OCCURRENCE}.`);
    case 'unknown': return `Not confirmed: the write that ${words.does} ${text} ${settled.putError === undefined ? 'was sent' : `gave an error (${settled.putError})`}, `
      + `and ${settled.why}, so whether it was done is unknown; ${CHECK_OCCURRENCE}.${mayHaveMailed(mail)}`;
  }
}
