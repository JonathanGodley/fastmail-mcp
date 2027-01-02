import type { DAVCalendarObject, DAVClient } from 'tsdav';
import type { CalendarClientMembers } from './caldav-client-members.js';
import { asBrokenCollectionsField } from './caldav-collections.js';
import { asksFloating, describeDateProperty, hasNoZone } from './caldav-date-frames.js';
import { assertDavOk, davCall } from './caldav-dav-answers.js';
import type { CalendarObjectMatch } from './caldav-dav-answers.js';
import { classifyWrittenLine } from './caldav-event-display.js';
import { patchOccurrence, patchSeriesReminders, refuseZoneOnFloating } from './caldav-event-patch.js';
import { KEEP_DEFAULT_REMINDERS, textAsStored } from './caldav-event-reminders.js';
import { changesStart, invitesSilent } from './caldav-guest-lines.js';
import { LEFT_AS_WRITTEN, NOTIFY_ALONE } from './caldav-invitation.js';
import { toldSkippedStart, withClocksKept } from './caldav-new-times.js';
import { withoutReset } from './caldav-notify.js';
import { heldAsEdited, isSameListing, occurrenceMismatch } from './caldav-occurrence-check.js';
import type { OccurrenceCheck, SettledOccurrence } from './caldav-occurrence-check.js';
import { changesUnseen, endingByClocks, isFirstOccurrenceChange, numberedBlock, occurrenceContent, sameContent } from './caldav-occurrence-edit.js';
import { startsTogether } from './caldav-occurrence-key.js';
import { occurrenceSeriesRefusal, unusableExpansion } from './caldav-occurrence-resolve.js';
import { SeriesWriteError } from './caldav-record-write.js';
import { organisedBlocks, putOnFloating } from './caldav-scheduling.js';
import { blockStart, expandedStart, occurrenceMapKey, occurrenceWindows, recordAsHeld } from './caldav-series-clock.js';
import { expansionOf, hiddenOccurrences, refuseFloatingBesideUnread, refuseUncovering, seriesOwnAt, sharesClock, unreadStart } from './caldav-series-hidden.js';
import { isDayStoredAsClock, refuseUnreadableLength, startsOnADate, unreadableSide, withItsDates, withLinesOf } from './caldav-series-length.js';
import { atLeftStarts, inListedOrder, unlistedInAnyOrder } from './caldav-series-listing.js';
import { changeSeriesPeople, mayHaveMailed, NO_MAIL, seriesHeaders } from './caldav-series-people.js';
import { displayStart, movedTo, shownName } from './caldav-series-request.js';
import { refuseMixedForms } from './caldav-series-shift.js';
import { steppableSeries, veventEnd } from './caldav-series-steps.js';
import type { AskedOfSeries, ReminderChanges, ReminderOutcome } from './caldav-series-types.js';
import { quietState, raisesNumber, storesSeriesAs, wholeRecord } from './caldav-stored-state.js';
import type { BrokenCollections } from './caldav-types.js';
import { ownUid } from './caldav-uid-matches.js';
import type { NoChange, SeriesMail, UpdateCalendarEventResult, UpdateEventFields } from './caldav-write-results.js';
import { classifyWrittenSide } from './caldav-write-text.js';
import { refuseContradictedZone } from './caldav-zone-offset.js';
import { zoneNamesEqual } from './caldav-zones.js';
import { echoCallerText, InvalidInputError, resolveUsableTimezone, validateCallerTimezone } from './coerce.js';
import { getDefaultTimezone } from './email-formatter.js';
import { calendarObjectTitle, editVEvents, extractVEventBlocks } from './ical-components.js';
import { hasICalProperty, parseAllICalProperties, parseICalValue } from './ical-properties.js';
import { icalNow, raisedSequence } from './ical-revision.js';
import { unescapeICalText } from './ical-text.js';
import { regenerateVTimezones, removeOrphanedVTimezones } from './ical-vtimezone.js';

export type OccurrenceUpdateClient = Pick<CalendarClientMembers,
  'seriesPeopleGate' | 'updateReceivedOccurrence' | 'seriesPeopleRequest' | 'proveOccurrence' | 'config' | 'nowMs'
  | 'expandAtNewStart' | 'expandAfter' | 'readRecord' | 'settleOccurrenceWrite' | 'restoreRecord'
>;

/**
 * Change one occurrence of a repeating event (#146): its own block is patched, or one is added,
 * and every block carries the same SEQUENCE afterwards, raised where the web app raises it. The
 * server's expansion around the occurrence, where it was and where it goes, is read before and
 * after, and `settleOccurrenceWrite` judges the write by the two.
 */
export async function updateOneOccurrence(
  caldav: OccurrenceUpdateClient, client: DAVClient, match: CalendarObjectMatch, eventId: string, given: UpdateEventFields,
  parsed: Pick<AskedOfSeries, 'reminders' | 'rule' | 'endsRepeat' | 'notify'> & { replaceReminders: boolean | undefined },
  dryRun: boolean, brokenCollections: BrokenCollections,
): Promise<UpdateCalendarEventResult> {
  const obj = match.object;
  const previousICalendar = obj.data!;
  const title = calendarObjectTitle(previousICalendar, eventId);
  const configuredZone = resolveUsableTimezone(getDefaultTimezone());
  const gate = await caldav.seriesPeopleGate(client, match.calendar.url, previousICalendar, 'occurrence');
  if ('reason' in gate) throw occurrenceSeriesRefusal('update', title, gate.reason);
  if (gate.isReceived) return caldav.updateReceivedOccurrence(client, match, eventId, given, parsed, gate.own!, dryRun, brokenCollections);
  if (parsed.rule || parsed.endsRepeat) {
    throw new InvalidInputError('recurrenceRule cannot be passed with occurrence: a repeat rule belongs to the whole series, not to one occurrence. Nothing was changed.');
  }
  const { reminders } = parsed;
  const people = await caldav.seriesPeopleRequest(client, match, eventId, gate.own, parsed.notify, given.participants);
  const changes = [given.title, given.description, given.location, given.start, given.end, given.timeZone, given.transparency, given.participants, reminders];
  if (changes.every(value => value === undefined) && !given.clearFields?.length && !invitesSilent(people, extractVEventBlocks(previousICalendar))) {
    throw new InvalidInputError(`Nothing to change on that occurrence: pass title, description, location, start, end, participants, transparency, reminders or clearFields. ${NOTIFY_ALONE}`);
  }

  const proven = await caldav.proveOccurrence(client, match, given.occurrence, 'update', eventId, configuredZone, given.end !== undefined);
  const { resolved, editedAt, currentStart } = proven;
  // One not edited yet can have a length for its end, which no longer shows the zone the series' end has.
  const zoned = withItsDates(editedAt === undefined ? endingByClocks(proven.block, proven.master) : proven.block);
  const fields = withClocksKept(given, zoned);
  if (fields.start !== undefined || fields.end !== undefined) refuseUncovering('update', title, extractVEventBlocks(previousICalendar), proven, configuredZone);
  const isFloating = proven.series.frame === 'floating';
  if (!isFloating && asksFloating(fields.timeZone) && !hasNoZone(withItsDates(proven.block))) refuseFloatingBesideUnread(title, extractVEventBlocks(previousICalendar), configuredZone);
  if (isFloating) refuseZoneOnFloating(proven.block, fields);
  // The block of one not edited yet has the end the listing gave it.
  if (fields.start !== undefined && fields.end === undefined) refuseUnreadableLength(editedAt === undefined ? proven.master : proven.block, 'end');
  if (editedAt === undefined && !(fields.end !== undefined && unreadableSide(proven.master))) refuseMixedForms(proven.master, 'This event', 'Change the series first, passing both start and end with series: true');
  const patched = patchOccurrence(proven.block, fields, configuredZone);
  const { startSide, endSide, lineEnding } = patched;
  let { data: block } = patched;
  let reminderOutcome: ReminderOutcome | undefined;
  let reminderChanges: ReminderChanges | undefined;
  if (reminders !== undefined) {
    ({ data: block, outcome: reminderOutcome, changes: reminderChanges } =
      patchSeriesReminders(proven.block, block, reminders, parsed.replaceReminders ?? false, caldav.config.username, lineEnding));
    if (reminderOutcome) reminderOutcome.of = 'occurrence';
  }
  const stored = extractVEventBlocks(previousICalendar);
  const peopled = changeSeriesPeople(people, {
    of: 'occurrence', stored: [proven.block], others: stored.filter((_, at) => at !== editedAt),
    end: ([after]) => veventEnd(withItsDates(after), configuredZone, caldav.nowMs()),
  }, [proven.block], [block], 0, changesStart(proven.block, block));
  [block] = peopled.next;
  const eventUid = ownUid(obj) || eventId;
  const { username } = caldav.config;
  const isMainChange = raisesNumber(proven.block, block);
  const isNoChange = !isMainChange && quietState(proven.block, username) === quietState(block, username);
  const mail = isNoChange ? NO_MAIL : peopled.mail;
  const planned = {
    ...mail.plan,
    occurrence: {
      on: resolved.display,
      title: unescapeICalText(parseICalValue(proven.block, 'SUMMARY') ?? ''),
      ...movedTo(proven, configuredZone),
    },
  };
  if (isNoChange) {
    const stored = describeDateProperty(parseAllICalProperties(proven.block, 'DTSTART')[0]);
    const storedZone = stored.frame === 'utc' ? 'UTC' : stored.tzid;
    const readsOneSide = fields.timeZone !== undefined && (fields.start === undefined) !== (fields.end === undefined);
    const isKept = readsOneSide && storedZone !== undefined && !zoneNamesEqual(storedZone, validateCallerTimezone(fields.timeZone)!);
    const unchanged: NoChange = { of: 'occurrence', ...(isKept ? { keptZone: storedZone } : {}) };
    return dryRun ? { eventId: eventUid, plan: { ...planned, unchanged } }
      : { eventId: eventUid, unchanged, brokenCollections: asBrokenCollectionsField(brokenCollections) };
  }

  const raises = isFirstOccurrenceChange(stored) || (editedAt !== undefined && isMainChange);
  const now = raises ? icalNow() : undefined;
  const sequence = raisedSequence(stored)! - (raises ? 0 : 1);
  const numbered = (b: string) => numberedBlock(b, sequence, now, lineEnding);
  const occurrenceText = `occurrence "${echoCallerText(proven.named)}" of "${echoCallerText(title)}"`;
  const floating = putOnFloating(fields.timeZone, zoned, withItsDates(block), configuredZone);
  const sentenceText = () => `${occurrenceText[0].toUpperCase()}${occurrenceText.slice(1)}`;
  let data = editVEvents(previousICalendar, (b, at) => {
    if (at === editedAt) return numbered(block);
    return editedAt === undefined && at === stored.length - 1 ? `${numbered(b)}${lineEnding}${numbered(block)}` : numbered(b);
  });
  data = organisedBlocks(data, mail);
  if (mail.isOn) refuseContradictedZone(data, proven, 'update', title);
  if (startSide || endSide) data = inListedOrder(removeOrphanedVTimezones(regenerateVTimezones(data, lineEnding, 'as-forever')), configuredZone);

  const newStart = blockStart(block, true)!;
  const shownNewStart = displayStart(newStart, block, configuredZone);
  if (startSide) {
    const nameAt = (all: string[]) => (at: number) => parseAllICalProperties(all[at], 'RECURRENCE-ID')[0];
    const was = unlistedInAnyOrder(stored, configuredZone).map(nameAt(stored));
    const written = extractVEventBlocks(data);
    if (atLeftStarts(expansionOf(written, configuredZone)).map(nameAt(written)).some(name => !was.includes(name))) {
      throw new InvalidInputError(
        `${sentenceText()} cannot be moved to start at "${shownNewStart}": it and another edited occurrence would then have taken each other's starts, `
        + 'and the calendar server would not list both. Nothing was changed. Move the other one to another start first.',
      );
    }
  }

  const checked = [resolved.target, currentStart, newStart];
  const targetKey = occurrenceMapKey(resolved.target);
  const before = new Map(proven.shown);
  let sharesStart = false;
  if (startSide) {
    const there = await caldav.expandAtNewStart(client, match, newStart, shownNewStart, proven.series.start, configuredZone);
    if ('unusable' in there) throw unusableExpansion('update', title, proven.named, there.unusable);
    refuseUncovering('update', title, stored, { ...proven, leftovers: there.leftovers }, configuredZone, extractVEventBlocks(data), checked);
    // The server's expansion holds one occurrence at any instant; the rest must come from the record.
    const [others, atClock] = [there.shown, there.atClock].map(of => [...of].filter(([key]) => key !== targetKey));
    const sharing = others.filter(([, shown]) => startsTogether(expandedStart(shown, isFloating), newStart)).map(([key]) => key);
    const recovered = new Set(hiddenOccurrences(data, configuredZone).map(({ key }) => key));
    const onOneClock = sharesClock(block, shownNewStart, proven.series, stored, configuredZone);
    const told = [...others, ...atClock].filter(([key, shown]) => onOneClock(key, shown) ?? sharing.includes(key)).map(([key]) => key);
    sharesStart = told.length > 0;
    const seriesOwn = seriesOwnAt(newStart, there.leftovers, stored);
    // Where only the series' own is listed, it is the row a listing has for that one.
    const shownThen = new Set([...told, ...seriesOwn.filter(key => !there.leftovers.get(key))]);
    if ([...sharing, ...seriesOwn, targetKey].filter(key => !recovered.has(key)).length > 1) {
      const unread = unreadStart(extractVEventBlocks(data));
      const cause = unread === undefined ? 'the repeat rule is not one this server can work the other out from'
        : `the other cannot be worked out beside the edited occurrence of ${shownName(unread, configuredZone)}, whose start cannot be read`;
      throw new InvalidInputError(
        `${sentenceText()} cannot be moved to start at "${shownNewStart}": `
        + `${[...sharing, ...seriesOwn].some(key => shownThen.has(key)) ? 'another occurrence of the series starts then, the calendar server'
          : 'the calendar server would put it and another occurrence of the series at one moment, though they start at different times, and'} would show only one of them, and ${cause}. Nothing was changed.`,
      );
    }
    for (const [key, shown] of there.shown) before.set(key, shown);
  }
  if (dryRun) return { eventId: eventUid, plan: { ...planned, occurrence: { ...planned.occurrence, ...(sharesStart ? { sharesStart: true as const } : {}) }, ...toldSkippedStart(startSide?.formatted.line, configuredZone), ...(floating ? { putOnFloating: floating } : {}), ...(reminderChanges ? { reminders: reminderChanges } : {}) } };

  // Times this call did not write are expected where the server itself showed them.
  const contentOf = (shown: string) => occurrenceContent(shown, configuredZone, username, isFloating);
  const was = contentOf(before.get(targetKey)!);
  // A clock with no zone can be read in a stored block, whatever the series. Its zone is not needed for
  // an end: a write that gives times stores a length.
  const wanted = occurrenceContent(block, configuredZone, username, true);
  if (!startSide && !endSide) Object.assign(wanted, { start: was.start, endMs: was.endMs });
  // The reminders of one given dates in place of a clock are written over (`remindersHeld`).
  const leavesClock = isDayStoredAsClock(proven.block) && !isDayStoredAsClock(block);
  // So are reminders it did not change: an expansion need not say that a block follows the defaults.
  if (!reminderOutcome && !leavesClock && startsOnADate(block) === startsOnADate(proven.block)) wanted.reminders = was.reminders;
  // Where the rule cannot be stepped, one behind this one's old start is not known before it shows.
  const mayUncover = editedAt !== undefined && !steppableSeries(stored, configuredZone) ? occurrenceMapKey(currentStart) : undefined;
  const hides = [previousICalendar, data].some(record => hiddenOccurrences(record, configuredZone).length > 0);
  const isShown = !sameContent(was, wanted) && !changesUnseen(proven.block, block);
  const check = async (): Promise<OccurrenceCheck> => {
    const after = await caldav.expandAfter(client, match, occurrenceWindows(checked), proven.series.start, configuredZone, hides ? undefined : data);
    if ('unusable' in after) return after;
    // Only what the answer is judged by: `isUnchanged` compares it as it was given.
    const judged = new Map(after.shown);
    const shown = judged.get(targetKey);
    if (leavesClock && shown !== undefined && !hasICalProperty(shown, 'X-JMAP-USEDEFAULTALERTS')) {
      judged.set(targetKey, withLinesOf(shown, block, 'X-JMAP-USEDEFAULTALERTS'));
    }
    const mismatch = occurrenceMismatch(before, judged, targetKey, mayUncover, wanted, contentOf);
    if (!isShown && mismatch === undefined) {
      const held = (await caldav.readRecord(client, match)).held?.data;
      if (typeof held === 'string' && storesSeriesAs(held, data, username)) return { isUnchanged: false };
      if (textAsStored(held) === textAsStored(recordAsHeld(match))) return { mismatch: 'does not show the change on it', isUnchanged: true };
      return { unusable: 'what the calendar server now holds is neither the series as it was nor what was asked for' };
    }
    return heldAsEdited(after.record, resolved.target, block, username, { mismatch, isUnchanged: isSameListing(before, after.shown) });
  };
  const settled = await caldav.settleOccurrenceWrite(client, match, data, 'change', mail, check);
  const failed = (message: string) => new SeriesWriteError(message, wholeRecord(recordAsHeld(match)));
  if (settled.state === 'unchanged') throw failed(settled.message);
  if (settled.state === 'undone') throw failed(`Nothing was changed: ${occurrenceText} could not be changed as asked, because after the write the calendar server ${settled.mismatch}. The series ${settled.now}.`);
  const failure = settled.state === 'done' ? undefined
    : settled.state === 'not-undone' && settled.isMailed
      ? `Not as asked: ${occurrenceText} was written, but after the write the calendar server ${settled.mismatch}. ${LEFT_AS_WRITTEN}${mayHaveMailed(mail)}`
    : settled.state === 'not-undone'
      ? `Not as asked: ${occurrenceText} was written, but after the write the calendar server ${settled.mismatch}, and the series was not shown to be put back as it was; check it with list_calendar_events.`
      : settled.putError !== undefined
        ? `Not confirmed: the write that changes ${occurrenceText} gave an error (${settled.putError}), and ${settled.why}, so whether the change is stored is unknown; check it with list_calendar_events.${mayHaveMailed(mail)}`
        : `Not confirmed: the change to ${occurrenceText} was written, but ${settled.why}, so whether the series now reads as asked is unknown; check it with list_calendar_events.${mayHaveMailed(mail)}`;
  const unconfirmed = failure === undefined ? {} : { unconfirmed: { failure, previousICalendar: wholeRecord(recordAsHeld(match)) } };
  const scheduling = mail.outcome && { scheduling: failure === undefined ? mail.outcome : withoutReset(mail.outcome) };
  if (settled.state === 'not-undone') return { eventId: eventUid, ...scheduling, ...unconfirmed, brokenCollections: asBrokenCollectionsField(brokenCollections) };

  return {
    eventId: eventUid,
    start: startSide ? classifyWrittenLine(startSide.formatted.line, configuredZone) : undefined,
    ...(sharesStart ? { sharesStart: true as const } : {}),
    ...(floating ? { putOnFloating: floating } : {}),
    end: endSide ? classifyWrittenSide(endSide, configuredZone) : undefined,
    ...(reminderOutcome ? { reminders: reminderOutcome } : {}),
    ...scheduling,
    ...unconfirmed,
    brokenCollections: asBrokenCollectionsField(brokenCollections),
  };
}

/**
 * Write a record in which one occurrence is changed or deleted, and judge it by `check`, a reading
 * of the series: a write after which that differs from what was asked for is undone. A write that
 * gave an error, a refusal included, may have been stored all the same (see `judgeWrite`), so it is
 * judged by the same reading, and never undone. Nor is one that may have mailed the guests, since
 * putting the record back would mail them again.
 */
export async function settleOccurrenceWrite(
  caldav: OccurrenceUpdateClient, client: DAVClient, match: CalendarObjectMatch, data: string, verb: 'change' | 'delete' | 'answer', mail: SeriesMail, check: () => Promise<OccurrenceCheck>,
  look = 'check it with list_calendar_events',
): Promise<SettledOccurrence> {
  const put = (calendarObject: DAVCalendarObject) =>
    davCall(() => client.updateCalendarObject({ calendarObject, headers: { ...seriesHeaders(mail), ...KEEP_DEFAULT_REMINDERS } }));
  let written: unknown;
  let putError: string | undefined;
  let isRefusal = false;
  try {
    written = await put({ ...match.object, data });
    assertDavOk(written, `${verb} one occurrence`);
  } catch (err) {
    const status = (written as { status?: number } | undefined)?.status;
    isRefusal = status !== undefined && status < 500;
    putError = (err as Error).message;
  }

  const seen = await check().catch(() => ({ unusable: 'the read that would confirm it failed' }));
  if ('unusable' in seen) return { state: 'unknown', putError, why: seen.unusable };
  const { mismatch } = seen;
  if (putError !== undefined && seen.isUnchanged) {
    if (isRefusal) return { state: 'unchanged', message: `${putError}. Nothing was ${verb === 'answer' ? 'answered' : `${verb}d`}: the series read as unchanged just afterwards.` };
    // A gateway can give up on a write the server goes on to store.
    return { state: 'unchanged', message: `${putError}. The series read as unchanged just afterwards, but the write may still land: ${look} before trying again.${mayHaveMailed(mail)}` };
  }
  if (mismatch === undefined) return { state: 'done' };
  if (putError !== undefined) return { state: 'unknown', putError, why: `after it the calendar server ${mismatch}` };
  if (mail.isOn) return { state: 'not-undone', mismatch, isMailed: true };
  const now = await caldav.restoreRecord(client, match, put, { before: recordAsHeld(match), written: data }, written);
  return now === undefined ? { state: 'not-undone', mismatch } : { state: 'undone', mismatch, now };
}
