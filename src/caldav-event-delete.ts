import type { DAVClient } from 'tsdav';
import type { CalendarClientMembers } from './caldav-client-members.js';
import { asBrokenCollectionsField } from './caldav-collections.js';
import { assertDavOk, davCall } from './caldav-dav-answers.js';
import type { CalendarObjectMatch, DryRunOptions } from './caldav-dav-answers.js';
import { addressCollisionError, ambiguousEventIdError, eventNotFoundError, refuseUnreadableMatches } from './caldav-event-errors.js';
import { textAsStored } from './caldav-event-reminders.js';
import { LEFT_AS_WRITTEN } from './caldav-invitation.js';
import { decideNotify, planGuests, SUPPRESS_SCHEDULING_DELETE } from './caldav-notify.js';
import { isSameListing, occurrenceMismatch, STILL_LISTED } from './caldav-occurrence-check.js';
import type { OccurrenceCheck } from './caldav-occurrence-check.js';
import { isFirstOccurrenceChange, numberedBlock, occurrenceContent } from './caldav-occurrence-edit.js';
import { expandedMs, isNamed, sameOccurrence } from './caldav-occurrence-key.js';
import type { OccurrenceKey } from './caldav-occurrence-key.js';
import { occurrenceSeriesRefusal } from './caldav-occurrence-resolve.js';
import { assessOccurrenceSeries, hiddenLayoutRefusal } from './caldav-occurrence-series.js';
import { SeriesWriteError } from './caldav-record-write.js';
import { eventSchedulingFacts, organisedBlocks } from './caldav-scheduling.js';
import { matchOnSeriesClock, occurrenceMapKey, readOnSeriesClock, recordAsHeld } from './caldav-series-clock.js';
import { occurrenceEndMs } from './caldav-series-end.js';
import { hiddenOccurrences, refuseUncovering } from './caldav-series-hidden.js';
import { withItsDates } from './caldav-series-length.js';
import { inListedOrder } from './caldav-series-listing.js';
import { mayHaveMailed, seriesDeleteMail } from './caldav-series-people.js';
import { movedTo } from './caldav-series-request.js';
import { steppableSeries, veventEnd } from './caldav-series-steps.js';
import { wholeRecord } from './caldav-stored-state.js';
import type { BrokenCollections } from './caldav-types.js';
import { matchesToCopies, ownUid } from './caldav-uid-matches.js';
import type { DeleteCalendarEventResult } from './caldav-write-results.js';
import { notASeries, recurringSeriesRefusal, writeScope } from './caldav-write-scope.js';
import { describeExcludedOccurrence } from './caldav-write-text.js';
import { refuseContradictedZone } from './caldav-zone-offset.js';
import { coerceBool, echoCallerText, InvalidInputError, resolveUsableTimezone } from './coerce.js';
import { getDefaultTimezone } from './email-formatter.js';
import { calendarObjectTitle, editVEvents, extractVEvent, extractVEventBlocks, hasRecurrenceId, insertBeforeEndVEvent, isRecurringSeriesResource, normalizeMasterVEventFirst, walkICalComponents, withoutVEvents } from './ical-components.js';
import { formatICalDate } from './ical-dates.js';
import { foldICalLine } from './ical-fold.js';
import { detectLineEnding, parseICalValue } from './ical-properties.js';
import { icalNow, raisedSequence } from './ical-revision.js';
import { unescapeICalText } from './ical-text.js';
import { removeOrphanedVTimezones } from './ical-vtimezone.js';

export type EventDeleteClient = Pick<CalendarClientMembers,
  'getClient' | 'findCalendarObjectByUID' | 'deleteWholeSeries' | 'deleteFromOccurrence' | 'datesReading' | 'seriesPeopleRefusal'
  | 'wholeSeriesFault' | 'cutFault' | 'ownAddressTest' | 'config' | 'sendEventWrite' | 'deleteOneOccurrence' | 'seriesPeopleGate'
  | 'declineOccurrence' | 'proveOccurrence' | 'seriesPeopleRequest' | 'nowMs' | 'findAnotherOccurrence' | 'expandAfter'
  | 'settleOccurrenceWrite'
>;

/**
 * Delete an event, with `series` a whole repeating one, with `fromOccurrence` one occurrence and every later one, or with
 * `occurrence` one occurrence (`deleteOneOccurrence`).
 *
 * The occurrence is proved to exist by asking the server to expand the series, never by
 * expanding the rule here: an EXDATE matching no instance is a silent no-op, and a hostile rule
 * expanded locally is a denial of service.
 */
export async function deleteCalendarEvent(
  caldav: EventDeleteClient, eventId: string, occurrence?: unknown, notify?: unknown, options: { series?: unknown; fromOccurrence?: unknown } & DryRunOptions = {},
): Promise<DeleteCalendarEventResult> {
  const notifyArg = coerceBool(notify, 'notify');
  const scope = writeScope('delete', { occurrence, series: options.series, fromOccurrence: options.fromOccurrence });
  const client = await caldav.getClient();
  // Proceeds on the copy it found, as update does (#136).
  const lookup = options.found ?? await caldav.findCalendarObjectByUID(eventId);
  refuseUnreadableMatches(eventId, 'delete', lookup);
  const { matches, addressed, collision, brokenCollections } = lookup;
  const match = matches[0] && matchOnSeriesClock(matches[0]);
  const obj = match?.object;
  if (!obj) {
    throw eventNotFoundError(eventId, brokenCollections);
  }

  // Same rule and order as update's; see ambiguousEventIdError (#101).
  const copies = matchesToCopies(matches);
  if (!addressed && copies.length > 1) {
    throw ambiguousEventIdError(eventId, 'delete', copies, brokenCollections);
  }
  if (collision) {
    throw addressCollisionError(eventId, 'delete', copies, collision.addressedUid, brokenCollections);
  }

  // Keyed on the resolved RESOURCE, not the argument's shape, so passing a row's url cannot
  // bypass it (#146).
  const title = calendarObjectTitle(obj.data, eventId);
  // `null` reads as absent (docs/conventions.md, lenient input coercion). The occurrence path
  // refuses the same layouts through `assessOccurrenceSeries`, with its own reason.
  const wholeEvent = occurrence === undefined || occurrence === null;
  const notRepeating = (param: string) => new InvalidInputError(
    `${param} was passed, but "${echoCallerText(title)}" is not a repeating event, so it has no occurrences to delete. `
    + `Nothing was deleted. To delete this event, call again without ${param}.`,
  );
  if (wholeEvent && obj.data && !walkICalComponents(obj.data)) {
    throw hiddenLayoutRefusal('delete', title);
  }
  const isSeries = isRecurringSeriesResource(obj.data);
  if (wholeEvent) {
    if (isSeries && scope === 'series') return caldav.deleteWholeSeries(client, match, eventId, notifyArg, options.dryRun ?? false, brokenCollections);
    if (isSeries && scope === 'fromOccurrence') return caldav.deleteFromOccurrence(client, match, eventId, options.fromOccurrence, notifyArg, options.dryRun ?? false, brokenCollections);
    if (isSeries) {
      const assessed = assessOccurrenceSeries(await caldav.datesReading(client, match.calendar.url, obj.data!));
      throw recurringSeriesRefusal('delete', title, {
        occurrence: 'reason' in assessed ? assessed.reason : await caldav.seriesPeopleRefusal(client, match.calendar.url, obj.data!, 'delete-occurrence').catch(() => undefined),
        series: await caldav.wholeSeriesFault(client, match.calendar.url, obj.data!, 'delete').catch(() => undefined),
        fromOccurrence: await caldav.cutFault(client, match.calendar.url, obj.data!, 'delete-from').catch(() => undefined),
      });
    }
    if (scope === 'series') throw notASeries('delete', title);
    if (scope === 'fromOccurrence') throw notRepeating(scope);
    const isOwn = await caldav.ownAddressTest(client, match.calendar.url, obj.data ?? '', 'delete');
    const facts = eventSchedulingFacts(obj.data ?? '', isOwn,
      resolveUsableTimezone(getDefaultTimezone()), (caldav.config.now ?? Date.now)());
    const { notify: effective, outcome } = decideNotify(facts, notifyArg);
    const vevent = extractVEvent(normalizeMasterVEventFirst(obj.data ?? '')) ?? '';
    if (options.dryRun) {
      return {
        eventId: ownUid(obj) || eventId,
        url: obj.url,
        plan: {
          notify: effective,
          ...(outcome ? { outcome } : {}),
          role: facts.role,
          ended: facts.ended,
          endKnown: facts.endMs !== undefined,
          ...planGuests(vevent, undefined, facts.role, facts.role, effective, facts),
        },
      };
    }
    const send = () => client.deleteCalendarObject({
      calendarObject: obj,
      ...(effective ? {} : { headers: { ...SUPPRESS_SCHEDULING_DELETE } }),
    });
    let told: string | undefined;
    if (effective && facts.role === 'organised' && (facts.mailed.length > 0 || facts.hasOtherGuests)) told = 'Its guests may already have been mailed a cancellation';
    else if (effective && facts.role === 'received' && !facts.organizerSilent) told = 'Its organizer may already have been mailed a decline';
    if (told) await caldav.sendEventWrite(client, match, obj.data ?? '', undefined, send, `${told}: look for it with list_calendar_events before trying again.`);
    else assertDavOk(await davCall(send), 'delete calendar event');
    const uid = ownUid(obj) || eventId;
    return {
      eventId: uid,
      url: obj.url,
      ...(outcome ? { scheduling: outcome } : {}),
      brokenCollections: asBrokenCollectionsField(brokenCollections),
    };
  }

  // Never falls through to a whole-resource delete: a caller who believed they held an
  // occurrence must not destroy a whole event.
  if (!isSeries) {
    throw notRepeating('occurrence');
  }
  return caldav.deleteOneOccurrence(client, match, eventId, occurrence, notifyArg, options.dryRun ?? false, brokenCollections);
}

/**
 * Delete one occurrence (#146): an exclusion at the start the series gave it, and without its own
 * block where it was edited, as the web app does (measured, docs/fastmail-action-availability.md,
 * "Editing one occurrence of a series"). Another occurrence must be found first, so that no series
 * is left empty, and is read again after the write, so that an answer without the series is not
 * taken for one that shows the occurrence gone; one known only from the stored record cannot show
 * that, so the record must then hold the exclusion. A stored time zone definition the server reads
 * otherwise than this server can put the exclusion on another occurrence; the reading after the
 * write then differs, and the write is undone.
 */
export async function deleteOneOccurrence(
  caldav: EventDeleteClient, client: DAVClient, match: CalendarObjectMatch, eventId: string, occurrence: unknown, notify: boolean | undefined, dryRun: boolean, brokenCollections: BrokenCollections,
): Promise<DeleteCalendarEventResult> {
  const obj = match.object;
  const previousICalendar = obj.data!;
  const title = calendarObjectTitle(previousICalendar, eventId);
  const configuredZone = resolveUsableTimezone(getDefaultTimezone());
  // Before the value is read: no value of occurrence could fix these.
  const assessed = assessOccurrenceSeries(await caldav.datesReading(client, match.calendar.url, previousICalendar));
  const gate = 'reason' in assessed ? assessed : await caldav.seriesPeopleGate(client, match.calendar.url, previousICalendar, 'delete-occurrence');
  if ('reason' in gate) throw occurrenceSeriesRefusal('delete', title, gate.reason);
  if (gate.isReceived) return caldav.declineOccurrence(client, match, eventId, occurrence, notify, gate.own!, dryRun, brokenCollections);
  const proven = await caldav.proveOccurrence(client, match, occurrence, 'delete', eventId, configuredZone);
  const { resolved, series, editedAt, currentStart, block, master } = proven;
  refuseUncovering('delete', title, extractVEventBlocks(previousICalendar), proven, configuredZone);
  const people = await caldav.seriesPeopleRequest(client, match, eventId, gate.own, notify);
  // The exclusion goes on the series, so each guest of it is reached, on this occurrence or not.
  const mail = seriesDeleteMail(people, {
    of: 'occurrence', stored: [...new Set([block, master])], others: extractVEventBlocks(previousICalendar).filter((_, at) => at !== editedAt),
    end: () => {
      if (editedAt !== undefined) return veventEnd(withItsDates(block), configuredZone, caldav.nowMs());
      const endMs = occurrenceEndMs(master, formatICalDate(resolved.value)!.replace(/Z$/, ''), configuredZone);
      return { endMs, ended: endMs !== undefined && endMs < caldav.nowMs() };
    },
  });
  if (mail.isOn) refuseContradictedZone(previousICalendar, proven, 'delete', title);
  const before = await caldav.findAnotherOccurrence(client, match, proven, title, configuredZone);

  const ids = { eventId: ownUid(obj) || eventId, url: obj.url };
  if (dryRun) {
    const now = movedTo(proven, configuredZone);
    return { ...ids, plan: { ...mail.plan, occurrence: { on: resolved.display, title: unescapeICalText(parseICalValue(block, 'SUMMARY') ?? ''), ...now } } };
  }

  const stored = extractVEventBlocks(previousICalendar);
  const isEdited = editedAt !== undefined;
  const lineEnding = detectLineEnding(previousICalendar);
  const raises = isFirstOccurrenceChange(stored) || isEdited;
  const now = raises ? icalNow() : undefined;
  const sequence = raisedSequence(stored)! - (raises ? 0 : 1);
  const isExcluded = series.exclusions.some(key => sameOccurrence(key, resolved.target));
  let data = editVEvents(previousICalendar, (b) => {
    const numbered = numberedBlock(b, sequence, now, lineEnding);
    return hasRecurrenceId(b) || isExcluded ? numbered : insertBeforeEndVEvent(numbered, foldICalLine(`EXDATE${resolved.params}:${resolved.value}`, lineEnding));
  });
  data = organisedBlocks(data, mail);
  if (isEdited) {
    const targetMs = expandedMs(resolved.target);
    data = inListedOrder(removeOrphanedVTimezones(withoutVEvents(data, b => hasRecurrenceId(b) && isNamed(b, targetMs)), previousICalendar), configuredZone);
  }

  const targetKey = occurrenceMapKey(resolved.target);
  // Where the rule cannot be stepped, one behind this one's start is not known before it shows.
  const mayUncover = isEdited && !steppableSeries(stored, configuredZone) ? occurrenceMapKey(currentStart) : undefined;
  const hides = [previousICalendar, data].some(record => hiddenOccurrences(record, configuredZone).length > 0);
  const contentOf = (shown: string) => occurrenceContent(shown, configuredZone, caldav.config.username, series.frame === 'floating');
  const check = async (): Promise<OccurrenceCheck> => {
    const after = await caldav.expandAfter(client, match, before.windows, series.start, configuredZone, hides ? undefined : data, targetKey);
    if ('unusable' in after) return after;
    const { record } = after;
    // An occurrence `expandWindows` adds from `record` is not in the server's answer, so the record must say this one is gone.
    const held = assessOccurrenceSeries(readOnSeriesClock(record));
    const holds = (keys: OccurrenceKey[]) => keys.some(key => sameOccurrence(key, resolved.target));
    const isHeldDeleted = 'series' in held && holds(held.series.exclusions) && !holds(held.series.overrides);
    return {
      mismatch: occurrenceMismatch(before.shown, after.shown, targetKey, mayUncover, undefined, contentOf) ?? (isHeldDeleted ? undefined : 'does not hold it as deleted'),
      isUnchanged: isSameListing(before.shown, after.shown) || textAsStored(record) === textAsStored(recordAsHeld(match)),
    };
  };
  const settled = await caldav.settleOccurrenceWrite(client, match, data, 'delete', mail, check);

  const named = `occurrence "${echoCallerText(proven.named)}"`;
  const text = `${named} of "${echoCallerText(title)}"`;
  const failed = (message: string) => new SeriesWriteError(message, wholeRecord(recordAsHeld(match)));
  if (settled.state === 'unchanged') throw failed(settled.message);
  if (settled.state === 'undone') throw failed(`Nothing was deleted: ${text} could not be deleted as asked, because after the write the calendar server ${settled.mismatch}. The series ${settled.now}.`);
  const exclusion = `an exclusion for ${describeExcludedOccurrence(resolved.display, resolved.written, resolved.writtenAs)}`;
  let failure: string | undefined;
  if (settled.state === 'not-undone') {
    const isStillListed = settled.mismatch === STILL_LISTED;
    const leftAsWritten = isStillListed
      ? `Not removed: the calendar server still lists ${text} after the write. ${LEFT_AS_WRITTEN} It may now carry ${exclusion}, which may have removed a different occurrence.`
      : `Not confirmed: after the write that deletes ${text} the calendar server ${settled.mismatch}. ${LEFT_AS_WRITTEN}`;
    const notPutBack = isStillListed
      ? `Not removed: the calendar server still lists ${text} after the write, and the series was not shown to be put back as it was. It may now carry ${exclusion}, which may have removed a different occurrence; check the series with list_calendar_events.`
      : `Not confirmed: after the write that deletes ${text} the calendar server ${settled.mismatch}, and the series was not shown to be put back as it was; check it with list_calendar_events.`;
    failure = settled.isMailed ? leftAsWritten + mayHaveMailed(mail) : notPutBack;
  } else if (settled.state === 'unknown') {
    failure = settled.putError !== undefined
      ? `Not confirmed: the write that deletes ${text} gave an error (${settled.putError}), and ${settled.why}, so what became of it is unknown; check the series with list_calendar_events.${mayHaveMailed(mail)}`
      : `Not confirmed: the series "${echoCallerText(title)}" now carries ${exclusion}, but ${settled.why}, so whether ${named} is gone is unknown; check the series with list_calendar_events.${mayHaveMailed(mail)}`;
  }

  return {
    ...ids,
    ...(mail.outcome && { scheduling: mail.outcome }),
    occurrence: {
      excluded: resolved.display,
      written: resolved.written,
      ...(resolved.writtenAs !== undefined && { writtenAs: resolved.writtenAs }),
      ...(isEdited && { wasEdited: true as const }),
      previousICalendar: wholeRecord(recordAsHeld(match)),
      ...(failure !== undefined && { failure }),
    },
    brokenCollections: asBrokenCollectionsField(brokenCollections),
  };
}
