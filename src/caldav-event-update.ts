import type { CalendarClientMembers } from './caldav-client-members.js';
import { asBrokenCollectionsField } from './caldav-collections.js';
import { asksFloating, describeDateProperty, hasNoZone, skippedClock } from './caldav-date-frames.js';
import { assertDavOk, davCall } from './caldav-dav-answers.js';
import type { DryRunOptions } from './caldav-dav-answers.js';
import { classifyWrittenLine } from './caldav-event-display.js';
import { addressCollisionError, ambiguousEventIdError, eventNotFoundError, refuseUnreadableMatches } from './caldav-event-errors.js';
import { patchEventFields, patchReminders } from './caldav-event-patch.js';
import { changesStart, keptGuestLine, newGuestLine, unsilencedLine, withAnswersReset } from './caldav-guest-lines.js';
import { OWN_COPY_OUTCOME } from './caldav-invitation.js';
import { refuseStoredSeriesTimes, ruleOnClockOf, seriesOver, toldSkippedStart, withClocksKept } from './caldav-new-times.js';
import type { ScopeEnd } from './caldav-new-times.js';
import { becauseItWasRunning, decideNotify, NO_ONE_MAILED, planGuests, SUPPRESS_SCHEDULING } from './caldav-notify.js';
import { assessOccurrenceSeries, beyondRuleReason, hiddenLayoutRefusal, resourcePropertyNames } from './caldav-occurrence-series.js';
import { assertLoginIn, attendeesByAddress, changesOwnCopyOnly, eventSchedulingFacts, guestsOn, invitedGuests, ONLY_OWN_COPY, putOnFloating, refuseUpdateNotOrganised, unreadableGuestsOn, writtenOrganizerKey } from './caldav-scheduling.js';
import { matchOnSeriesClock } from './caldav-series-clock.js';
import { describeFixedLength } from './caldav-series-length.js';
import { fieldValue } from './caldav-series-request.js';
import { seriesStart, veventEnd } from './caldav-series-steps.js';
import type { ReminderChanges, ReminderOutcome } from './caldav-series-types.js';
import { resolveDisplayName } from './caldav-types.js';
import type { SchedulingFacts } from './caldav-types.js';
import { matchesToCopies } from './caldav-uid-matches.js';
import type { NoChange, UpdateCalendarEventResult, UpdateEventFields, WritePlan } from './caldav-write-results.js';
import { notASeries, recurringSeriesRefusal, writeScope } from './caldav-write-scope.js';
import { classifyWrittenSide } from './caldav-write-text.js';
import { coerceReminders } from './calendar-reminders.js';
import { coerceBool, echoCallerText, InvalidInputError, resolveUsableTimezone } from './coerce.js';
import { getDefaultTimezone } from './email-formatter.js';
import { calendarAddressKey, paramName, validateAttendeeEmail, validateOrganizerUsername } from './ical-attendees.js';
import { calendarObjectTitle, editVEvents, extractVEvent, extractVEventBlocks, insertBeforeEndVEvent, isRecurringSeriesResource, normalizeMasterVEventFirst, walkICalComponents } from './ical-components.js';
import { icalContentLines } from './ical-content-lines.js';
import { foldICalLine } from './ical-fold.js';
import { splitPropertyLine } from './ical-line.js';
import { icalProperties, parseAllICalProperties, parseICalValue, removeAllICalProperties, replaceICalProperty } from './ical-properties.js';
import { coerceRecurrenceRule, recurrenceRuleLine } from './ical-recurrence-rule.js';
import { raisedSequence, withSequence } from './ical-revision.js';
import { quoteParamValue } from './ical-text.js';
import { regenerateVTimezones, removeOrphanedVTimezones } from './ical-vtimezone.js';

export type EventUpdateClient = Pick<CalendarClientMembers,
  'getClient' | 'findCalendarObjectByUID' | 'updateOneOccurrence' | 'updateFromOccurrence' | 'updateWholeSeries' | 'datesReading'
  | 'seriesPeopleGate' | 'seriesPeopleRefusal' | 'wholeSeriesFault' | 'cutFault' | 'config' | 'ownAddressTest'
  | 'schedulingAddresses' | 'sendEventWrite'
>;

export async function updateCalendarEvent(caldav: EventUpdateClient, eventId: string, given: UpdateEventFields, options: DryRunOptions = {}): Promise<UpdateCalendarEventResult> {
  let fields = given;
  const notifyArg = coerceBool(fields.notify, 'notify');
  const reminders = coerceReminders(fields.reminders);
  const replaceReminders = coerceBool(fields.replaceReminders, 'replaceReminders');
  if (replaceReminders !== undefined && reminders === undefined) {
    throw new InvalidInputError('replaceReminders changes nothing by itself: it says the reminders list passed beside it may remove a stored reminder. Pass reminders too.');
  }
  const scope = writeScope('update', fields);
  const rule = coerceRecurrenceRule(fields.recurrenceRule);
  const changesMore = Object.entries(fields).some(([name, value]) => value !== undefined && !['recurrenceRule', 'series', 'notify'].includes(name));
  // Alone on a series it gets that path's own refusal, of a call with nothing in it.
  if (typeof fields.recurrenceRule === 'string' && rule === undefined && (scope !== 'series' || changesMore)) {
    throw new InvalidInputError('recurrenceRule is empty. Leave it out to keep the event\'s repeat rule as it is; to stop a series repeating, pass clearFields: ["recurrenceRule"] with series: true. Nothing was changed.');
  }
  const endsRepeat = fields.clearFields?.includes('recurrenceRule') ?? false;
  if (endsRepeat && rule) throw new InvalidInputError('cannot both set and clear recurrenceRule; pass it as a value or in clearFields, not both');
  const moveSeriesTo = coerceBool(fields.moveSeriesTo, 'moveSeriesTo') ?? false;
  if (moveSeriesTo && (scope !== 'series' || fields.start === undefined)) {
    throw new InvalidInputError('moveSeriesTo changes nothing by itself: it says that the start passed beside series: true may move the whole series to another date. Pass both, or leave it out; with fromOccurrence, a start on another date needs no flag.');
  }
  const client = await caldav.getClient();
  // PROCEEDS ON THE COPY IT FOUND, naming the collection it could not check (#136). Refusing
  // every write while one collection is unhealthy is NOT the safe default here: it guards only
  // a duplicate UID whose other copy sits in the broken collection, and this path writes once,
  // to the one resource it resolved.
  const lookup = options.found ?? await caldav.findCalendarObjectByUID(eventId);
  refuseUnreadableMatches(eventId, 'update', lookup);
  const { matches, addressed, collision, brokenCollections } = lookup;
  const obj = matches[0]?.object;
  if (!obj) {
    throw eventNotFoundError(eventId, brokenCollections);
  }

  // Before the repeating-series refusal and all argument validation; see ambiguousEventIdError
  // (#101). `addressed` keeps the url escape hatch open.
  const copies = matchesToCopies(matches);
  if (!addressed && copies.length > 1) {
    throw ambiguousEventIdError(eventId, 'update', copies, brokenCollections);
  }
  if (collision) {
    throw addressCollisionError(eventId, 'update', copies, collision.addressedUid, brokenCollections);
  }

  // UNREACHABLE DEFENCE (#137): `isResolvedCalendarObject` already requires a VEVENT. A plain
  // Error, since no argument could fix it.
  if (!obj.data || extractVEventBlocks(obj.data).length === 0) {
    throw new Error('Cannot update event: no iCal data found');
  }

  // A line whose name cannot be read could be an ORGANIZER to the server (#278).
  const unnamed = icalProperties(icalContentLines(extractVEvent(normalizeMasterVEventFirst(obj.data)) ?? '').map(l => l.text))
    .some(p => p.own && p.name === '');
  if (!walkICalComponents(obj.data) || unnamed) {
    throw hiddenLayoutRefusal('update', calendarObjectTitle(obj.data, eventId));
  }

  // Before the fields are validated: only a scope can make this legal. Keyed on the
  // resolved RESOURCE, so the url form of the id reaches it too (#146).
  if (isRecurringSeriesResource(obj.data)) {
    const match = matchOnSeriesClock(matches[0]);
    const { url } = match.calendar;
    const data = match.object.data!;
    if (scope === 'occurrence') {
      return caldav.updateOneOccurrence(client, match, eventId, fields, { reminders, replaceReminders, rule, endsRepeat, notify: notifyArg }, options.dryRun ?? false, brokenCollections);
    }
    const request = { rule, endsRepeat, moveSeriesTo, reminders, replaceReminders: replaceReminders ?? false, notify: notifyArg };
    if (scope === 'fromOccurrence') return caldav.updateFromOccurrence(client, match, eventId, fields, request, options.dryRun ?? false, brokenCollections);
    if (scope === 'series') {
      return caldav.updateWholeSeries(client, match, eventId, fields, request, options.dryRun ?? false, brokenCollections);
    }
    const assessed = assessOccurrenceSeries(await caldav.datesReading(client, url, data));
    // Refused whatever the answers, so a failed address lookup only leaves a reason out.
    const gate = await caldav.seriesPeopleGate(client, url, data, 'series').catch(() => undefined);
    const isReceived = gate !== undefined && 'isReceived' in gate;
    throw recurringSeriesRefusal('update', calendarObjectTitle(data, eventId), {
      occurrence: !isReceived && (rule || endsRepeat) ? 'a repeat rule is the whole series\', not one occurrence\'s'
        : 'reason' in assessed ? assessed.reason : await caldav.seriesPeopleRefusal(client, url, data, 'occurrence').catch(() => undefined),
      series: await caldav.wholeSeriesFault(client, url, data, endsRepeat && !isReceived ? 'end-repeat' : 'series').catch(() => undefined),
      fromOccurrence: endsRepeat ? 'it does not take the repeat rule off' : await caldav.cutFault(client, url, data, 'update-from').catch(() => undefined),
    }, isReceived ? `Someone else organises it, so ${ONLY_OWN_COPY} but which part of it is meant. ` : '');
  }
  if (scope === 'series') throw notASeries('update', calendarObjectTitle(obj.data, eventId));
  if (scope !== undefined) {
    throw new InvalidInputError(
      `${scope} was passed, but "${echoCallerText(calendarObjectTitle(obj.data, eventId))}" is not a repeating event, so it has no occurrences to change. `
      + `Nothing was changed. To change this event, call again without ${scope}.`,
    );
  }
  if (endsRepeat) {
    throw new InvalidInputError(`"${echoCallerText(calendarObjectTitle(obj.data, eventId))}" is not a repeating event, so it has no recurrenceRule to clear. Nothing was changed.`);
  }

  const nowMs = (caldav.config.now ?? Date.now)();
  const configuredZoneForFacts = resolveUsableTimezone(getDefaultTimezone());
  const isOwn = await caldav.ownAddressTest(client, matches[0].calendar.url, obj.data, 'update');
  const storedFacts = eventSchedulingFacts(obj.data, isOwn, configuredZoneForFacts, nowMs);
  // Reminders and free/busy are this account's own on an invitation someone else organised:
  // the Fastmail web app edits those there and nothing else this tool can set (#287).
  // `notify` is not among them, since such a write is sent with scheduling off.
  const ownCopyEdit = refuseUpdateNotOrganised(obj.data, eventId, storedFacts.role, changesOwnCopyOnly(fields));
  if (rule) {
    const refused = beyondRuleReason(name => resourcePropertyNames(obj.data!)!.filter(n => n === name).length, 'make')
      ?? await caldav.seriesPeopleRefusal(client, matches[0].calendar.url, obj.data, 'repeat');
    if (refused !== undefined) {
      throw new InvalidInputError(`"${echoCallerText(calendarObjectTitle(obj.data, eventId))}" cannot be made to repeat here: ${refused}. Nothing was changed.`);
    }
  }
  const givesNoField = fields.title === undefined && fields.description === undefined && fields.start === undefined
    && fields.end === undefined && fields.location === undefined && fields.participants === undefined
    && !(fields.clearFields && fields.clearFields.length > 0)
    && fields.transparency === undefined && reminders === undefined && rule === undefined;
  // Explicit notify: true is itself a change on an organised event with a silent guest: it invites them.
  const invitesSilentGuest = notifyArg && storedFacts.role === 'organised' && storedFacts.silent.length > 0;
  if (fields.notify !== undefined && givesNoField && fields.timeZone === undefined && !invitesSilentGuest) {
    throw new InvalidInputError(
      'notify on its own changes nothing on this event: it says whether the call\'s other changes are mailed, and there are none. '
      + 'Only notify: true on an event you organise that has a silent guest is a change by itself: it invites them.',
    );
  }

  const configuredZone = configuredZoneForFacts;
  const originalVevent = extractVEvent(normalizeMasterVEventFirst(obj.data))!;
  // Trimmed: returned as `eventId`, which a caller may feed to an exact-match lookup.
  const existingUid = parseICalValue(originalVevent, 'UID')?.trim() || eventId;
  if (givesNoField && !invitesSilentGuest && asksFloating(fields.timeZone) && hasNoZone(originalVevent)) {
    const unchanged: NoChange = { of: 'event' };
    return { eventId: existingUid, ...(options.dryRun ? { plan: { ...NO_ONE_MAILED, unchanged } } : { unchanged, brokenCollections: asBrokenCollectionsField(brokenCollections) }) };
  }
  fields = withClocksKept(fields, originalVevent, configuredZone);
  const patched = patchEventFields(normalizeMasterVEventFirst(obj.data), fields, configuredZone, rule && 'new-series');
  const { startSide, endSide, lineEnding } = patched;
  let { data } = patched;
  const fold = (line: string) => foldICalLine(line, lineEnding);
  let repeats: WritePlan['repeats'];
  let seriesStartLine: string | undefined;
  let lengthNote: string | undefined;
  if (rule) {
    const vevent = extractVEvent(data)!;
    refuseStoredSeriesTimes(vevent, startSide || fields.end !== undefined ? undefined : parseAllICalProperties(originalVevent, 'DTEND')[0]);
    lengthNote = describeFixedLength(vevent);
    [seriesStartLine] = parseAllICalProperties(vevent, 'DTSTART');
    const start = seriesStart(describeDateProperty(seriesStartLine ?? 'DTSTART:'));
    // Before the rule there was nothing to exclude, so a stray exclusion is not one of its occurrences.
    data = removeAllICalProperties(data, 'EXDATE');
    data = replaceICalProperty(data, 'RRULE', fold(recurrenceRuleLine(rule, { ...start, untilZone: configuredZone })));
    repeats = ruleOnClockOf(rule, start.zone, configuredZone);
  }

  // "Ended" is judged on the end this write leaves. Guests added to an event with no guest of its
  // own are invited by default, as on create (#282); on an event with no organizer they make this
  // account its organizer.
  const endAfter: ScopeEnd = rule ? seriesOver(obj.data, [data], configuredZone, nowMs) : veventEnd(extractVEvent(data) ?? '', configuredZone, nowMs);
  let guestsIn: Array<{ email: string; name?: string }> | undefined;
  let gainedOwn: Map<string, string> | undefined;
  const isSelf = (key: string) => storedFacts.isSelf(key) || !!gainedOwn?.has(key);
  if (fields.participants !== undefined) {
    for (const p of fields.participants) {
      validateAttendeeEmail(p.email);
    }
    // A guest line this server cannot read is one it cannot show the plan or keep (#283).
    if (parseAllICalProperties(originalVevent, 'ATTENDEE').some(line => !splitPropertyLine(line))) {
      throw hiddenLayoutRefusal('update', calendarObjectTitle(obj.data, eventId));
    }
    if (storedFacts.role === 'none' && fields.participants.length > 0) {
      gainedOwn = await caldav.schedulingAddresses(client, matches[0].calendar.url, 'update');
    }
    guestsIn = invitedGuests(fields.participants, isSelf);
  }
  const addsGuests = (guestsIn?.length ?? 0) > 0;
  const gainsOrganizer = storedFacts.role === 'none' && addsGuests;
  const firstGuests = gainsOrganizer
    || (addsGuests && storedFacts.role === 'organised' && storedFacts.mailed.length === 0 && storedFacts.silent.length === 0);
  const facts: SchedulingFacts = {
    ...storedFacts,
    role: gainsOrganizer ? 'organised' : storedFacts.role,
    ended: endAfter.ended && !endAfter.wasRunning,
  };
  // An edit to this account's copy of someone else's event always goes with scheduling off.
  const { notify, outcome: decided } = ownCopyEdit ? { notify: false, outcome: OWN_COPY_OUTCOME } : firstGuests
    ? {
      notify: notifyArg ?? true,
      outcome: notifyArg === undefined
        ? { notify: true, source: 'default' as const, reason: 'create' as const, role: 'organised' as const }
        : { notify: notifyArg, source: 'caller' as const, role: 'organised' as const },
    }
    // An event made to repeat with no guest on it has no one to mail, whatever is asked.
    : decideNotify(facts, rule && guestsOn([originalVevent], storedFacts.isSelf).length + unreadableGuestsOn([originalVevent]) === 0 ? undefined : notifyArg);
  const outcome = endAfter.wasRunning ? becauseItWasRunning(decided) : decided;
  const inviteSilent = notifyArg === true && facts.role === 'organised';
  let silentGuests = 0;
  let unsilenced = 0;

  if (guestsIn !== undefined) {
    // A guest who stays keeps their stored line, its agent included: marking an invited guest NONE sends them a
    // cancel, and dropping a NONE invites them.
    const storedGuests = attendeesByAddress(originalVevent);
    // A replacement keeps every attendee line at one of this account's addresses, the organizer's
    // and an alias's, as the Fastmail web app keeps the organizer's (#283).
    const organizerKey = writtenOrganizerKey(data);
    const ownLines = parseAllICalProperties(extractVEvent(data) ?? '', 'ATTENDEE').filter(line => {
      const split = splitPropertyLine(line);
      return !!split && storedFacts.isSelf(calendarAddressKey(split.value));
    });
    const organizerLines = ownLines.filter(line => calendarAddressKey(splitPropertyLine(line)!.value) === organizerKey);
    data = removeAllICalProperties(data, 'ATTENDEE');
    if (ownLines.length > 0) data = insertBeforeEndVEvent(data, ownLines.map(fold).join(lineEnding));
    // The ORGANIZER this write gives an event with none, and the organizer's accepted line when
    // first guests are invited, as create writes them.
    let organizerLine: string | undefined;
    let acceptedLine: string | undefined;
    if (gainsOrganizer) {
      const caldavUsername = caldav.config.username;
      validateOrganizerUsername(caldavUsername);
      assertLoginIn(gainedOwn!, caldavUsername);
      const cnPart = `;CN=${quoteParamValue(resolveDisplayName(caldav.config.displayName, caldavUsername))}`;
      organizerLine = fold(`ORGANIZER${cnPart}:mailto:${caldavUsername}`);
      if (notify) acceptedLine = fold(`ATTENDEE${cnPart};PARTSTAT=ACCEPTED:mailto:${caldavUsername}`);
    } else if (firstGuests && notify && organizerLines.length === 0) {
      const split = splitPropertyLine(parseAllICalProperties(extractVEvent(data) ?? '', 'ORGANIZER')[0] ?? '');
      const cn = split?.head.slice(1).find(param => paramName(param) === 'CN');
      if (split) acceptedLine = fold(`ATTENDEE${cn ? `;${cn}` : ''};PARTSTAT=ACCEPTED:${split.value}`);
    }
    if (guestsIn.length > 0) {
      const attendeeLines = [...(acceptedLine ? [acceptedLine] : []), ...guestsIn.map(p => {
        const key = calendarAddressKey(p.email);
        const stored = storedGuests.get(key);
        if (!stored) {
          if (!notify) silentGuests++;
          return fold(newGuestLine(p, !notify));
        }
        const kept = keptGuestLine(stored, p.name);
        const invited = inviteSilent ? unsilencedLine(kept, storedFacts.isSelf) : undefined;
        if (invited) unsilenced++;
        return fold(invited?.line ?? kept);
      })].join(lineEnding);
      data = insertBeforeEndVEvent(data, attendeeLines);
    }
    // RFC 5545 §3.8.4.1.
    if (organizerLine) data = replaceICalProperty(data, 'ORGANIZER', organizerLine);
  } else if (inviteSilent && storedFacts.silent.length > 0) {
    const lines = parseAllICalProperties(extractVEvent(data) ?? '', 'ATTENDEE').map(line => {
      const invited = unsilencedLine(line, storedFacts.isSelf);
      if (invited) unsilenced++;
      return fold(invited?.line ?? line);
    });
    data = removeAllICalProperties(data, 'ATTENDEE');
    data = insertBeforeEndVEvent(data, lines.join(lineEnding));
  }
  let answersReset = 0;
  if (changesStart(originalVevent, extractVEvent(data)!)) {
    const reset = withAnswersReset(originalVevent, data, isSelf);
    data = reset.data;
    answersReset = reset.answered.size;
  }
  const told = outcome && { ...outcome, ...(answersReset ? { answersReset } : {}) };
  const floating = putOnFloating(fields.timeZone, originalVevent, extractVEvent(data)!, configuredZone);

  let reminderOutcome: ReminderOutcome | undefined;
  let reminderChanges: ReminderChanges | undefined;
  if (reminders !== undefined) {
    ({ data, outcome: reminderOutcome, changes: reminderChanges } = patchReminders(originalVevent, data, reminders, replaceReminders ?? false, caldav.config.username, lineEnding));
  }

  // The event's own attendees: an email reminder's ATTENDEE is its recipient, not a guest (#284).
  const hasAttendees = parseAllICalProperties(originalVevent, 'ATTENDEE').length > 0;
  const schedulingSignificant = fields.start !== undefined || fields.end !== undefined ||
    fields.participants !== undefined || (fields.location !== undefined && fieldValue(extractVEvent(data)!, 'LOCATION') !== fieldValue(originalVevent, 'LOCATION'));

  // Making an event repeat, or taking its zone off, raises it with or without guests, as in the web app (#146, #328).
  const losesZone = asksFloating(fields.timeZone) && !hasNoZone(originalVevent);
  if (rule || losesZone || (hasAttendees && schedulingSignificant)) {
    const sequence = raisedSequence([originalVevent]);
    // Never for a rule: seriesPeopleRefusal has refused such a number by here.
    if (sequence === undefined) {
      throw new InvalidInputError(`"${echoCallerText(calendarObjectTitle(obj.data, eventId))}" cannot be given a new start, end, location or participants here: the revision number stored on it is not one this server can raise. Nothing was changed. `
        + 'Its title, description, free/busy and reminders can still be changed, in a call without those.');
    }
    // By block: withSequence finds no stored line, and so no parameters, in a whole record.
    data = editVEvents(data, block => withSequence(block, sequence, lineEnding));
  }

  // The web app's save of an own-copy edit leaves DTSTAMP alone, and LAST-MODIFIED too once the
  // copy has one; a copy without one comes back carrying DTSTAMP's value (measured, #287).
  if (ownCopyEdit) {
    const vevent = extractVEvent(data) ?? '';
    const stamp = parseICalValue(vevent, 'DTSTAMP');
    if (stamp && !parseICalValue(vevent, 'LAST-MODIFIED')) data = replaceICalProperty(data, 'LAST-MODIFIED', `LAST-MODIFIED:${stamp}`);
  } else {
    const now = new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');
    data = replaceICalProperty(data, 'DTSTAMP', `DTSTAMP:${now}`);
    data = replaceICalProperty(data, 'LAST-MODIFIED', `LAST-MODIFIED:${now}`);
  }

  // LAST, after every patch; regeneration before the orphan sweep.
  if (startSide || endSide || rule) {
    data = regenerateVTimezones(data, lineEnding);
    data = removeOrphanedVTimezones(data);
  }

  if (options.dryRun) {
    return {
      eventId: existingUid,
      plan: {
        notify,
        ...(told ? { outcome: told } : {}),
        role: facts.role,
        ended: endAfter.ended,
        // A series with no end is not one whose end cannot be read.
        endKnown: rule !== undefined || endAfter.endMs !== undefined,
        ...planGuests(originalVevent, extractVEvent(data) ?? '', storedFacts.role, facts.role, notify, {
          ...storedFacts,
          // The ORGANIZER this write gives an event that had none is its own line, not a guest.
          isSelf: key => storedFacts.isSelf(key) || key === writtenOrganizerKey(data),
        }),
        ...(reminderChanges ? { reminders: reminderChanges } : {}),
        ...(floating ? { putOnFloating: floating } : {}),
        ...(repeats ? { repeats, ...toldSkippedStart(seriesStartLine, configuredZone) } : {}),
      },
    };
  }

  const previousICalendar = obj.data;
  obj.data = data;
  const send = () => client.updateCalendarObject({
    calendarObject: obj,
    ...(notify ? {} : { headers: { ...SUPPRESS_SCHEDULING } }),
  });
  const isMailed = notify && facts.role === 'organised' && (addsGuests || parseAllICalProperties(originalVevent, 'ATTENDEE').some((line) => {
    const split = splitPropertyLine(line);
    return !split || !storedFacts.isSelf(calendarAddressKey(split.value));
  }));
  if (isMailed) await caldav.sendEventWrite(client, matches[0], previousICalendar, data, send, 'Its guests may already have been mailed about it, and another try can mail them again: look for it with list_calendar_events first.');
  else assertDavOk(await davCall(send), 'update calendar event');

  return {
    eventId: existingUid,
    // A stored start the rule repeats at another time than a read shows is told too.
    start: startSide ? classifyWrittenLine(startSide.formatted.line, configuredZone)
      : seriesStartLine !== undefined && skippedClock(seriesStartLine) ? classifyWrittenLine(seriesStartLine, configuredZone) : undefined,
    end: endSide ? classifyWrittenSide(endSide, configuredZone) : undefined,
    ...(floating ? { putOnFloating: floating } : {}),
    ...(lengthNote ? { lengthNote } : {}),
    ...(told ? { scheduling: { ...told, ...(silentGuests ? { silentGuests } : {}), ...(unsilenced ? { unsilenced } : {}) } } : {}),
    ...(reminderOutcome ? { reminders: reminderOutcome } : {}),
    brokenCollections: asBrokenCollectionsField(brokenCollections),
  };
}
