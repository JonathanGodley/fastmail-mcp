import { resolveCalendarTarget, selectableCalendars, unwrapDisplayName } from './caldav-calendar-target.js';
import type { CalendarClientMembers } from './caldav-client-members.js';
import { asBrokenCollectionsField } from './caldav-collections.js';
import { sortEventsByStart } from './caldav-comparison.js';
import { davCall, readCalendarObjects } from './caldav-dav-answers.js';
import type { CalendarObjectLookup, UnreadableHit } from './caldav-dav-answers.js';
import { presentCalendarEvent, windowBoundText } from './caldav-event-display.js';
import { eventNotFoundError, unusableMatchError } from './caldav-event-errors.js';
import { parseCalendarObject, parseCalendarObjects } from './caldav-event-parse.js';
import { eventSchedulingFacts } from './caldav-scheduling.js';
import { expandedOccurrenceKey, matchOnSeriesClock, occurrenceMapKey, onSeriesClock, withClockNames } from './caldav-series-clock.js';
import { hiddenOccurrences } from './caldav-series-hidden.js';
import { isWithin } from './caldav-series-listing.js';
import { applyStoredRecord, dropLeftovers, readStoredRecords, withoutLeftovers } from './caldav-stored-reads.js';
import type { StoredReadEntry } from './caldav-stored-reads.js';
import type { CalendarEventQueryResult, CalendarWindowClamp, ParsedCalendarEvent, UnusableCopy } from './caldav-types.js';
import { matchesToCopies, toUnusableCopy } from './caldav-uid-matches.js';
import { resolveResponseHref, toRequestHref, writtenAddress } from './caldav-urls.js';
import { CALENDAR_MAX_OCCURRENCES_PER_SERIES, CALENDAR_OPEN_WINDOW_DAYS, eventIntersectsWindow, MAX_UTC_OFFSET_MS, saturateInstant, saturationEdge, shiftIsoDays, shiftIsoMs } from './caldav-window.js';
import type { CalendarEventResult } from './caldav-write-results.js';
import { coerceCalendarWindowEnd, coerceCalendarWindowStart, describeTimezone, echoCallerText, InvalidInputError, relativeDateResolutions, resolveUsableTimezone, startOfLocalDayUtcIso } from './coerce.js';
// A calendar window interprets local dates in the same zone the rest of the server displays,
// so it reads that stored value rather than re-deriving one from the environment.
import { getDefaultTimezone } from './email-formatter.js';
import { extractVEventBlocks } from './ical-components.js';
import { parseICalValue } from './ical-properties.js';

export type EventReadClient = Pick<CalendarClientMembers,
  'getClient' | 'discoverCalendars' | 'config' | 'findCalendarObjectByUID' | 'proveOccurrence' | 'ownAddressTest'
>;

export async function getCalendarEvents(caldav: EventReadClient, calendarId?: string, limit: number = 50, startDate?: string, endDate?: string, position: number = 0): Promise<CalendarEventQueryResult> {
  const client = await caldav.getClient();
  const { calendars, brokenCollections } = await caldav.discoverCalendars();

  let targetCalendars = selectableCalendars(calendars);
  // PRESENCE, not truthiness: a narrowing argument fails CLOSED, so `''` must be refused, never
  // read as "every calendar" (docs/conventions.md).
  if (calendarId !== undefined && calendarId !== null) {
    targetCalendars = [resolveCalendarTarget(calendarId, targetCalendars, brokenCollections)];
  }

  // Normalised ONCE for both the server's time range and the local re-filter. A DATE IS A
  // LOCAL DAY in the configured zone, the same one email dates render in (docs/conventions.md).
  const zone = getDefaultTimezone();
  // `zone` stays raw for the window coercions, which hand it to `zoneOffsetMsAt` unresolved;
  // safe only because an unusable configured zone stops the server at startup (#157).
  // `configuredZone` is the one value the filter and the sort both read.
  const configuredZone = resolveUsableTimezone(zone);
  // Read once, so a relative bound and the default window cannot straddle a midnight.
  const nowMs = (caldav.config.now ?? Date.now)();
  const rawStart = coerceCalendarWindowStart(startDate, 'startDate', zone, nowMs);
  const rawEnd = coerceCalendarWindowEnd(endDate, 'endDate', zone, nowMs);

  // Caller-named bounds are saturated too; see `saturateInstant`.
  const start = rawStart === undefined ? undefined : saturateInstant(rawStart);
  const end = rawEnd === undefined ? undefined : saturateInstant(rawEnd);
  // From the saturated bounds: the note names the instant actually searched.
  const relativeDates = relativeDateResolutions(
    [['startDate', startDate, start], ['endDate', endDate, end, end === rawEnd ? 'whole-day' : 'saturated']], nowMs, zone);
  const saturated: NonNullable<CalendarWindowClamp['saturated']> = [];
  if (rawStart !== undefined && start !== rawStart) {
    saturated.push({ bound: 'startDate', edge: saturationEdge(start!) });
  }
  if (rawEnd !== undefined && end !== rawEnd) {
    saturated.push({ bound: 'endDate', edge: saturationEdge(end!) });
  }

  const fetchOptions: any = {};
  let windowClamp: CalendarWindowClamp | undefined;
  // THE WINDOW THE CALLER ASKED FOR (#162). Everything caller-facing derives from these, never
  // from the widened `fetchOptions.timeRange`.
  let trueWindowStart: string | undefined;
  let trueWindowEnd: string | undefined;
  // UNCONDITIONAL: every listing is windowed, since tsdav drops `expand` without a time range
  // and the window bounds what the server materialises (#142).
  {
    let windowStart = start;
    let windowEnd = end;
    let invented: 'startDate' | 'endDate' | 'both' | undefined;
    if (!windowStart && !windowEnd) {
      // The local-day rule a date-only `startDate` gets.
      windowStart = startOfLocalDayUtcIso(nowMs, zone);
      windowEnd = shiftIsoDays(windowStart, CALENDAR_OPEN_WINDOW_DAYS);
      invented = 'both';
    } else if (!windowStart) {
      windowStart = shiftIsoDays(windowEnd!, -CALENDAR_OPEN_WINDOW_DAYS);
      invented = 'startDate';
    } else if (!windowEnd) {
      windowEnd = shiftIsoDays(windowStart, CALENDAR_OPEN_WINDOW_DAYS);
      invented = 'endDate';
    }

    // AFTER the invented half is filled in: saturation can make a ONE-SIDED window
    // zero-length (`startDate: "9999-12-31T23:59:59Z"`).
    if (Date.parse(windowStart!) >= Date.parse(windowEnd!)) {
      // Checked here because tsdav's plain Error would read as InternalError
      // (docs/conventions.md). The message quotes what the caller TYPED beside what it
      // resolved to, and names the zone, so a local-day reading is recognisable as one.
      const resolved = windowStart === windowEnd
        ? `both resolve to the same instant, ${windowBoundText(windowStart!, configuredZone)}, which is a zero-length window`
        : `which resolve to the range ${windowBoundText(windowStart!, configuredZone)} .. ${windowBoundText(windowEnd!, configuredZone)}`;
      const quote = (v: unknown) => (v === undefined || v === null ? '(omitted)' : `"${echoCallerText(v)}"`);
      // An invented bound needs its own advice: "put startDate before endDate" is unfollowable
      // for a caller who passed one or neither.
      const advice = invented === 'both'
        ? 'Neither startDate nor endDate was given, so the window was taken as a month from today — but today ' +
          'sits at the edge of the range this server can express, so that month had nowhere to go. Pass ' +
          'startDate and endDate.'
        : invented
        ? `${invented} was not given, so it was filled in ${CALENDAR_OPEN_WINDOW_DAYS} days away — but the bound ` +
          'you did give sits at the edge of the range this server can express, so the invented one had nowhere ' +
          'to go. Pass both startDate and endDate.'
        : `Dates are read as whole days in ${describeTimezone(zone)}, and a date-only endDate covers the whole of ` +
          'that day — so a single-day window is startDate and endDate on the same date, written as dates rather ' +
          'than as the same instant twice.';
      throw new InvalidInputError(
        `startDate must be before endDate (got startDate ${quote(startDate)}, endDate ${quote(endDate)}, ` +
        `${resolved}). ${advice}`,
      );
    }

    // Against the pre-widening bounds: the margin below does not change the caller's window.
    if (invented || saturated.length > 0) {
      windowClamp = {
        invented,
        saturated: saturated.length > 0 ? saturated : undefined,
        start: windowBoundText(windowStart!, configuredZone),
        end: windowBoundText(windowEnd!, configuredZone),
      };
    }
    trueWindowStart = windowStart;
    trueWindowEnd = windowEnd;

    // WIDENED on both edges; see MAX_UTC_OFFSET_MS. A saturated widening is deliberately NOT
    // disclosed in `saturated[]`: that reports caller-named bounds, and the exact filter drops
    // whatever the lost hours would have reached anyway.
    fetchOptions.timeRange = {
      start: shiftIsoMs(windowStart!, -MAX_UTC_OFFSET_MS),
      end: shiftIsoMs(windowEnd!, MAX_UTC_OFFSET_MS),
    };
    // Reports the in-window occurrence rather than the original DTSTART (#64). tsdav forwards
    // <C:expand> only alongside a timeRange.
    fetchOptions.expand = true;
  }

  // From the TRUE window, never `fetchOptions.timeRange`.
  const windowStartMs = trueWindowStart === undefined ? NaN : Date.parse(trueWindowStart);
  const windowEndMs = trueWindowEnd === undefined ? NaN : Date.parse(trueWindowEnd);

  const allEvents: ParsedCalendarEvent[] = [];
  for (const cal of targetCalendars) {
    const objects = await davCall(() => readCalendarObjects(client, cal, fetchOptions));
    // Read in one request per calendar, BEFORE the filter; see `readStoredRecords`.
    const toRead = new Map<string, StoredReadEntry>();
    const refuseTooMany = (blocks: string[], url: string | undefined) => {
      // THE CALL FAILS on the first such resource, rather than burying the omission under a
      // complete-looking listing. Title and id come from the first block, without a parse.
      const title = parseICalValue(blocks[0], 'SUMMARY') || 'Untitled';
      // Not trimmed: no exact match here, and the echo trims it.
      const id = parseICalValue(blocks[0], 'UID') || url || '';
      const calendar = unwrapDisplayName(cal.displayName) ?? cal.url ?? '';
      // Invitation-authored values, echoed (#141). The guarantee is no extra LINES, not no
      // attacker prose inside the quotes.
      throw new InvalidInputError(
        `Refused: repeating event "${echoCallerText(title)}" (id "${echoCallerText(id)}", ` +
        `calendar "${echoCallerText(calendar)}") expands to ${blocks.length} occurrences in the ` +
        `range searched for this window, more than the ${CALENDAR_MAX_OCCURRENCES_PER_SERIES} ` +
        'this server will materialise for one series. This is a deliberate limit; narrow the ' +
        'window to list around it. If you have a genuine use for a series this dense, open an ' +
        'issue at https://github.com/JonathanGodley/fastmail-mcp/issues.',
      );
    };
    const parsed: ParsedCalendarEvent[][] = [];
    for (const obj of objects) {
      // ONE structural extraction per resource, counted here and handed to the parser.
      // Not a string for an empty calendar-data element; see isReadableHit.
      const blocks = extractVEventBlocks(typeof obj.data === 'string' ? obj.data : '');
      if (blocks.length > CALENDAR_MAX_OCCURRENCES_PER_SERIES) {
        const kept = await withoutLeftovers(client, cal, obj, blocks, configuredZone, fetchOptions.timeRange);
        if (kept.length > CALENDAR_MAX_OCCURRENCES_PER_SERIES) refuseTooMany(kept, obj.url);
      }
      // `expanded` is passed rather than sniffed; see parseCalendarObjects.
      const rows = parseCalendarObjects(obj, { expanded: !!fetchOptions.expand, configuredZone, blocks });
      parsed.push(rows);
      // Every one is asked about: a lone block is what `blockCountProvesSeries` cannot decide, a
      // timed one has lost its zone, and any series can hold a start two occurrences share. A
      // resource with no url cannot be asked about and keeps what the expansion said.
      if (obj.url && blocks.length > 0) {
        toRead.set(resolveResponseHref(obj.url, cal.url), {
          requestHref: toRequestHref(obj.url, cal.url),
          blocks,
          rows,
          object: obj,
        });
      }
    }
    const stored = await readStoredRecords(client, cal, toRead);
    for (const [url, entry] of toRead) {
      const read = onSeriesClock(stored.get(url)!, configuredZone);
      const { data: record } = read;
      withClockNames(entry.blocks, read.names).forEach((block, at) => {
        if (block === entry.blocks[at]) return;
        entry.blocks[at] = block;
        [entry.rows[at]] = parseCalendarObjects(entry.object, { expanded: true, configuredZone, blocks: [block] });
      });
      const leftovers = dropLeftovers(entry, read, configuredZone, fetchOptions.timeRange);
      applyStoredRecord(entry, record, !!fetchOptions.expand, configuredZone, leftovers);
      const listed = new Set(entry.blocks.map((block) => { const key = expandedOccurrenceKey(block); return key && occurrenceMapKey(key); }));
      const blocks = hiddenOccurrences(record, configuredZone).filter(o => !listed.has(o.key) && isWithin(o, fetchOptions.timeRange)).map(o => o.block);
      if (blocks.length === 0) continue;
      if (entry.blocks.length + blocks.length > CALENDAR_MAX_OCCURRENCES_PER_SERIES) refuseTooMany([...entry.blocks, ...blocks], entry.object.url);
      const rows = parseCalendarObjects(entry.object, { expanded: true, configuredZone, blocks });
      applyStoredRecord({ blocks, rows }, record, true, configuredZone);
      parsed.push(rows);
    }
    for (const event of parsed.flat()) {
      // A block still carrying RRULE or RDATE (#162) is never dropped on its dates: a master
      // the server declined to expand shows its ORIGINAL DTSTART, and judging that would turn
      // a wrongly-dated row into a missing one.
      const provablyOutside = !event.recurrenceRule
        && !event.recurrenceDates
        && !eventIntersectsWindow(event, windowStartMs, windowEndMs, configuredZone);
      if (!provablyOutside) allEvents.push(event);
    }
    // No early exit on `limit`: the slice is only a genuine top-N across calendars once every
    // calendar is read (#100).
  }

  sortEventsByStart(allEvents, configuredZone);
  const page = allEvents.slice(position, position + limit).map(e => presentCalendarEvent(e, configuredZone));

  return {
    events: page,
    total: allEvents.length,
    position,
    windowClamp,
    // Collections that failed at discovery (#136). A calendar that listed and then failed on
    // its event read still fails the whole call.
    brokenCollections: asBrokenCollectionsField(brokenCollections),
    ...(relativeDates ? { relativeDates } : {}),
  };
}

/**
 * `occurrence` (#146) reads one occurrence of a repeating event in place of the series block:
 * its own block when it has been edited, else the one the series gives it.
 */
export async function getCalendarEventById(caldav: EventReadClient, eventId: string, occurrence?: unknown, found?: CalendarObjectLookup): Promise<CalendarEventResult> {
  const { matches, addressed, collision, unreadable, brokenCollections } = found ?? await caldav.findCalendarObjectByUID(eventId);
  // A hit at a match's own url is that match failing the writes' stricter rule, not a copy.
  const answered = new Set(matches.map(m => writtenAddress(m.object.url)));
  // A UID-query hit whose data holds another UID is not a copy (the server matches case-
  // insensitively); the writes still refuse on it, as they cannot tell what they did not write.
  const otherUid = (h: UnreadableHit) => !h.addressed && !!h.ownUid && h.ownUid !== eventId.trim();
  const unusable: UnusableCopy[] = unreadable
    .filter(h => h.misdirected || (!h.wholeAnswer && !answered.has(writtenAddress(h.url)) && !otherUid(h)))
    .map(toUnusableCopy);
  const obj = matches[0]?.object;
  if (!obj) {
    if (unusable.length > 0) throw unusableMatchError(eventId, unusable, brokenCollections);
    throw eventNotFoundError(eventId, brokenCollections);
  }
  const configuredZone = resolveUsableTimezone(getDefaultTimezone());
  // Always states free/busy (#194): on a single event, absence cannot mean "busy".
  let data = obj.data ?? '';
  const one = occurrence !== undefined && occurrence !== null;
  if (one) {
    const { block } = await caldav.proveOccurrence(await caldav.getClient(), matchOnSeriesClock(matches[0]), occurrence, 'read', eventId, configuredZone);
    data = ['BEGIN:VCALENDAR', block, 'END:VCALENDAR'].join('\n');
  }
  const parsed = parseCalendarObject({ ...obj, data }, { includeParticipants: true, includeDefaultTransparency: true, configuredZone, reminderLogin: caldav.config.username });
  const event = presentCalendarEvent(parsed, configuredZone);
  // The caller passed it.
  if (one) delete event.recurrenceId;
  const isOwn = await caldav.ownAddressTest(await caldav.getClient(), matches[0].calendar.url, data);
  const { isSelf: _isSelf, ...scheduling } = eventSchedulingFacts(data, isOwn, configuredZone, (caldav.config.now ?? Date.now)());
  return {
    event,
    scheduling,
    // ANSWERS AND DISCLOSES where the writes refuse (#101): a read harms no copy, and this is
    // the tool that hands over each copy's url. Disclosed even when a copy was addressed.
    otherCopies: matches.length > 1 ? matchesToCopies(matches.slice(1)) : undefined,
    addressedByUrl: addressed,
    addressCollision: collision,
    unreadableCopies: unusable.length > 0 ? unusable : undefined,
    brokenCollections: asBrokenCollectionsField(brokenCollections),
  };
}
