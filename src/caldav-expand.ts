import type { DAVCalendar, DAVClient } from 'tsdav';
import type { CalendarClientMembers } from './caldav-client-members.js';
import { davCall, readCalendarObjects } from './caldav-dav-answers.js';
import type { CalendarObjectMatch } from './caldav-dav-answers.js';
import { occurrenceBlock } from './caldav-occurrence-edit.js';
import { expandedMs, sameOccurrence } from './caldav-occurrence-key.js';
import type { OccurrenceKey } from './caldav-occurrence-key.js';
import { notAnOccurrence, occurrenceSeriesRefusal, requireOccurrenceText, resolveOccurrence, unusableExpansion } from './caldav-occurrence-resolve.js';
import type { ProvenOccurrence } from './caldav-occurrence-resolve.js';
import { assessOccurrenceSeries } from './caldav-occurrence-series.js';
import { blockStart, expandedOccurrenceKey, expandedStart, isStartIn, leftoversIn, OCCURRENCE_TWICE, occurrenceMapKey, occurrenceWindow, occurrenceWindows, onSeriesClock, recordAsHeld, withClockNames } from './caldav-series-clock.js';
import type { ClockReading, ExpandedSeries, HeldRecord, RecordBeside, ShownOccurrences } from './caldav-series-clock.js';
import { isInReach, searchReachMs, seriesExtent } from './caldav-series-end.js';
import { clockOf, hiddenOccurrences, hiddenReason } from './caldav-series-hidden.js';
import { isDayStoredAsClock, unreadableSide } from './caldav-series-length.js';
import { endsAsStored, isWithin } from './caldav-series-listing.js';
import { isSameRecord } from './caldav-urls.js';
import { CALENDAR_MAX_OCCURRENCES_PER_SERIES, EARLIEST_REPRESENTABLE_INSTANT, LATEST_REPRESENTABLE_INSTANT, shiftIsoMs } from './caldav-window.js';
import type { OccurrenceAction } from './caldav-write-scope.js';
import { echoCallerText, InvalidInputError } from './coerce.js';
import { calendarObjectTitle, extractVEventBlocks, hasRecurrenceId, isRecurringSeriesResource } from './ical-components.js';
import { unfoldedICalLines } from './ical-content-lines.js';
import { DAY_MS } from './ical-dates.js';
import { hasICalProperty, mapICalProperties, removeAllICalProperties } from './ical-properties.js';

export type ExpandClient = Pick<CalendarClientMembers, 'datesReading' | 'expandAround' | 'expandWindows' | 'readRecord' | 'expandSeries'>;

/**
 * Find `occurrence` in the series and prove it against the server's own expansion, never by
 * expanding the rule here (see `deleteCalendarEvent`). Finding the occurrence at the instant this
 * server works out is itself the evidence that both read the series' zone alike.
 */
export async function proveOccurrence(
  caldav: ExpandClient, client: DAVClient, match: CalendarObjectMatch, occurrence: unknown, action: OccurrenceAction, eventId: string, configuredZone: string, givesEnd = false,
): Promise<ProvenOccurrence> {
  const data = match.object.data ?? '';
  const title = calendarObjectTitle(data, eventId);
  if (!isRecurringSeriesResource(data)) {
    throw new InvalidInputError(
      `occurrence was passed, but "${echoCallerText(title)}" is not a repeating event, so it has no occurrences to read. Call again without occurrence.`,
    );
  }
  const assessed = assessOccurrenceSeries(await caldav.datesReading(client, match.calendar.url, data));
  if ('reason' in assessed) throw occurrenceSeriesRefusal(action, title, assessed.reason);
  const { series } = assessed;
  const named = requireOccurrenceText(occurrence, action);
  const resolved = resolveOccurrence(named, series, title, configuredZone, action);
  const { target } = resolved;

  const blocks = extractVEventBlocks(data);
  // `series.overrides` holds one key per edited block, in record order.
  const editedBlocks = blocks.flatMap((block, at) => (hasRecurrenceId(block) ? [at] : []))
    .filter((_, i) => sameOccurrence(series.overrides[i], target));
  if (editedBlocks.length > 1) throw occurrenceSeriesRefusal(action, title, 'it stores more than one edited copy of that occurrence');
  const editedAt = editedBlocks[0];
  let currentStart: OccurrenceKey | undefined = target;
  if (editedAt === undefined) {
    if (series.exclusions.some(excluded => sameOccurrence(excluded, target))) {
      if (action !== 'delete') throw notAnOccurrence(action, title, named);
      throw new InvalidInputError(
        `occurrence "${echoCallerText(named)}" of "${echoCallerText(title)}" is already deleted: the series excludes it. Nothing was deleted. Check the series with list_calendar_events.`,
      );
    }
  } else {
    currentStart = blockStart(blocks[editedAt], true);
    if (currentStart === undefined) throw occurrenceSeriesRefusal(action, title, 'that occurrence has been edited, and its own start cannot be read');
  }

  const around = await caldav.expandAround(client, match, [target, currentStart], series.start, configuredZone, recordAsHeld(match), action === 'delete' ? occurrenceMapKey(target) : undefined);
  if ('unusable' in around) throw unusableExpansion(action, title, named, around.unusable);
  const expandedBlock = around.shown.get(occurrenceMapKey(target));
  // The series' own block for it shows that it is there, and a read gives it as stored.
  const isShownByOwn = action === 'read' && series.frame === 'floating' && around.leftovers.has(occurrenceMapKey(target));
  if (expandedBlock === undefined && !isShownByOwn) {
    const hidden = hiddenReason(blocks, editedAt, resolved, configuredZone);
    if (hidden !== undefined) throw occurrenceSeriesRefusal(action, title, hidden);
    if (editedAt !== undefined) throw occurrenceSeriesRefusal(action, title, 'that occurrence has been edited, and the calendar server does not list it');
    throw notAnOccurrence(action, title, named);
  }
  const master = blocks.find(b => !hasRecurrenceId(b))!;
  // A delete makes no block, nor does a cut, so an end that cannot be read does not stop either.
  const block = editedAt !== undefined ? blocks[editedAt] : ['delete', 'update-from', 'delete-from'].includes(action) ? master
    : occurrenceBlock(givesEnd && unreadableSide(master) ? removeAllICalProperties(master, 'DTEND') : master, resolved, expandedBlock!, configuredZone);
  return { named, resolved, series, editedAt, master, block, currentStart, ...around };
}

/**
 * The server's expansion of one series around each of `keys`, by `occurrenceMapKey`. An entry
 * that does not name its occurrence is taken for the one at its start only at `seriesStart`,
 * the one place the server leaves the name off: elsewhere it could be one moved there. What the
 * server leaves out at a shared start is added from `record`, the series as it is stored.
 */
export async function expandAround(
  caldav: ExpandClient, client: DAVClient, match: CalendarObjectMatch, keys: OccurrenceKey[], seriesStart: OccurrenceKey, configuredZone: string,
  record = recordAsHeld(match), target?: string,
): Promise<ShownOccurrences | { unusable: string }> {
  return caldav.expandWindows(client, match, occurrenceWindows(keys), seriesStart, configuredZone, { record }, target);
}

/**
 * `expandAround` for a new start, and what starts at its clock (`display`) read as UTC, where the server puts a
 * floating start: with the configured zone at UTC+14 the window around the new start ends there.
 */
export async function expandAtNewStart(
  caldav: ExpandClient, client: DAVClient, match: CalendarObjectMatch, newStart: OccurrenceKey, display: string, seriesStart: OccurrenceKey, configuredZone: string,
): Promise<ShownOccurrences & { atClock: Map<string, string> } | { unusable: string }> {
  const around = await caldav.expandAround(client, match, [newStart], seriesStart, configuredZone);
  const start = `${clockOf(display)}Z`;
  if ('unusable' in around) return around;
  if (isStartIn(Date.parse(start), occurrenceWindow(newStart))) return { ...around, atClock: new Map() };
  const past = await caldav.expandWindows(client, match, [{ start, end: shiftIsoMs(start, 1000) }], seriesStart, configuredZone, { record: recordAsHeld(match) });
  return 'unusable' in past ? past : { ...around, atClock: past.shown };
}

/**
 * `expandWindows` after a write, by the record the server now holds where the answer depends on
 * it; `record` is then the one read. `written` is what was sent, undefined where some occurrence
 * can be hidden and so only the record shows it.
 */
export async function expandAfter(
  caldav: ExpandClient, client: DAVClient, match: CalendarObjectMatch, windows: Array<{ start: string; end: string }>, seriesStart: OccurrenceKey, configuredZone: string, written: string | undefined, target?: string,
): Promise<{ shown: Map<string, string>; record: string } | { unusable: string }> {
  const reread = async (what: string): Promise<HeldRecord> => {
    const held = (await caldav.readRecord(client, match)).held?.data;
    return typeof held === 'string' ? { record: held } : { unusable: `the read that would show ${what} did not return the event` };
  };
  const of: HeldRecord = written === undefined ? await reread('every occurrence at a shared start') : { record: written };
  if ('unusable' in of) return of;
  return caldav.expandWindows(client, match, windows, seriesStart, configuredZone, { ...of, ...(written === undefined ? {} : { reread }) }, target);
}

/**
 * `expandAround` for windows already worked out. Two occurrences of one name make the answer
 * unusable, or, for a delete, which passes its `target`, only where they have that name: any
 * other two are both kept, the second under a key of its own. The series' own block in place of an
 * edited occurrence (`leftoversIn`) is left out, so it proves nothing of that one, which `leftovers` names.
 */
export async function expandWindows(
  caldav: ExpandClient, client: DAVClient, match: CalendarObjectMatch, windows: Array<{ start: string; end: string }>, seriesStart: OccurrenceKey, configuredZone: string, { record, reread }: RecordBeside, target?: string,
): Promise<ShownOccurrences & { record: string } | { unusable: string }> {
  const shown = new Map<string, string>();
  const leftovers = new Map<string, boolean>();
  let held: HeldRecord = { record };
  let read = onSeriesClock(record, configuredZone);
  let mayReread = reread;
  // A write that was not stored leaves the record there was before it.
  const either = [read, onSeriesClock(recordAsHeld(match), configuredZone)];
  const daysAsClocks = new Set(extractVEventBlocks(match.object.data ?? '').filter(isDayStoredAsClock).map((block) => {
    const key = expandedOccurrenceKey(block);
    return key && occurrenceMapKey(key);
  }));
  // The expansion writes a clock with no zone as that clock in UTC (measured), which reads as a time.
  const withItsClock = (key: string, given: string) => {
    const asStored = daysAsClocks.has(key) ? mapICalProperties(given, 'DTSTART', line => line.replace(/Z$/, '')) : given;
    return isDayStoredAsClock(asStored) ? asStored : given;
  };
  for (const window of windows) {
    const expanded = await caldav.expandSeries(client, match.calendar, match.object.url, window);
    if ('unusable' in expanded) return expanded;
    if ('absent' in expanded) continue;
    const answered = new Set<string>();
    const dependsOn = (of: ClockReading) => {
      const answer = withClockNames(expanded.blocks, of.names);
      return answer.some((block, at) => block !== expanded.blocks[at]) || leftoversIn(answer, of, window).length > 0;
    };
    if (mayReread && either.some(dependsOn)) {
      held = await mayReread('which occurrences have been edited');
      if ('unusable' in held) return held;
      read = onSeriesClock(held.record, configuredZone);
      mayReread = undefined;
    }
    const answer = withClockNames(expanded.blocks, read.names);
    const leftBeside = new Set(leftoversIn(answer, read, window).map(({ at }) => at));
    for (const [at, given] of answer.entries()) {
      const occurrence = expandedOccurrenceKey(given)!;
      if (!hasRecurrenceId(given) && !sameOccurrence(occurrence, seriesStart)) {
        return { unusable: 'the answer does not say which occurrence one of its entries is' };
      }
      const name = occurrenceMapKey(occurrence);
      if (leftBeside.has(at)) {
        leftovers.set(name, false);
        continue;
      }
      const block = withItsClock(name, given);
      let key = name;
      while (target !== undefined && name !== target && answered.has(key)) key += '+';
      // One long enough to reach two windows is in both answers, the same in each.
      if (answered.has(key) || (shown.has(key) && shown.get(key) !== block)) {
        return { unusable: OCCURRENCE_TWICE };
      }
      answered.add(key);
      shown.set(key, block);
    }
  }
  for (const name of leftovers.keys()) leftovers.set(name, shown.has(name));
  const isUnsure = either.some(of => [...shown.values()].some(endsAsStored(of.data, configuredZone).isUnsure));
  if (mayReread && isUnsure) {
    held = await mayReread('the end as it is stored');
    if ('unusable' in held) return held;
    read = onSeriesClock(held.record, configuredZone);
  }
  const { withItsEnd } = endsAsStored(read.data, configuredZone);
  for (const [key, block] of shown) shown.set(key, withItsEnd(block));
  for (const hidden of hiddenOccurrences(read.data, configuredZone)) {
    if (!shown.has(hidden.key) && windows.some(window => isWithin(hidden, window))) shown.set(hidden.key, withItsClock(hidden.key, hidden.block));
  }
  return { shown, leftovers, ...held };
}

/**
 * The resource's own response to an expand query over `timeRange`. A calendar-query answers only
 * the resources with an instance in the window (RFC 4791 section 7.8), so `absent` is what an
 * empty window looks like, but also what a server answering under another address looks like;
 * the caller skips the window either way. Fastmail also answers an empty window with the resource and
 * calendar data holding no event, so that is `absent` too. `unusable` says why the response
 * cannot be read. In `blocks`, every block names an occurrence `readOccurrenceKey` can place.
 */
export async function expandSeries(
  client: DAVClient, calendar: DAVCalendar, url: string, timeRange: { start: string; end: string },
): Promise<ExpandedSeries> {
  const objects = await davCall(() => readCalendarObjects(client, calendar, { timeRange, expand: true }));
  const own = objects.find(o => isSameRecord(url, o.url, calendar.url));
  if (!own) return { absent: true };
  // tsdav gives text only for calendar-data that holds some; a missing, empty or failed
  // property arrives as no data or an object, and never shows the window empty.
  const blocks = typeof own.data === 'string' ? extractVEventBlocks(own.data) : [];
  if (blocks.length === 0) {
    // Any trace of a VEVENT, even one this server cannot read whole, may be the target.
    const noEvent = typeof own.data === 'string' && !unfoldedICalLines(own.data).some(line => /VEVENT/i.test(line));
    return noEvent ? { absent: true } : { unusable: 'the answer holds the series without any event data' };
  }
  if (blocks.length > CALENDAR_MAX_OCCURRENCES_PER_SERIES) {
    return {
      unusable: `it expanded to ${blocks.length} occurrences, more than the ${CALENDAR_MAX_OCCURRENCES_PER_SERIES} this server will read for one series`,
    };
  }
  if (blocks.some(b => hasICalProperty(b, 'RRULE'))) return { unusable: 'the calendar server did not expand the series' };
  // A block this server cannot place could be the target, or the first instance, under a
  // spelling it does not read, so it voids both the existence proof and the proof of absence.
  if (blocks.some(block => expandedOccurrenceKey(block) === undefined)) {
    return { unusable: 'the answer holds an occurrence whose date cannot be read' };
  }
  return { blocks };
}

/**
 * The reading a delete of one occurrence is judged against: the occurrences around it and around
 * the nearest other one, with the windows read. Looks outwards in steps, so that a dense series
 * is never expanded whole, to `searchReachMs` on either side, and refuses where none is found.
 */
export async function findAnotherOccurrence(
  caldav: ExpandClient, client: DAVClient, match: CalendarObjectMatch, { resolved, series, currentStart, shown, master, named }: ProvenOccurrence, title: string, configuredZone: string,
): Promise<{ shown: Map<string, string>; windows: Array<{ start: string; end: string }> }> {
  const targetKey = occurrenceMapKey(resolved.target);
  const around = [resolved.target, currentStart];
  if ([...shown.keys()].some(key => key !== targetKey)) return { shown, windows: occurrenceWindows(around) };

  const record = recordAsHeld(match);
  const at = expandedMs(resolved.target);
  const startOf = (block: string) => expandedStart(block, true);
  const { from, to } = seriesExtent(extractVEventBlocks(match.object.data!), configuredZone);
  const reach = searchReachMs(master);
  const [earliest, latest] = [EARLIEST_REPRESENTABLE_INSTANT, LATEST_REPRESENTABLE_INSTANT].map(iso => Date.parse(iso));
  const inRange = (ms: number) => Math.min(Math.max(ms, earliest), latest);
  let isWhole = false;
  for (const width of [...[9, 70, 800].map(days => days * DAY_MS).filter(ms => ms < reach), reach]) {
    const [first, last] = [Math.max(from ?? -Infinity, at - width), Math.min(to ?? Infinity, at + width)].map(inRange);
    const [window] = occurrenceWindows([{ kind: 'instant', ms: first }]);
    window.end = occurrenceWindow({ kind: 'instant', ms: last }).end;
    const found = await caldav.expandWindows(client, match, [window], series.start, configuredZone, { record }, targetKey);
    if ('unusable' in found) throw unusableExpansion('delete', title, named, found.unusable);
    const others = [...found.shown].flatMap(([key, block]) => { const start = key === targetKey ? undefined : startOf(block); return start && isInReach(expandedMs(start), at, reach) ? [start] : []; })
      .sort((a, b) => Math.abs(expandedMs(a) - at) - Math.abs(expandedMs(b) - at));
    if (others.length > 0) {
      const windows = occurrenceWindows([...around, others[0]]);
      const all = await caldav.expandWindows(client, match, windows, series.start, configuredZone, { record }, targetKey);
      if ('unusable' in all) throw unusableExpansion('delete', title, named, all.unusable);
      return { shown: all.shown, windows };
    }
    isWhole = from !== undefined && to !== undefined && at - width <= from && at + width >= to;
    if (isWhole) break;
  }
  const text = `occurrence "${echoCallerText(named)}"`;
  if (isWhole) {
    throw new InvalidInputError(
      `${text} is the only occurrence left of "${echoCallerText(title)}", and this server does not leave a series empty. Nothing was deleted. To delete the whole series, pass series: true in place of occurrence.`,
    );
  }
  const dayOf = (ms: number) => new Date(inRange(ms)).toISOString().slice(0, 10);
  const where = from !== undefined && at - reach <= from ? `before ${dayOf(at + reach)}` : `from ${dayOf(at - reach)} to ${dayOf(at + reach)}`;
  throw new InvalidInputError(
    `${text} of "${echoCallerText(title)}" cannot be deleted by itself here: no other occurrence was found ${where}, where this server stops looking, `
    + 'so the series could be left empty. Nothing was deleted. To delete the whole series, pass series: true in place of occurrence.',
  );
}
