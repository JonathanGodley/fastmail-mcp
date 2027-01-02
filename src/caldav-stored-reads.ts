import type { DAVCalendar, DAVCalendarObject, DAVClient, DAVResponse } from 'tsdav';
import { describeDateProperty } from './caldav-date-frames.js';
import type { DatePropertyFrame } from './caldav-date-frames.js';
import { calendarLabel, checkedReadFetch, davCall, readCalendarObjects } from './caldav-dav-answers.js';
import type { CalendarQueryFilters } from './caldav-dav-answers.js';
import { readsAsRecurringSeries } from './caldav-event-parse.js';
import { isStartIn, leftoversIn, onSeriesClock, withClockNames } from './caldav-series-clock.js';
import type { ClockReading, Leftover } from './caldav-series-clock.js';
import { hiddenOccurrences } from './caldav-series-hidden.js';
import { isDayStoredAsClock, startsOnADate, withItsDates } from './caldav-series-length.js';
import type { ParsedCalendarEvent } from './caldav-types.js';
import { isAnswerFor, resolveResponseHref, toRequestHref, writtenAddress } from './caldav-urls.js';
import { isUsableTimezone, normalizeZoneForComparison, zoneNamesEqual } from './caldav-zones.js';
import { echoCallerText, resolveCalendarInstantMs } from './coerce.js';
import { extractVEventBlocks, hasRecurrenceId, walkICalComponents } from './ical-components.js';
import { formatICalDate } from './ical-dates.js';
import { parseICalDuration } from './ical-duration.js';
import { findValueBoundary } from './ical-line.js';
import { parseAllICalProperties, parseICalValue } from './ical-properties.js';

export interface AskedRead {
  objects: DAVCalendarObject[];
  wasAsked: (obj: DAVCalendarObject) => boolean;
}

/**
 * `readCalendarObjects`, with whether each object is one asked for. `objectUrls` are what a caller
 * passed, which the server may spell another way. A query asks for the addresses its own answer
 * named, which the library then reads; those are the server's, so they match only as written (see
 * `writtenAddress`). They are unknown only for a stubbed client that never calls the fetch, and then
 * every object passes.
 */
export async function readAskedObjects(
  client: DAVClient, calendar: DAVCalendar, options: { objectUrls: string[] } | { filters: CalendarQueryFilters },
): Promise<AskedRead> {
  if ('objectUrls' in options) {
    const objects = await readCalendarObjects(client, calendar, options);
    return { objects, wasAsked: ({ url }) => options.objectUrls.some(passed => isAnswerFor(passed, url)) };
  }
  let named: Set<string> | undefined;
  const objects = await readCalendarObjects(client, calendar, options, (entries) => {
    // The first answer is the query's.
    named ??= new Set(entries.map(({ href }) => writtenAddress(resolveResponseHref(href ?? '', calendar.url))));
  });
  return { objects, wasAsked: ({ url }) => named?.has(writtenAddress(url)) ?? true };
}

/** One resource the listing re-reads: the href to ASK about, and its expanded blocks and rows. */
export interface StoredReadEntry {
  requestHref: string;
  blocks: string[];
  rows: ParsedCalendarEvent[];
  object: DAVCalendarObject;
}

/**
 * Read the STORED record of every resource a listing has to ask about (#155, #257), one request
 * per calendar, before the window filter. The expansion strips what only the stored record still
 * says: a series' first instance with no sibling in the window is indistinguishable from a
 * one-off (see `parseCalendarObjects`), and every value comes back as a `Z` instant with its
 * TZID or floating marker gone (`applyStoredRecord`). One occurrence at a start two share is not
 * in it at all (`hiddenOccurrences`).
 *
 * AN INCOMPLETE ANSWER FAILS THE WHOLE LISTING: an absent `isRecurring` claims the event does
 * not repeat, and a time with no frame is shown on the wrong clock. See docs/conventions.md.
 */
export async function readStoredRecords(
  client: DAVClient,
  calendar: DAVCalendar,
  entries: Map<string, Pick<StoredReadEntry, 'requestHref'>>,
): Promise<Map<string, string>> {
  const stored = new Map<string, string>();
  if (entries.size === 0) return stored;

  const responses = await davCall(() => client.calendarMultiGet({
    url: calendar.url,
    props: { 'd:getetag': {}, 'c:calendar-data': {} },
    objectUrls: [...entries.values()].map(entry => entry.requestHref),
    depth: '1',
    fetch: checkedReadFetch(client, calendar),
  }));

  for (const res of responses) {
    const href = res.href;
    if (!href) continue;
    const url = resolveResponseHref(href, calendar.url);
    if (!entries.has(url) || stored.has(url)) continue;
    const ical = readCalendarData(res);
    if (ical === undefined) continue;
    // No readable VEVENT (an empty payload or VCALENDAR) has not answered: `readsAsRecurringSeries`
    // would return false, a positive "does not repeat".
    if (extractVEventBlocks(ical).length === 0) continue;
    stored.set(url, ical);
  }

  if (stored.size < entries.size) {
    // The label is server-authored, not caller-authored, and still goes through the echo.
    throw new Error(
      `Calendar "${echoCallerText(calendarLabel(calendar))}": the follow-up read of the stored events, ` +
      `which settles whether an event repeats and what zone its times are in, did not answer for ` +
      `${entries.size - stored.size} of the ${entries.size} resources it asked about, so this listing ` +
      'cannot say which of its rows repeat or which clock their times are on. It fails rather than ' +
      'report those rows on no evidence. Retry the call; a failure that persists is the calendar ' +
      'server not answering a multiget it accepted.',
    );
  }
  return stored;
}

/**
 * `leftoversIn`, as a listing takes them: `all` as they are, and `dropped` by place, but for one whose
 * date would have no row without it. An occurrence has its row where its edited block is in the answer
 * too, or `hiddenOccurrences` gives it, and needs none where each edited copy starts outside `range`,
 * which the server was asked for.
 */
function sortedLeftovers(blocks: string[], record: ClockReading, configuredZone: string, range: { start: string; end: string }): { dropped: Set<number>; all: Set<string> } {
  const leftovers = leftoversIn(blocks, record, range);
  const hidden = new Set(leftovers.length === 0 ? [] : hiddenOccurrences(record.data, configuredZone).map(({ key }) => key));
  const isKept = ({ isBesideEdited, name, starts }: Leftover) => !isBesideEdited && !hidden.has(name) && starts.some(start => Number.isNaN(start) || isStartIn(start, range));
  return {
    dropped: new Set(leftovers.filter(of => !isKept(of)).map(({ at }) => at)),
    all: new Set(leftovers.map(({ at }) => blocks[at])),
  };
}

/** In place, since the listing holds these rows already. Returns every leftover, those dropped too. */
export function dropLeftovers({ blocks, rows }: Pick<StoredReadEntry, 'blocks' | 'rows'>, record: ClockReading, configuredZone: string, range: { start: string; end: string }): Set<string> {
  const { dropped, all } = sortedLeftovers(blocks, record, configuredZone, range);
  for (const at of [...dropped].reverse()) {
    blocks.splice(at, 1);
    rows.splice(at, 1);
  }
  return all;
}

/** The blocks `dropLeftovers` would keep; all of them where the stored record cannot be read. */
export async function withoutLeftovers(client: DAVClient, calendar: DAVCalendar, object: DAVCalendarObject, blocks: string[], configuredZone: string, range: { start: string; end: string }): Promise<string[]> {
  if (!object.url) return blocks;
  const url = resolveResponseHref(object.url, calendar.url);
  const asked = new Map([[url, { requestHref: toRequestHref(object.url, calendar.url) }]]);
  const record = (await readStoredRecords(client, calendar, asked).catch(() => undefined))?.get(url);
  if (record === undefined) return blocks;
  const read = onSeriesClock(record, configuredZone);
  const { dropped } = sortedLeftovers(withClockNames(blocks, read.names), read, configuredZone, range);
  return blocks.filter((_, at) => !dropped.has(at));
}

/**
 * Label a resource's listing rows from its stored record: `isRecurring` (#155),
 * `malformedStructure` judged on the stored record (#237), and, for an expanded read, each
 * row's stored frame (#257).
 *
 * The frame comes from the stored block an expanded block was made from: the override whose
 * RECURRENCE-ID names the same occurrence, else the RDATE value that produced it, else the
 * master. Cyrus's expansion (`expand_cb`, imap/http_caldav.c) converts every value to UTC and
 * strips TZID; a floating value is relabelled as UTC without being shifted, so its `Z` value's
 * clock IS the floating clock (measured: scripts/probes/calendar-window-frames.probe.mjs). The
 * expanded end is on the start's frame (`get_mydtend`, imap/ical_support.c), except where the
 * stored DTEND names its own zone beside a start that is not floating. One of `leftovers` is made
 * from the master, though an override has its name.
 */
export function applyStoredRecord(entry: Pick<StoredReadEntry, 'blocks' | 'rows'>, ical: string, expanded: boolean, configuredZone: string, leftovers?: Set<string>): void {
  if (readsAsRecurringSeries(ical)) for (const row of entry.rows) row.isRecurring = true;
  if (!walkICalComponents(ical)) for (const row of entry.rows) row.malformedStructure = true;
  // `parseVEventBlocks` makes one row per expanded block, in order.
  if (!expanded || entry.rows.length !== entry.blocks.length) return;
  const storedBlocks = extractVEventBlocks(ical);
  const master = storedBlocks.find(b => !hasRecurrenceId(b));
  // Read once, not once a row: a record can hold thousands of edited occurrences.
  const overrides = new Map<string, string>();
  for (const block of storedBlocks) {
    const line = parseAllICalProperties(block, 'RECURRENCE-ID')[0];
    const key = line === undefined ? undefined : occurrenceKey(describeDateProperty(line));
    if (key !== undefined && !overrides.has(key)) overrides.set(key, block);
  }
  const stored = { master, overrides, rdates: master === undefined ? new Map<string, DatePropertyFrame>() : rdateFrames(master) };
  entry.rows.forEach((row, i) => applyStoredFrame(row, entry.blocks[i], leftovers?.has(entry.blocks[i]) ? { ...stored, overrides: new Map() } : stored, configuredZone));
}

const UTC_EVENT_VALUE = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}Z$/;

/** The first DTSTART/DTEND line of a block, classified; undefined when it has none. */
function storedFrame(block: string, key: 'DTSTART' | 'DTEND'): DatePropertyFrame | undefined {
  const line = parseAllICalProperties(block, key)[0];
  return line === undefined ? undefined : describeDateProperty(line);
}

/**
 * A key on which an expanded RECURRENCE-ID and a stored one, or an RDATE value, name the same
 * occurrence: the instant, or the date for an all-day one. A floating value is keyed on its
 * clock read as UTC, the relabelling the expansion applies. Undefined for a value in a zone
 * ICU cannot resolve, which matches nothing.
 */
function occurrenceKey(frame: DatePropertyFrame): string | undefined {
  const iso = formatICalDate(frame.value);
  if (!iso) return undefined;
  if (frame.frame === 'date') return `date:${iso}`;
  let ms: number;
  if (frame.frame === 'zoned') {
    const zone = normalizeZoneForComparison(frame.tzid!);
    if (!isUsableTimezone(zone)) return undefined;
    ms = resolveCalendarInstantMs(iso, zone);
  } else {
    ms = Date.parse(frame.frame === 'floating' ? `${iso}Z` : iso);
  }
  return Number.isNaN(ms) ? undefined : `ms:${ms}`;
}

/** The frame each RDATE value of a master is written in, by occurrence key. */
function rdateFrames(master: string): Map<string, DatePropertyFrame> {
  const frames = new Map<string, DatePropertyFrame>();
  // Each line is already unfolded.
  for (const line of parseAllICalProperties(master, 'RDATE')) {
    const boundary = findValueBoundary(line);
    if (boundary === -1) continue;
    const params = line.slice(0, boundary);
    for (const value of line.slice(boundary + 1).split(',')) {
      // A PERIOD's occurrence starts at its first half.
      const frame = describeDateProperty(`${params}:${value.split('/')[0].trim()}`);
      const key = occurrenceKey(frame);
      if (key !== undefined && !frames.has(key)) frames.set(key, frame);
    }
  }
  return frames;
}

function applyStoredFrame(
  row: ParsedCalendarEvent, expandedBlock: string,
  { master, overrides, rdates }: { master?: string; overrides: Map<string, string>; rdates: Map<string, DatePropertyFrame> }, configuredZone: string,
): void {
  const ridLine = parseAllICalProperties(expandedBlock, 'RECURRENCE-ID')[0];
  const ridKey = ridLine === undefined ? undefined : occurrenceKey(describeDateProperty(ridLine));
  let start: DatePropertyFrame | undefined;
  let end: DatePropertyFrame | undefined;
  // What the occurrence's RECURRENCE-ID is written in: the stored override's own, else the
  // value that produced the occurrence.
  let ridFrame: DatePropertyFrame | undefined;
  const override = ridKey === undefined ? undefined : overrides.get(ridKey);
  if (override) {
    start = storedFrame(override, 'DTSTART');
    end = storedFrame(override, 'DTEND');
    ridFrame = describeDateProperty(parseAllICalProperties(override, 'RECURRENCE-ID')[0]);
  } else if (master) {
    const rdate = ridKey === undefined ? undefined : rdates.get(ridKey);
    if (rdate) {
      start = rdate;
    } else {
      start = storedFrame(master, 'DTSTART');
      end = storedFrame(master, 'DTEND');
    }
    ridFrame = start;
  }
  if (ridFrame?.frame === 'floating' && row.recurrenceId !== undefined && UTC_EVENT_VALUE.test(row.recurrenceId)) {
    row.recurrenceId = row.recurrenceId.slice(0, -1);
    row.recurrenceIdZone = null;
  }

  if (override && isDayStoredAsClock(override) && (!master || startsOnADate(master))) {
    const dated = withItsDates(override);
    row.start = formatICalDate(parseICalValue(dated, 'DTSTART'));
    row.end = parseICalDuration(parseICalValue(dated, 'DURATION')!, row.start!);
    return;
  }

  // A block whose start is not a `Z` value carries its own frame, and an all-day one has none.
  if (!start || !row.start || !UTC_EVENT_VALUE.test(row.start)) return;

  if (start.frame === 'floating') {
    row.start = row.start.slice(0, -1);
    row.timeZone = null;
    if (!row.end || !UTC_EVENT_VALUE.test(row.end)) return;
    // The expansion keeps an override's UTC or zoned DTEND as a true instant; a master's end is
    // derived from its relabelled start.
    if (override && end?.frame === 'utc') return;
    if (override && end?.frame === 'zoned' && isUsableTimezone(normalizeZoneForComparison(end.tzid!))) {
      row.endTimeZone = end.tzid!.trim();
      row.endOnZone = true;
    } else {
      row.end = row.end.slice(0, -1);
    }
    return;
  }
  if (start.frame === 'zoned' && !zoneNamesEqual(start.tzid!, configuredZone)) {
    row.timeZone = start.tzid!.trim();
    row.startOnZone = true;
  }
  if (!row.end || !UTC_EVENT_VALUE.test(row.end)) return;
  const startZone = start.frame === 'zoned' ? start.tzid! : configuredZone;
  if (end?.frame === 'zoned' && !zoneNamesEqual(end.tzid!, startZone)) {
    row.endTimeZone = end.tzid!.trim();
  }
  if (row.timeZone !== undefined || row.endTimeZone !== undefined) row.endOnZone = true;
}

/** The iCalendar payload of a `calendar-data` prop, which tsdav hands back CDATA-wrapped or bare. */
function readCalendarData(res: DAVResponse): string | undefined {
  const data = (res.props as { calendarData?: unknown } | undefined)?.calendarData;
  if (typeof data === 'string') return data;
  const cdata = (data as { _cdata?: unknown } | undefined)?._cdata;
  return typeof cdata === 'string' ? cdata : undefined;
}
