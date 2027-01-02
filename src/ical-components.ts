import { parseICalDateAsUTC } from './caldav-window.js';
import { componentMarker, icalContentLines, markerLine, refuseFoldedComponentMarkers, unfoldedICalLines } from './ical-content-lines.js';
import { formatICalDate } from './ical-dates.js';
import { detectLineEnding, firstVEventBounds, hasICalProperty, parseICalValue, propertiesNamed } from './ical-properties.js';
import { unescapeICalText } from './ical-text.js';

/**
 * Every VEVENT's BEGIN and END line indices in physical `lines`: a block opens at a BEGIN:VEVENT
 * and closes at the next END:VEVENT, whatever lies between (`walkICalComponents` refuses the
 * layouts where that misreads).
 */
function veventSpans(lines: string[]): Array<{ start: number; end: number }> {
  const spans: Array<{ start: number; end: number }> = [];
  let openIdx = -1;
  for (let i = 0; i < lines.length; i++) {
    const marker = componentMarker(lines[i]);
    if (marker?.name !== 'VEVENT') continue;
    if (marker.begin) {
      if (openIdx === -1) openIdx = i;
    } else if (openIdx !== -1) {
      spans.push({ start: openIdx, end: i });
      openIdx = -1;
    }
  }
  return spans;
}

/** Every VEVENT block in a payload, as verbatim substrings of it. */
export function extractVEventBlocks(data: string): string[] {
  const lines = icalContentLines(data);
  return veventSpans(lines.map(l => l.text)).map(s => data.slice(lines[s.start].start, lines[s.end].end));
}

export function extractVEvent(data: string): string | null {
  return extractVEventBlocks(data)[0] ?? null;
}

/**
 * Whether a STORED calendar resource holds a repeating series; what update, delete and respond
 * refuse on where the call names no part of it.
 * Read off the resource, never a listing row, whose RRULE expansion has stripped.
 *
 * Fails CLOSED, since it fronts an irreversible write. Any of four markers is enough: an
 * RRULE; an RDATE (RFC 5545 §3.8.5.2, a series with no rule at all, #162); more than one
 * VEVENT block (one resource is one UID, so a second block is an override); or any
 * RECURRENCE-ID (a series whose master was removed). The last two are what the read path's
 * `blockCountProvesSeries` counts, so the two halves agree on what a series is.
 *
 * The scan is VEVENT-WIDE, not position-aware, so a marker inside a VALARM counts. The reads
 * are position-aware (`ICalProperty.own`) and ignore it, so such an event reads as one-off
 * while update/delete/respond refuse it as repeating. The split is deliberate: the payload is
 * malformed, and refusing an irreversible write is the fail-closed direction. For the same
 * reason a marker hidden behind a fold throws: the block count cannot see the VEVENT it opens.
 */
export function isRecurringSeriesResource(icalData: string | null | undefined): boolean {
  if (!icalData) return false;
  refuseFoldedComponentMarkers(icalData.split(/\r?\n/));
  const blocks = extractVEventBlocks(icalData);
  if (blocks.length === 0) return false;
  if (blocks.length > 1) return true;
  return blocks.some((block) =>
    hasICalProperty(block, 'RRULE') || hasICalProperty(block, 'RDATE') || hasRecurrenceId(block));
}

/**
 * The event's SUMMARY for an error message, unescaped, falling back to the caller's id. Read off
 * the MASTER block so an override's re-titled occurrence cannot rename the series.
 */
export function calendarObjectTitle(icalData: string | null | undefined, eventId: string): string {
  const blocks = extractVEventBlocks(icalData || '');
  // The master is the block with no RECURRENCE-ID; RFC 5545 does not fix component order, and
  // an all-overrides resource has no master at all, so fall through to the first block.
  const vevent = blocks.find((b) => !hasICalProperty(b, 'RECURRENCE-ID')) ?? blocks[0];
  const summary = vevent ? parseICalValue(vevent, 'SUMMARY') : undefined;
  return summary ? unescapeICalText(summary) : eventId;
}

/**
 * Walk a resource's logical lines with the stack of open components, calling `onProperty` for
 * each property line. Returns false when the component markers do not nest, or a VEVENT opens
 * anywhere but directly inside the VCALENDAR: the layouts that hide lines from
 * `extractVEventBlocks`, which closes a block at the first END:VEVENT (#146, #237). Also when a
 * BEGIN or END line carries parameters: this server reads it as a property, and a parser that
 * reads it as a marker would see another structure. And when a marker's component name is empty
 * or not letters, digits and hyphens.
 */
export function walkICalComponents(icalData: string, onProperty: (line: string, stack: string[]) => void = () => {}): boolean {
  const stack: string[] = [];
  for (const line of unfoldedICalLines(icalData)) {
    if (/^(BEGIN|END);/.test(markerLine(line) ?? '')) return false;
    const marker = componentMarker(line);
    if (marker && !/^[A-Za-z0-9-]+$/.test(marker.name)) return false;
    if (marker?.begin) {
      if (marker.name === 'VEVENT' && (stack.length !== 1 || stack[0] !== 'VCALENDAR')) return false;
      stack.push(marker.name);
    } else if (marker) {
      if (stack.pop() !== marker.name) return false;
    } else {
      onProperty(line, stack);
    }
  }
  return stack.length === 0;
}

/** `data` with each VEVENT block replaced by what `edit` returns for it; every byte outside them is kept. */
export function editVEvents(data: string, edit: (block: string, index: number) => string): string {
  const lines = icalContentLines(data);
  let out = '';
  let at = 0;
  veventSpans(lines.map(l => l.text)).forEach((span, index) => {
    const start = lines[span.start].start;
    const end = lines[span.end].end;
    out += data.slice(at, start) + edit(data.slice(start, end), index);
    at = end;
  });
  return out + data.slice(at);
}

export function withoutVEvents(icalData: string, drop: (block: string) => boolean): string {
  const lines = icalData.split(/\r?\n/);
  for (const { start, end } of veventSpans(lines).reverse()) {
    if (drop(lines.slice(start, end + 1).join('\n'))) lines.splice(start, end - start + 1);
  }
  return lines.join(detectLineEnding(icalData));
}

/**
 * Insert a property line into the first VEVENT block, before any sub-components
 * (VALARM etc.) per RFC 5545 ABNF (eventprop before alarmc).
 * Falls back to before END:VEVENT if no sub-components exist.
 */
export function insertBeforeEndVEvent(icalData: string, newLine: string): string {
  const lineEnding = detectLineEnding(icalData);
  const lines = icalData.split(/\r?\n/);
  const bounds = firstVEventBounds(lines);
  lines.splice(bounds.firstNested !== -1 ? bounds.firstNested : bounds.end, 0, ...newLine.split(/\r?\n/));
  return lines.join(lineEnding);
}

/**
 * Remove exception VEVENT blocks whose RECURRENCE-ID matches one of the orphaned dates.
 * Operates on the full iCal string. Never touches the master VEVENT (no RECURRENCE-ID).
 *
 * NO PRODUCTION CALLER: a whole-series change drops edited occurrences through `withoutVEvents`.
 */
export function removeExceptionVEvents(icalData: string, orphanedRecurrenceIds: Date[]): string {
  if (orphanedRecurrenceIds.length === 0) return icalData;

  // Compared as ISO strings in a fixed UTC frame, so floating and UTC values are not
  // reinterpreted in the process's local zone.
  const orphanedDateStrings = orphanedRecurrenceIds.map(d => {
    return d.toISOString().replace(/\.\d{3}Z$/, 'Z');
  });
  return withoutVEvents(icalData, block => {
    // Trimmed because formatICalDate anchors its pattern.
    const recurrenceId = parseICalValue(block, 'RECURRENCE-ID')?.trim();
    if (!recurrenceId) return false; // master VEVENT — never remove
    const recIdFormatted = formatICalDate(recurrenceId);
    if (!recIdFormatted) return false;
    const recDate = parseICalDateAsUTC(recIdFormatted);
    const recDateStr = recDate.toISOString().replace(/\.\d{3}Z$/, 'Z');
    return orphanedDateStrings.includes(recDateStr);
  });
}

/** Every VEVENT block in an iCalendar payload, in the order the server serialised them. */
export function extractAllVEvents(data: string): string[] {
  return extractVEventBlocks(data);
}

export function hasRecurrenceId(block: string): boolean {
  return hasICalProperty(block, 'RECURRENCE-ID');
}

/**
 * `hasICalProperty` over the block's own lines only (`ICalProperty.own`): a property inside a
 * nested VALARM is the alarm's.
 */
export function hasOwnICalProperty(block: string, key: string): boolean {
  return propertiesNamed(block, key).some(p => p.own);
}

/**
 * Reorder VEVENT blocks so the master (no RECURRENCE-ID) comes first. RFC 5545/4791 do not fix
 * component order, and every in-place patch helper targets the first VEVENT.
 */
export function normalizeMasterVEventFirst(icalData: string): string {
  const vevents = extractAllVEvents(icalData);
  if (vevents.length < 2) return icalData;
  const first = vevents[0];
  if (!first || !hasRecurrenceId(first)) return icalData;
  const master = vevents.find(v => !hasRecurrenceId(v));
  if (!master) return icalData;
  // Swap the two blocks. Function replacements avoid `$`-pattern expansion.
  const SENTINEL = '\u0000MASTER-VEVENT\u0000';
  let out = icalData.replace(master, () => SENTINEL);
  out = out.replace(first, () => master);
  out = out.replace(SENTINEL, () => first);
  return out;
}
