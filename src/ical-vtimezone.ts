import { describeDateProperty } from './caldav-date-frames.js';
import type { DatePropertyFrame } from './caldav-date-frames.js';
import { occurrenceEndMs } from './caldav-series-end.js';
import { unreadableSide } from './caldav-series-length.js';
import { seriesSteps } from './caldav-series-steps.js';
import type { SteppableSeries } from './caldav-series-steps.js';
import { DATE_ONLY_EVENT_VALUE, parseICalDateAsUTC } from './caldav-window.js';
import { isUsableTimezone } from './caldav-zones.js';
import { InvalidInputError, resolveCalendarInstantMs } from './coerce.js';
import { extractVEventBlocks, hasRecurrenceId } from './ical-components.js';
import { componentMarker, isVEventBegin, refuseFoldedComponentMarkers, unfoldLines } from './ical-content-lines.js';
import { formatICalDate } from './ical-dates.js';
import { resolveDurationEndMs } from './ical-duration.js';
import { findValueBoundary } from './ical-line.js';
import { detectLineEnding, hasICalProperty, parseAllICalProperties, parseICalValue, removeAllICalProperties } from './ical-properties.js';
import { extractTzidParam } from './ical-zone-params.js';
import { lastOccurrence, SeriesTooLongError } from './recurrence-step.js';
import type { LastOccurrence } from './recurrence-step.js';
import { generateVTimezone, MAX_SPAN_END_MS, MAX_VTIMEZONE_SPAN_DAYS } from './vtimezone.js';

/**
 * Remove orphaned VTIMEZONE blocks whose TZID has no remaining references
 * in the file (outside VTIMEZONE blocks themselves). With `before`, only those it references go.
 */
export function removeOrphanedVTimezones(icalData: string, before?: string): string {
  const lineEnding = detectLineEnding(icalData);
  const lines = icalData.split(/\r?\n/);

  const tzBlocks = extractVTimezoneBlocks(lines);
  if (tzBlocks.length === 0) return icalData;

  const referenced = referencedZones(lines, tzBlocks);
  const beforeLines = before?.split(/\r?\n/);
  const wasReferenced = beforeLines && referencedZones(beforeLines, extractVTimezoneBlocks(beforeLines));
  const orphaned = tzBlocks.filter(tz => tz.tzid !== '' && !referenced.has(tz.tzid) && (wasReferenced?.has(tz.tzid) ?? true));

  for (let i = orphaned.length - 1; i >= 0; i--) {
    lines.splice(orphaned[i].start, orphaned[i].end - orphaned[i].start + 1);
  }

  return lines.join(lineEnding);
}

/** The TZIDs named outside the time zone definitions. */
function referencedZones(lines: string[], tzBlocks: ReturnType<typeof extractVTimezoneBlocks>): Set<string> {
  const excludedLines = new Set<number>();
  for (const block of tzBlocks) {
    for (let i = block.start; i <= block.end; i++) excludedLines.add(i);
  }
  const nonTzLines = lines.filter((_, i) => !excludedLines.has(i));
  // Unfolded, so a reference split across a folded line isn't missed.
  const unfoldedNonTzLines = unfoldLines(nonTzLines);

  // A reference is decided by the same parser that reads a TZID everywhere else (#187). A
  // substring search would count a `;TZID=` inside a quoted parameter or a DESCRIPTION, and
  // match `Europe/Pari` as a prefix of `Europe/Paris`.
  const referenced = new Set<string>();
  for (const line of unfoldedNonTzLines) {
    const tzid = extractTzidParam(line);
    if (tzid !== undefined) referenced.add(tzid.replace(/^"|"$/g, ''));
  }
  return referenced;
}

/**
 * The TZID spelling of every usable zoned frame, as WRITTEN, not canonicalised: a reader looks
 * a block up by the spelling on the wire, so `US/Pacific` and `America/Los_Angeles` each need
 * their own block (#166). An unresolvable TZID contributes nothing, as in
 * `validateDateConsistency`.
 */
export function referencedZoneTzids(frames: DatePropertyFrame[]): Set<string> {
  const tzids = new Set<string>();
  for (const frame of frames) {
    if (frame.frame === 'zoned' && frame.tzid && isUsableTimezone(frame.tzid)) tzids.add(frame.tzid);
  }
  return tzids;
}

/**
 * The UTC instant of each usable zoned frame, feeding ONE span shared by every zone the VEVENT
 * references (#166): a cross-zone event needs both zones' blocks to cover the same range.
 * An unresolvable value throws rather than being skipped: a span missing an endpoint is wrong.
 * An unresolvable TZID is skipped, not refused: it gets no block (docs/conventions.md, "The
 * VTIMEZONE residual", item 2), and no generated block needs its value.
 */
export function collectZoneInstants(labeled: Array<{ label: string; frame: DatePropertyFrame }>): number[] {
  const instants: number[] = [];
  for (const { label, frame } of labeled) {
    if (frame.frame !== 'zoned' || !frame.tzid || !isUsableTimezone(frame.tzid)) continue;
    const ms = resolveCalendarInstantMs(formatICalDate(frame.value), frame.tzid);
    if (Number.isNaN(ms)) {
      throw new InvalidInputError(`Cannot place ${label} in time in its time zone.`);
    }
    instants.push(ms);
  }
  return instants;
}

/**
 * Every VTIMEZONE block in `lines`, with its TZID and inclusive line-index span. The one scan
 * every caller needing VTIMEZONE boundaries uses, so a malformed resource is refused the same
 * way on every path.
 *
 * Boundaries come from tracking nesting depth, not from scanning to the next END:VTIMEZONE.
 * Refused as too broken to edit: a VTIMEZONE not directly under the VCALENDAR; anything inside
 * one other than STANDARD/DAYLIGHT as direct children (RFC 5545 §3.6.5 allows no deeper
 * component); a BEGIN:/END: hidden behind a fold; and an unterminated block, which takes
 * precedence over "malformed". Component names compare case-insensitively
 * (#57, #111). Markers are read as `icalProperties` reads them, a bare `BEGIN:` included.
 */
export function extractVTimezoneBlocks(lines: string[]): Array<{ tzid: string; start: number; end: number }> {
  refuseFoldedComponentMarkers(lines);

  const blocks: Array<{ tzid: string; start: number; end: number }> = [];
  const stack: string[] = [];
  // The VTIMEZONE being tracked. A second BEGIN:VTIMEZONE inside it marks it malformed rather
  // than becoming a second candidate.
  let candidateStart = -1;
  let candidateOpenDepth = -1;
  let malformed = false;

  for (let i = 0; i < lines.length; i++) {
    const marker = componentMarker(lines[i]);
    if (marker === null) continue;
    const name = marker.name;

    if (marker.begin) {
      const openDepth = stack.length;
      if (candidateStart === -1 && name === 'VTIMEZONE') {
        candidateStart = i;
        candidateOpenDepth = openDepth;
        malformed = openDepth !== 1;
      } else if (candidateStart !== -1) {
        const isDirectChild = openDepth === candidateOpenDepth + 1;
        if (!isDirectChild || !['STANDARD', 'DAYLIGHT'].includes(name)) {
          malformed = true;
        }
      }
      stack.push(name);
    } else {
      // A mismatched END: closes nothing.
      if (stack[stack.length - 1] === name) stack.pop();
      if (candidateStart !== -1 && stack.length === candidateOpenDepth) {
        if (malformed) {
          throw new InvalidInputError('The stored record has a malformed time zone definition.');
        }
        const tzid = (parseICalValue(lines.slice(candidateStart, i + 1).join('\n'), 'TZID') || '').trim();
        blocks.push({ tzid, start: candidateStart, end: i });
        candidateStart = -1;
      }
    }
  }
  if (candidateStart !== -1) {
    throw new InvalidInputError('The stored record has a time zone definition that is never closed.');
  }
  return blocks;
}

/**
 * Remove any existing VTIMEZONE block(s) spelled exactly `tzid`, so a stale one never sits
 * beside the replacement `regenerateVTimezones` inserts. Exact, not by zone identity: a
 * same-zone block under another spelling ('/America/New_York') may still be referenced by a
 * TZID nothing regenerates, and `removeOrphanedVTimezones` drops it once it is not.
 */
export function stripVTimezoneBlockFor(icalData: string, tzid: string): string {
  const lineEnding = detectLineEnding(icalData);
  const lines = icalData.split(/\r?\n/);
  const toRemove = extractVTimezoneBlocks(lines).filter(b => b.tzid === tzid);
  for (let i = toRemove.length - 1; i >= 0; i--) {
    lines.splice(toRemove[i].start, toRemove[i].end - toRemove[i].start + 1);
  }
  return lines.join(lineEnding);
}

/**
 * Insert a generated VTIMEZONE `block` right before the first VEVENT, where
 * `createCalendarEvent` places one.
 */
function insertVTimezoneBlock(icalData: string, block: string, lineEnding: string): string {
  const lines = icalData.split(/\r?\n/);
  const veventIdx = lines.findIndex(isVEventBegin);
  lines.splice(veventIdx === -1 ? lines.length : veventIdx, 0, ...block.split(/\r?\n/));
  return lines.join(lineEnding);
}

/**
 * The instants of one VEVENT's own zoned values: DTSTART, RECURRENCE-ID, and DTEND or the end a
 * DURATION gives, which shares DTSTART's zone (#166).
 */
function veventZoneInstants(vevent: string, startLabel: string): number[] {
  const startLine = parseAllICalProperties(vevent, 'DTSTART')[0];
  const endLine = parseAllICalProperties(vevent, 'DTEND')[0];
  const recurrenceIdLine = parseAllICalProperties(vevent, 'RECURRENCE-ID')[0];
  const startFrame = startLine ? describeDateProperty(startLine) : undefined;
  const labeled: Array<{ label: string; frame: DatePropertyFrame }> = [];
  if (startFrame) labeled.push({ label: startLabel, frame: startFrame });
  if (endLine) labeled.push({ label: 'end', frame: describeDateProperty(endLine) });
  if (recurrenceIdLine) labeled.push({ label: 'the date an edited occurrence replaces', frame: describeDateProperty(recurrenceIdLine) });
  const instants = collectZoneInstants(labeled);

  if (!endLine && startFrame?.frame === 'zoned' && startFrame.tzid && isUsableTimezone(startFrame.tzid)) {
    const durationLine = parseAllICalProperties(vevent, 'DURATION')[0];
    if (durationLine) {
      const colonIdx = findValueBoundary(durationLine);
      const durationValue = colonIdx === -1 ? '' : durationLine.slice(colonIdx + 1).trim();
      const startIso = formatICalDate(startFrame.value);
      const endMs = startIso ? resolveDurationEndMs(durationValue, startIso, startFrame.tzid) : undefined;
      if (endMs !== undefined) {
        if (Number.isNaN(endMs)) {
          throw new InvalidInputError('Cannot place the end the event\'s stored length gives in time.');
        }
        instants.push(endMs);
      }
    }
  }
  return instants;
}

/** Where the web app bounds the definition of a series with an UNTIL: that instant plus the length of its last occurrence. */
function untilEndMs({ rule, at }: SteppableSeries, last: LastOccurrence, lastEndMs: number): number | undefined {
  if (rule.until === undefined || last.kind !== 'last') return undefined;
  const until = DATE_ONLY_EVENT_VALUE.test(rule.until) ? `${rule.until}T23:59:59` : rule.until;
  return resolveCalendarInstantMs(until, at.untilZone ?? at.zone) + lastEndMs - resolveCalendarInstantMs(last.start, at.zone);
}

/** The first instant a stored definition gives an offset for: the earliest start of its parts. Undefined where one cannot be read. */
function definitionStartMs(definition: string): number | undefined {
  const starts = definition.split(/^BEGIN:(?:STANDARD|DAYLIGHT)[ \t]*$/im).slice(1).map(part => {
    const start = formatICalDate(parseICalValue(part, 'DTSTART')?.trim() ?? '');
    const offset = /^([+-])(\d{2})(\d{2})(\d{2})?$/.exec(parseICalValue(part, 'TZOFFSETFROM')?.trim() ?? '');
    if (!start || !offset) return NaN;
    const [sign, h, m, s] = [offset[1] === '-' ? -1 : 1, ...offset.slice(2).map(n => Number(n ?? 0))];
    return parseICalDateAsUTC(start).getTime() - sign * (h * 3600 + m * 60 + s) * 1000;
  });
  const first = Math.min(...starts);
  return Number.isFinite(first) ? first : undefined;
}

/**
 * Recompute the VTIMEZONE block(s) a record's current values need (#166): one span shared by
 * every zone, covering every VEVENT of the record. Must run after every other patch, so it reads
 * the FINAL values, and before `removeOrphanedVTimezones`.
 *
 * On a record that repeats (#146), a stored definition with no TZUNTIL is left as it is unless it
 * starts after the record's earliest instant. How far a generated one reaches, and what is assumed
 * of a stored one, is in docs/conventions.md, "The VTIMEZONE residual".
 *
 * `overlongRule` says what to do with a menu rule whose end lies past that span. `refuse` throws
 * `SeriesTooLongError`, for a rule the caller passed; `as-forever` treats it as having no end, for
 * a rule already stored, so that neither it nor a far edited occurrence blocks an unrelated change.
 * `isCutShort` is for a series this write gives an end: a definition with no TZUNTIL is then
 * replaced too, by the bounded one a series with an end has.
 */
export function regenerateVTimezones(icalData: string, lineEnding: string, overlongRule: 'refuse' | 'as-forever' = 'refuse', isCutShort = false): string {
  const vevents = extractVEventBlocks(icalData);
  // A plain Error: every tool refuses such a series before this, so reaching here is a server bug.
  if (vevents.some(vevent => hasICalProperty(vevent, 'RDATE'))) {
    throw new Error('Cannot work out the time zone span of a repeating event that lists its dates.');
  }

  const frames = vevents.flatMap(vevent => ['DTSTART', 'DTEND', 'RECURRENCE-ID']
    .flatMap(name => parseAllICalProperties(vevent, name).slice(0, 1)).map(line => describeDateProperty(line)));
  let zoneTzids = [...referencedZoneTzids(frames)];
  if (zoneTzids.length === 0) return icalData;

  const hasRule = vevents.some(vevent => hasICalProperty(vevent, 'RRULE'));
  // Blocks of a repeating event that this change leaves alone can keep an end that cannot be read, which is at no time to cover.
  const placeable = (vevent: string) => ((hasRule || vevents.length > 1) && unreadableSide(vevent) === 'end' ? removeAllICalProperties(vevent, 'DTEND') : vevent);
  const instants = vevents.flatMap(vevent => veventZoneInstants(placeable(vevent), hasRecurrenceId(vevent) ? 'the start of an edited occurrence' : 'start'));

  const master = vevents.find(vevent => !hasRecurrenceId(vevent));
  const masterStart = parseAllICalProperties(master ?? '', 'DTSTART')[0];
  const masterFrame = masterStart === undefined ? undefined : describeDateProperty(masterStart);
  // Measured from the earliest start, which an edited occurrence can put before the series' own.
  const earliestMs = Math.min(...instants);
  const longestEndMs = earliestMs + MAX_VTIMEZONE_SPAN_DAYS * 24 * 60 * 60 * 1000;
  const reachMs = Math.min(longestEndMs, MAX_SPAN_END_MS - 1000);
  let capped = hasRule && overlongRule === 'as-forever';
  let endless = false;
  // Occurrences of an all-day, floating or UTC series need no definition; its edited ones may.
  const steps = hasRule && masterFrame && referencedZoneTzids([masterFrame]).size > 0 ? seriesSteps(vevents, masterFrame.tzid!) : undefined;
  // A rule that ends before its start leaves only that start, which `instants` holds.
  if (steps && !steps.isEnded) {
    const zone = masterFrame!.tzid!;
    const series = steps.steppable;
    const last = series && lastOccurrence(series.rule, series.at);
    const lastEndMs = last?.kind === 'last' ? occurrenceEndMs(series!.master, last.start, zone) : undefined;
    const overlong = last?.kind === 'limit' || (lastEndMs !== undefined && lastEndMs > reachMs);
    if (overlong && overlongRule === 'refuse') throw new SeriesTooLongError(longestEndMs > reachMs ? 'year' : 'span');
    endless = lastEndMs === undefined || overlong;
    if (endless) capped = true;
    instants.push(lastEndMs === undefined || overlong ? reachMs : Math.min(reachMs, untilEndMs(series!, last!, lastEndMs) ?? lastEndMs));
  }

  if (hasRule || vevents.length > 1) {
    const lines = icalData.split(/\r?\n/);
    const stored = extractVTimezoneBlocks(lines).map(b => ({ tzid: b.tzid, text: lines.slice(b.start, b.end + 1).join('\n') }));
    zoneTzids = zoneTzids.filter(tzid => {
      const own = stored.filter(b => b.tzid === tzid);
      return own.length === 0 || (isCutShort && !endless) || own.some(b => hasICalProperty(b.text, 'TZUNTIL') || (definitionStartMs(b.text) ?? earliestMs) > earliestMs);
    });
  }

  const latestMs = Math.max(...instants);
  const spanMaxMs = capped ? Math.min(latestMs, reachMs) : latestMs;
  // A start in the last hours of 9999 can fall past the cap, in UTC.
  const spanMinMs = Math.min(earliestMs, spanMaxMs);

  let result = icalData;
  for (const tzid of zoneTzids) {
    result = stripVTimezoneBlockFor(result, tzid);
  }
  for (const tzid of zoneTzids) {
    result = insertVTimezoneBlock(result, generateVTimezone(tzid, spanMinMs, spanMaxMs, lineEnding, endless), lineEnding);
  }
  return result;
}
