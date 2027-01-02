import { displayFrame, displaySide } from './caldav-display-clock.js';
import { nextDay } from './caldav-window.js';
import { isUsableTimezone, normalizeZoneForComparison, zoneNamesEqual } from './caldav-zones.js';
import { canonicalZoneName, describeUntrustedAt, echoCallerText, etcGmtOffsetNote, InvalidInputError, resolveCalendarInstantMs, ZONE_ECHO_LIMIT } from './coerce.js';
import { unfoldedLine } from './ical-content-lines.js';
import { formatICalDate, isStoredTime, plainClockIn, WALL_CLOCK_ISO_RE } from './ical-dates.js';
import type { DateFrame } from './ical-dates.js';
import { findValueBoundary } from './ical-line.js';
import { asciiLower, parseAllICalProperties } from './ical-properties.js';
import type { FormattedDateProperty, TzidSource } from './ical-write-dates.js';
import { extractTzidParam } from './ical-zone-params.js';

/** A line's clock where daylight saving skips it that day, its zone, and the instant it falls at; undefined for any other line. */
export function skippedClock(line: string): { clock: string; zone: string; ms: number } | undefined {
  const d = describeDateProperty(line);
  // One on no day or at no time is not one daylight saving skips.
  if (!isStoredTime(d.value)) return undefined;
  const clock = formatICalDate(d.value);
  const zone = d.frame === 'zoned' ? normalizeZoneForComparison(d.tzid!) : undefined;
  if (zone === undefined || clock === undefined || !WALL_CLOCK_ISO_RE.test(clock) || !isUsableTimezone(zone)) return undefined;
  const ms = resolveCalendarInstantMs(clock, zone);
  const falls = plainClockIn(ms, zone);
  return WALL_CLOCK_ISO_RE.test(falls) && falls !== clock ? { clock, zone, ms } : undefined;
}

/** Whether two date lines are on one clock: both dates, both floating, both UTC, or in one zone however it is spelled. */
export const onOneClock = (a: DatePropertyFrame, b: DatePropertyFrame) => a.frame === b.frame && (a.frame !== 'zoned' || zoneNamesEqual(a.tzid!, b.tzid!));

/** Whether `zone`, which a call names beside both times, is another than the one a series' start is stored in. */
export const isAnotherZone = (start: DatePropertyFrame, zone: string) => {
  const stored = start.frame === 'utc' ? 'UTC' : start.tzid;
  return stored === undefined || !zoneNamesEqual(stored, zone);
};

export const zoneState = (line: string) => {
  const { frame, tzid } = describeDateProperty(line);
  return `${frame}:${tzid === undefined ? '' : canonicalZoneName(tzid)}`;
};

function isDateOnlyProperty(rawLine: string): boolean {
  return /;VALUE=DATE[;:]/.test(rawLine) || /;VALUE=DATE$/.test(rawLine);
}

export interface DatePropertyFrame {
  frame: DateFrame;
  /** TZID parameter value, unquoted. Set only when frame === 'zoned'. */
  tzid?: string;
  /** Where a `zoned` frame's TZID came from (#157); passed in, since a line cannot say. */
  tzidSource?: TzidSource;
  /**
   * Serialized iCal value (20260320 / 20260320T093000 / 20260320T093000Z).
   * Fixed-width within a frame, so lexical order is chronological order.
   */
  value: string;
  /** Human-readable rendering, for error messages. */
  display: string;
  /** For a side the caller passed: their value as given, and the instant it was read as. */
  input?: string;
  readAs?: string;
  moved?: string;
  /** For a stored side shown on the configured clock: the clock it is stored at, and its zone. */
  storedAs?: string;
}

/** A side the caller passed, as a refusal shows it (#257): what was passed and how it was read. */
export function describeWrittenSide(formatted: FormattedDateProperty): DatePropertyFrame {
  return { ...describeDateProperty(formatted.line, undefined, formatted.tzidSource), input: formatted.input, readAs: formatted.readAs, moved: formatted.moved };
}

/** An end written in `zone`: in the second pass of a repeated hour it is on that zone's clock like any other, though its line is in UTC. */
export function describeWrittenEnd(formatted: FormattedDateProperty, zone: string | undefined): DatePropertyFrame {
  const end = describeWrittenSide(formatted);
  return formatted.secondPass ? { ...end, frame: 'zoned', tzid: zone, tzidSource: formatted.tzidSource } : end;
}

/** A stored side left alone, as a refusal shows it (#257): by the display rule. `stored` is the line as stored, where `line` is the time it is listed at (`startLineOf`). */
export function describeStoredSide(line: string, configuredZone: string, stored = line): DatePropertyFrame {
  const isoOf = ({ value }: DatePropertyFrame) => formatICalDate(value) ?? value;
  const d = describeDateProperty(line);
  const [iso, storedIso] = [isoOf(d), isoOf(describeDateProperty(stored))];
  const storedZone = d.frame === 'zoned' ? d.tzid : d.frame === 'floating' ? null : undefined;
  const display = displaySide(iso, displayFrame(iso, storedZone, configuredZone, false), configuredZone).shown;
  if (display === storedIso) return { ...d, display };
  // The frame named beside it is the stored line's, so the clock it was read from goes with it.
  const storedAs = d.frame === 'zoned' ? `${storedIso} in time zone "${describeUntrustedAt(d.tzid!, ZONE_ECHO_LIMIT)}"` : storedIso;
  return { ...d, display, storedAs };
}

/** One side in a refusal: the caller's value and how it was read, or the stored value as shown. */
function describeSideValue(label: 'start' | 'end', d: DatePropertyFrame): string {
  if (d.input === undefined) {
    return `the stored ${label} "${echoCallerText(d.display)}"${d.storedAs === undefined ? '' : ` (stored as ${d.storedAs})`}`;
  }
  return `${label} "${echoCallerText(d.input)}"${d.readAs === undefined ? '' : ` (${d.moved === undefined ? '' : `${d.moved}; `}read as ${d.readAs})`}`;
}

/**
 * Classify a DTSTART/DTEND property line into its time frame. Runs on the line that will be
 * WRITTEN, not the caller's input, so a plain value written into a stored TZID classifies
 * as `zoned`. The stored and the freshly formatted side go through this one classifier so the
 * comparison means something.
 *
 * @param displayOverride the caller's own input, echoed in errors instead of our rendering.
 * @param tzidSourceOverride see `DatePropertyFrame.tzidSource`; omitted for a stored line.
 */
export function describeDateProperty(rawLine: string, displayOverride?: string, tzidSourceOverride?: TzidSource): DatePropertyFrame {
  // Unfold first: a long TZID can push the line past the 75-octet fold width.
  const line = unfoldedLine(rawLine);
  const colonIdx = findValueBoundary(line);
  const params = colonIdx === -1 ? line : line.slice(0, colonIdx);
  const value = (colonIdx === -1 ? '' : line.slice(colonIdx + 1)).trim();
  const display = displayOverride ?? formatICalDate(value) ?? value;

  // The 8-digit shape is checked alongside VALUE=DATE because a third-party
  // client can write a bare `DTSTART:20260401`; it is still an all-day value.
  if (isDateOnlyProperty(line) || /^\d{8}$/.test(value)) {
    return { frame: 'date', value, display };
  }
  // Before the TZID test: a malformed `;TZID=X:...Z` line names a UTC instant, and the read
  // reports it as one, so every consumer here must too.
  if (/Z$/.test(value)) {
    return { frame: 'utc', value, display };
  }
  const storedTzid = extractTzidParam(params);
  if (storedTzid !== undefined) {
    return { frame: 'zoned', tzid: storedTzid.replace(/^"|"$/g, ''), tzidSource: tzidSourceOverride, value, display };
  }
  return { frame: 'floating', value, display };
}

export function describeFrame(d: DatePropertyFrame): string {
  switch (d.frame) {
    case 'date': return 'a date-only (all-day) value';
    case 'floating': return 'a date-time with no time zone';
    case 'utc': return 'a UTC date-time';
    case 'zoned':
      // A `default` or `configured` TZID (#157) was chosen by this server; never word it as the
      // caller's.
      if (d.tzidSource === 'default' || d.tzidSource === 'configured') {
        return `a date-time in the account's configured time zone (${describeUntrustedAt(d.tzid!, ZONE_ECHO_LIMIT)}${etcGmtOffsetNote(d.tzid!)}), `
          + (d.tzidSource === 'default' ? 'applied because you named none' : 'where this event is written');
      }
      return `a date-time in time zone "${describeUntrustedAt(d.tzid!, ZONE_ECHO_LIMIT)}"${etcGmtOffsetNote(d.tzid!)}`;
  }
}

/**
 * Validate the DTSTART/DTEND pair that is about to be written: they must be in
 * the same time frame (RFC 5545 §3.6.1 value-type agreement) and in the right
 * order (RFC 5545 §3.8.2.2, "DTEND MUST be later than DTSTART").
 *
 * Ordering is judged only after the frames agree: a floating/UTC pair has no single duration.
 *
 * Every DTSTART/DTEND value these refusals render goes through `echoCallerText` inside DOUBLE
 * quotes (#190): a side the caller left alone is read verbatim from the stored VEVENT, so an
 * invitation wrote it. `describeFrame`'s TZID is quoted the same way.
 * `suggestion` needs no echo: `nextDay` constrains it to `^\d{4}-\d{2}-\d{2}$`.
 */
export function validateDateConsistency(start: DatePropertyFrame, end: DatePropertyFrame, isOrdered?: boolean): void {
  if (start.frame !== end.frame) {
    throw new InvalidInputError(
      `start and end must use the same date/time form — ` +
      `${describeSideValue('start', start)} is ${start.input === undefined ? '' : 'written as '}${describeFrame(start)} ` +
      `but ${describeSideValue('end', end)} is ${end.input === undefined ? '' : 'written as '}${describeFrame(end)}. ` +
      `Pass start and end together, both date-only (2026-03-20) or both with no Z or offset ` +
      `(2026-03-20T09:30:00) and with timeZone, which writes the event in that zone.`
    );
  }

  // Two different zones (a flight) are legal; order them on INSTANTS, not text (#140). An
  // unresolvable vendor TZID (`AUS Eastern Standard Time`) has no instant, so the check stands
  // down rather than reject a record the account already holds. `isUsableTimezone` must run
  // first: `zoneOffsetMsAt` throws on a name it cannot resolve.
  let ordered: boolean;
  if (isOrdered !== undefined) {
    // Two clocks in a repeated hour say nothing of which comes first.
    ordered = isOrdered;
  } else if (start.frame === 'zoned' && start.tzid && end.tzid && !zoneNamesEqual(start.tzid, end.tzid)) {
    if (!isUsableTimezone(start.tzid) || !isUsableTimezone(end.tzid)) return;
    const startMs = resolveCalendarInstantMs(formatICalDate(start.value), start.tzid);
    const endMs = resolveCalendarInstantMs(formatICalDate(end.value), end.tzid);
    // An unplaceable value stands down the same way.
    if (Number.isNaN(startMs) || Number.isNaN(endMs)) return;
    ordered = startMs < endMs;
  } else {
    ordered = start.value < end.value;
  }

  if (ordered) return;

  if (start.frame === 'date') {
    const startDate = formatICalDate(start.value) ?? start.value;
    const suggestion = nextDay(startDate);
    throw new InvalidInputError(
      `end is the day after the last day — for a one-day event on "${echoCallerText(startDate)}", ` +
      (suggestion === undefined ? 'pass an end one day later.' : `pass end: "${suggestion}"`)
    );
  }
  throw new InvalidInputError(
    `end must be later than start — ${describeSideValue('start', start)} ` +
    `is not before ${describeSideValue('end', end)}. Pass an end later than the start.`
  );
}

/** The `timeZone` that asks for times with no zone; no zone has this name. */
export const FLOATING = 'floating';
export const asksFloating = (timeZone: unknown) => typeof timeZone === 'string' && asciiLower(timeZone.trim()) === FLOATING;

/** Whether a block's start and end are both clocks with no zone; one that states no end ends as it starts. */
export function hasNoZone(block: string): boolean {
  const [start, end] = ['DTSTART', 'DTEND'].map(name => parseAllICalProperties(block, name)[0]);
  return [start ?? 'DTSTART:', end ?? start ?? 'DTEND:'].every(line => describeDateProperty(line).frame === 'floating');
}

/**
 * Whether new times on an occurrence of a floating series have no zone either, which they have
 * unless it was edited to a start in one. An all-day one given a time takes the series' form.
 */
export const isWrittenFloating = (block: string) => {
  const [start, named] = ['DTSTART', 'RECURRENCE-ID'].map(name => describeDateProperty(parseAllICalProperties(block, name)[0] ?? `${name}:`).frame);
  return start === 'floating' || (start === 'date' && named === 'floating');
};
