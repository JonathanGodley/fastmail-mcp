import { describeDateProperty } from './caldav-date-frames.js';
import { appliesToRange, placedKey, readOccurrenceKey } from './caldav-occurrence-key.js';
import type { OccurrenceKey } from './caldav-occurrence-key.js';
import { actionVerb } from './caldav-write-scope.js';
import type { EventWriteAction } from './caldav-write-scope.js';
import { isUsableTimezone } from './caldav-zones.js';
import { describeUntrustedAt, echoCallerText, InvalidInputError, ZONE_ECHO_LIMIT } from './coerce.js';
import { extractVEventBlocks, hasOwnICalProperty, hasRecurrenceId, walkICalComponents } from './ical-components.js';
import type { DateFrame } from './ical-dates.js';
import { findValueBoundary } from './ical-line.js';
import { parseAllICalProperties, propertyName } from './ical-properties.js';
import { inheritableStoredTzid } from './ical-zone-params.js';

/** A series one occurrence of which can be written or read; see `assessOccurrenceSeries`. */
export interface OccurrenceSeries {
  frame: DateFrame;
  /** The master DTSTART's value: `YYYYMMDD`, `YYYYMMDDTHHMMSS` or `…Z`. */
  value: string;
  /** The master's TZID as stored (quotes kept), which the EXDATE repeats; zoned only. */
  storedTzid?: string;
  /** The same TZID unquoted, as ICU resolves it; zoned only. */
  zone?: string;
  /** This and the keys below hold a floating series' clocks as if they were UTC, as the server's expansion gives them. */
  start: OccurrenceKey;
  overrides: OccurrenceKey[];
  /** Every occurrence the master's EXDATEs already exclude, where it can be read. */
  exclusions: OccurrenceKey[];
}

/**
 * The refusal update, respond and whole-event delete raise on a stored resource
 * `walkICalComponents` rejects: every gate they run reads the resource block by block, so such a
 * layout can hide an RRULE or an ATTENDEE from them (#237).
 */
export function hiddenLayoutRefusal(action: EventWriteAction, title: string): InvalidInputError {
  return new InvalidInputError(
    `"${echoCallerText(title)}" is stored in a malformed form, so this server will not ${action === 'update' ? 'change' : actionVerb(action)} it.`,
  );
}

/**
 * The names of the resource's properties, read over the WHOLE text rather than per VEVENT block,
 * so a component `extractVEventBlocks` cannot see past cannot hide a line from the series gates.
 * A top-level VTIMEZONE's RRULE and RDATE lines are left out: they are daylight rules, not the
 * event's. Undefined for a layout `walkICalComponents` rejects.
 */
export function resourcePropertyNames(icalData: string): string[] | undefined {
  const names: string[] = [];
  const nests = walkICalComponents(icalData, (line, stack) => {
    const name = propertyName(line);
    const daylightRule = stack[0] === 'VCALENDAR' && stack[1] === 'VTIMEZONE' && (name === 'RRULE' || name === 'RDATE');
    if (name && !daylightRule) names.push(name);
  });
  return nests ? names : undefined;
}

/** A record that is one series: one main event (no RECURRENCE-ID) carrying the record's only RRULE, plus edited occurrences. */
export interface RuledSeries {
  master: string;
  overrides: string[];
  /** How many properties of a name the whole record holds (`resourcePropertyNames`). */
  count: (name: string) => number;
}

export function ruledSeries(icalData: string): RuledSeries | { reason: string } {
  const names = resourcePropertyNames(icalData);
  if (!names) {
    return { reason: 'it is stored in a malformed form' };
  }
  const count = (name: string) => names.filter(n => n === name).length;
  const blocks = extractVEventBlocks(icalData);
  const masters = blocks.filter(b => !hasRecurrenceId(b));
  const master = masters[0];
  if (masters.length !== 1 || count('RRULE') !== 1 || !hasOwnICalProperty(master, 'RRULE')) {
    return { reason: 'it is not one series with a single repeat rule on one main event' };
  }
  return { master, overrides: blocks.filter(b => hasRecurrenceId(b)), count };
}

/** Why a series is more than its rule and its edited and deleted occurrences, or undefined. */
export function beyondRuleReason(count: RuledSeries['count'], cannot: 'verify' | 'make'): string | undefined {
  if (count('RDATE') > 0) return `it lists extra occurrence dates, which this server cannot ${cannot}`;
  if (count('EXRULE') > 0) return `it excludes occurrences by a rule, which this server cannot ${cannot}`;
  return undefined;
}

/**
 * The series a whole-series write is for, or why this server writes none like it (#146). Any
 * repeat rule will do, one outside the create menu included: the test is the kind of record
 * (CONTRIBUTING, "A destroy must not remove what the server cannot recreate").
 */
export function wholeSeries(icalData: string): RuledSeries | { reason: string } {
  const series = ruledSeries(icalData);
  if ('reason' in series) return series;
  const beyond = beyondRuleReason(series.count, 'make');
  if (beyond !== undefined) return { reason: beyond };
  if (series.overrides.some(appliesToRange)) {
    return { reason: 'an edited occurrence of it applies to every later one too, which this server cannot make' };
  }
  return series;
}

/**
 * Whether one occurrence of this stored series can be deleted, changed or read here, or why not.
 *
 * Accepted: a `ruledSeries`. The property gates read the whole resource (`resourcePropertyNames`).
 * Who the series reaches is each write's own test (`seriesPeopleRefusal`), and a read mails no one.
 *
 * Returns the reason as a clause of the server's own words with any stored value already echoed.
 */
export function assessOccurrenceSeries(icalData: string): { series: OccurrenceSeries } | { reason: string } {
  const ruled = ruledSeries(icalData);
  if ('reason' in ruled) return ruled;
  const { master, overrides, count } = ruled;
  const beyond = beyondRuleReason(count, 'verify');
  if (beyond !== undefined) return { reason: beyond };
  const starts = parseAllICalProperties(master, 'DTSTART');
  const d = starts.length === 1 ? describeDateProperty(starts[0]) : undefined;
  const readKey = d?.frame === 'floating' ? placedKey : readOccurrenceKey;
  const start = starts.length === 1 ? readKey(starts[0]) : undefined;
  // Before the frame: a parameter that cannot be read hides a TZID, so the start reads as floating.
  let storedTzid: string | undefined;
  if (d?.frame === 'zoned' || d?.frame === 'floating') {
    try {
      storedTzid = inheritableStoredTzid('DTSTART', starts[0]);
    } catch {
      return { reason: 'the time zone parameter on its start cannot be read' };
    }
  }
  if (d?.frame === 'zoned') {
    if (!isUsableTimezone(d.tzid!)) {
      return { reason: `its start's time zone "${describeUntrustedAt(d.tzid, ZONE_ECHO_LIMIT)}" is not one this server can resolve` };
    }
  }
  if (!d || !start || (d.frame === 'zoned' && storedTzid === undefined)) {
    return { reason: 'its start cannot be read' };
  }
  const overrideKeys: OccurrenceKey[] = [];
  for (const block of overrides) {
    const ids = parseAllICalProperties(block, 'RECURRENCE-ID');
    const boundary = ids.length === 1 ? findValueBoundary(ids[0]) : -1;
    if (boundary !== -1 && /;RANGE=/i.test(ids[0].slice(0, boundary))) {
      return { reason: 'an edited occurrence applies to a range of occurrences' };
    }
    const key = ids.length === 1 ? readKey(ids[0]) : undefined;
    if (!key || key.kind !== start.kind) {
      const valueAt = ids[0] === undefined ? -1 : findValueBoundary(ids[0]);
      const raw = valueAt === -1 ? '' : ` "${describeUntrustedAt(ids[0].slice(valueAt + 1), ZONE_ECHO_LIMIT)}"`;
      return { reason: `which occurrence an edited occurrence${raw} replaces cannot be read` };
    }
    overrideKeys.push(key);
  }
  // An EXDATE value list (RFC 5545 section 3.8.5.1) shares one parameter list; each value is read
  // in it. An unreadable one is skipped: this list only stops a duplicate being written.
  const exclusions: OccurrenceKey[] = [];
  for (const line of parseAllICalProperties(master, 'EXDATE')) {
    const boundary = findValueBoundary(line);
    if (boundary === -1) continue;
    for (const value of line.slice(boundary + 1).split(',')) {
      const key = readKey(`${line.slice(0, boundary)}:${value.trim()}`);
      if (key) exclusions.push(key);
    }
  }
  return {
    series: {
      frame: d.frame,
      value: d.value,
      storedTzid,
      zone: d.frame === 'zoned' ? d.tzid : undefined,
      start,
      overrides: overrideKeys,
      exclusions,
    },
  };
}
