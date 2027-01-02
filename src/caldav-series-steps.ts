import { describeDateProperty } from './caldav-date-frames.js';
import type { DatePropertyFrame } from './caldav-date-frames.js';
import { appliesToRange, startLineOf } from './caldav-occurrence-key.js';
import type { CalendarRecurrenceRule } from './caldav-types.js';
import { DATE_ONLY_EVENT_VALUE, nextDateOnly } from './caldav-window.js';
import { isUsableTimezone } from './caldav-zones.js';
import { resolveCalendarInstantMs } from './coerce.js';
import { hasRecurrenceId } from './ical-components.js';
import { formatICalDate } from './ical-dates.js';
import { parseICalDuration } from './ical-duration.js';
import { hasICalProperty, parseAllICalProperties, parseICalValue } from './ical-properties.js';
import { parseRecurrenceRule } from './ical-recurrence-rule.js';
import { endsBeforeStart, menuRuleProblem } from './recurrence-step.js';
import type { SeriesStart } from './recurrence-step.js';

// The widest offset from UTC any zone uses.
export const MAX_ZONE_OFFSET_MS = 14 * 60 * 60 * 1000;

/**
 * Whether a VEVENT has ended by `nowMs`, and its end instant where that can be placed. The end is
 * DTEND, else DTSTART plus DURATION, else DTSTART, or the day after a date-only one (RFC 5545
 * §3.6.1). A date or floating value is read in `configuredZone`. A wall clock in a zone ICU cannot
 * resolve (an Outlook name) has ended once it is more than the widest zone offset behind now; an
 * end that still cannot be judged counts as not ended.
 */
export function veventEnd(vevent: string, configuredZone: string, nowMs: number): { endMs?: number; ended: boolean } {
  // `zone` null: a TZID that cannot be resolved.
  const sideOf = (line: string) => {
    const d = describeDateProperty(line);
    const iso = formatICalDate(d.value) ?? d.value;
    const zone = d.frame === 'utc' ? 'UTC' : d.frame !== 'zoned' ? configuredZone
      : /[\x00-\x1F\x7F]/.test(d.tzid!) || !isUsableTimezone(d.tzid!) ? null : d.tzid!;
    return { iso, zone, zoned: d.frame === 'zoned' };
  };
  let end: { iso: string; zone: string | null } | undefined;
  const dtend = parseAllICalProperties(vevent, 'DTEND')[0];
  const dtstart = startLineOf(vevent);
  const start = dtstart === undefined ? undefined : sideOf(dtstart);
  if (dtend !== undefined) {
    end = sideOf(dtend);
  } else if (start !== undefined) {
    const duration = parseICalValue(vevent, 'DURATION')?.trim();
    if (duration) {
      const iso = parseICalDuration(duration, start.iso, start.zoned && start.zone !== null ? start.zone : undefined);
      end = iso === undefined ? undefined : { iso, zone: /Z$/.test(iso) ? 'UTC' : start.zone };
    } else {
      end = DATE_ONLY_EVENT_VALUE.test(start.iso) ? { iso: nextDateOnly(start.iso), zone: start.zone } : start;
    }
  }
  if (end === undefined) return { ended: false };
  // An end before the start (a backwards DTEND, a negative DURATION) is read as the start, as
  // respond's `eventEndMs` reads it.
  const latest = (a: number, b: number | undefined) => (b !== undefined && Number.isFinite(b) ? Math.max(a, b) : a);
  if (end.zone === null) {
    // Only a TZID'd date-time has no zone, so its iso is a wall clock with no Z.
    const wall = (side: { iso: string }) => Date.parse(`${side.iso}Z`);
    const wallMs = latest(wall(end), start?.zone === null ? wall(start) : undefined);
    return { ended: Number.isFinite(wallMs) && wallMs + MAX_ZONE_OFFSET_MS < nowMs };
  }
  const instant = (side: { iso: string; zone: string }) =>
    (/Z$/.test(side.iso) ? Date.parse(side.iso) : resolveCalendarInstantMs(side.iso, side.zone));
  const ms = latest(instant({ iso: end.iso, zone: end.zone }),
    start !== undefined && start.zone !== null ? instant({ iso: start.iso, zone: start.zone }) : undefined);
  return Number.isFinite(ms) ? { endMs: ms, ended: ms < nowMs } : { ended: false };
}

/** A series' DTSTART as the menu-rule stepper takes it. */
export function seriesStart(d: DatePropertyFrame): SeriesStart {
  return { start: (formatICalDate(d.value) ?? '').replace(/Z$/, ''), zone: d.frame === 'utc' ? 'UTC' : d.tzid };
}

export interface SteppableSeries {
  master: string;
  rule: CalendarRecurrenceRule;
  at: SeriesStart;
}

/**
 * A record's series block with its rule, when the menu-rule stepper can take it. Undefined for
 * anything else that repeats: a rule outside the menu, a second rule, extra dates, an exclusion
 * rule, an edited occurrence that applies to a range or repeats on its own, or a start that
 * cannot be read. `floatingZone` is the zone a floating or all-day series is read in.
 */
export function steppableSeries(vevents: string[], floatingZone: string): SteppableSeries | undefined {
  return seriesSteps(vevents, floatingZone).steppable;
}

/** `steppableSeries` and `ruleEnded` together, for reading every block of the record once. */
export function seriesSteps(vevents: string[], floatingZone: string): { steppable?: SteppableSeries; isEnded: boolean } {
  const series = seriesOfOneRule(vevents, floatingZone);
  return {
    steppable: series && !menuRuleProblem(series.rule, series.at) ? series : undefined,
    isEnded: series !== undefined && endsBeforeStart(series.rule, series.at),
  };
}

/** Whether a record is a series whose rule ends before its start, as a move of the start past that end leaves one. */
export function ruleEnded(vevents: string[], floatingZone: string): boolean {
  return seriesSteps(vevents, floatingZone).isEnded;
}

/** `steppableSeries` for any rule that can be read, one outside the menu included. */
function seriesOfOneRule(vevents: string[], floatingZone: string): SteppableSeries | undefined {
  const masters = vevents.filter(vevent => !hasRecurrenceId(vevent));
  const master = masters[0];
  if (masters.length !== 1 || vevents.some(vevent => hasICalProperty(vevent, 'RDATE') || hasICalProperty(vevent, 'EXRULE'))) return undefined;
  const reachesFurther = (vevent: string) => hasICalProperty(vevent, 'RRULE') || appliesToRange(vevent);
  if (vevents.some(vevent => vevent !== master && reachesFurther(vevent))) return undefined;

  const rules = parseAllICalProperties(master, 'RRULE');
  const startLine = parseAllICalProperties(master, 'DTSTART')[0];
  if (rules.length !== 1 || startLine === undefined) return undefined;
  const d = describeDateProperty(startLine);
  const { start, zone } = seriesStart(d);
  if (zone !== undefined && !isUsableTimezone(zone)) return undefined;
  const untilZone = zone ?? floatingZone;
  const rule = parseRecurrenceRule(parseICalValue(master, 'RRULE')?.trim() ?? '', untilZone, d.frame);
  return rule && { master, rule, at: { start, zone, untilZone } };
}
