import { DATE_ONLY_EVENT_VALUE } from './caldav-window.js';
import { isUsableTimezone, normalizeZoneForComparison, zoneNamesEqual } from './caldav-zones.js';
import { resolveCalendarInstantMs, zoneOffsetMsAt } from './coerce.js';
import { formatWallClockIso, plainClockIn, rollsOver, WALL_CLOCK_ISO_RE } from './ical-dates.js';

/**
 * THE DISPLAY RULE (#257), for every time a calendar tool shows: the instant as a plain
 * `YYYY-MM-DDTHH:MM:SS` on `zone`'s clock. A time in the second pass through an hour repeated
 * when daylight saving ends carries its offset, because a plain clock there reads as the first
 * pass. Where the local year falls outside 0001-9999, or that offset is not a whole minute (a
 * local-mean-time zone), the instant is given in UTC with `Z`. `zone` must be usable.
 */
export function displayInstant(ms: number, zone: string): string {
  const whole = Math.floor(ms / 1000) * 1000;
  const utc = `${formatWallClockIso(whole)}Z`;
  const clock = plainClockIn(whole, zone);
  if (clock === 'out-of-range') return utc;
  if (clock !== 'second-pass') return clock;
  const offsetMs = zoneOffsetMsAt(whole, zone);
  const wall = formatWallClockIso(whole + offsetMs);
  if (offsetMs % 60_000 !== 0) return utc;
  const minutes = Math.abs(offsetMs) / 60_000;
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${wall}${offsetMs < 0 ? '-' : '+'}${pad(Math.floor(minutes / 60))}:${pad(minutes % 60)}`;
}

// What one stored side of an event is written in, as `presentCalendarEvent` shows it. `self` is
// a value that names its own instant (`Z`) or has no time (date-only), or one this server cannot
// read, which is shown as it came. `unresolvedInstant` is an instant whose stored zone ICU
// cannot resolve: the calendar server resolved it, so only the zone's clock is unknown.
type DisplayFrame =
  | { kind: 'self' }
  | { kind: 'configured' }
  | { kind: 'floating' }
  | { kind: 'zoned'; name: string; zone: string }
  | { kind: 'unresolved'; name: string }
  | { kind: 'unresolvedInstant'; name: string };

/** `onZone`: see `ParsedCalendarEvent.startOnZone`. */
export function displayFrame(value: string, storedZone: string | null | undefined, configuredZone: string, onZone: boolean): DisplayFrame {
  const wallClock = WALL_CLOCK_ISO_RE.test(value);
  if (!wallClock && !(onZone && typeof storedZone === 'string' && !DATE_ONLY_EVENT_VALUE.test(value.trim()))) {
    return { kind: 'self' };
  }
  if (storedZone === null) return { kind: 'floating' };
  if (storedZone === undefined || zoneNamesEqual(storedZone, configuredZone)) return { kind: 'configured' };
  const zone = normalizeZoneForComparison(storedZone);
  if (isUsableTimezone(zone)) return { kind: 'zoned', name: storedZone, zone };
  return wallClock ? { kind: 'unresolved', name: storedZone } : { kind: 'unresolvedInstant', name: storedZone };
}

/** One side's shown value and, for a `zoned` frame, its clock in that zone. */
export function displaySide(value: string, frame: DisplayFrame, configuredZone: string): { shown: string; native?: string } {
  if (frame.kind === 'floating' || frame.kind === 'unresolved' || rollsOver(value)) return { shown: value };
  if (frame.kind === 'self' && DATE_ONLY_EVENT_VALUE.test(value.trim())) return { shown: value };
  const ms = resolveCalendarInstantMs(value, frame.kind === 'zoned' ? frame.zone : configuredZone);
  if (Number.isNaN(ms)) return { shown: value };
  const shown = displayInstant(ms, configuredZone);
  return frame.kind === 'zoned' ? { shown, native: displayInstant(ms, frame.zone) } : { shown };
}
