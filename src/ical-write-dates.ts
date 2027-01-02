import { displayInstant } from './caldav-display-clock.js';
import { zoneNamesEqual } from './caldav-zones.js';
import { describeUntrustedAt, echoCallerText, etcGmtOffsetNote, InvalidInputError, resolveCalendarInstantMs, ZONE_ECHO_LIMIT } from './coerce.js';
import { formatICalDate, icalUtc, plainClockIn, validateAndFormatICalDate, YEAR_RANGE } from './ical-dates.js';
import { foldICalLine } from './ical-fold.js';
import { sideOf } from './ical-zone-params.js';

// Where a freshly written TZID came from (#157), so a frame-mismatch error does not name a zone
// the caller never wrote:
//   - 'caller' - the caller passed `timeZone` on this call.
//   - 'stored' - the event's existing TZID, which the value was converted into.
//   - 'default' - the configured zone, applied because the call named none.
//   - 'configured' - the configured zone, where an update writes a UTC event although the
//     call's `timeZone` said how to read the value (#257).
export type TzidSource = 'caller' | 'stored' | 'default' | 'configured';

/**
 * Where a start/end is written (#257): a named zone, with `tzid` the spelling written on the line
 * and `zone` the name it is converted with; a floating clock; or UTC.
 */
export type WriteTarget =
  | { kind: 'zone'; tzid: string; zone: string; source: TzidSource }
  | { kind: 'floating' }
  | { kind: 'utc' };

export interface FormattedDateProperty {
  line: string;
  /** Where the zone the value is on the clock of came from. */
  tzidSource?: TzidSource;
  /** The instant written, for a timed value not kept as the clock it was given as. */
  ms?: number;
  /** The value named its own instant: a `Z`/offset input, or a stored `Z` side being rewritten. */
  namesInstant?: boolean;
  /**
   * The instant falls in the second pass through an hour repeated in the target zone, where no
   * plain clock names it; `line` is then provisionally written in UTC (see `settleSecondPass`).
   */
  secondPass?: boolean;
  /**
   * The caller's value as given; for one read into an instant, that instant by the display rule
   * and its zone; and for a clock the read zone skips, where it was moved to.
   */
  input?: string;
  readAs?: string;
  moved?: string;
  /** For a skipped clock written in the zone it was read in: the line that keeps it, and `moved` for that, which a repeating event takes. */
  asGiven?: { line: string; moved: string };
}

/**
 * Format a start/end input into the property line written (#257):
 * 1. date-only → `VALUE=DATE`, untouched by any zone;
 * 2. a plain clock with `readZone` null → kept as given, floating (a floating event, no `timeZone`);
 * 3. otherwise the value is read into an instant (a plain clock on `readZone`'s clock, a `Z`/offset
 *    as itself) and written as that instant's clock in `target`, so a clock skipped when daylight
 *    saving starts is written as the clock it resolved to, never as given.
 *
 * The form is decided from validateAndFormatICalDate's serialized value, never by re-reading
 * the input, so the two cannot disagree about what the caller wrote.
 */
export function formatDateTimeProperty(
  propName: 'DTSTART' | 'DTEND',
  value: string,
  target: WriteTarget,
  readZone: string | null,
  configuredZone: string,
  lineEnding: string,
): FormattedDateProperty {
  const serialized = validateAndFormatICalDate(value, sideOf(propName));
  const fold = (line: string) => foldICalLine(line, lineEnding);

  if (/^\d{8}$/.test(serialized)) {
    return { line: fold(`${propName};VALUE=DATE:${serialized}`), input: value };
  }
  const namesInstant = serialized.endsWith('Z');
  if (!namesInstant && readZone === null) {
    return { line: fold(`${propName}:${serialized}`), input: value };
  }
  const ms = resolveCalendarInstantMs(formatICalDate(serialized), readZone ?? 'UTC');
  const readAs = `${displayInstant(ms, configuredZone)} in time zone "${configuredZone}"${etcGmtOffsetNote(configuredZone)}`;
  const read: Pick<FormattedDateProperty, 'ms' | 'namesInstant' | 'input' | 'readAs' | 'moved' | 'asGiven'> = { ms, namesInstant, input: value, readAs };
  if (!namesInstant && readZone !== null) {
    const clockRead = plainClockIn(ms, readZone);
    if (clockRead !== 'second-pass' && clockRead !== 'out-of-range' && clockRead !== formatICalDate(serialized)) {
      const skipped = `no such clock in time zone "${readZone}"${etcGmtOffsetNote(readZone)}, which skips it when daylight saving starts, so it`;
      read.moved = `${skipped} was moved forward to ${clockRead} there`;
      if (target.kind === 'zone' && zoneNamesEqual(target.zone, readZone)) {
        read.asGiven = { line: fold(`${propName};TZID=${target.tzid}:${serialized}`), moved: `${skipped} falls at ${clockRead} there` };
      }
    }
  }
  if (target.kind === 'utc') return { line: fold(`${propName}:${icalUtc(ms)}`), ...read };

  const zone = target.kind === 'zone' ? target.zone : configuredZone;
  const clock = plainClockIn(ms, zone);
  if (clock === 'out-of-range') {
    throw new InvalidInputError(
      `${sideOf(propName)} falls outside years 0001-9999 on the clock of zone "${describeUntrustedAt(zone, ZONE_ECHO_LIMIT)}" it is written in; ${YEAR_RANGE} (got: "${echoCallerText(value)}")`,
    );
  }
  const tzidSource = target.kind === 'zone' ? target.source : undefined;
  if (clock === 'second-pass') return { line: fold(`${propName}:${icalUtc(ms)}`), secondPass: true, tzidSource, ...read };
  // Interpolated unescaped: a caller zone is ICU's canonical spelling, and a stored TZID passed
  // `inheritableStoredTzid`, so neither can carry `:`, `"`, CR or LF.
  const value8601 = clock.replace(/[-:]/g, '');
  return target.kind === 'zone'
    ? { line: fold(`${propName};TZID=${target.tzid}:${value8601}`), tzidSource, ...read }
    : { line: fold(`${propName}:${value8601}`), ...read };
}

/**
 * A pair in which a side has no plain clock in its zone (#257). Written in UTC on both sides when
 * every value names its own instant, or a stored UTC side being rewritten is the one with no
 * clock; refused otherwise, since a plain clock beside a UTC value is two forms. `others` are
 * stored sides left as they are: `true` for one stored in UTC.
 */
export function settleSecondPass(
  sides: Array<{ label: 'start' | 'end'; propName: 'DTSTART' | 'DTEND'; formatted: FormattedDateProperty; rewritten?: boolean; zone?: string }>,
  othersStoredUtc: boolean[],
  zoneOf: (label: 'start' | 'end') => string,
  lineEnding: string,
): void {
  const stranded = sides.find(s => s.formatted.secondPass);
  if (!stranded) return;
  const allInstants = sides.every(s => s.formatted.namesInstant) && othersStoredUtc.every(Boolean);
  if (allInstants || sides.some(s => s.rewritten && s.formatted.secondPass)) {
    for (const s of sides) {
      s.formatted = { ...s.formatted, line: foldICalLine(`${s.propName}:${icalUtc(s.formatted.ms!)}`, lineEnding), tzidSource: undefined, secondPass: undefined };
    }
    return;
  }
  const zone = zoneOf(stranded.label);
  throw new InvalidInputError(
    `${stranded.label} "${echoCallerText(stranded.formatted.input ?? '')}", read as ${stranded.formatted.readAs}, falls in the second pass ` +
    `through the hour repeated when daylight saving ends in zone "${describeUntrustedAt(zone, ZONE_ECHO_LIMIT)}"${etcGmtOffsetNote(zone)}, ` +
    'so no clock in that zone names it. Pass start and end with no Z or offset and with a timeZone whose clock does (e.g. "UTC"), or both with Z or a UTC offset, which are then written in UTC.',
  );
}
