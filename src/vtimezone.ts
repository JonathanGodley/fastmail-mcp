// Generates a VTIMEZONE component (RFC 5545 §3.6.5) for an IANA zone, from Node's own ICU
// timezone data, so `caldav-client.ts` can attach one to every `TZID` it writes (#166). This
// server has no timezone database of its own; the offsets below all come from `Intl` through
// `zoneOffsetMsAt`.
//
// Where the zone follows one yearly rule across the event's span, it writes the block the Fastmail
// web app stores (measured 2026-12-25, #146): a part per change with a yearly RRULE, or one part
// for a zone that keeps one offset. The app's LAST-MODIFIED is the stamp of its server's zone data
// and is left out. Elsewhere it emits one explicit, RRULE-free observance per offset change inside
// the span, plus the observance already in force when the span starts. Either way the block
// resolves to the zone's offset for every instant the event touches.

import { zoneOffsetMsAt, InvalidInputError, utcMsFromComponents, canonicalZoneName } from './coerce.js';
import { foldICalLine } from './ical-fold.js';

const SECOND_MS = 1000;
const DAY_MS = 24 * 60 * 60 * 1000;

// At least a year (366 days, so a leap year is covered): wide enough that the observance in
// force at the start of the span is findable even for a zone whose transitions are six months
// apart, narrow enough that a day-by-day scan over it stays cheap.
const LOOKBACK_MS = 366 * DAY_MS;

// The earliest lookback start allowed, one day INTO year 1 so that rendering it as local wall
// time in a zone behind UTC cannot land in year 0, where `pad`'s 4-digit year prints a
// negative number (`pad(-1, 4)` is "00-1"); RFC 5545 has no year-0 or negative-year DATE-TIME.
// Refused rather than clamped: a clamped lookback would misreport which observance was "in
// force" at a window start that never really existed.
const MIN_LOOKBACK_START_MS = utcMsFromComponents(1, 1, 2, 0, 0, 0);

// The longest span this generator will compute. Both findTransitions (one sample per day) and
// a listed definition (one observance per transition found) are linear in the span, and nothing
// else bounds it: the caller controls it, up to validateAndFormatICalDate's own year-9999
// ceiling. A century (100 366-day years, this file's own leap-safe unit) costs 150 to 300 ms the
// first time a zone is asked for, and 201 observances or more where they are listed (Node 26,
// December 2026); the reachable ceiling, a DTEND in year 9999, is about 80 times that, ~16000
// observances and a 1.64 MB payload when listed — unacceptable on a
// single-threaded stdio server, for a PUT the server rejects on size anyway. The span is bounded
// here, rather than the observance count or the output size, because it is the only one of the
// three known before the cost of finding out is paid.
export const MAX_VTIMEZONE_SPAN_DAYS = 36600;

// The latest instant a span may end at (exclusive): RFC 5545's DATE-TIME form is a fixed 4-digit
// year, and TZUNTIL's own stamp would print a 5-digit one the moment spanEndUtcMs reaches year
// 10000, which no downstream parser can read back as a valid year. Refused outright rather than
// clamped: a clamped TZUNTIL would misreport the span this actually generated for. This ceiling
// only guards TZUNTIL, which is stamped in UTC; an observance's own DTSTART is the transition
// onset written in the OLD offset, so a zone ahead of UTC could in principle still print a
// 5-digit DTSTART year from a transition in the last ~14 hours of 9999 UTC even though TZUNTIL
// stayed under this bound. That depends on tzdata actually carrying such a transition: none of
// the 418 zones in Node 25.2.1's ICU 77.1 / tz 2025b has one in the final 48 hours of year 9999,
// so this is a live gap only if a future tzdata release adds one — worth rechecking if it ever
// does, on whatever Node/ICU/tz build is current then.
export const MAX_SPAN_END_MS = utcMsFromComponents(10000, 1, 1, 0, 0, 0);

interface Transition {
  utcMs: number;
  fromOffsetMs: number;
  toOffsetMs: number;
}

interface Observance {
  /** The transition instant this observance begins at (or the lookback boundary, for the
   * observance already in force with nothing earlier examined). */
  onsetUtcMs: number;
  fromOffsetMs: number;
  toOffsetMs: number;
}

/**
 * Every offset change `zone` makes between `fromMs` and `toMs`, in chronological order.
 *
 * Sampled once a day: no IANA zone has ever changed offset twice within 24 hours, so a change
 * between two day-apart samples can only have one transition behind it. Coarse only in WHERE it
 * looks — each change found is then refined to the exact SECOND by `bisectTransition`.
 *
 * A real calendar event's own span is often under a day, unlike the day-spaced sampling grid: the
 * day-stepping loop below never samples inside a sub-day span, so the tail check's one last
 * comparison against `toMs` is what catches a transition in it.
 *
 * `fromMs` and `toMs` are floored to a whole second, and every sample stays on that grid
 * (`DAY_MS` is a whole number of seconds), which is `bisectTransition`'s precondition.
 *
 * Requires `fromMs <= toMs`, unchecked: an inverted span silently returns no transitions, and
 * cannot occur because `generateVTimezone`'s two callers pass `Math.min`/`Math.max` of their instants.
 */
function scanTransitions(zone: string, fromMs: number, toMs: number): Transition[] {
  const transitions: Transition[] = [];
  const to = Math.floor(toMs / SECOND_MS) * SECOND_MS;
  let prevMs = Math.floor(fromMs / SECOND_MS) * SECOND_MS;
  let prevOffsetMs = zoneOffsetMsAt(prevMs, zone);
  for (let t = prevMs + DAY_MS; t <= to; t += DAY_MS) {
    const offsetMs = zoneOffsetMsAt(t, zone);
    if (offsetMs !== prevOffsetMs) {
      transitions.push({ utcMs: bisectTransition(zone, prevMs, t, prevOffsetMs), fromOffsetMs: prevOffsetMs, toOffsetMs: offsetMs });
      prevOffsetMs = offsetMs;
    }
    prevMs = t;
  }
  if (prevMs < to) {
    const offsetMs = zoneOffsetMsAt(to, zone);
    if (offsetMs !== prevOffsetMs) {
      transitions.push({ utcMs: bisectTransition(zone, prevMs, to, prevOffsetMs), fromOffsetMs: prevOffsetMs, toOffsetMs: offsetMs });
    }
  }
  return transitions;
}

// Each zone's changes by UTC year, since one definition reads the same years several times over and
// the next event in the zone reads them again. Emptied when full: a caller can name any zone and
// year, and a century in one zone is about a hundred entries.
const YEAR_CACHE_LIMIT = 20_000;
const yearTransitionsCache = new Map<string, Transition[]>();

/** What `scanTransitions` finds, read a whole UTC year at a time. */
// Exported for its own test coverage; every real caller goes through `generateVTimezone`.
export function findTransitions(zone: string, fromMs: number, toMs: number): Transition[] {
  const canonical = canonicalZoneName(zone);
  const transitions: Transition[] = [];
  const lastYear = new Date(toMs).getUTCFullYear();
  // A change on the first second of a year belongs to the year before it.
  for (let year = new Date(fromMs).getUTCFullYear(); year <= lastYear; year++) {
    const key = `${year} ${canonical}`;
    let inYear = yearTransitionsCache.get(key);
    if (inYear === undefined) {
      inYear = scanTransitions(zone, utcMsFromComponents(year, 1, 1, 0, 0, 0), utcMsFromComponents(year + 1, 1, 1, 0, 0, 0));
      if (yearTransitionsCache.size >= YEAR_CACHE_LIMIT) yearTransitionsCache.clear();
      yearTransitionsCache.set(key, inYear);
    }
    transitions.push(...inYear.filter(t => t.utcMs > fromMs && t.utcMs <= toMs));
  }
  return transitions;
}

/**
 * The exact second `zone` moves away from `lowOffsetMs`, somewhere in `(lowMs, highMs]`. `lowMs`
 * is known to still be at `lowOffsetMs`, `highMs` is known not to be, and (per `findTransitions`)
 * there is exactly one transition between them — so ordinary bisection on the step function
 * `zoneOffsetMsAt` finds the boundary exactly.
 *
 * Bisection stays on WHOLE-SECOND instants: `zoneOffsetMsAt` resolves to whole seconds
 * internally, and every real IANA transition lands on one, so a finer probe buys nothing.
 * Precondition: both bounds must be whole-second, checked at entry rather than trusted, since a
 * fractional bound either returns a silent sub-second result or, for a gap strictly between 1
 * and 2 seconds, stalls the loop. Whole-second bounds make `highSec - lowSec` strictly decrease
 * each pass, so the loop needs no iteration bound.
 */
// Exported for its own test coverage; every real caller goes through generateVTimezone -> findTransitions.
export function bisectTransition(zone: string, lowMs: number, highMs: number, lowOffsetMs: number): number {
  if (lowMs % SECOND_MS !== 0 || highMs % SECOND_MS !== 0) {
    throw new Error('Timezone transition bisection requires whole-second bounds.');
  }
  let lowSec = lowMs / SECOND_MS;
  let highSec = highMs / SECOND_MS;
  while (highSec - lowSec > 1) {
    const midSec = lowSec + Math.floor((highSec - lowSec) / 2);
    if (zoneOffsetMsAt(midSec * SECOND_MS, zone) === lowOffsetMs) lowSec = midSec;
    else highSec = midSec;
  }
  return highSec * SECOND_MS;
}

/**
 * One offset change that comes every year: on the `weekday` (0 is Sunday) that falls in the seven
 * days from `firstDay` of `month` (1 to 12), at `wallSecond` seconds past midnight on the clock
 * running until then.
 */
export interface YearlyChange {
  month: number;
  weekday: number;
  firstDay: number;
  wallSecond: number;
  fromOffsetMs: number;
  toOffsetMs: number;
}

/** What a zone does over a span: one offset throughout, or the same two changes every year. */
export type ZoneRule = { offsetMs: number; changes?: undefined } | { changes: [YearlyChange, YearlyChange] };

// Within 12 years a date falls on every weekday, so a yearly change shows its whole seven days.
const RULE_SIGHT_MS = 12 * LOOKBACK_MS;

/**
 * The rule `zone` follows across the span, or null where its changes there are not the same two
 * every year. The years after the span are read too: they show the rule of a span too short to
 * hold a year's changes, and tell apart rules that agree inside it. One that stops holding after
 * the span still answers for it.
 */
export function yearlyZoneRule(zone: string, spanStartUtcMs: number, spanEndUtcMs: number): ZoneRule | null {
  const sightMs = spanEndUtcMs + RULE_SIGHT_MS;
  const seen = findTransitions(zone, spanStartUtcMs, sightMs);
  if (seen.length === 0) return { offsetMs: zoneOffsetMsAt(spanStartUtcMs, zone) };
  const inSpan = seen.filter(t => t.utcMs <= spanEndUtcMs).length;
  for (let count = seen.length; count >= inSpan; count--) {
    const toMs = count === seen.length ? sightMs : seen[count].utcMs - SECOND_MS;
    const changes = yearlyChangesOf(seen.slice(0, count), spanStartUtcMs, toMs);
    if (changes) return { changes };
  }
  return null;
}

/** The two yearly changes that give exactly `transitions` between `fromMs` and `toMs`, or null. */
function yearlyChangesOf(transitions: Transition[], fromMs: number, toMs: number): [YearlyChange, YearlyChange] | null {
  if (transitions.length < 2) return null;
  const first = yearlyChangeOf(transitions.filter((_, i) => i % 2 === 0));
  const second = yearlyChangeOf(transitions.filter((_, i) => i % 2 === 1));
  if (!first || !second || first.fromOffsetMs !== second.toOffsetMs) return null;

  const given = yearlyOnsets([first, second], new Date(fromMs).getUTCFullYear() - 1, new Date(toMs).getUTCFullYear() + 1)
    .filter(o => o.utcMs > fromMs && o.utcMs <= toMs);
  const same = given.length === transitions.length &&
    given.every((o, i) => o.utcMs === transitions[i].utcMs && o.toOffsetMs === transitions[i].toOffsetMs);
  return same ? [first, second] : null;
}

/** The day the last seven of `month` start on in a common year, so the last week of a leap February fits no rule. */
function lastWeekStart(month: number): number {
  return new Date(Date.UTC(2001, month, 0)).getUTCDate() - 6;
}

/** The yearly change every one of `transitions` is an instance of, or null. */
function yearlyChangeOf(transitions: Transition[]): YearlyChange | null {
  const { fromOffsetMs, toOffsetMs } = transitions[0];
  const clocks = transitions.map(t => new Date(t.utcMs + fromOffsetMs));
  const month = clocks[0].getUTCMonth() + 1;
  const days = clocks.map(c => c.getUTCDate());
  const lastWeek = lastWeekStart(month);
  const earliest = Math.max(1, Math.max(...days) - 6);
  const latest = Math.min(lastWeek, Math.min(...days));
  if (earliest > latest) return null;
  // Too few years to show all seven days: take the first to fourth, or the last, of its weekday.
  const firstDay = [1, 8, 15, 22, lastWeek].find(day => day >= earliest && day <= latest) ?? earliest;
  const wallSecond = clocks[0].getUTCHours() * 3600 + clocks[0].getUTCMinutes() * 60 + clocks[0].getUTCSeconds();
  return { month, weekday: clocks[0].getUTCDay(), firstDay, wallSecond, fromOffsetMs, toOffsetMs };
}

type YearlyOnset = Transition & { change: YearlyChange };

/** Every onset of `changes` in the years from `fromYear` to `toYear`, in chronological order. */
function yearlyOnsets(changes: YearlyChange[], fromYear: number, toYear: number): YearlyOnset[] {
  const onsets: YearlyOnset[] = [];
  for (let year = fromYear; year <= toYear; year++) {
    for (const change of changes) {
      const firstMs = utcMsFromComponents(year, change.month, change.firstDay, 0, 0, 0);
      const daysOn = (change.weekday - new Date(firstMs).getUTCDay() + 7) % 7;
      const { fromOffsetMs, toOffsetMs } = change;
      onsets.push({ utcMs: firstMs + daysOn * DAY_MS + change.wallSecond * SECOND_MS - fromOffsetMs, fromOffsetMs, toOffsetMs, change });
    }
  }
  return onsets.sort((a, b) => a.utcMs - b.utcMs);
}

// How far back a rule is followed. The century keeps an event in a far year from a scan of all the
// years before it.
const RULE_START_YEAR = 1970;
const RULE_WALK_YEARS = 100;

/**
 * The first onset of each change in the run that reaches `spanStartUtcMs` with no other change by
 * the runtime in between, so the two parts together hold from the earlier of them on. The web app
 * dates each part by its own history: its London summer part starts in 1981 and its winter one in
 * 1996, which gives the winters between an hour too much. Null where the run does not reach back
 * to a change before the span.
 */
function firstOnsets(zone: string, changes: YearlyChange[], spanStartUtcMs: number): [YearlyOnset, YearlyOnset] | null {
  const startYear = new Date(spanStartUtcMs).getUTCFullYear();
  const onsets = yearlyOnsets(changes, Math.max(RULE_START_YEAR, startYear - RULE_WALK_YEARS), startYear + 1);
  let first: number | null = null;
  let clearTo = spanStartUtcMs;
  for (let i = onsets.filter(o => o.utcMs <= spanStartUtcMs).length - 1; i >= 0; i--) {
    const { utcMs, fromOffsetMs, toOffsetMs } = onsets[i];
    const real = zoneOffsetMsAt(utcMs - SECOND_MS, zone) === fromOffsetMs && zoneOffsetMsAt(utcMs, zone) === toOffsetMs;
    if (!real || findTransitions(zone, utcMs, clearTo).length > 0) break;
    first = i;
    clearTo = utcMs - SECOND_MS;
  }
  return first === null ? null : [onsets[first], onsets[first + 1]];
}

const RULE_WEEKDAY_CODES = ['SU', 'MO', 'TU', 'WE', 'TH', 'FR', 'SA'];

/** The yearly RRULE of `change`, with the day spelled as the web app's definitions spell it. */
function yearlyRuleLine({ month, weekday, firstDay }: YearlyChange): string {
  const day = RULE_WEEKDAY_CODES[weekday];
  const which = firstDay % 7 === 1 && firstDay < 29 ? `BYDAY=${(firstDay + 6) / 7}${day}`
    : firstDay === lastWeekStart(month) ? `BYDAY=-1${day}`
      : `BYMONTHDAY=${[0, 1, 2, 3, 4, 5, 6].map(n => firstDay + n).join(',')};BYDAY=${day}`;
  return `RRULE:FREQ=YEARLY;BYMONTH=${month};${which}`;
}

/** The lines of a definition by rule, or null where the span has none that covers it. */
function ruleLines(zone: string, spanStartUtcMs: number, spanEndUtcMs: number, endless: boolean): string[] | null {
  const rule = yearlyZoneRule(zone, spanStartUtcMs, spanEndUtcMs);
  if (rule === null) return null;
  const head = ['BEGIN:VTIMEZONE', `TZID:${zone}`, `X-LIC-LOCATION:${zone}`, ...(endless ? [] : [`TZUNTIL:${toUtcStamp(spanEndUtcMs)}`])];
  const part = (t: Transition, change?: YearlyChange) => {
    const kind = t.toOffsetMs > t.fromOffsetMs ? 'DAYLIGHT' : 'STANDARD';
    return [
      `BEGIN:${kind}`,
      `TZNAME:${zoneAbbreviation(zone, t.utcMs)}`,
      `TZOFFSETFROM:${formatOffset(t.fromOffsetMs)}`,
      `TZOFFSETTO:${formatOffset(t.toOffsetMs)}`,
      `DTSTART:${localWallClockString(t.utcMs, t.fromOffsetMs)}`,
      ...(change ? [yearlyRuleLine(change)] : []),
      `END:${kind}`,
    ];
  };
  if (rule.changes) {
    const onsets = firstOnsets(zone, rule.changes, spanStartUtcMs);
    return onsets && [...head, ...onsets.flatMap(o => part(o, o.change)), 'END:VTIMEZONE'];
  }
  // A clock ahead of UTC can already be in the year 10000, which has no four-digit spelling.
  if (spanStartUtcMs + rule.offsetMs >= MAX_SPAN_END_MS) return null;
  return [...head, ...part({ utcMs: spanStartUtcMs, fromOffsetMs: rule.offsetMs, toOffsetMs: rule.offsetMs }), 'END:VTIMEZONE'];
}

function pad(n: number, width = 2): string {
  return String(n).padStart(width, '0');
}

/** A UTC offset as RFC 5545's `utc-offset` (§3.3.14): `+HHMM`, seconds appended only when the
 * offset itself carries them (real for some pre-modern zones; the ABNF allows it). */
function formatOffset(offsetMs: number): string {
  const sign = offsetMs < 0 ? '-' : '+';
  const totalSeconds = Math.round(Math.abs(offsetMs) / 1000);
  const hh = Math.floor(totalSeconds / 3600);
  const mm = Math.floor((totalSeconds % 3600) / 60);
  const ss = totalSeconds % 60;
  return ss === 0 ? `${sign}${pad(hh)}${pad(mm)}` : `${sign}${pad(hh)}${pad(mm)}${pad(ss)}`;
}

/** The wall-clock reading `utcMs` has when shifted by `offsetMs`, as an unfolded local
 * DATE-TIME (`YYYYMMDDTHHMMSS`) — the shift-then-read-UTC-components trick every wall-clock
 * conversion in `coerce.ts` uses, in the opposite direction from `zoneOffsetMsAt`. */
function localWallClockString(utcMs: number, offsetMs: number): string {
  const d = new Date(utcMs + offsetMs);
  return `${pad(d.getUTCFullYear(), 4)}${pad(d.getUTCMonth() + 1)}${pad(d.getUTCDate())}` +
    `T${pad(d.getUTCHours())}${pad(d.getUTCMinutes())}${pad(d.getUTCSeconds())}`;
}

/** `utcMs` as an RFC 5545 UTC DATE-TIME (`YYYYMMDDTHHMMSSZ`). */
function toUtcStamp(utcMs: number): string {
  const d = new Date(utcMs);
  return `${pad(d.getUTCFullYear(), 4)}${pad(d.getUTCMonth() + 1)}${pad(d.getUTCDate())}` +
    `T${pad(d.getUTCHours())}${pad(d.getUTCMinutes())}${pad(d.getUTCSeconds())}Z`;
}

// ICU gives a zone's abbreviation only in a locale of the region that uses it, and `GMT+11` in the
// others. Asked in this order; the first is the one whose `GMT+11` is written when none has one.
const ABBREVIATION_LOCALES = ['en-US', 'en-AU', 'en-GB', 'en-HK', 'en-IN', 'en-IE', 'en-ZA', 'en-NZ', 'en-CA'];

const abbreviationFormatterCache = new Map<string, Intl.DateTimeFormat[]>();

/** How many zones have formatters cached. */
export function abbreviationFormatterCacheSize(): number {
  return abbreviationFormatterCache.size;
}

/** `zone`'s abbreviation at `utcMs` (`AEDT`), or its offset (`GMT-3`) where ICU has none in
 * English: the `TZNAME` value. The formatters are cached per canonical zone, as `zoneOffsetMsAt`'s
 * are, and a locale is asked only once those before it had no abbreviation.
 *
 * The key is canonical but the formatters are built from the first spelling looked up, and ICU
 * names some aliases differently (`Etc/Greenwich` is `GMT`, its canonical `UTC` is `UTC`), so
 * TZNAME follows whichever alias came first in this process. Accepted: the offsets are
 * identical, and TZNAME is descriptive only (RFC 5545 section 3.8.3.2). */
function zoneAbbreviation(zone: string, utcMs: number): string {
  const key = canonicalZoneName(zone);
  let formatters = abbreviationFormatterCache.get(key);
  if (formatters === undefined) abbreviationFormatterCache.set(key, formatters = []);
  let fallback: string | undefined;
  for (const [i, locale] of ABBREVIATION_LOCALES.entries()) {
    formatters[i] ??= new Intl.DateTimeFormat(locale, { timeZone: zone, timeZoneName: 'short' });
    const name = formatters[i].formatToParts(new Date(utcMs)).find(p => p.type === 'timeZoneName')?.value;
    if (name !== undefined && /^[A-Za-z]+$/.test(name)) return name;
    fallback ??= name;
  }
  return fallback ?? zone;
}

/**
 * Generate a `VTIMEZONE` component for `zone`, valid across `[spanStartUtcMs, spanEndUtcMs]`
 * (the event's own start and end, as UTC instants) — folded content lines joined by
 * `lineEnding`, `BEGIN:VTIMEZONE` through `END:VTIMEZONE` inclusive.
 *
 * `endless` is for an event that never ends, whose span is only as far as the zone is checked: a
 * definition by rule then has no `TZUNTIL`, as the web app writes one. One that lists its changes
 * keeps it, since it does run out.
 *
 * What follows is the list, written where `ruleLines` finds no rule. One observance covers the
 * instant the span starts at, found by scanning backwards over a lookback of a year plus a day: a zone
 * with no transition anywhere in that lookback is
 * fixed-offset for this purpose, and that observance's `DTSTART` is then the lookback boundary
 * itself (there being no real onset in range to report). Every further offset change up to
 * `spanEndUtcMs` gets its own observance. `TZOFFSETFROM`/`TZOFFSETTO` are exact per observance;
 * `TZNAME` is whatever ICU calls the zone at that observance's onset. Per RFC 5545 §3.6.5, an
 * observance's `DTSTART` is the transition instant read in the OLD (`TZOFFSETFROM`) offset — the
 * wall clock reading immediately before the jump, e.g. Sydney's `20261004T020000` immediately
 * before the local clock skips to 3am.
 *
 * The higher of two offsets is `DAYLIGHT` only when some transition in range is actually seen
 * FALLING BACK from it to the lower one — DST advances the clock and later reverts, in every
 * hemisphere, so this holds regardless of which side of the equator `zone` is on. A permanent
 * one-way step (Asia/Pyongyang's 2018 move to +09:00, Europe/Moscow's 2011 move to +04:00)
 * touches exactly two offsets the same way a DST cycle does but never reverts, so it stays
 * `STANDARD` throughout. A zone with only one offset in range is `STANDARD` outright.
 *
 * `TZUNTIL` (RFC 7808 §7.1) is `spanEndUtcMs`, in either form, but for the `endless` one above.
 */
export function generateVTimezone(
  zone: string,
  spanStartUtcMsInput: number,
  spanEndUtcMsInput: number,
  lineEnding: string = '\r\n',
  endless: boolean = false,
): string {
  // Floored to a whole second: `spanDays` and the lookback boundary are plain arithmetic on
  // these, bypassing `zoneOffsetMsAt`'s own floor, so this keeps `DTSTART`/`TZUNTIL` and the
  // lookback boundary on the whole-second grid `findTransitions` samples.
  const spanStartUtcMs = Math.floor(spanStartUtcMsInput / SECOND_MS) * SECOND_MS;
  const spanEndUtcMs = Math.floor(spanEndUtcMsInput / SECOND_MS) * SECOND_MS;
  const lookbackStartMs = spanStartUtcMs - LOOKBACK_MS;
  if (lookbackStartMs < MIN_LOOKBACK_START_MS) {
    throw new InvalidInputError(
      'Cannot write a time zone definition this far back: the event must start on or after 3 January of year 2 (UTC).'
    );
  }
  const spanDays = Math.ceil((spanEndUtcMs - spanStartUtcMs) / DAY_MS);
  if (spanDays > MAX_VTIMEZONE_SPAN_DAYS) {
    throw new InvalidInputError(
      `Event spans ${spanDays} days; a time zone definition can cover at most ${MAX_VTIMEZONE_SPAN_DAYS} days. Shorten the event.`
    );
  }
  if (spanEndUtcMs >= MAX_SPAN_END_MS) {
    throw new InvalidInputError(
      'Cannot write a time zone definition this far ahead: the event must end before year 10000 (UTC).'
    );
  }
  const fold = (lines: string[]) => lines.map(l => foldICalLine(l, lineEnding)).join(lineEnding);
  const byRule = ruleLines(zone, spanStartUtcMs, spanEndUtcMs, endless);
  if (byRule) return fold(byRule);

  const priorTransitions = findTransitions(zone, lookbackStartMs, spanStartUtcMs);

  let initial: Observance;
  if (priorTransitions.length > 0) {
    const onset = priorTransitions[priorTransitions.length - 1];
    initial = { onsetUtcMs: onset.utcMs, fromOffsetMs: onset.fromOffsetMs, toOffsetMs: onset.toOffsetMs };
  } else {
    const offsetMs = zoneOffsetMsAt(lookbackStartMs, zone);
    initial = { onsetUtcMs: lookbackStartMs, fromOffsetMs: offsetMs, toOffsetMs: offsetMs };
  }

  const spanTransitions = findTransitions(zone, spanStartUtcMs, spanEndUtcMs);
  const observances: Observance[] = [
    initial,
    ...spanTransitions.map(t => ({ onsetUtcMs: t.utcMs, fromOffsetMs: t.fromOffsetMs, toOffsetMs: t.toOffsetMs })),
  ];

  // Both offsets of every observance, not just what it changes TO: a span with a single
  // observance (no transition inside it) still has a `fromOffsetMs` inherited from whatever
  // observance preceded it — a Sydney span sitting entirely inside daylight saving carries only
  // one observance, `to: +1100`, but its `from: +1000` is what makes the +1000/+1100 PAIR
  // visible at all.
  const distinctOffsets = Array.from(new Set(observances.flatMap(o => [o.fromOffsetMs, o.toOffsetMs])));
  const lowerOffsetMs = distinctOffsets.length > 1 ? Math.min(...distinctOffsets) : null;
  const higherOffsetMs = distinctOffsets.length > 1 ? Math.max(...distinctOffsets) : null;
  // Two known limits, both labelling-only — every offset's own value stays exact either way: a
  // zone's first-ever DST season reads as STANDARD, because the reversion it will eventually make
  // has not happened yet inside this lookback/span window; and with three or more distinct
  // offsets in range, this only looks for a reversion to the LOWEST one, so a reversion to a
  // middle offset is not counted as "returned". The two come from the same min/max pair: since
  // `higherOffsetMs` is always the maximum, a genuinely-daylight MIDDLE offset can never be
  // labelled DAYLIGHT either, even where a reversion from it is seen.
  const seenReturnToLower = higherOffsetMs !== null && [...priorTransitions, ...spanTransitions].some(
    t => t.fromOffsetMs === higherOffsetMs && t.toOffsetMs === lowerOffsetMs,
  );
  const daylightOffsetMs = seenReturnToLower ? higherOffsetMs : null;

  const lines: string[] = ['BEGIN:VTIMEZONE', `TZID:${zone}`, `TZUNTIL:${toUtcStamp(spanEndUtcMs)}`];
  for (const obs of observances) {
    const kind = obs.toOffsetMs === daylightOffsetMs ? 'DAYLIGHT' : 'STANDARD';
    lines.push(
      `BEGIN:${kind}`,
      `DTSTART:${localWallClockString(obs.onsetUtcMs, obs.fromOffsetMs)}`,
      `TZOFFSETFROM:${formatOffset(obs.fromOffsetMs)}`,
      `TZOFFSETTO:${formatOffset(obs.toOffsetMs)}`,
      `TZNAME:${zoneAbbreviation(zone, obs.onsetUtcMs)}`,
      `END:${kind}`,
    );
  }
  lines.push('END:VTIMEZONE');

  return fold(lines);
}
