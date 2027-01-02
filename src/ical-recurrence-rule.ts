import { displayInstant } from './caldav-display-clock.js';
import type { CalendarRecurrenceRule } from './caldav-types.js';
import { DATE_ONLY_EVENT_VALUE, nextDay } from './caldav-window.js';
import { coerceStringArrayStrict, describeUntrusted, describeUntrustedAt, InvalidInputError, resolveCalendarInstantMs, ZONE_ECHO_LIMIT } from './coerce.js';
import { formatICalDate, icalUtc, rollsOver, validateAndFormatICalDate } from './ical-dates.js';
import type { DateFrame } from './ical-dates.js';
import { lastOccurrence, menuRuleProblem, SeriesTooLongError } from './recurrence-step.js';
import type { SeriesStart } from './recurrence-step.js';
import { MAX_SPAN_END_MS, MAX_VTIMEZONE_SPAN_DAYS } from './vtimezone.js';

export const RULE_WEEKDAYS: Record<string, string> = {
  SU: 'sunday', MO: 'monday', TU: 'tuesday', WE: 'wednesday', TH: 'thursday', FR: 'friday', SA: 'saturday',
};
const RULE_MONTHS = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];
const RULE_FREQUENCIES = new Set(['SECONDLY', 'MINUTELY', 'HOURLY', 'DAILY', 'WEEKLY', 'MONTHLY', 'YEARLY']);

function ruleOrdinal(n: number): string {
  const tens = n % 100;
  const suffix = tens >= 11 && tens <= 13 ? 'th' : ({ 1: 'st', 2: 'nd', 3: 'rd' } as Record<number, string>)[n % 10] ?? 'th';
  return `${n}${suffix}`;
}

/** A comma list of integers in `min..max`, each signed only when `signed`; undefined for any bad item. */
function ruleNumbers(value: string, min: number, max: number, signed: boolean): number[] | undefined {
  const out: number[] = [];
  for (const item of value.split(',')) {
    const m = /^([+-]?)(\d{1,3})$/.exec(item);
    if (!m || (m[1] !== '' && !signed)) return undefined;
    const n = Number(m[2]);
    if (n < min || n > max) return undefined;
    out.push(m[1] === '-' ? -n : n);
  }
  return out;
}

/**
 * An RRULE value as a read shows it (`CalendarRecurrenceRule`). Undefined for any rule this
 * cannot carry whole (a part RFC 5545 and RFC 7529 do not define, a bad value, a repeated part,
 * no FREQ, or both COUNT and UNTIL), which the read returns as stored instead.
 *
 * On an all-day series the date an UNTIL is written with is the last day, whatever time follows
 * it: the web app stores midnight UTC, which on the configured clock can be the day before.
 */
export function parseRecurrenceRule(text: string, configuredZone: string, frame: DateFrame): CalendarRecurrenceRule | undefined {
  const parts = new Map<string, string>();
  for (const part of text.split(';')) {
    // A part with no `=` has an empty value, which no part accepts; an empty name is unknown.
    const eq = part.indexOf('=');
    const name = (eq === -1 ? part : part.slice(0, eq)).toUpperCase();
    const value = eq === -1 ? '' : part.slice(eq + 1);
    if (parts.has(name)) return undefined;
    parts.set(name, value);
  }
  const frequency = parts.get('FREQ')?.toUpperCase() ?? '';
  if (!RULE_FREQUENCIES.has(frequency)) return undefined;
  if (parts.has('COUNT') && parts.has('UNTIL')) return undefined;

  const rule: CalendarRecurrenceRule = { frequency: frequency.toLowerCase() };
  const fields: Array<() => boolean> = [];
  const read = (name: string, apply: (value: string) => boolean) => {
    const value = parts.get(name);
    if (value !== undefined) fields.push(() => apply(value));
  };
  const positive = (value: string) => (/^\d{1,9}$/.test(value) && Number(value) >= 1 ? Number(value) : undefined);
  const list = (key: keyof CalendarRecurrenceRule, min: number, max: number, signed: boolean) => (value: string) => {
    const numbers = ruleNumbers(value, min, max, signed);
    if (numbers) (rule as unknown as Record<string, unknown>)[key] = numbers;
    return numbers !== undefined;
  };

  read('INTERVAL', (value) => {
    const n = positive(value);
    if (n !== undefined && n !== 1) rule.interval = n;
    return n !== undefined;
  });
  read('BYDAY', (value) => {
    const days: string[] = [];
    for (const item of value.split(',')) {
      const m = /^([+-]?)(\d{1,2})?(SU|MO|TU|WE|TH|FR|SA)$/i.exec(item);
      if (!m) return false;
      const day = RULE_WEEKDAYS[m[3].toUpperCase()];
      if (m[2] === undefined) {
        if (m[1] !== '') return false;
        days.push(day);
        continue;
      }
      const n = Number(m[2]);
      if (n < 1 || n > 53) return false;
      days.push(m[1] === '-' ? `${n === 1 ? 'last' : `${ruleOrdinal(n)}-last`} ${day}` : `${ruleOrdinal(n)} ${day}`);
    }
    rule.byDay = days;
    return true;
  });
  read('BYMONTH', (value) => {
    // Another calendar (RFC 7529) has its own months, up to 13, which a Gregorian name would misname.
    const gregorian = (parts.get('RSCALE') ?? 'GREGORIAN').toUpperCase() === 'GREGORIAN';
    const months: string[] = [];
    for (const item of value.split(',')) {
      const m = /^(\d{1,2})(L?)$/i.exec(item);
      const n = Number(m?.[1]);
      if (!m || n < 1 || n > (gregorian ? 12 : 13)) return false;
      months.push(`${gregorian ? RULE_MONTHS[n - 1] : String(n)}${m[2] ? ' (leap)' : ''}`);
    }
    rule.byMonth = months;
    return true;
  });
  read('BYMONTHDAY', list('byMonthDay', 1, 31, true));
  read('BYYEARDAY', list('byYearDay', 1, 366, true));
  read('BYWEEKNO', list('byWeekNo', 1, 53, true));
  read('BYHOUR', list('byHour', 0, 23, false));
  read('BYMINUTE', list('byMinute', 0, 59, false));
  read('BYSECOND', list('bySecond', 0, 60, false));
  read('BYSETPOS', list('bySetPosition', 1, 366, true));
  read('COUNT', (value) => {
    const n = positive(value);
    if (n !== undefined) rule.count = n;
    return n !== undefined;
  });
  read('UNTIL', (value) => {
    if (!/^\d{8}(T\d{6}Z?)?$/i.test(value)) return false;
    const iso = formatICalDate(value.toUpperCase());
    if (iso === undefined || rollsOver(iso) || Number.isNaN(Date.parse(iso.endsWith('Z') || iso.length === 10 ? iso : `${iso}Z`))) return false;
    // A floating series' end is a moment on its own clock, which is stored with a Z all the same (measured, #146).
    rule.until = frame === 'date' ? iso.slice(0, 10) : frame === 'floating' ? iso.replace(/Z$/, '') : iso.endsWith('Z') ? displayInstant(Date.parse(iso), configuredZone) : iso;
    return true;
  });
  read('WKST', (value) => {
    const day = RULE_WEEKDAYS[value.toUpperCase()];
    if (day !== undefined && day !== 'monday') rule.firstDayOfWeek = day;
    return day !== undefined;
  });
  read('RSCALE', (value) => {
    if (!/^[A-Za-z0-9-]+$/.test(value)) return false;
    rule.rscale = value.toLowerCase();
    return true;
  });
  read('SKIP', (value) => {
    if (!/^(OMIT|BACKWARD|FORWARD)$/i.test(value)) return false;
    rule.skip = value.toLowerCase();
    return true;
  });

  const known = new Set(['FREQ', 'INTERVAL', 'BYDAY', 'BYMONTH', 'BYMONTHDAY', 'BYYEARDAY', 'BYWEEKNO', 'BYHOUR', 'BYMINUTE',
    'BYSECOND', 'BYSETPOS', 'COUNT', 'UNTIL', 'WKST', 'RSCALE', 'SKIP']);
  if ([...parts.keys()].some(name => !known.has(name))) return undefined;
  return fields.every(apply => apply()) ? rule : undefined;
}

/**
 * The `recurrenceRule` parameter as an object, or undefined when it was not passed: a blank string
 * is not a rule, as for `reminders`. A null part reads as left out. Spellings are settled here and
 * the values are otherwise not checked: `recurrenceRuleLine` does that, against the start.
 */
export function coerceRecurrenceRule(value: unknown): CalendarRecurrenceRule | undefined {
  if (value === undefined || value === null) return undefined;
  const shapeError = () => new InvalidInputError('recurrenceRule must be an object such as {"frequency": "weekly", "byDay": ["monday"], "count": 10}.');
  let raw: unknown = value;
  if (typeof value === 'string') {
    if (!value.trim()) return undefined;
    try { raw = JSON.parse(value); } catch { throw shapeError(); }
  }
  if (typeof raw !== 'object' || raw === null || Array.isArray(raw)) throw shapeError();

  const rule: Record<string, unknown> = Object.fromEntries(Object.entries(raw).filter(([, part]) => part !== null));
  if (typeof rule.frequency === 'string') rule.frequency = rule.frequency.trim().toLowerCase();
  if (rule.until !== undefined) rule.until = coerceRuleUntil(rule.until);
  for (const part of ['interval', 'count']) {
    const text = rule[part];
    if (typeof text === 'string' && /^\d+$/.test(text.trim())) rule[part] = Number(text);
  }
  rule.byDay = coerceStringArrayStrict(rule.byDay, 'recurrenceRule.byDay')?.map(day => day.toLowerCase());
  return rule as unknown as CalendarRecurrenceRule;
}

/** `until` in the spellings `start` takes, as a date, a plain clock or a `Z` instant. */
function coerceRuleUntil(value: unknown): string {
  try {
    return formatICalDate(validateAndFormatICalDate(value as string, 'recurrenceRule.until'))!;
  } catch (err) {
    throw new InvalidInputError(`${(err as Error).message}. Pass a date (2027-06-30) or a time spelled 2027-06-30T09:00:00, 2027-06-30T09:00:00Z or 2027-06-30T09:00:00+10:00.`);
  }
}

// The largest interval `parseRecurrenceRule` reads back.
const MAX_RULE_INTERVAL = 999_999_999;
const WRITABLE_RULE_PARTS = new Set(['frequency', 'interval', 'byDay', 'count', 'until']);

/**
 * The RRULE line, unfolded, for a rule a caller passed on a series starting at `at`, as the Fastmail
 * web app writes the same choice (docs/fastmail-action-availability.md, "Authoring the rest of the
 * repeat menu"). `at.untilZone` is the zone a plain clock in `until` is read in, the one a read
 * shows it on. Throws an `InvalidInputError` naming the part for a rule the app's menu cannot make,
 * and `SeriesTooLongError` for one that ends more than a time zone definition's span away, though
 * an all-day or floating series needs no definition (#146).
 */
export function recurrenceRuleLine(rule: CalendarRecurrenceRule, at: SeriesStart): string {
  const fault = menuRuleProblem(rule, at);
  if (fault && fault.part !== 'start' && !WRITABLE_RULE_PARTS.has(fault.part)) {
    throw new InvalidInputError(`recurrenceRule "${describeUntrusted(fault.part)}" is not supported. A new series takes frequency, interval, byDay, and count or until.`);
  }
  if (fault) {
    // The weekday is the one in the series' zone, where the date can differ from the one a read shows.
    const clock = fault.part === 'byDay' && at.zone !== undefined && /\bthe start\b/.test(fault.problem)
      ? `, a ${Object.values(RULE_WEEKDAYS)[new Date(at.start.slice(0, 10)).getUTCDay()]} on the clock of "${describeUntrustedAt(at.zone, ZONE_ECHO_LIMIT)}"` : '';
    throw new InvalidInputError(`${fault.part === 'start' ? 'start' : `recurrenceRule.${fault.part}`} ${fault.problem}${clock}.`);
  }
  const { frequency, interval = 1, byDay, count, until } = rule;
  if (interval > MAX_RULE_INTERVAL) throw new InvalidInputError(`recurrenceRule.interval must be at most ${MAX_RULE_INTERVAL}.`);

  const last = lastOccurrence(rule, at);
  const dayMs = (iso: string) => Date.parse(iso.slice(0, 10));
  const longestMs = dayMs(at.start) + MAX_VTIMEZONE_SPAN_DAYS * 24 * 60 * 60 * 1000;
  if (last.kind === 'limit' || (last.kind === 'last' && dayMs(last.start) > longestMs)) {
    throw new SeriesTooLongError(longestMs >= MAX_SPAN_END_MS ? 'year' : 'span');
  }

  const parts = [`FREQ=${frequency.toUpperCase()}`];
  if (interval > 1) parts.push(`INTERVAL=${interval}`);
  // The one day a weekly rule always holds is the start's own, which the app leaves to the start.
  if (byDay && (frequency === 'monthly' || new Set(byDay).size > 1)) parts.push(`BYDAY=${byDayValue(byDay)}`);
  if (count !== undefined) parts.push(`COUNT=${count}`);
  if (until !== undefined) parts.push(`UNTIL=${ruleUntilValue(until, at)}`);
  return `RRULE:${parts.join(';')}`;
}

/** BYDAY's value for a menu rule's `byDay`: weekdays in the order of the week, or the one ordinal weekday of a monthly rule. */
export function byDayValue(byDay: string[]): string {
  const codeOf = (day: string) => Object.keys(RULE_WEEKDAYS).find(code => RULE_WEEKDAYS[code] === day)!;
  const [ordinal, day] = byDay[0].split(' ');
  if (day !== undefined) return `${ordinal === 'last' ? -1 : ordinal[0]}${codeOf(day)}`;
  return ['monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday'].filter(name => byDay.includes(name)).map(codeOf).join(',');
}

const REPEAT_UNIT: Record<string, string> = { daily: 'days', weekly: 'weeks', monthly: 'months', yearly: 'years' };

/** How often a menu rule repeats and on which days, in words that follow "repeats"; its end is not part of it. */
export function ruleInWords({ frequency, interval = 1, byDay }: CalendarRecurrenceRule): string {
  const every = interval === 1 ? frequency : `every ${interval} ${REPEAT_UNIT[frequency]}`;
  const days = [...new Set(byDay)].map(day => day.replace(/[a-z]+$/, name => name[0].toUpperCase() + name.slice(1)));
  const listed = days.length > 1 ? `${days.slice(0, -1).join(', ')} and ${days.at(-1)}` : days[0];
  return `${every}${listed === undefined ? '' : ` on ${frequency === 'monthly' ? 'the ' : ''}${listed}`}`;
}

/** UNTIL's value for an `until` that `menuRuleProblem` has accepted for this start. */
export function ruleUntilValue(until: string, at: SeriesStart): string {
  const compact = (iso: string) => iso.replace(/[-:]/g, '');
  if (DATE_ONLY_EVENT_VALUE.test(at.start)) return `${compact(until)}T000000Z`;
  const wholeDay = DATE_ONLY_EVENT_VALUE.test(until);
  // A floating series ends on its own clock, written with a Z as the web app writes it.
  if (at.zone === undefined) return `${compact(until)}${wholeDay ? 'T235959' : ''}Z`;
  let ms: number;
  if (wholeDay) {
    // Counted back from the next day, since the last hour of a day can come twice.
    const next = nextDay(until);
    ms = next === undefined ? resolveCalendarInstantMs(`${until}T23:59:59`, at.zone) : resolveCalendarInstantMs(next, at.zone) - 1000;
  } else {
    ms = resolveCalendarInstantMs(until, at.untilZone ?? at.zone);
  }
  if (ms >= MAX_SPAN_END_MS) throw new SeriesTooLongError('year');
  return icalUtc(ms);
}
