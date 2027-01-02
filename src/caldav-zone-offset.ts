import { occurrenceSeriesRefusal } from './caldav-occurrence-resolve.js';
import type { ProvenOccurrence } from './caldav-occurrence-resolve.js';
import type { EventWriteAction } from './caldav-write-scope.js';
import { zoneNamesEqual } from './caldav-zones.js';
import { describeUntrustedAt, ZONE_ECHO_LIMIT, zoneOffsetMsAt } from './coerce.js';
import { unfoldedICalLines } from './ical-content-lines.js';
import { findValueBoundary } from './ical-line.js';
import { hasICalProperty, parseAllICalProperties, parseICalValue } from './ical-properties.js';
import { extractVTimezoneBlocks } from './ical-vtimezone.js';

/**
 * Refuses a write to one occurrence that could mail, where the stored definition of the series'
 * zone does not have the offset the write goes by: the server could then change another occurrence,
 * which a write that mails no one finds out afterwards and undoes.
 */
export function refuseContradictedZone(icalData: string, { series, resolved }: ProvenOccurrence, action: EventWriteAction, title: string, whom = 'its guests'): void {
  if (series.zone === undefined || resolved.target.kind !== 'instant' || definitionHasOffset(icalData, series.zone, resolved.target.ms)) return;
  throw occurrenceSeriesRefusal(action, title, `the time zone definition stored on it does not agree with "${describeUntrustedAt(series.zone, ZONE_ECHO_LIMIT)}", so the calendar server could take the change for another occurrence and mail ${whom} about that`
    + (action === 'respond' ? '' : '. With notify: false it is made, checked, and undone if it went wrong'));
}

/** Whether every stored definition of the series' time zone gives, at `ms`, the offset this server reads it at; true where none is stored. */
function definitionHasOffset(icalData: string, zone: string, ms: number): boolean {
  const lines = icalData.split(/\r?\n/);
  return extractVTimezoneBlocks(lines).filter(b => zoneNamesEqual(b.tzid, zone))
    .every(({ start, end }) => definitionOffsetMs(unfoldedICalLines(lines.slice(start, end + 1).join('\n')).join('\n'), ms) === zoneOffsetMsAt(ms, zone));
}

/** The offset a time zone definition gives at `ms`: that of its last change by then. Undefined where one of its changes cannot be placed, two at that moment differ, or a part states its start or an offset twice or leaves a change out. */
export function definitionOffsetMs(definition: string, ms: number): number | undefined {
  let latest: { atMs: number; offsetMs: number | undefined } | undefined;
  for (const part of definition.split(/^BEGIN:(?:STANDARD|DAYLIGHT)[ \t]*$/im).slice(1)) {
    const isStatedTwice = ['TZOFFSETFROM', 'TZOFFSETTO', 'DTSTART'].some(name => parseAllICalProperties(part, name).length > 1);
    if (isStatedTwice || hasICalProperty(part, 'EXDATE')) return undefined;
    const [from, to] = ['TZOFFSETFROM', 'TZOFFSETTO'].map(name => utcOffsetMs(parseICalValue(part, name)));
    if (from === undefined || to === undefined) return undefined;
    const clockMs = (value: string | undefined) => {
      const m = /^(\d{4})(\d{2})(\d{2})T(\d{2})(\d{2})(\d{2})$/.exec(value?.trim() ?? '');
      return m ? Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +m[6]) : NaN;
    };
    const startMs = clockMs(parseICalValue(part, 'DTSTART'));
    const listed = parseAllICalProperties(part, 'RDATE').flatMap(line => line.slice(findValueBoundary(line) + 1).split(',')).map(clockMs);
    const rules = parseAllICalProperties(part, 'RRULE');
    const ruled = rules.map(line => lastYearlyChange(line.slice(findValueBoundary(line) + 1), startMs, from, ms));
    if ([startMs, ...listed].some(Number.isNaN) || rules.length > 1 || ruled.includes('unknown')) return undefined;
    for (const clock of [startMs, ...listed, ...ruled as Array<number | undefined>]) {
      if (clock === undefined || clock - from > ms || (latest && clock - from < latest.atMs)) continue;
      const isContradicted = latest?.atMs === clock - from && latest.offsetMs !== to;
      latest = { atMs: clock - from, offsetMs: isContradicted ? undefined : to };
    }
  }
  return latest?.offsetMs;
}

function utcOffsetMs(value: string | undefined): number | undefined {
  const m = /^([+-])(\d{2})(\d{2})(\d{2})?$/.exec(value?.trim() ?? '');
  return m ? (m[1] === '-' ? -1 : 1) * (+m[2] * 3600 + +m[3] * 60 + +(m[4] ?? 0)) * 1000 : undefined;
}

/**
 * The last change by `ms` that a definition's yearly rule makes, as its clock before the change
 * read as UTC; undefined for none. `unknown` for a rule that is not one day of one month a year.
 */
function lastYearlyChange(rule: string, startMs: number, fromMs: number, ms: number): number | undefined | 'unknown' {
  const parts = new Map(rule.trim().toUpperCase().split(';').map(part => part.split('=') as [string, string]));
  const day = /^([+-]?[1-5])?(SU|MO|TU|WE|TH|FR|SA)$/.exec(parts.get('BYDAY') ?? '');
  const monthDays = parts.get('BYMONTHDAY')?.split(',').map(Number);
  const month = Number(parts.get('BYMONTH'));
  const until = /^(\d{4})(\d{2})(\d{2})(?:T(\d{2})(\d{2})(\d{2})(Z)?)?$/.exec(parts.get('UNTIL') ?? '');
  const isRead = parts.get('FREQ') === 'YEARLY' && (parts.get('INTERVAL') ?? '1') === '1' && month >= 1 && month <= 12
    && (day ? day[1] !== undefined || monthDays !== undefined : !parts.has('BYDAY') && monthDays?.length === 1)
    && (monthDays ?? []).every(n => n >= 1 && n <= 31) && (until !== null || !parts.has('UNTIL'))
    && [...parts.keys()].every(name => ['FREQ', 'INTERVAL', 'BYMONTH', 'BYDAY', 'BYMONTHDAY', 'UNTIL', 'WKST'].includes(name));
  if (!isRead) return 'unknown';
  const untilMs = !until ? Infinity
    : until[4] === undefined ? Date.UTC(+until[1], +until[2] - 1, +until[3] + 1) - 1 - fromMs
      : Date.UTC(+until[1], +until[2] - 1, +until[3], +until[4], +until[5], +until[6]) - (until[7] ? 0 : fromMs);
  const limitMs = Math.min(ms, untilMs) + fromMs;
  const nth = Number(day?.[1] ?? 0);
  for (let year = new Date(limitMs).getUTCFullYear(); year >= new Date(startMs).getUTCFullYear(); year--) {
    const length = new Date(Date.UTC(year, month, 0)).getUTCDate();
    const days = Array.from({ length }, (_, i) => i + 1).filter(d => (!monthDays || monthDays.includes(d))
      && (!day || new Date(Date.UTC(year, month - 1, d)).getUTCDay() === ['SU', 'MO', 'TU', 'WE', 'TH', 'FR', 'SA'].indexOf(day[2]))
      && (nth === 0 || nth === (nth > 0 ? Math.ceil(d / 7) : -Math.ceil((length - d + 1) / 7))));
    const changes = days.map(d => Date.UTC(year, month - 1, d) + (startMs % 86_400_000 + 86_400_000) % 86_400_000).filter(at => at >= startMs && at <= limitMs);
    if (changes.length > 0) return Math.max(...changes);
  }
  return undefined;
}
