// The calendar server's expansion of a stored repeating event, for tests whose stub server must
// list occurrences. Test-only, and in src/testing/ for the reasons given in mock-calls.ts.

import { resolveCalendarInstantMs, zoneOffsetMsAt } from '../coerce.js';

export const without = (block: string[], ...starts: string[]) => block.filter(line => !starts.some(start => line.startsWith(start)));

export const property = (block: string[], name: string) => block.find(line => new RegExp(`^${name}[;:]`).test(line));
export const valueOf = (line: string) => line.slice(line.lastIndexOf(':') + 1);
export const isDate = (value: string) => /^\d{8}$/.test(value);
export const stamp = (ms: number) => new Date(ms).toISOString().replace(/[-:]|\.\d{3}/g, '');
export function instant(line: string): number {
  const v = valueOf(line);
  const zone = v.endsWith('Z') ? 'UTC' : /TZID=([^:;]+)/.exec(line)?.[1] ?? 'UTC';
  const iso = `${v.slice(0, 4)}-${v.slice(4, 6)}-${v.slice(6, 8)}T${isDate(v) ? '00:00:00' : `${v.slice(9, 11)}:${v.slice(11, 13)}:${v.slice(13, 15)}`}`;
  return resolveCalendarInstantMs(iso, isDate(v) ? 'UTC' : zone);
}
export const length = (block: string[]) => {
  const end = property(block, 'DTEND');
  if (end) return instant(end) - instant(property(block, 'DTSTART')!);
  const line = property(block, 'DURATION');
  if (!line) return isDate(valueOf(property(block, 'DTSTART')!)) ? 86_400_000 : 0;
  const week = /^DURATION:P(\d+)W$/.exec(line);
  if (week) return Number(week[1]) * 7 * 86_400_000;
  const [, days, hours, minutes, seconds] = /^DURATION:P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?)?$/.exec(line)!;
  return ((Number(days ?? 0) * 24 + Number(hours ?? 0)) * 3600 + Number(minutes ?? 0) * 60 + Number(seconds ?? 0)) * 1000;
};
export function eventBlocks(data: string): string[][] {
  const lines = data.replace(/\r\n[ \t]/g, '').split('\r\n');
  const blocks: string[][] = [];
  lines.forEach((line, i) => { if (line === 'BEGIN:VEVENT') blocks.push(lines.slice(i, lines.indexOf('END:VEVENT', i) + 1)); });
  return blocks;
}

/** Whether an edited block's start has the digits of its name, one of the two having no zone. */
function hasDigitsOfName(edited: string[]): boolean {
  const lines = ['DTSTART', 'RECURRENCE-ID'].map(name => property(edited, name)!);
  return lines.some(line => !line.includes(';TZID=')) && valueOf(lines[0]) === valueOf(lines[1]);
}

/**
 * The expansion in the form Fastmail's was measured in: UTC values, no rule or extra dates, and a RECURRENCE-ID
 * on every block but an unedited first instance. `starts` are the rule's own occurrences. As in
 * the Cyrus source, one thing stands at any instant: an edited block replaces whatever started
 * there, and empties the start it was moved from. One whose start has the digits of its name empties
 * nothing where either of the two has no zone: the series' own stays listed beside it
 * (docs/fastmail-action-availability.md, "One occurrence on floating time"). In a series with no zone that is
 * measured for Sydney and New York: both in a range that holds both, and either alone in one that
 * holds only its moment. For any other zone it is derived from the Cyrus source. An end in the second
 * pass of an hour that comes twice is given in the first, as a length of less than nothing where that is before the start
 * (docs/fastmail-action-availability.md, "An occurrence in an hour that comes twice").
 */
export function expand(data: string, starts: string[], from: number, to: number): string[][] {
  const blocks = eventBlocks(data);
  const series = blocks.find(b => !property(b, 'RECURRENCE-ID'))!;
  const startLine = property(series, 'DTSTART')!;
  const params = startLine.slice(0, startLine.lastIndexOf(':')).replace('DTSTART', '');
  const day = isDate(valueOf(startLine));
  const show = (name: string, ms: number, ofDay: boolean) => (ofDay ? `${name};VALUE=DATE:${stamp(ms).slice(0, 8)}` : `${name}:${stamp(ms)}`);

  const at = new Map<number, { source: string[]; names: number } | undefined>();
  for (const value of starts) at.set(instant(`X${params}:${value}`), { source: series, names: instant(`X${params}:${value}`) });
  // A date alone excludes nothing from a timed series (probe of 25 December 2026).
  for (const line of series.filter(l => l.startsWith('EXDATE') && (day || !isDate(valueOf(l))))) at.set(instant(line), undefined);
  for (const source of blocks.filter(b => property(b, 'RECURRENCE-ID'))) {
    const names = instant(property(source, 'RECURRENCE-ID')!);
    const start = instant(property(source, 'DTSTART')!);
    if (start !== names && !hasDigitsOfName(source)) at.set(names, undefined);
    at.set(start, { source, names });
  }
  return [...at].sort(([a], [b]) => a - b).flatMap(([start, shown]) => {
    if (!shown) return [];
    const { source, names } = shown;
    if (start >= to || start + length(source) <= from) return [];
    const ownDay = isDate(valueOf(property(source, 'DTSTART')!));
    // A reminder's own lines come back as stored, a DURATION among them (probe of 28 December 2026).
    let inReminder = false;
    const rest = source.slice(1).filter((line) => {
      if (/^(BEGIN|END):VALARM$/.test(line)) inReminder = line.startsWith('BEGIN');
      return inReminder || without([line], 'DTSTART', 'DTEND', 'DURATION', 'RRULE', 'RDATE', 'EXDATE', 'RECURRENCE-ID').length > 0;
    });
    const zone = /TZID=([^:;]+)/.exec(property(source, 'DTSTART')!)?.[1];
    const endMs = start + length(source);
    const clock = stamp(endMs + (zone === undefined || ownDay ? 0 : zoneOffsetMsAt(endMs, zone))).slice(0, -1);
    const given = zone === undefined || ownDay ? endMs : instant(`X;TZID=${zone}:${clock}`);
    const seconds = (given - start) / 1000;
    const sign = seconds < 0 ? '-' : '';
    // Measured for this block alone, whose clock with no zone comes back written as UTC (probe of 25 December 2026).
    const isLength = property(source, 'SHOW-WITHOUT-TIME') !== undefined || (given !== endMs && property(source, 'DURATION') !== undefined);
    const end = isLength ? `DURATION:${sign}PT${Math.abs(seconds)}S` : show('DTEND', given, ownDay);
    return [['BEGIN:VEVENT', show('DTSTART', start, ownDay), end,
      ...(source !== series || names !== instant(startLine) ? [show('RECURRENCE-ID', names, day)] : []), ...rest]];
  });
}
