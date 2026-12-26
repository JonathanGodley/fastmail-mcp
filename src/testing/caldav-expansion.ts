// The calendar server's expansion of a stored repeating event, for tests whose stub server must
// list occurrences. Test-only, and in src/testing/ for the reasons given in mock-calls.ts.

import { resolveCalendarInstantMs } from '../coerce.js';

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

/**
 * The expansion in the form Fastmail's was measured in: UTC values, no rule, and a RECURRENCE-ID
 * on every block but an unedited first instance. `starts` are the rule's own occurrences. As in
 * the Cyrus source, one thing stands at any instant: an edited block replaces whatever started
 * there, and empties the start it was moved from.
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
  // A date alone excludes nothing from a timed series (measured).
  for (const line of series.filter(l => l.startsWith('EXDATE') && (day || !isDate(valueOf(l))))) at.set(instant(line), undefined);
  for (const source of blocks.filter(b => property(b, 'RECURRENCE-ID'))) {
    const names = instant(property(source, 'RECURRENCE-ID')!);
    const start = instant(property(source, 'DTSTART')!);
    if (start !== names) at.set(names, undefined);
    at.set(start, { source, names });
  }
  return [...at].sort(([a], [b]) => a - b).flatMap(([start, shown]) => {
    if (!shown) return [];
    const { source, names } = shown;
    if (start >= to || start + length(source) <= from) return [];
    const ownDay = isDate(valueOf(property(source, 'DTSTART')!));
    const rest = without(source, 'DTSTART', 'DTEND', 'DURATION', 'RRULE', 'EXDATE', 'RECURRENCE-ID').slice(1);
    // Measured for this block alone, whose clock with no zone comes back written as UTC (probe of 25 December 2026).
    const end = property(source, 'SHOW-WITHOUT-TIME') ? `DURATION:PT${length(source) / 1000}S` : show('DTEND', start + length(source), ownDay);
    return [['BEGIN:VEVENT', show('DTSTART', start, ownDay), end,
      ...(source !== series || names !== instant(startLine) ? [show('RECURRENCE-ID', names, day)] : []), ...rest]];
  });
}
