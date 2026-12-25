// Reads a time zone definition from its text alone, sharing nothing with the generator, so a test
// can hold what was written against the runtime's own offsets.

import assert from 'node:assert/strict';
import { zoneOffsetMsAt } from '../coerce.js';

const DAY_MS = 24 * 60 * 60 * 1000;
const WEEKDAYS = ['SU', 'MO', 'TU', 'WE', 'TH', 'FR', 'SA'];

/** Unfold RFC 5545 continuation lines back into one logical line each. */
export function unfold(block: string): string[] {
  return block.split(/\r?\n/).reduce<string[]>((lines, raw) => {
    if (raw.startsWith(' ') && lines.length > 0) lines[lines.length - 1] += raw.slice(1);
    else lines.push(raw);
    return lines;
  }, []);
}

const offsetMs = (text: string) => {
  const [, sign, h, m, s] = /^([+-])(\d\d)(\d\d)(\d\d)?$/.exec(text)!;
  return (sign === '-' ? -1 : 1) * (Number(h) * 3600 + Number(m) * 60 + Number(s ?? 0)) * 1000;
};
export const clockMs = (text: string) => Date.parse(text.replace(/^(....)(..)(..T..)(..)(..)$/, '$1-$2-$3:$4:$5Z'));

/**
 * What a definition says, read from its text alone: every change up to `toMs`, each date its
 * rule allows found by trying every day of the month.
 */
export function changesWritten(definition: string, toMs: number): Array<{ ms: number; from: number; to: number }> {
  const changes: Array<{ ms: number; from: number; to: number }> = [];
  for (const [, body] of unfold(definition).join('\n').matchAll(/BEGIN:(?:STANDARD|DAYLIGHT)\n([^]*?)\nEND:/g)) {
    const of = (name: string) => new RegExp(`^${name}:(.*)$`, 'm').exec(body)?.[1];
    const [start, from, to] = [clockMs(of('DTSTART')!), offsetMs(of('TZOFFSETFROM')!), offsetMs(of('TZOFFSETTO')!)];
    changes.push({ ms: start - from, from, to });
    const rule = of('RRULE');
    if (!rule) continue;
    const parts = Object.fromEntries(rule.split(';').map(part => part.split('=')));
    const { FREQ, BYMONTH, BYDAY, BYMONTHDAY, ...other } = parts;
    assert.deepEqual([FREQ, other], ['YEARLY', {}]);
    const [, nth, weekday] = /^(-?\d)?(..)$/.exec(BYDAY)!;
    assert.notEqual(nth === undefined, BYMONTHDAY === undefined, rule);
    for (let year = new Date(start).getUTCFullYear(); year <= new Date(toMs).getUTCFullYear() + 1; year++) {
      const length = new Date(Date.UTC(year, Number(BYMONTH), 0)).getUTCDate();
      const days = Array.from({ length }, (_, i) => i + 1)
        .filter(d => WEEKDAYS[new Date(Date.UTC(year, Number(BYMONTH) - 1, d)).getUTCDay()] === weekday);
      const day = nth ? days.at(Number(nth) < 0 ? Number(nth) : Number(nth) - 1)! : days.find(d => BYMONTHDAY.split(',').includes(String(d)))!;
      const ms = Date.UTC(year, Number(BYMONTH) - 1, day) + start % DAY_MS;
      // RFC 5545 counts DTSTART as the first; a rule that misses it would add a change.
      if (year === new Date(start).getUTCFullYear()) assert.equal(ms, start, rule);
      else changes.push({ ms: ms - from, from, to });
    }
  }
  return changes.sort((a, b) => a.ms - b.ms);
}

/** The first instant, from the definition's first change to `toMs`, where it and the runtime disagree. */
export function firstWrong(zone: string, definition: string, toMs: number): string | undefined {
  const changes = changesWritten(definition, toMs);
  const samples: number[] = [];
  for (let ms = changes[0].ms; ms < toMs; ms += 7 * DAY_MS) samples.push(ms);
  for (const { ms } of changes) samples.push(ms - 1000, ms);
  let next = 0;
  const wrong = samples.filter(ms => ms >= changes[0].ms && ms <= toMs).sort((a, b) => a - b).find(ms => {
    while (next < changes.length && changes[next].ms <= ms) next++;
    return changes[next - 1].to !== zoneOffsetMsAt(ms, zone);
  });
  return wrong === undefined ? undefined : new Date(wrong).toISOString();
}
