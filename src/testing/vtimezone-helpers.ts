// Shared by vtimezone-generate.test.ts and vtimezone-yearly-rule.test.ts. Test-only, and in
// src/testing/ for the reasons given in mock-calls.ts.

import { unfold } from './vtimezone-text.js';

export function utc(iso: string): number {
  return Date.parse(iso);
}

interface ParsedObservance {
  kind: string;
  dtstart: string;
  from: string;
  to: string;
  name: string;
}

/** Every STANDARD/DAYLIGHT sub-component in a generated block, in order. */
export function observances(block: string): ParsedObservance[] {
  const result: ParsedObservance[] = [];
  let current: Partial<ParsedObservance> | null = null;
  for (const line of unfold(block)) {
    if (line === 'BEGIN:STANDARD' || line === 'BEGIN:DAYLIGHT') {
      current = { kind: line.slice('BEGIN:'.length) };
    } else if (current) {
      if (line.startsWith('DTSTART:')) current.dtstart = line.slice('DTSTART:'.length);
      else if (line.startsWith('TZOFFSETFROM:')) current.from = line.slice('TZOFFSETFROM:'.length);
      else if (line.startsWith('TZOFFSETTO:')) current.to = line.slice('TZOFFSETTO:'.length);
      else if (line.startsWith('TZNAME:')) current.name = line.slice('TZNAME:'.length);
      else if (line === 'END:STANDARD' || line === 'END:DAYLIGHT') {
        result.push(current as ParsedObservance);
        current = null;
      }
    }
  }
  return result;
}
