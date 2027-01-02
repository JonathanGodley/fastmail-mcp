import { foldICalLine } from './ical-fold.js';
import { findValueBoundary } from './ical-line.js';
import { parseAllICalProperties, parseICalValue, replaceICalProperty } from './ical-properties.js';

const MAX_ICAL_INTEGER = 2_147_483_647;

/**
 * One above the highest SEQUENCE on any of `blocks`, or undefined where that is not a number the
 * property can hold, or a stored one is not: a write refuses rather than replace such a value.
 */
export function raisedSequence(blocks: string[]): number | undefined {
  const stored = blocks.map((block) => {
    const lines = parseAllICalProperties(block, 'SEQUENCE');
    const value = parseICalValue(block, 'SEQUENCE')?.trim() ?? '';
    return lines.length === 0 ? 0 : lines.length === 1 && /^\+?\d+$/.test(value) ? Number(value) : NaN;
  });
  const next = 1 + Math.max(...stored);
  return next <= MAX_ICAL_INTEGER ? next : undefined;
}

/** `block` with its SEQUENCE set to `sequence`, the line's parameters kept, and the line itself where it already says that. */
export function withSequence(block: string, sequence: number, lineEnding: string): string {
  const line = parseAllICalProperties(block, 'SEQUENCE')[0];
  if (Number(parseICalValue(block, 'SEQUENCE') ?? 0) === sequence) return block;
  const head = line === undefined ? 'SEQUENCE' : line.slice(0, findValueBoundary(line));
  return replaceICalProperty(block, 'SEQUENCE', foldICalLine(`${head}:${sequence}`, lineEnding));
}

export const icalNow = () => new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');

export const stamped = (block: string, now: string) =>
  replaceICalProperty(replaceICalProperty(block, 'DTSTAMP', `DTSTAMP:${now}`), 'LAST-MODIFIED', `LAST-MODIFIED:${now}`);
