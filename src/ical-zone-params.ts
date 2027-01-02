import { describeUntrustedAt, InvalidInputError, ZONE_ECHO_LIMIT } from './coerce.js';
import { findValueBoundary } from './ical-line.js';

/**
 * The TZID parameter's value AS STORED (quotes included), searched quote-aware and only
 * before the value boundary, so a `;TZID=` inside another parameter's quoted value or inside
 * the value itself never matches.
 *
 * Takes a whole property line or the segment before its colon, property name included; a
 * string with no unquoted colon is read as all parameters. Do not pass a bare
 * `TZID=Europe/Paris` (no property name): segment 0 would then match.
 *
 * Returns `undefined`, never `''`, for an empty `TZID=`, so callers' no-TZID fallback fires.
 * A repeated TZID (malformed per RFC 5545 §3.2): the first wins. `TZID` matches in any case
 * (RFC 5545 §3.1).
 */
export function extractTzidParam(line: string): string | undefined {
  const boundary = findValueBoundary(line);
  const params = boundary === -1 ? line : line.slice(0, boundary);

  let inQuote = false;
  let segStart = 0;
  const segments: string[] = [];
  for (let i = 0; i < params.length; i++) {
    const ch = params[i];
    if (ch === '"') {
      inQuote = !inQuote;
    } else if (ch === ';' && !inQuote) {
      segments.push(params.slice(segStart, i));
      segStart = i + 1;
    }
  }
  segments.push(params.slice(segStart));

  for (const segment of segments) {
    if (segment.slice(0, 5).toUpperCase() === 'TZID=') {
      const value = segment.slice('TZID='.length);
      return value === '' ? undefined : value;
    }
  }
  return undefined;
}

/**
 * Why a stored property line's parameters cannot be trusted to locate its value, or `undefined`.
 * RFC 5545 §3.1: a parameter value is unquoted text with no `"`, or one quoted string, and values
 * are comma-separated. So a `"` must open a value (straight after `=` or `,`) and its partner must
 * close one (straight before `;`, `:` or `,`). A misplaced one, in any number, lets the quote-aware
 * scans in `findValueBoundary` and `extractTzidParam` read parameters as value or the reverse.
 */
export function storedParamFault(line: string): 'quote' | 'no-value' | 'name-space' | undefined {
  let atValueStart = false;
  // Between a `;` and its `=`. §3.1's grammar allows no whitespace there, and a name with any
  // beside it is not recognised, so its value (a TZID, say) is silently not read.
  let inName = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (inName && (ch === ' ' || ch === '\t')) return 'name-space';
    if (ch === '"') {
      if (!atValueStart) return 'quote';
      const close = line.indexOf('"', i + 1);
      if (close === -1) return 'quote';
      const next = line[close + 1];
      if (next === undefined) return 'no-value';
      if (next !== ';' && next !== ':' && next !== ',') return 'quote';
      i = close;
      atValueStart = false;
      continue;
    }
    if (ch === ':') return undefined;
    if (ch === ';') inName = true;
    else if (ch === '=') inName = false;
    atValueStart = ch === '=' || ch === ',';
  }
  return 'no-value';
}

export const sideOf = (prop: 'DTSTART' | 'DTEND') => (prop === 'DTSTART' ? 'start' : 'end');

/**
 * The TZID read from a stored DTSTART/DTEND line, for an update to write into or a deleted
 * occurrence to repeat, or a refusal when that line
 * cannot be read (#234): a misplaced quote or a missing value means what `extractTzidParam`
 * returns is wrong or missing, and a control character in the TZID (a lone CR included) would be
 * written into the new line.
 *
 * Deliberately not RFC 5545 §3.2's grammar: an unquoted comma (`TZID=Eastern Time (US & Canada),
 * Bogota`) or an empty `TZID=` breaks it but round-trips, so it is read as before.
 */
export function inheritableStoredTzid(storedProp: 'DTSTART' | 'DTEND', line: string): string | undefined {
  const paramFault = storedParamFault(line);
  const tzid = paramFault === undefined ? extractTzidParam(line) : undefined;
  let reason: string;
  let echoed = '';
  if (paramFault !== undefined) {
    // What was parsed may not be the TZID, so the zone is shown as written, up to the next ; or :.
    const written = /;\s*TZID\s*=([^;:]*)/i.exec(line)?.[1];
    reason = paramFault === 'quote' ? 'a quote in its parameters is misplaced'
      : paramFault === 'name-space' ? 'a parameter name has whitespace beside it' : 'it has no value';
    if (written) echoed = ` (time zone "${describeUntrustedAt(written, ZONE_ECHO_LIMIT)}")`;
  } else if (tzid !== undefined && /[\x00-\x08\x0A-\x1F\x7F]/.test(tzid)) {
    reason = 'its time zone contains a control character';
    echoed = ` (time zone "${describeUntrustedAt(tzid, ZONE_ECHO_LIMIT)}")`;
  } else {
    return tzid;
  }
  throw new InvalidInputError(
    `The stored ${sideOf(storedProp)} is malformed: ${reason}${echoed}, so its time zone cannot be carried ` +
    `over to the new value. Pass both start and end with no Z or offset and with timeZone, ` +
    `or both as date-only values.`
  );
}
