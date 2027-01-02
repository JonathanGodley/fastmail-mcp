import type { Participant } from './caldav-types.js';
import { echoCallerText, InvalidInputError } from './coerce.js';
import { foldICalLine } from './ical-fold.js';
import { findValueBoundary, splitPropertyLine } from './ical-line.js';
import { asciiLower, veventProperties } from './ical-properties.js';
import type { StoredProperty } from './ical-properties.js';
import { UNSAFE_ICAL_CHARS } from './ical-text.js';

/**
 * Parse a raw ATTENDEE or ORGANIZER line into a Participant.
 */
export function parseAttendee(rawLine: string): Participant {
  const boundaryIdx = findValueBoundary(rawLine);
  const paramPart = boundaryIdx >= 0 ? rawLine.substring(0, boundaryIdx) : rawLine;
  const valuePart = boundaryIdx >= 0 ? rawLine.substring(boundaryIdx + 1) : '';

  const email = valuePart.replace(/^mailto:/i, '');

  const params: string[] = [];
  let current = '';
  let inQuote = false;
  const firstSemi = paramPart.indexOf(';');
  const paramStr = firstSemi >= 0 ? paramPart.substring(firstSemi + 1) : '';

  for (let i = 0; i < paramStr.length; i++) {
    const ch = paramStr[i];
    if (ch === '"') {
      inQuote = !inQuote;
      current += ch;
    } else if (ch === ';' && !inQuote) {
      if (current) params.push(current);
      current = '';
    } else {
      current += ch;
    }
  }
  if (current) params.push(current);

  const result: Participant = { email };
  let agentSeen = false;

  for (const param of params) {
    const eqIdx = param.indexOf('=');
    if (eqIdx === -1) continue;
    const pName = param.substring(0, eqIdx).toUpperCase();
    let pValue = param.substring(eqIdx + 1);
    if (pValue.startsWith('"') && pValue.endsWith('"')) {
      pValue = pValue.slice(1, -1);
    }

    switch (pName) {
      case 'CN':
        if (pValue) result.name = pValue;
        break;
      case 'PARTSTAT':
        result.status = pValue;
        break;
      case 'ROLE':
        result.role = pValue;
        break;
      case 'CUTYPE':
        result.cutype = pValue;
        break;
      case 'RSVP':
        result.rsvp = pValue.toUpperCase() === 'TRUE';
        break;
      case 'SCHEDULE-AGENT':
        // Only the first counts, as Cyrus reads it.
        if (!agentSeen && /^ATTENDEE/i.test(paramPart) && pValue.toUpperCase() !== 'SERVER') result.silent = true;
        agentSeen = true;
        break;
    }
  }

  return result;
}

export const paramName = (param: string) => param.split('=', 1)[0].trim().toUpperCase();

export function paramValue(param: string): string {
  const value = param.slice(param.indexOf('=') + 1);
  return value.length >= 2 && value.startsWith('"') && value.endsWith('"') ? value.slice(1, -1) : value;
}

export const hasMailto = (value: string) => /^mailto:/i.test(value);

/**
 * A calendar address as upstream Cyrus compares it (derived from upstream Cyrus), as a byte
 * string (one char per byte): `mailto:` stripped only at offset 0, never trimmed, then
 * percent-decoded byte by byte as libxml2's `xmlURIUnescapeString` does (each valid `%XX` becomes
 * its byte, `%00` included, and anything else is copied as written), then cut at the first NUL,
 * where Cyrus's C string compare stops. A look-alike or a stray space is therefore not this
 * account's address, as Cyrus would not schedule for it.
 */
export function calendarAddress(value: string): string {
  const raw = Buffer.from(hasMailto(value) ? value.slice('mailto:'.length) : value, 'utf8');
  const hex = (byte: number) => /[0-9A-Fa-f]/.test(String.fromCharCode(byte));
  const bytes: number[] = [];
  for (let i = 0; i < raw.length; i++) {
    if (raw[i] === 0x25 && i + 2 < raw.length && hex(raw[i + 1]) && hex(raw[i + 2])) {
      bytes.push(parseInt(String.fromCharCode(raw[i + 1], raw[i + 2]), 16));
      i += 2;
    } else {
      bytes.push(raw[i]);
    }
  }
  const nul = bytes.indexOf(0);
  return Buffer.from(nul === -1 ? bytes : bytes.slice(0, nul)).toString('latin1');
}

/** A `calendarAddress` byte string as text, for a result. */
export const addressText = (bytes: string) => Buffer.from(bytes, 'latin1').toString('utf8');

export const calendarAddressKey = (value: string) => asciiLower(calendarAddress(value));

/**
 * The address an ORGANIZER value names, or undefined where it names none: an empty value,
 * `mailto:` alone, another kind of URI, or an address without text on both sides of an `@`.
 * Cyrus counts the first two as no organizer; refusing the others, which no reply could reach,
 * is stricter than Cyrus.
 */
export function organizerAddress(value: string): string | undefined {
  if (!hasMailto(value) && value.includes(':')) return undefined;
  const address = calendarAddress(value);
  const at = address.lastIndexOf('@');
  return at > 0 && at < address.length - 1 ? address : undefined;
}

export function nonServerAgent(params: string[]): string | undefined {
  return params.filter(p => paramName(p) === 'SCHEDULE-AGENT').map(paramValue)
    .find(value => asciiLower(value) !== 'server');
}

interface OwnAttendeeLine extends StoredProperty {
  head: string[];
  value: string;
  address: string;
}

export function ownAttendeeLines(icalData: string, isOwn: (address: string) => boolean): OwnAttendeeLine[] {
  return veventProperties(icalData, 'ATTENDEE').flatMap((property) => {
    const split = splitPropertyLine(property.text);
    const address = split && calendarAddressKey(split.value);
    return split && address && isOwn(address) ? [{ ...property, ...split, address }] : [];
  });
}

/** Whether a line's first PARTSTAT, the one Cyrus reads, is `partstat`. */
const carriesPartstat = (line: OwnAttendeeLine, partstat: string) =>
  asciiLower(paramValue(line.head.slice(1).find(p => paramName(p) === 'PARTSTAT') ?? 'PARTSTAT=NEEDS-ACTION')) === asciiLower(partstat);

/** A property line's head with `values` set, each in place of its parameter or after the last. */
export const withParams = (head: string[], values: Record<string, string>): string[] => Object.entries(values).reduce(([property, ...params], [name, value]) => (
  params.some(p => paramName(p) === name)
    ? [property, ...params.map(p => (paramName(p) === name ? `${p.split('=', 1)[0]}=${value}` : p))]
    : [property, ...params, `${name}=${value}`]), head);

/**
 * Set PARTSTAT on every VEVENT-level ATTENDEE line whose address `isOwn` accepts (addresses are
 * passed as `calendarAddressKey` makes them). An address is judged by its FIRST line, the one
 * Cyrus reads: when that line already carries the answer, none of its lines is touched, since
 * rewriting a later one would mail nobody. Only the rewritten lines' spans are replaced, each
 * refolded with its own line ending, so every other byte is as stored: an attendee may change
 * only its own PARTSTAT. `answered` holds each address rewritten. `beside` holds parameters set on
 * the line with the answer, as the web app does on a repeating invitation.
 */
export function setAttendeePartstat(
  icalData: string,
  isOwn: (address: string) => boolean,
  partstat: string,
  beside: Record<string, string> = {},
): { data: string; answered: string[] } {
  const lines = ownAttendeeLines(icalData, isOwn);
  const settled = new Set(lines.filter((line, i) =>
    lines.findIndex(l => l.address === line.address) === i && carriesPartstat(line, partstat)).map(l => l.address));
  const answered: string[] = [];
  let data = '';
  let at = 0;
  for (const line of lines) {
    if (settled.has(line.address) || carriesPartstat(line, partstat)) continue;
    const head = withParams(line.head, { PARTSTAT: partstat, ...beside });
    data += icalData.slice(at, line.start) + foldICalLine(`${head.join(';')}:${line.value}`, line.ending);
    at = line.end;
    if (!answered.includes(line.address)) answered.push(line.address);
  }
  return { data: data + icalData.slice(at), answered };
}

/**
 * Validate an email address for use in ATTENDEE lines, against iCal property injection.
 * Rejections are caller-fixable; the configured username goes through
 * validateOrganizerUsername instead, which rethrows as a plain Error.
 */
export function validateAttendeeEmail(email: string): void {
  if (!email || typeof email !== 'string') {
    throw new InvalidInputError('Participant email is required');
  }
  // Both refusals echo: neither shape check screens line separators out of the quoted value.
  if (!/^[^@]+@[^@]+$/.test(email)) {
    throw new InvalidInputError(`Invalid participant email: "${echoCallerText(email)}"`);
  }
  // A CRITERION, not a whitelist: RFC 5322 specials (a route, display name, second address or
  // parameter delimiter), any whitespace, and every Unicode category C code point.
  if (/[()<>[\]:;\\,"]|\s|\p{C}/u.test(email)) {
    throw new InvalidInputError(`Invalid participant email (contains illegal characters): "${echoCallerText(email)}"`);
  }
}

/**
 * The participant addr-spec check, applied to the configured CalDAV username, which goes on the
 * ORGANIZER line and is the address an email reminder is sent to. Rethrown as a plain Error:
 * server configuration is not caller-fixable.
 */
export function validateOrganizerUsername(username: string, use: 'the organizer\'s address' | 'the address an email reminder goes to' = 'the organizer\'s address'): void {
  try {
    validateAttendeeEmail(username);
  } catch (e) {
    // `detail` is already echoed at its throw; do not echo the finished sentence
    // (docs/conventions.md, sanitise the value, never the sentence).
    const detail = e instanceof Error ? e.message : String(e);
    throw new Error(`The configured CalDAV username is not usable as ${use}. ${detail}`);
  }
}

/**
 * Quote a CN parameter value per RFC 5545 §3.2: DQUOTE quoting, not backslash escaping.
 * RFC 5545 cannot escape a DQUOTE inside one, so it becomes a single quote, as Python
 * icalendar and Outlook do (RFC 6868 caret encoding is poorly adopted).
 */
export function quoteParamValue(value: string): string {
  let cleaned = value.replace(/[\r\n]+/g, ' ');
  cleaned = cleaned.replace(UNSAFE_ICAL_CHARS, '');
  cleaned = cleaned.replace(/"/g, "'");
  if (/[,;:]/.test(cleaned) || value.includes('"')) {
    return `"${cleaned}"`;
  }
  return cleaned;
}
