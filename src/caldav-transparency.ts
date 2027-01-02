import { echoCallerText, InvalidInputError } from './coerce.js';
import { findValueBoundary } from './ical-line.js';
import { propertiesNamed } from './ical-properties.js';

/**
 * FREE/BUSY TRANSPARENCY (#194). Callers say `busy`/`free`; iCalendar stores RFC 5545
 * §3.8.2.7's `OPAQUE`/`TRANSPARENT`. The iCal spellings stay in this file and are not accepted
 * as parameter aliases. The read direction is not total; see `readTransparency`.
 */
export const TRANSPARENCY_VALUES = ['busy', 'free'] as const;
export type Transparency = typeof TRANSPARENCY_VALUES[number];

const ICAL_TRANSP: Record<Transparency, string> = { busy: 'OPAQUE', free: 'TRANSPARENT' };
const TRANSPARENCY_BY_ICAL_TRANSP: Record<string, Transparency> = { OPAQUE: 'busy', TRANSPARENT: 'free' };

/**
 * The one write-side mapping, shared by the all-day default and an explicit `transparency`.
 */
export function transpLine(transparency: Transparency): string {
  return `TRANSP:${ICAL_TRANSP[transparency]}`;
}

/**
 * A caller's `transparency` argument, resolved to one of the two values this server accepts.
 *
 * WHITELIST, NOT AN ESCAPE: the line is built by concatenation, so only one of two literals
 * this file owns ever reaches the payload, never the caller's text.
 *
 * The trim and case-fold are a backstop for a non-validating client and MUST NOT be
 * advertised: the schema's closed enum stops a validating client first. `OPAQUE`/`TRANSPARENT`
 * are refused too. The refusal echoes an unvalidated value (#190).
 */
export function normalizeTransparency(value: unknown, fieldName = 'transparency'): Transparency {
  const text = typeof value === 'string' ? value.trim().toLowerCase() : undefined;
  const match = TRANSPARENCY_VALUES.find(v => v === text);
  if (!match) {
    throw new InvalidInputError(
      `${fieldName} must be "busy" or "free" (got: "${echoCallerText(value)}"). ` +
      'busy blocks this event\'s time in your free/busy; free leaves you showing as available.',
    );
  }
  return match;
}

/**
 * What an event's `TRANSP` property says, for the `transparency` response field.
 *
 * An absent or empty `TRANSP` means `busy` (RFC 5545 §3.8.2.7 default). A token neither
 * spelling covers is reported verbatim, trimmed: folding it into `busy` would silently drop it.
 *
 * CASE-INSENSITIVE and unfolded, like `hasICalProperty` and unlike `parseICalValue`: a miss
 * here fails OPEN, reporting busy for a free event.
 *
 * FLAT, where `replaceICalProperty` tracks `nestDepth`, so a `TRANSP` inside a VALARM is read
 * here but not cleared by `clearFields`. Left: it needs an already-malformed record.
 */
export function readTransparency(vevent: string): string {
  const line = propertiesNamed(vevent, 'TRANSP')[0]?.text;
  const boundary = line === undefined ? -1 : findValueBoundary(line);
  // §3.1 case-insensitivity applies to the value as well as the property name.
  const raw = boundary === -1 ? undefined : line!.slice(boundary + 1).trim();
  if (!raw) return 'busy';
  return TRANSPARENCY_BY_ICAL_TRANSP[raw.toUpperCase()] ?? raw;
}
