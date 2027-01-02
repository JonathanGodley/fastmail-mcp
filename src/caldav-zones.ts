import { canonicalZoneName, isUsableTimezone as testTimezone } from './coerce.js';

const usableTimezones = new Map<string, boolean>();

/** `isUsableTimezone` remembered: each answer builds a formatter, and a record can name one zone on thousands of lines. */
export function isUsableTimezone(zone: string): boolean {
  let usable = usableTimezones.get(zone);
  if (usable === undefined) {
    usable = testTimezone(zone);
    // Zone names come from stored text, so how many are kept is bounded.
    if (usableTimezones.size >= 1000) usableTimezones.clear();
    usableTimezones.set(zone, usable);
  }
  return usable;
}

// Comparison-only; the stored spelling is what gets emitted. Strips the one leading '/' RFC 5545
// §3.2.19 allows, as libical does; a vendor-prefixed TZID still compares unequal, the safe
// direction. Then canonicalises through `canonicalZoneName` (#157), so an alias such as 'NZ'
// equals the 'Pacific/Auckland' this server writes and a round trip is not falsely rejected
// as a two-zone event (#139). A name ICU cannot resolve is compared as the stripped string.
export function normalizeZoneForComparison(name: string): string {
  const trimmed = name.trim();
  const stripped = trimmed.startsWith('/') ? trimmed.slice(1) : trimmed;
  return canonicalZoneName(stripped);
}

// Normalised as above, then case-insensitive, and no looser: an extra emitted field is the
// safe direction, calling two different zones the same is not.
export function zoneNamesEqual(a: string, b: string): boolean {
  return normalizeZoneForComparison(a).toLowerCase() === normalizeZoneForComparison(b).toLowerCase();
}
