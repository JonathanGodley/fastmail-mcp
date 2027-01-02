import type { CalendarEvent, ParsedCalendarEvent } from './caldav-types.js';
import { zoneForValue } from './caldav-window.js';
import { resolveCalendarInstantMs } from './coerce.js';

/**
 * What a record, a block or a part of one says, as a text to compare or sort by and never to emit.
 * JSON and not joined text, since free text in it can hold any separator and would then read as other parts.
 */
export const comparisonState = (parts: unknown) => JSON.stringify(parts);

/**
 * Order events by the INSTANT their start names, ascending, in place. Not a string sort:
 * starts arrive as bare wall clocks, `Z` instants and bare dates, which interleave wrongly as
 * text, and `limit` then cuts a genuinely earlier event. Zones come from `zoneForValue`, shared
 * with the window filter (#139, #162).
 *
 * An unreadable or absent start sorts FIRST: last is where `limit` truncates.
 *
 * Rows sharing an instant (and the unreadable group) fall to `compareEventTiebreak`, so every
 * read orders them the same way and a page boundary cuts the same place each time (#169).
 */
export function sortEventsByStart(events: ParsedCalendarEvent[], zone: string | undefined): void {
  const instants = new Map<ParsedCalendarEvent, number>();
  for (const event of events) {
    instants.set(event, resolveCalendarInstantMs(event.start, zoneForValue(event.timeZone, zone)));
  }
  events.sort((a, b) => {
    const aMs = instants.get(a)!;
    const bMs = instants.get(b)!;
    const aNaN = Number.isNaN(aMs);
    const bNaN = Number.isNaN(bMs);
    if (aNaN !== bNaN) return aNaN ? -1 : 1;
    if (!aNaN && aMs !== bMs) return aMs - bMs;
    return compareEventTiebreak(a, b);
  });
}

// `url` separates one UID held in two calendars; `recurrenceId` (absent first) an override
// from the occurrence it shares an instant with; the raw `start` two spellings of one instant
// and the unreadable group. Rows equal on all four (a record's duplicated block) fall to their
// whole serialisation, so only identical rows tie, and those are interchangeable. Code-unit
// comparison throughout, so the order does not depend on the host's locale.
const EVENT_TIEBREAK_KEYS = ['url', 'id', 'recurrenceId', 'start'] as const;
type TiebreakFields = Pick<CalendarEvent, (typeof EVENT_TIEBREAK_KEYS)[number]>;

function compareEventTiebreak(a: TiebreakFields, b: TiebreakFields): number {
  for (const key of EVENT_TIEBREAK_KEYS) {
    const x = a[key];
    const y = b[key];
    if (x === y) continue;
    if (x === undefined) return -1;
    if (y === undefined) return 1;
    return x < y ? -1 : 1;
  }
  const [x, y] = [a, b].map((row) => JSON.stringify(row));
  return x === y ? 0 : x < y ? -1 : 1;
}
