import { comparisonState } from './caldav-comparison.js';
import { saysAsSeries } from './caldav-invitation.js';
import { sameContent } from './caldav-occurrence-edit.js';
import type { OccurrenceContent } from './caldav-occurrence-edit.js';
import { expandedMs, isNamed } from './caldav-occurrence-key.js';
import type { OccurrenceKey } from './caldav-occurrence-key.js';
import { readOnSeriesClock } from './caldav-series-clock.js';
import { fieldValue } from './caldav-series-request.js';
import { peopleState, quietState } from './caldav-stored-state.js';
import { extractVEventBlocks, hasRecurrenceId } from './ical-components.js';

export const STILL_LISTED = 'still lists that occurrence';

/**
 * How the expansion after a write to one occurrence differs from the one before it with only the
 * wanted change made, as what the server did; undefined when it does not. `wanted` is undefined for
 * a delete. One at `mayUncover` that was not known before is no difference.
 */
export function occurrenceMismatch(
  before: Map<string, string>, after: Map<string, string>, target: string, mayUncover: string | undefined,
  wanted: OccurrenceContent | undefined, contentOf: (block: string) => OccurrenceContent,
): string | undefined {
  const shown = after.get(target);
  if (wanted === undefined) {
    if (shown !== undefined) return STILL_LISTED;
  } else if (shown === undefined) {
    return 'no longer lists that occurrence';
  } else if (!sameContent(contentOf(shown), wanted)) return 'does not show the change on it';
  const others = new Set([...before.keys(), ...after.keys()].filter(key => key !== target));
  const changed = [...others].some((key) => {
    const [was, is] = [before.get(key), after.get(key)];
    if (was === undefined && key === mayUncover) return false;
    return was === undefined || is === undefined || !sameContent(contentOf(was), contentOf(is));
  });
  return changed ? 'shows another occurrence of the series changed too' : undefined;
}

export const isSameListing = (before: Map<string, string>, after: Map<string, string>) =>
  before.size === after.size && [...before].every(([key, shown]) => after.get(key) === shown);

/** What a reading after a write to one occurrence found: how it differs from what was asked for, and whether it is the reading from before. */
export type OccurrenceCheck = { mismatch?: string; isUnchanged?: boolean } | { unusable: string };

/**
 * `seen` of an occurrence just written as `block`, but where nothing differs and `record` has no
 * block for it: its end was then taken from the series, which stands only where `block` says what
 * the series does, since such a block may be gone (see `holdsInvitation`).
 */
export function heldAsEdited(record: string, target: OccurrenceKey, block: string, login: string, seen: { mismatch?: string; isUnchanged: boolean }): OccurrenceCheck {
  const content = (of: string) => comparisonState([['SUMMARY', 'DESCRIPTION', 'LOCATION'].map(name => fieldValue(of, name)), peopleState(of), quietState(of, login)]);
  const held = extractVEventBlocks(readOnSeriesClock(record));
  const series = held.find(of => !hasRecurrenceId(of));
  const isHeld = held.some(of => hasRecurrenceId(of) && isNamed(of, expandedMs(target))) || (series !== undefined && saysAsSeries(block, series, content));
  return seen.mismatch !== undefined || isHeld ? seen : { unusable: 'the record read back does not hold that occurrence as an edited one' };
}

/** What became of a write to one occurrence. `unchanged` is only for one that gave an error; `now` says how an undone one left the series. */
export type SettledOccurrence =
  | { state: 'done' }
  | { state: 'unchanged'; message: string }
  | { state: 'undone'; mismatch: string; now: string }
  /** `isMailed`: left as written on purpose, since the write may have mailed the guests. */
  | { state: 'not-undone'; mismatch: string; isMailed?: true }
  | { state: 'unknown'; putError?: string; why: string };
