import { describeDateProperty } from './caldav-date-frames.js';
import { expandedMs, lineValue, placedKey, startsTogether } from './caldav-occurrence-key.js';
import type { OccurrenceKey } from './caldav-occurrence-key.js';
import { occurrenceSeriesRefusal } from './caldav-occurrence-resolve.js';
import type { ProvenOccurrence, ResolvedOccurrence } from './caldav-occurrence-resolve.js';
import { wholeSeries } from './caldav-occurrence-series.js';
import type { OccurrenceSeries } from './caldav-occurrence-series.js';
import { blockStart, displayOccurrence, editedEntries, expandedOccurrenceKey, expandedStart, heldByEdited, isInNamedZone, isOnFloatingTime, isStartIn, occurrenceMapKey, occurrenceWindows } from './caldav-series-clock.js';
import { occurrenceEndMs } from './caldav-series-end.js';
import { isDayStoredAsClock, withItsDates } from './caldav-series-length.js';
import { shownName, shownStart } from './caldav-series-request.js';
import { exclusionLines, seriesClockAt, withoutRepeatedDates } from './caldav-series-shift.js';
import { seriesSteps, veventEnd } from './caldav-series-steps.js';
import { zoneOffsetMsAt } from './coerce.js';
import { extractVEventBlocks, hasRecurrenceId } from './ical-components.js';
import { unfoldedICalLines } from './ical-content-lines.js';
import { DAY_MS, formatWallClockIso, icalUtc } from './ical-dates.js';
import type { DateFrame } from './ical-dates.js';
import { detectLineEnding, parseAllICalProperties, removeAllICalProperties, replaceICalProperty } from './ical-properties.js';
import { occurrencesAt } from './recurrence-step.js';

/** An edited occurrence that is, or hides, one the server does not list, by its block's place in the record; see `hiddenStarts`. */
export interface HiddenStart {
  at: number;
  /** Where the server's expansion puts it; undefined where that cannot be read. */
  start?: number;
  /** `shared`: another occurrence has its start. `cleared`: a block stored later was edited away from there. `unchecked`: neither can be told. */
  why: 'shared' | 'cleared' | 'unchecked';
}

/**
 * What the server's expansion holds at each instant. It holds one thing there and is filled in this order, a later
 * entry replacing an earlier one: each exclusion, as nothing; then each edited block in the
 * record's order, which clears the start it was made from and takes its own. The rule's own
 * occurrences go where nothing is held. That the blocks' order counts is measured
 * (docs/fastmail-action-availability.md, "Two occurrences at one start"); the rest is the Cyrus source's.
 * One with the digits its name has, where either has no zone, clears nothing there (`leftoversIn`) and does here, on
 * purpose: one taken for hidden that is listed is not added again, and one taken for listed would be lost.
 * The blocks are those of a record `wholeSeries` accepts. Undefined where no edited one can hide another.
 */
export function expansionOf(blocks: string[], configuredZone: string) {
  const placed = (key: OccurrenceKey | undefined) => key && expandedMs(key);
  const edited = editedEntries(blocks);
  // One where the series puts it stands in for the rule's own occurrence there.
  const moved = edited.filter(({ start, name }) => start === undefined || start !== name);
  const taken = new Map<number, number>();
  for (const { start } of edited) if (start !== undefined) taken.set(start, (taken.get(start) ?? 0) + 1);
  // One at its own original start comes last, where another shares it: one that moved there is the one to name.
  const isShared = (start: number) => (taken.get(start) ?? 0) > 1;
  const joined = edited.filter(({ start, name }) => start !== undefined && start === name && isShared(start));
  const master = blocks.find(block => !hasRecurrenceId(block));
  if (moved.length + joined.length === 0 || master === undefined) return undefined;
  const { steppable: series, isEnded } = seriesSteps([master], configuredZone);
  // Past the rule's end the first start is the one occurrence there is, which Fastmail shows and the server does not.
  const onlyStart = !series && isEnded ? placed(placedKey(parseAllICalProperties(master, 'DTSTART')[0])) : undefined;
  const givenAt = (starts: number[]) => (series ? occurrencesAt(series.rule, series.at, starts)
    : (start: number) => (onlyStart === undefined ? 'limit' : start === onlyStart ? 'occurrence' : 'none'));
  const given = givenAt(moved.flatMap(({ start }) => start ?? []));

  const replaced = new Set([...edited.map(({ name }) => name), ...exclusionLines(master).map(line => placed(placedKey(line)))]);
  return { edited, moved, joined, isShared, master, isListed: series !== undefined, given, givenAt, replaced, held: heldByEdited(edited) };
}

/** Each edited occurrence that the server's expansion would not list beside all the others. */
export function hiddenStarts(blocks: string[], configuredZone: string): HiddenStart[] {
  const expansion = expansionOf(blocks, configuredZone);
  if (!expansion) return [];
  const { moved, joined, isShared, given, replaced, held } = expansion;
  return [...moved, ...joined].flatMap(({ at, start }): HiddenStart[] => {
    if (start === undefined) return [{ at, why: 'unchecked' }];
    if (isShared(start)) return [{ at, start, why: 'shared' }];
    if (held.get(start) !== at) return [{ at, start, why: 'cleared' }];
    if (replaced.has(start)) return [];
    const rule = given(start);
    return rule === 'none' ? [] : [{ at, start, why: rule === 'limit' ? 'unchecked' : 'shared' }];
  });
}

/** The edited occurrence whose start cannot be read, which stops every hidden one from being worked out, whatever the rule. */
export const unreadStart = (blocks: string[]) => blocks.find(block => hasRecurrenceId(block) && expandedStart(block, true) === undefined);

/** The hidden edited blocks that, in a series on floating time, the server lists the series' own for (`leftoversIn`). */
function hiddenBesideOwn(blocks: string[]): Array<{ name?: number; start: number }> {
  const edited = editedEntries(blocks);
  const held = heldByEdited(edited);
  const hasDigitsOfName = (block: string) => lineValue(parseAllICalProperties(block, 'DTSTART')[0]) === lineValue(parseAllICalProperties(block, 'RECURRENCE-ID')[0]);
  return edited.flatMap(({ at, start, name }) => (
    start !== undefined && start !== name && held.get(start) !== at && isInNamedZone(blocks[at]) && hasDigitsOfName(blocks[at]) ? [{ name, start }] : []));
}

/**
 * The name of a zoned occurrence that, in a series on floating time, the server lists the series' own for at a
 * new start, where the series holds a start that cannot be read. One moved there takes that block's place, and
 * what is hidden or listed after that cannot be worked out, so for a refusal it counts as one that starts there.
 */
export function seriesOwnAt(newStart: OccurrenceKey, leftovers: Map<string, boolean>, stored: string[]): string[] {
  const name = occurrenceMapKey({ kind: 'instant', ms: expandedMs(newStart) });
  const isFloating = stored.some(block => !hasRecurrenceId(block) && isOnFloatingTime(block));
  return isFloating && leftovers.has(name) && unreadStart(stored) !== undefined ? [name] : [];
}

/**
 * Refuses to delete an occurrence on floating time in a series that is not, or to give it times, where the series
 * holds an edited start that cannot be read: one that came into view would read as another one changed. Times
 * that leave it at its moment can bring one into view too, since they put the edited blocks in another order (`inListedOrder`).
 * In a series on floating time, only one the server gave the series' own beside is refused, or, for an update,
 * any whose answer held such a pair, or one that gives a new start, edited or not, where what is to be `written`
 * would bring one into view in the windows of the read after it, those of `checked` (#341 is about the rest).
 */
export function refuseUncovering(action: 'update' | 'delete', title: string, blocks: string[], { editedAt, series, resolved, leftovers }: ProvenOccurrence, configuredZone: string, written = blocks, checked: OccurrenceKey[] = []): void {
  const isBesidePair = editedAt !== undefined && (action === 'delete' ? leftovers.get(occurrenceMapKey(resolved.target)) : [...leftovers.values()].includes(true));
  const stillHidden = new Set(hiddenBesideOwn(written).map(({ name }) => name));
  const uncovers = hiddenBesideOwn(blocks).some(({ name, start }) => !stillHidden.has(name) && occurrenceWindows(checked).some(window => isStartIn(start, window)));
  if (!(series.frame === 'floating' ? isBesidePair || uncovers : editedAt !== undefined && isOnFloatingTime(blocks[editedAt]))) return;
  const unread = unreadStart(blocks);
  if (unread === undefined) return;
  throw occurrenceSeriesRefusal(action, title, 'whether that occurrence hides another one of the series cannot be worked out, because the edited occurrence of '
    + `${shownName(unread, configuredZone)} has a start that cannot be read. Give that one a start in Fastmail first`);
}

/** Refuses to put an occurrence on floating time where `refuseUncovering` would then refuse to move or delete it. */
export function refuseFloatingBesideUnread(title: string, blocks: string[], configuredZone: string): void {
  const unread = unreadStart(blocks);
  if (unread === undefined) return;
  throw occurrenceSeriesRefusal('update', title, `it was not put on floating time, because the edited occurrence of ${shownName(unread, configuredZone)} has a start that cannot be read, `
    + 'and beside that one these tools could not move or delete it afterwards');
}

/** The clock of a start as it is shown: a date's is midnight, and one in the second pass of a repeated hour is shown with its offset. */
export const clockOf = (shown: string) => (shown.length === 10 ? `${shown}T00:00:00` : shown.slice(0, 19));

/** Why the server does not list an occurrence, where edited ones are put at its moment: the block at `editedAt`, or one not edited. */
export function hiddenReason(blocks: string[], editedAt: number | undefined, { target, display }: ResolvedOccurrence, configuredZone: string): string | undefined {
  const own = editedAt === undefined ? blocks.find(block => !hasRecurrenceId(block))! : blocks[editedAt];
  const [standsAt, start] = editedAt === undefined ? [target, display] : [expandedStart(own, true), shownStart(withItsDates(own), configuredZone)];
  const over = blocks.filter((block, at) => at !== editedAt && hasRecurrenceId(block) && startsTogether(expandedStart(block, true), standsAt));
  if (over.length === 0) return undefined;
  const startsApart = (block: string) => [own, block].some(isOnFloatingTime) && clockOf(shownStart(withItsDates(block), configuredZone)) !== clockOf(start);
  return over.every(startsApart)
    ? 'the calendar server puts it and another occurrence of the series at one moment, though they start at different times, and shows only one of them'
    : 'another occurrence of the series is stored at the same start, and the calendar server shows only one of them';
}

/**
 * Tells whether an occurrence starts at the same clock as `block`, whose start is shown as `start`,
 * where one of the two is on floating time and the other is not: the server puts a floating start at
 * that clock in UTC, so its moments do not say. Undefined for any other pair.
 */
export function sharesClock(block: string, start: string, series: OccurrenceSeries, stored: string[], configuredZone: string) {
  const edited = new Map(stored.filter(hasRecurrenceId).map((of) => {
    const name = placedKey(parseAllICalProperties(of, 'RECURRENCE-ID')[0]);
    return [name && occurrenceMapKey(name), of];
  }));
  return (key: string, shown: string): boolean | undefined => {
    const own = edited.get(key);
    const isFloating = own === undefined ? series.frame === 'floating' : isOnFloatingTime(own);
    if (isFloating === isOnFloatingTime(block)) return undefined;
    const at = blockStart(shown, false);
    return at !== undefined && clockOf(displayOccurrence(at, isFloating ? 'UTC' : configuredZone)) === clockOf(start);
  };
}

/** An occurrence of a stored series in the form the server's expansion gives one. */
export interface RecoveredOccurrence {
  block: string;
  key: string;
  startMs: number;
  endMs: number;
}

/**
 * The occurrences of a stored series that the server's expansion leaves out because another holds
 * their instant (`expansionOf`): an edited one from its own block, the rule's own from the series.
 * Empty for a record `wholeSeries` does not accept, and for one with a start or a name that cannot
 * be read or lies outside four-digit years, since a listing of other events reads it too; the
 * rule's own is missing where the rule is not one this server can step, and so are two edited
 * copies of one occurrence.
 */
export function hiddenOccurrences(stored: string, configuredZone: string): RecoveredOccurrence[] {
  // Unfolded: no property can be replaced in a record with a component's own line folded.
  const unfolded = unfoldedICalLines(stored).join(detectLineEnding(stored));
  const repeated = withoutRepeatedDates(unfolded, configuredZone);
  const icalData = repeated?.isKnown ? repeated.data : unfolded;
  const blocks = extractVEventBlocks(icalData);
  if (!blocks.some(hasRecurrenceId) || 'reason' in wholeSeries(icalData)) return [];
  const expansion = expansionOf(blocks, configuredZone);
  if (!expansion) return [];
  const { edited, moved, master, isListed, given, replaced, held } = expansion;
  const seriesLine = parseAllICalProperties(master, 'DTSTART')[0];
  const seriesStart = seriesLine === undefined ? undefined : placedKey(seriesLine);
  if (seriesStart === undefined) return [];
  const copies = new Map<number | undefined, number>();
  for (const { name } of edited) copies.set(name, (copies.get(name) ?? 0) + 1);

  const recovered = (of: string, startMs: number, named: { ms: number; isDate: boolean } | undefined, endMs: number | undefined): RecoveredOccurrence | undefined => {
    const lineOf = (property: string, ms: number, isDate: boolean) => (isDate ? `${property};VALUE=DATE:${icalUtc(ms).slice(0, 8)}` : `${property}:${icalUtc(ms)}`);
    const isDate = describeDateProperty(parseAllICalProperties(of, 'DTSTART')[0]).frame === 'date';
    const name = named === undefined ? [] : [lineOf('RECURRENCE-ID', named.ms, named.isDate)];
    let block = replaceICalProperty(removeAllICalProperties(of, 'RECURRENCE-ID'), 'DTSTART', [...name, lineOf('DTSTART', startMs, isDate)].join(detectLineEnding(of)));
    // One stored as a clock keeps its length, which says how many days it is on.
    if (endMs !== undefined && !isDayStoredAsClock(of)) {
      block = replaceICalProperty(removeAllICalProperties(block, 'DURATION'), 'DTEND', lineOf('DTEND', endMs, isDate));
    }
    const key = expandedOccurrenceKey(block);
    return key && { block, key: occurrenceMapKey(key), startMs, endMs: endMs ?? startMs };
  };
  const zoneFor = (frame: DateFrame) => (frame === 'floating' || frame === 'date' ? 'UTC' : configuredZone);

  const ofEdited = edited.map(({ at, start, name }) => {
    if (start === undefined || name === undefined) return undefined;
    if (held.get(start) === at || (copies.get(name) ?? 0) > 1) return [];
    const block = blocks[at];
    const [own, named] = ['DTSTART', 'RECURRENCE-ID'].map(property => describeDateProperty(parseAllICalProperties(block, property)[0]));
    return recovered(block, start, { ms: name, isDate: named.frame === 'date' }, veventEnd(block, zoneFor(own.frame), 0).endMs);
  });
  const { frame, value, tzid } = describeDateProperty(seriesLine);
  const taken = [...new Set(moved.flatMap(({ start }) => start ?? []))];
  const ofRule = !isListed ? [] : taken.filter(ms => held.get(ms) !== undefined && !replaced.has(ms) && given(ms) === 'occurrence').map((ms) => {
    const clockMs = tzid === undefined ? ms : seriesClockAt(ms, value, tzid) ?? ms + zoneOffsetMsAt(ms, tzid);
    const clock = formatWallClockIso(clockMs);
    const endMs = occurrenceEndMs(master, frame === 'date' ? clock.slice(0, 10) : clock, zoneFor(frame));
    const plain = removeAllICalProperties(removeAllICalProperties(master, 'RRULE'), 'EXDATE');
    // The server names every occurrence but the first.
    return recovered(plain, ms, ms === expandedMs(seriesStart) ? undefined : { ms, isDate: frame === 'date' }, endMs);
  });
  const all = [...ofEdited, ...ofRule];
  return all.includes(undefined) ? [] : all.flatMap(occurrence => occurrence ?? []);
}

/** Whether `ms` is in the first pass of an hour that comes twice in `zone`: the same clock comes again within the day. */
export function comesAgain(ms: number, zone: string): boolean {
  const later = zoneOffsetMsAt(ms + DAY_MS, zone);
  const again = ms + zoneOffsetMsAt(ms, zone) - later;
  return again > ms && zoneOffsetMsAt(again, zone) === later;
}
