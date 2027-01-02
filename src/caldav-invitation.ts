import { randomUUID } from 'node:crypto';
import { comparisonState } from './caldav-comparison.js';
import { patchBlockReminders, patchEventFields } from './caldav-event-patch.js';
import { followsDefaultReminders, OWN_REMINDERS_FLAG, reminderState, scanAlarmBlocks, storedReminders } from './caldav-event-reminders.js';
import type { ScopeEnd } from './caldav-new-times.js';
import { planGuests } from './caldav-notify.js';
import { isWrittenAlike } from './caldav-occurrence-key.js';
import type { ProvenOccurrence } from './caldav-occurrence-resolve.js';
import { agentSilences, firstScheduleAgent, peopleAsOne, writtenOrganizerKey } from './caldav-scheduling.js';
import { readOnSeriesClock } from './caldav-series-clock.js';
import { sameLength, startsOnADate } from './caldav-series-length.js';
import { fieldValue, occurrenceNameKey } from './caldav-series-request.js';
import { exclusionLines } from './caldav-series-shift.js';
import type { ReminderChanges, ReminderOutcome, WholeSeriesRequest } from './caldav-series-types.js';
import { linesState, quietState, ruleState, timesState } from './caldav-stored-state.js';
import { readTransparency } from './caldav-transparency.js';
import type { SchedulingOutcome, SchedulingReason, SeriesMail, UpdateEventFields, WritePlan } from './caldav-write-results.js';
import type { WritableReminderSpec } from './calendar-reminders.js';
import { nonServerAgent, ownAttendeeLines, paramName, paramValue, setAttendeePartstat } from './ical-attendees.js';
import { editVEvents, extractVEventBlocks, hasRecurrenceId } from './ical-components.js';
import { refuseFoldedComponentMarkers } from './ical-content-lines.js';
import { splitPropertyLine } from './ical-line.js';
import { asciiLower, detectLineEnding, parseAllICalProperties, parseICalValue, replaceICalProperty } from './ical-properties.js';

// ---- a repeating invitation (#146) ----

export const OWN_COPY_OUTCOME: SchedulingOutcome = { notify: false, source: 'default', reason: 'own-copy', role: 'received' };

/** Whether every block of a record names the one organizer, whose keys all its ORGANIZER lines gave are `organizers`; a line outside the blocks can name it as well. */
export const isOneOrganizers = (data: string, organizers: string[]) =>
  new Set(organizers).size === 1 && extractVEventBlocks(data).every(block => parseAllICalProperties(block, 'ORGANIZER').length === 1);

export const isWhollyOrganisedBy = (data: string, organizers: string[]) => isOneOrganizers(data, organizers) && organizers.length === extractVEventBlocks(data).length;

export type IsOwn = (key: string) => boolean;

/** The record with `block` in place of the occurrence's own, or after the last where it had none, and every other block as `other` leaves it. */
export function withBlock(icalData: string, { editedAt }: ProvenOccurrence, block: string, other: (block: string) => string = b => b): string {
  const last = extractVEventBlocks(icalData).length - 1;
  return editVEvents(icalData, (b, at) => (at === editedAt ? block : editedAt === undefined && at === last ? `${other(b)}${detectLineEnding(icalData)}${block}` : other(b)));
}

/** This account's answer on a block, by address, as `carriesPartstat` reads one; an address has the answer of its first line. */
export function answersOn(block: string, isOwn: IsOwn): Map<string, string> {
  const answers = new Map<string, string>();
  for (const { address, head } of ownAttendeeLines(block, isOwn)) {
    const answer = head.slice(1).find(p => paramName(p) === 'PARTSTAT');
    if (!answers.has(address)) answers.set(address, answer === undefined ? 'needs-action' : asciiLower(paramValue(answer)));
  }
  return answers;
}

/** A block with this account's answer on it, its line carrying what the web app writes with one (docs/fastmail-action-availability.md, "A repeating invitation"). */
export const answeredBlock = (block: string, isOwn: IsOwn, partstat: string, at: string) =>
  setAttendeePartstat(block, isOwn, partstat, { 'RSVP': 'FALSE', 'X-SEQUENCE': /^\+?(\d+)$/.exec(parseICalValue(block, 'SEQUENCE')?.trim() ?? '')?.[1] ?? '0', 'X-DTSTAMP': at });

/** A block with no reminder, the calendar's defaults included. */
export function withoutReminders(block: string): string {
  const lines = block.split(/\r?\n/);
  refuseFoldedComponentMarkers(lines);
  for (const { start, end } of scanAlarmBlocks(lines).blocks.reverse()) lines.splice(start, end - start + 1);
  const data = lines.join(detectLineEnding(block));
  return followsDefaultReminders(block) ? replaceICalProperty(data, 'X-JMAP-USEDEFAULTALERTS', OWN_REMINDERS_FLAG) : data;
}

export const isCancelled = (block: string) => asciiLower(parseICalValue(block, 'STATUS')?.trim() ?? '') === 'cancelled';

/** Whether the calendar server could mail the organizer a reply from this account about a block (derived from the Cyrus source). */
const canReply = (block: string, isOwn: IsOwn) => parseAllICalProperties(block, 'ORGANIZER').every((line) => {
  const split = splitPropertyLine(line);
  return split !== undefined && !agentSilences(firstScheduleAgent(split.head));
}) && ownAttendeeLines(block, isOwn).some(({ head }) => nonServerAgent(head.slice(1)) === undefined);

/** The part of a plan that says who is on an invitation; its organizer is the only one a write to it can mail. */
export const receivedPlan = (blocks: string[], isOwn: IsOwn, outcome: SchedulingOutcome, { ended, endMs }: ScopeEnd): Omit<WritePlan, 'reminders'> => {
  const organizer = writtenOrganizerKey(blocks[0]);
  return {
    notify: outcome.notify, outcome, role: 'received', ended, endKnown: endMs !== undefined,
    ...planGuests(peopleAsOne(blocks), undefined, 'received', 'received', false, { isSelf: key => key === organizer || isOwn(key) }),
  };
};

/**
 * What a delete of an invitation, whole or of one occurrence, asks of the server's scheduling:
 * the organizer may be mailed a decline of `blocks`. By default a whole one mails no one where the
 * series itself is not answered, as in the web app, which was measured; the default for one
 * answered tentative or declined is derived. A series that does not list this account goes by the
 * occurrences that do and are neither cancelled nor over.
 */
export function receivedDeleteMail(
  of: 'occurrence' | 'series', blocks: string[], master: string, isOwn: IsOwn, notifyArg: boolean | undefined, end: ScopeEnd, hasEnded: (block: string) => boolean,
): SeriesMail {
  const reaches = blocks.some(block => canReply(block, isOwn));
  const listing = blocks.filter(block => answersOn(block, isOwn).size > 0);
  const isByOccurrence = of === 'series' && !listing.includes(master);
  const judged = isByOccurrence ? listing.filter(block => !isCancelled(block) && !hasEnded(block)) : of === 'series' ? [master] : blocks;
  const isAnswered = judged.some(block => [...answersOn(block, isOwn).values()].some(answer => answer !== 'needs-action'));
  const received: SchedulingReason = of === 'occurrence' ? (end.endMs === undefined ? 'occurrence-end-unknown' : 'occurrence-received')
    : isByOccurrence ? (isAnswered ? 'occurrence-answered' : 'no-occurrence-answered')
    : !isAnswered ? 'unanswered' : end.isUnknown ? 'answered-end-unknown' : 'answered';
  const reason: SchedulingReason = !reaches ? 'no-reply' : end.ended ? `${of}-ended` : isCancelled(master) || (of === 'occurrence' && blocks.every(isCancelled)) ? 'cancelled' : received;
  const outcome: SchedulingOutcome = reaches && notifyArg !== undefined ? { notify: notifyArg, source: 'caller', role: 'received' }
    : { notify: reason === received && (of === 'occurrence' || isAnswered), source: 'default', reason, role: 'received' };
  return { isOn: outcome.notify, outcome, isReceived: true, plan: receivedPlan(blocks, isOwn, outcome, end) };
}

/** Whether an edited block says only what `series` gives its occurrence: its start, the length, and what `contentOf` reads. */
export function saysAsSeries(block: string, series: string, contentOf: (block: string) => string): boolean {
  const [start, name] = ['DTSTART', 'RECURRENCE-ID'].map(property => parseAllICalProperties(block, property)[0]);
  return isWrittenAlike(start, name) && sameLength(block, series) && contentOf(block) === contentOf(series);
}

/**
 * Whether a record read back holds what a write to an invitation changed, and the rest of the
 * event. Judged by this account's answer and not by the whole of its line: the server and the web
 * app keep other parameters there, and have dropped them again. A block that says what the series
 * does may be gone, which the web app's saves have done too (both measured,
 * docs/fastmail-action-availability.md, "A repeating invitation"; that this server's own writes
 * can meet either is derived).
 */
export const holdsInvitation = (isOwn: IsOwn) => (held: string, written: string, login: string): boolean => {
  const texts = (block: string) => ['SUMMARY', 'DESCRIPTION', 'LOCATION'].map(name => fieldValue(block, name));
  const ownPart = (block: string) => comparisonState([texts(block), [...answersOn(block, isOwn)].map(comparisonState).sort(), quietState(block, login)]);
  const state = (block: string) => comparisonState([timesState(block), ownPart(block), linesState(block, 'RRULE', ruleState(block)), [...new Set(exclusionLines(block).map(occurrenceNameKey))].sort()]);
  const isSame = (is: string, block: string) => state(is) === state(block);
  /** The edited blocks by name, in their order: two can share a name, or have none but in an alarm. */
  const editedByName = (blocks: string[]) => {
    const byName = new Map<string, string[]>();
    for (const block of blocks.filter(hasRecurrenceId)) {
      const line = parseAllICalProperties(block, 'RECURRENCE-ID')[0];
      const name = line === undefined ? '' : occurrenceNameKey(line);
      byName.set(name, [...byName.get(name) ?? [], block]);
    }
    return byName;
  };
  const [is, sent] = [held, written].map(data => extractVEventBlocks(readOnSeriesClock(data)));
  const series = is.find(block => !hasRecurrenceId(block));
  if (series === undefined || !sent.every(block => hasRecurrenceId(block) || isSame(series, block))) return false;
  const kept = editedByName(is);
  return [...editedByName(sent)].every(([name, blocks]) => {
    const now = kept.get(name) ?? [];
    return now.length <= blocks.length && blocks.every((block, at) => (at < now.length ? isSame(now[at], block) : saysAsSeries(block, series, ownPart)));
  });
};

/** What a change to this account's own copy leaves of the blocks of a repeating invitation. */
interface OwnCopyChange { next: string[]; outcome?: ReminderOutcome; changes?: ReminderChanges }

/**
 * Free/busy and reminders set on every occurrence of an invitation, as the web app leaves them
 * (docs/fastmail-action-availability.md, "A repeating invitation"): free/busy reaches each edited
 * occurrence that had the series', and a changed list of reminders each that had the series' or
 * none of its own, one reminder under one id throughout.
 */
export function changeOwnCopy(blocks: string[], fields: UpdateEventFields, asked: Pick<WholeSeriesRequest, 'reminders' | 'replaceReminders'>, login: string, configuredZone: string): OwnCopyChange {
  const master = blocks.find(block => !hasRecurrenceId(block))!;
  const { data, lineEnding } = patchEventFields(master, fields, configuredZone, 'series');
  const { reminders, replaceReminders } = asked;
  const ids = new Map<WritableReminderSpec, string>();
  const idOf = (spec: WritableReminderSpec) => { if (!ids.has(spec)) ids.set(spec, randomUUID()); return ids.get(spec)!; };
  const withList = (stored: string, block: string) => patchBlockReminders(stored, block, reminders!, replaceReminders, login, lineEnding, idOf);
  const patched = reminders && withList(master, data);
  const outcome = patched?.outcome;
  if (outcome) outcome.of = 'series';
  const [was, is] = [master, data].map(readTransparency);
  const hasNone = (block: string) => storedReminders(block, login).stored.length === 0 && !followsDefaultReminders(block);
  const line = parseAllICalProperties(data, 'TRANSP')[0];
  const next = blocks.map((block) => {
    if (block === master) return patched?.data ?? data;
    const edited = was !== is && readTransparency(block) === was ? replaceICalProperty(block, 'TRANSP', line ?? null) : block;
    const follows = startsOnADate(block) === startsOnADate(master) && (hasNone(block) || reminderState(block, login) === reminderState(master, login));
    if (!outcome || !follows) return edited;
    const given = withList(block, edited);
    if (given.outcome) outcome.removed = [...new Set([...outcome.removed, ...given.outcome.removed])];
    return given.data;
  });
  return { next, outcome, changes: patched?.changes };
}

export const NOTIFY_ALONE = 'notify by itself is a change only when it is true and a guest is marked silent.';

/** Ends a sentence on a write that is stored otherwise than asked and is not undone. */
export const LEFT_AS_WRITTEN = 'What was written was left in place, since putting the series back could mail its guests as well; check it with list_calendar_events.';
export const LEFT_AS_ANSWERED = 'What was written was left in place, since putting the series back could mail its organizer as well; check it with get_calendar_event and occurrence.';
export const CHECK_OCCURRENCE = 'check it with get_calendar_event and occurrence';
