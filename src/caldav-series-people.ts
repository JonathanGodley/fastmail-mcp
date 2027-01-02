import { comparisonState } from './caldav-comparison.js';
import { keptGuestLine, newGuestLine, unsilencedLine, withAnswersReset } from './caldav-guest-lines.js';
import type { ScopeEnd } from './caldav-new-times.js';
import { becauseItWasRunning, decideNotify, NO_ONE_MAILED, planGuests, SUPPRESS_SCHEDULING, SUPPRESS_SCHEDULING_DELETE } from './caldav-notify.js';
import { attendeesByAddress, guestsOn, invitedGuests, organizerOn, peopleAsOne, unreadableGuestsOn } from './caldav-scheduling.js';
import type { SeriesPeopleRequest } from './caldav-series-types.js';
import { raisesNumber } from './caldav-stored-state.js';
import type { SchedulingFacts } from './caldav-types.js';
import type { SchedulingOutcome, SeriesMail, WritePlan } from './caldav-write-results.js';
import { FROM_ADVICE } from './caldav-write-scope.js';
import { calendarAddressKey, paramName } from './ical-attendees.js';
import { insertBeforeEndVEvent } from './ical-components.js';
import { foldICalLine } from './ical-fold.js';
import { splitPropertyLine } from './ical-line.js';
import { detectLineEnding, hasICalProperty, parseAllICalProperties, removeAllICalProperties, replaceICalProperty } from './ical-properties.js';

// ---- a whole series (#146) ----

/** A write to a series, or one that makes an event into one, as its people gate names it. */
export type SeriesWrite = 'occurrence' | 'delete-occurrence' | 'series' | 'end-repeat' | 'repeat' | 'delete' | 'update-from' | 'delete-from';

/** The writes this server makes to an invitation (#146). */
export const RECEIVED_WRITES: ReadonlySet<SeriesWrite> = new Set(['occurrence', 'series', 'delete-occurrence', 'delete']);

export const NOT_ONE_ORGANIZER = 'someone else organises it, or part of it, and its parts do not all name the same organizer';
export const NAMED_OUTSIDE = 'someone else organises it, and its organizer is named outside its events as well';
const IN_PART_OR_WHOLE = 'someone else organises it, and one occurrence and every later one of an invitation cannot be';

/** Why each other write is refused on a series someone else organises. */
export const SERIES_PEOPLE_REFUSALS = {
  'end-repeat': 'someone else organises it, and this server does not stop an invitation repeating',
  'repeat': 'someone else organises it, and this server does not make an invitation repeat',
  'update-from': `${IN_PART_OR_WHOLE} changed${FROM_ADVICE}`,
  'delete-from': `${IN_PART_OR_WHOLE} deleted${FROM_ADVICE}`,
};

export const NO_MAIL: SeriesMail = { isOn: false, plan: NO_ONE_MAILED };

/** What a call names of a series: the blocks its guests are read from, and what they are judged by. */
interface MailScope {
  of: 'occurrence' | 'series' | 'fromOccurrence';
  /** The stored blocks whose guests the call reaches. */
  stored: string[];
  /** Blocks the call leaves, which a guest it takes off `stored` can still be on. */
  others?: string[];
  /** When what the call names is over, once the call is done. */
  end: (next: string[]) => ScopeEnd;
}

export const seriesHeaders = (mail: SeriesMail) => (mail.isOn ? {} : SUPPRESS_SCHEDULING);
export const seriesDeleteHeaders = (mail: SeriesMail) => (mail.isOn ? {} : SUPPRESS_SCHEDULING_DELETE);

/** What a failure says of a call whose requests may have mailed someone; nothing is written back after one. */
export const mayHaveMailed = (mail: SeriesMail) => (mail.isOn ? ` The ${mail.isReceived ? 'organizer' : 'guests'} may already have been mailed about it, and another try can mail them again.` : '');

/** The guests' fates over a call that leaves `next` of `stored`, of which `others` stay as they are; `named` is the block whose list the call names. */
function seriesGuests(request: SeriesPeopleRequest, notify: boolean, { stored, others = [] }: MailScope, next: string[], named?: { was: string; is: string }): Pick<WritePlan, 'guests' | 'unreadableGuests'> {
  const isSelf = (key: string) => request.own?.has(key) ?? false;
  const storedRole = request.isOrganised ? 'organised' : 'none';
  const planned = planGuests(peopleAsOne(stored), peopleAsOne(next), storedRole, 'organised', notify, { isSelf });
  const elsewhere = new Set(guestsOn(others, isSelf).map(([key]) => key));
  // One still on another part of the series is sent the series as it now is, not a cancellation.
  const guests = planned.guests.map(g => (g.fate === 'cancelled' && elsewhere.has(calendarAddressKey(`mailto:${g.email}`)) ? { ...g, fate: 'told' as const } : g));
  if (named) {
    const [was, is] = [named.was, named.is].map(block => new Set(guestsOn([block], isSelf).map(([key]) => key)));
    for (const guest of guests) {
      const key = calendarAddressKey(`mailto:${guest.email}`);
      guest.change = was.has(key) ? (is.has(key) ? 'kept' : 'removed') : is.has(key) ? 'added' : 'elsewhere';
    }
  }
  return { guests, unreadableGuests: Math.max(planned.unreadableGuests, unreadableGuestsOn(stored)) };
}

/** Whether the server's scheduling is left on for a call on a series, as `notify` decides on a single event. */
function decideSeriesNotify(request: SeriesPeopleRequest, scope: MailScope, next: string[], gainsFirst: boolean) {
  const { notifyArg } = request;
  const { endMs, ended, wasRunning } = scope.end(next);
  const guests = guestsOn(scope.stored, key => request.own?.has(key) ?? false).map(([, { guest }]) => guest);
  const facts: SchedulingFacts = { role: 'organised', mailed: guests.filter(g => !g.silent), silent: guests.filter(g => g.silent), endMs, ended: ended && !wasRunning };
  const { notify, outcome: decided } = gainsFirst
    ? { notify: notifyArg ?? true, outcome: notifyArg === undefined ? { notify: true, source: 'default' as const, reason: 'create' as const, role: 'organised' as const } : { notify: notifyArg, source: 'caller' as const, role: 'organised' as const } }
    : decideNotify(facts, notifyArg);
  const outcome = wasRunning ? becauseItWasRunning(decided) : decided;
  const reason = outcome?.reason === 'ended' ? (scope.of === 'occurrence' ? 'occurrence-ended' as const : 'series-ended' as const) : outcome?.reason;
  return {
    notify, outcome: { ...outcome!, ...(reason ? { reason } : {}) },
    ended: { ended, endKnown: endMs !== undefined },
  };
}

/** What a delete asks of the server's scheduling, `next` being the blocks it leaves of those it names. */
export function seriesDeleteMail(request: SeriesPeopleRequest, scope: MailScope, next: string[] = []): SeriesMail {
  if (guestsOn(scope.stored, key => request.own?.has(key) ?? false).length + unreadableGuestsOn(scope.stored) === 0) return NO_MAIL;
  const { notify, outcome, ended } = decideSeriesNotify(request, scope, next, false);
  return {
    isOn: notify, outcome, ...(notify ? { organizer: organizerOn([...scope.stored, ...(scope.others ?? [])]) } : {}),
    plan: { notify, outcome, role: 'organised', ...ended, ...seriesGuests(request, notify, scope, next) },
  };
}

/** Whether a call that turns `was` into `next` changes at most reminders and free/busy, which the server mails no one about (measured). */
const isQuietChange = (was: string[], next: string[]) => !next.some((block, i) => raisesNumber(was[i], block));

/**
 * The guest lists a change leaves on `next`, the blocks `was` became, and what it asks of the
 * server's scheduling. A new list goes to the blocks that had the one on `was[main]`, as the web
 * app's does (docs/fastmail-action-availability.md, "A series with guests"); a guest who stays keeps
 * their stored line, answer included unless the call `resetsAnswers`. `left` picks the blocks the
 * call leaves in the record.
 */
export function changeSeriesPeople(
  request: SeriesPeopleRequest, scope: MailScope, was: string[], next: string[], main: number, resetsAnswers: boolean, left: (next: string[]) => string[] = blocks => blocks,
): { next: string[]; mail: SeriesMail } {
  const isSelf = (key: string) => request.own?.has(key) ?? false;
  const { participants, notifyArg } = request;
  const unreadable = unreadableGuestsOn(scope.stored);
  if (participants && unreadable > 0) throw request.unreadable();
  const wanted = participants && invitedGuests(participants, isSelf);
  const stored = guestsOn(scope.stored, isSelf);
  if (stored.length + unreadable + (wanted?.length ?? 0) === 0) return { next, mail: NO_MAIL };

  const gainsFirst = stored.length + unreadable === 0;
  const decided = decideSeriesNotify(request, scope, left(next), gainsFirst);
  const { cn, login } = request.organizer;
  const organizer = organizerOn([...scope.stored, ...(scope.others ?? [])]) ?? `ORGANIZER${cn}:mailto:${login}`;
  const listOf = (block: string) => comparisonState(guestsOn([block], isSelf).map(([key]) => key).sort());
  const list = listOf(was[main]);
  const [silenced, unsilenced] = [new Set<string>(), new Set<string>()];

  const listed = next.map((block, i) => {
    const lineEnding = detectLineEnding(block);
    const byAddress = attendeesByAddress(block);
    const lines = parseAllICalProperties(block, 'ATTENDEE');
    let after = lines;
    if (wanted && listOf(was[i]) === list) {
      const own = lines.filter(line => isSelf(calendarAddressKey(splitPropertyLine(line)!.value)));
      const split = splitPropertyLine(organizer)!;
      const cnParam = split.head.slice(1).find(param => paramName(param) === 'CN');
      const accepted = own.length === 0 && byAddress.size === 0 && wanted.length > 0 && decided.notify
        ? [`ATTENDEE${cnParam ? `;${cnParam}` : ''};PARTSTAT=ACCEPTED:${split.value}`] : [];
      after = [...own, ...accepted, ...wanted.map((guest) => {
        const key = calendarAddressKey(guest.email);
        const held = byAddress.get(key);
        if (held) return keptGuestLine(held, guest.name);
        if (!decided.notify) silenced.add(key);
        return newGuestLine(guest, !decided.notify);
      })];
    }
    if (notifyArg === true) {
      after = after.map((line) => {
        const invited = unsilencedLine(line, isSelf);
        if (invited) unsilenced.add(invited.key);
        return invited?.line ?? line;
      });
    }
    if (after.join('\n') === lines.join('\n')) return block;
    let out = removeAllICalProperties(block, 'ATTENDEE');
    if (after.length > 0) out = insertBeforeEndVEvent(out, after.map(line => foldICalLine(line, lineEnding)).join(lineEnding));
    return hasICalProperty(out, 'ORGANIZER') ? out : replaceICalProperty(out, 'ORGANIZER', foldICalLine(organizer, lineEnding));
  });
  const reset = new Set<string>();
  const stays = new Set(left(listed));
  const changed = !resetsAnswers ? listed : listed.map((block, i) => {
    if (!stays.has(block)) return block;
    const { data, answered } = withAnswersReset(was[i], block, isSelf);
    for (const key of answered) reset.add(key);
    return data;
  });

  // A split is mailed to every guest of both series whatever it changes (measured).
  const isQuiet = scope.of !== 'fromOccurrence' && isQuietChange(was, changed);
  const notify = decided.notify && !isQuiet;
  const outcome: SchedulingOutcome = isQuiet ? { notify: false, source: 'default', reason: 'quiet-fields', role: 'organised' }
    : { ...decided.outcome, ...(silenced.size ? { silentGuests: silenced.size } : {}), ...(unsilenced.size ? { unsilenced: unsilenced.size } : {}), ...(reset.size ? { answersReset: reset.size } : {}) };
  return {
    next: changed,
    mail: {
      isOn: notify, outcome, ...(notify || !request.isOrganised ? { organizer } : {}),
      plan: { notify, outcome, role: 'organised', ...decided.ended, ...seriesGuests(request, notify, scope, left(changed), { was: was[main], is: changed[main] }) },
    },
  };
}
