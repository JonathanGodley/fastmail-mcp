import { attendeesByAddress } from './caldav-scheduling.js';
import type { Participant, SchedulingFacts, SchedulingRole } from './caldav-types.js';
import type { GuestFate, GuestPlan, SchedulingOutcome, SchedulingReason, WritePlan } from './caldav-write-results.js';
import { splitPropertyLine } from './ical-line.js';
import { parseAllICalProperties } from './ical-properties.js';

/**
 * Each attendee's fate from the stored VEVENT and the one the write sends (`after` undefined for a
 * delete). An attendee was invited when the stored event was organised and their line mailed;
 * a write that leaves the event anything but organised mails no attendee.
 */
export function planGuests(
  before: string, after: string | undefined, storedRole: SchedulingRole, role: SchedulingRole, notify: boolean,
  facts: { isSelf: (key: string) => boolean },
): Pick<WritePlan, 'guests' | 'unreadableGuests'> {
  // The stored event's: a write neither adds such a line nor takes one away.
  const unreadableGuests = parseAllICalProperties(before, 'ATTENDEE').filter(line => !splitPropertyLine(line)).length;
  const was = attendeesByAddress(before);
  const now = after === undefined ? new Map<string, { line: string; guest: Participant }>() : attendeesByAddress(after);
  const guests: GuestPlan[] = [];
  for (const key of new Set([...now.keys(), ...was.keys()])) {
    const b = was.get(key);
    const e = now.get(key);
    if (facts.isSelf(key)) continue;
    const invited = storedRole === 'organised' && !!b && !b.guest.silent;
    const mailed = (yes: GuestFate): GuestFate => (notify ? yes : 'not mailed');
    let fate: GuestFate;
    if (role !== 'organised') fate = 'not mailed';
    // Marking an invited attendee silent itself sends them a cancel (probe case O7).
    else if (e?.guest.silent) fate = invited ? mailed('cancelled') : 'silent';
    else if (e) fate = mailed(invited ? 'told' : 'invited');
    else fate = invited ? mailed('cancelled') : 'not mailed';
    const { email, name } = (e ?? b)!.guest;
    guests.push({ email, ...(name ? { name } : {}), change: b && e ? 'kept' : e ? 'added' : 'removed', fate });
  }
  return { guests, unreadableGuests };
}

/**
 * The notify default for an update or delete (#271): on unless the event has ended or its
 * organizer is silent, and for an organised event only when some guest is one the server mails.
 * The ended test is ours because the server keeps scheduling for about a week after the end
 * (`caldav_historical_age` in Cyrus).
 */
export function defaultNotify(facts: { role: SchedulingRole; mailed: number; ended: boolean; organizerSilent?: boolean }): boolean {
  if (facts.ended || facts.organizerSilent) return false;
  if (facts.role === 'received') return true;
  return facts.role === 'organised' && facts.mailed > 0;
}

export function decideNotify(
  facts: SchedulingFacts, notifyArg: boolean | undefined,
): { notify: boolean; outcome?: SchedulingOutcome } {
  const notify = notifyArg ?? defaultNotify({ ...facts, mailed: facts.mailed.length });
  if (facts.role !== 'organised' && facts.role !== 'received') return { notify };
  const reason: SchedulingReason = facts.ended ? 'ended'
    : facts.organizerSilent ? 'organizer-silent'
      : facts.role === 'received' ? 'received'
        : facts.mailed.length > 0 ? 'mailed-guests' : 'no-mailed-guests';
  return {
    notify,
    outcome: notifyArg === undefined
      ? { notify, source: 'default', reason, role: facts.role }
      : { notify, source: 'caller', role: facts.role },
  };
}

/** The outcome of a call that leaves a series over which was not over before it. */
export const becauseItWasRunning = <T extends SchedulingOutcome | undefined>(outcome: T): T =>
  (outcome?.reason === 'mailed-guests' ? { ...outcome, reason: 'was-running' } : outcome);

const SCHEDULING_REASON_TEXT: Record<SchedulingReason, string> = {
  'create': ', by default',
  'mailed-guests': ', by default, because the event has a guest the server mails and has not ended',
  'no-mailed-guests': ', by default, because no guest on the event is one the server mails',
  'ended': ', by default, because the event has ended',
  'received': ', by default, because this is an invitation you received and it has not ended, so the organizer can be sent your reply (on a delete, a decline)',
  'organizer-silent': ', by default, because the organizer line tells the server to leave this event\'s mail to another client',
  'own-copy': ', as always for a change to your own copy of an invitation you received',
  'series-ended': ', by default, because the last occurrence has ended',
  'occurrence-ended': ', by default, because that occurrence has ended',
  'was-running': ', by default, because the event has a guest the server mails and had not ended before this change',
  'quiet-fields': ', as always for a change to nothing but the reminders or free/busy of a repeating event, or of one occurrence',
  'answered': ', by default, because you have answered this invitation and its last occurrence has not ended',
  'answered-end-unknown': ', by default, because you have answered this invitation, and whether its last occurrence has ended cannot be told',
  'unanswered': ', by default, because you have not answered this invitation as a whole',
  'occurrence-answered': ', by default, because you have answered an occurrence of this invitation that is neither cancelled nor known to have ended',
  'no-occurrence-answered': ', by default, because you have answered no occurrence of this invitation that is neither cancelled nor ended',
  'occurrence-received': ', by default, because that occurrence is of an invitation you received and has not ended',
  'occurrence-end-unknown': ', by default, because that occurrence is of an invitation you received, and whether it has ended cannot be told',
  'cancelled': ', by default, because its organizer has cancelled it',
  'no-reply': ', as always where an invitation does not list you, or leaves your replies to another client',
};

/** For a write not shown to be stored as sent, which cannot say what became of the answers. */
export const withoutReset = ({ answersReset: _, ...outcome }: SchedulingOutcome): SchedulingOutcome => outcome;

/** The sentence a calendar write's result carries about scheduling; '' when it has nothing to say. */
export function describeScheduling(outcome: SchedulingOutcome | undefined): string {
  if (!outcome) return '';
  const why = outcome.source === 'caller' ? ', as you asked' : SCHEDULING_REASON_TEXT[outcome.reason!];
  const plural = (n: number, one: string, many: string) => `${n} ${n === 1 ? one : many}`;
  let text = outcome.notify
    ? `Scheduling was left on${why}: the calendar server decides what to mail.`
    : `Scheduling was suppressed${why} (Scheduling-Enabled: F): the calendar server was asked to mail no one about this write.`;
  if (outcome.silentGuests) {
    text += ` ${plural(outcome.silentGuests, 'guest was', 'guests were')} written silent, so later changes do not mail them either; notify: true on an update invites them.`;
  }
  if (outcome.unsilenced) {
    text += ` ${plural(outcome.unsilenced, 'silent guest', 'silent guests')} had the silent mark removed, which asks the server to invite them.`;
  }
  if (outcome.answersReset) {
    text += ` ${plural(outcome.answersReset, 'guest\'s answer was', 'guests\' answers were')} reset to not answered, because the start changed.`;
  }
  return text;
}

/** The scheduling part of the plan for a write to a series with no guests. */
export const NO_ONE_MAILED = { notify: false, role: 'none', ended: false, endKnown: true, guests: [], unreadableGuests: 0 } satisfies WritePlan;

export const SUPPRESS_SCHEDULING = { 'Scheduling-Enabled': 'F' } as const;
// On a received copy, a DELETE also sends the organizer a decline unless Schedule-Reply is off.
export const SUPPRESS_SCHEDULING_DELETE = { 'Scheduling-Enabled': 'F', 'Schedule-Reply': 'F' } as const;
