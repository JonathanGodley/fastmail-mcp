// Readable details for a tool call a person approves (#265). A client hook calls the unlisted
// `approval_preview` tool, which adds numbered fields to the call's input; the tool itself
// then refuses fields that no longer match. The contract is in docs/conventions.md.

import { coerceBool, coerceParticipants, coerceStringArrayStrict, describeUntrustedAt, etcGmtOffsetNote, InvalidInputError, joinCapped, toolJson } from './coerce.js';
import { htmlToText } from './body-format.js';
import { simplifyEmail } from './email-formatter.js';
import { simplifyContact } from './response-formatters.js';
import { buildMailboxPathMap } from './jmap-mailbox-paths.js';
import { resolveMailbox } from './jmap-mailbox-resolve.js';
import { AddressSetUnreadableError } from './caldav-addresses.js';
import { newSeriesRule, newTimesRefused } from './caldav-new-times.js';
import { UpdateNotOrganisedError } from './caldav-scheduling.js';
import {
  describeDropped, describeBothOn, describeDefaults, describeEnds, describeEndsFreed, describeEventLeft, describeKeeps,
  describeMoveEffects, describeNoChange, describeOwnLengths, describeSharedStarts, describeStarts, describeKind, describeLeft,
  describeWhatIsLeft, zoneInWords,
} from './caldav-write-text.js';
import { ruleInWords } from './ical-recurrence-rule.js';
import type { CalDAVCalendarClient } from './caldav-client.js';
import type { CalendarObjectLookup } from './caldav-dav-answers.js';
import type { TaskRecord } from './caldav-task-records.js';
import type { CalendarEvent, CalendarRecurrenceRule, SchedulingFacts } from './caldav-types.js';
import type { GuestFate, GuestPlan, SchedulingReason, SkippedStart, WritePlan } from './caldav-write-results.js';
import { countBlocks, namesPeople, readTask } from './task-record.js';
import type { TaskRow } from './task-record.js';
import { coerceReminders, describeReminder, newEventReminders, ReminderRemovalError, specReminder } from './calendar-reminders.js';
import type { CalendarReminder } from './calendar-reminders.js';
import { memoCallState } from './memo.js';
import type { MemoAccess } from './memo.js';

export const APPROVAL_PREVIEW_TOOL = 'approval_preview';

export type PreviewFields = Record<string, string>;

/** Getters, so a call needs only the credentials of the service it looks in. */
export interface PreviewSources {
  mail(): {
    getEmailById(id: string): Promise<any>;
    getEmailSummaries(ids: string[]): Promise<any[]>;
    getMailboxes(): Promise<any[]>;
    memoAccess(): Promise<MemoAccess>;
  };
  contacts(): { getContactById(id: string): Promise<any> };
  calendar(): {
    // Searches every calendar, so a preview does it once and hands `found` to what follows (#316).
    findCalendarObjectByUID(id: string): Promise<CalendarObjectLookup>;
    getCalendarEventById(id: string, occurrence?: undefined, found?: CalendarObjectLookup): Promise<{ event: CalendarEvent; scheduling: SchedulingFacts }>;
    planCalendarUpdate(id: string, fields: UpdateEventFields, found: CalendarObjectLookup): Promise<WritePlan>;
    planCalendarDelete(id: string, notify: unknown, series: unknown, occurrence: unknown, fromOccurrence: unknown, found: CalendarObjectLookup): Promise<WritePlan>;
    planCalendarResponse(id: string, response: unknown, scope: { occurrence?: unknown; series?: unknown }, found: CalendarObjectLookup): Promise<WritePlan | undefined>;
    planCalendarCreate<T extends { email: string }>(calendarId: string, participants: T[]): Promise<T[]>;
    getCalendars(): Promise<{ calendars: Array<{ id: string; displayName: string }> }>;
  };
  tasks(): { findTask(id: unknown): Promise<{ task: TaskRecord }> };
}

// A phone shows about seven lines of a call's input before it scrolls.
const LISTED_EMAILS = 5;
const LISTED_ATTACHMENTS = 5;
// Wide enough for any ordinary recipient list; a longer one states how many it left out.
const LISTED_PEOPLE = 20;
const NAME_MAX = 40;
const TEXT_MAX = 80;
// The longest address SMTP carries (RFC 5321 section 4.5.3.1.3): an address is never cut.
const ADDRESS_MAX = 254;
const MAILBOX_PATH_MAX = 200;
// A greeting and a sentence or two.
const OPENING_MAX = 300;
// A refusal this server wrote, shown whole.
const REFUSAL_MAX = 500;

// No declared parameter starts with a digit, so these names cannot collide with one. The
// number fixes the order, because some clients sort a call's input by name.
const PREVIEW_KEY = /^\d_[a-z0-9_]+$/;

const LOOKUP_FAILED_KEY = '1_lookup_failed';
// Constant, and accepted only verbatim: this is the one field the server does not look up again.
const LOOKUP_FAILED = 'Could not look this up, so nothing here says what it affects.';

// Set by a builder, from the write's own plan, when the write mails nobody (#296). Unset asks.
const MAILS_NOBODY: unique symbol = Symbol('mails nobody');
type BuiltFields = Record<string, string | undefined> & { [MAILS_NOBODY]?: boolean };
// The tools whose hook answer leaves the decision to the client's own rules when nobody is mailed.
const ASK_ONLY_WHEN_MAILING: ReadonlySet<string> = new Set(['create_calendar_event', 'update_calendar_event']);

/** Stored text as shown, '' when it is absent or blank. */
const shown = (value: unknown, max = NAME_MAX): string => describeUntrustedAt(value, max).trim();

function person(p: { name?: string; email?: string }): string {
  const stored = String(p.email ?? '');
  const address = describeUntrustedAt(stored, ADDRESS_MAX);
  // The mail goes to the stored address, so one the clean-up changed must not read as the clean one.
  const marked = address === stored ? address : `${address} (not exactly as stored)`;
  const name = shown(p.name);
  return name ? `${name} <${marked}>` : marked;
}

const people = (list: any[] | undefined): string | undefined =>
  list?.length ? joinCapped(list.map(person), ', ', LISTED_PEOPLE) : undefined;

/**
 * The opening of what an html-reading recipient is sent: every text part of `htmlBody`, in
 * order. It includes text the html hides, such as a preheader, so it can differ from what they see.
 */
function opening(raw: any): string {
  const text = (raw.htmlBody ?? []).map((part: any) => {
    const value = raw.bodyValues?.[part.partId]?.value ?? '';
    return part.type === 'text/html' ? htmlToText(value, 'unconditional') : value;
  }).join(' ');
  // Line breaks become spaces because the clean-up drops them, joining two words.
  return shown(text.replace(/\s/g, ' '), OPENING_MAX) || '(no readable text)';
}

async function sendFields(args: any, sources: PreviewSources): Promise<Record<string, string | undefined>> {
  const raw = await sources.mail().getEmailById(args.emailId);
  const email = simplifyEmail(raw) as Record<string, any>;
  const files = (email.attachments ?? []).map((a: any) => shown(a.name, TEXT_MAX) || `unnamed ${shown(a.contentType)}`);
  return {
    '1_to': people(raw.to),
    '2_cc': people(raw.cc),
    '3_bcc': people(raw.bcc),
    '4_subject': shown(email.subject, TEXT_MAX) || '(no subject)',
    '5_attachments': files.length ? joinCapped(files, ', ', LISTED_ATTACHMENTS) : undefined,
    '6_from': people(raw.from),
    '7_reply_to': people(raw.replyTo),
    '8_starts': opening(raw),
  };
}

function emailLine(raw: any): string {
  const { subject, date } = simplifyEmail(raw);
  const sender = raw.from?.[0];
  // No double quotes: a client prints the input as JSON, so they would read as \". The subject
  // goes last so that nothing it says can pass for the sender or the date.
  return `${shown(sender?.name) || shown(sender?.email, ADDRESS_MAX) || 'unknown sender'}` +
    `${date ? `, ${date.slice(0, 10)}` : ''}: ${shown(subject, TEXT_MAX) || '(no subject)'}`;
}

async function emailFields(
  verb: string, destination: string, ids: string[], sources: PreviewSources,
): Promise<PreviewFields> {
  const unique = [...new Set(ids)];
  const listed = unique.slice(0, LISTED_EMAILS);
  const byId = new Map((await sources.mail().getEmailSummaries(listed)).map(e => [e.id, e]));
  const fields: PreviewFields = {
    [`1_${verb}`]: `${unique.length} ${unique.length === 1 ? 'email' : 'emails'} to ${destination}`,
  };
  listed.forEach((id, i) => {
    const raw = byId.get(id);
    fields[`2_email_${i + 1}`] = raw ? emailLine(raw) : 'not found';
  });
  if (unique.length > listed.length) fields['3_not_shown'] = `${unique.length - listed.length} more`;
  return fields;
}

const REASON_TEXT: Record<SchedulingReason, string> = {
  'create': 'guests added to an event with none are invited',
  'mailed-guests': 'a guest is one the server mails and the event has not ended',
  'no-mailed-guests': 'no guest is one the server mails',
  'ended': 'the event has ended',
  'received': 'a received invitation that has not ended',
  'organizer-silent': 'the organizer line leaves this event\'s mail to another client',
  'own-copy': 'this changes only your copy of an invitation you received',
  'series-ended': 'its last occurrence has ended',
  'occurrence-ended': 'that occurrence has ended',
  'was-running': 'a guest is one the server mails and the event had not ended before this change',
  'quiet-fields': 'nothing but reminders or free/busy changes',
  'answered': 'you have answered this invitation and its last occurrence has not ended',
  'answered-end-unknown': 'you have answered this invitation, and whether its last occurrence has ended cannot be told',
  'unanswered': 'you have not answered this invitation as a whole',
  'occurrence-answered': 'you have answered an occurrence of this invitation that is neither cancelled nor known to have ended',
  'no-occurrence-answered': 'you have answered no occurrence of this invitation that is neither cancelled nor ended',
  'occurrence-received': 'that occurrence is of an invitation you received and has not ended',
  'occurrence-end-unknown': 'that occurrence is of an invitation you received, and whether it has ended cannot be told',
  'cancelled': 'its organizer has cancelled it',
  'no-reply': 'the calendar server sends no reply about it',
};

const FATE_TEXT: Record<GuestFate, string> = {
  'invited': 'invited',
  // Measured: a title change mails a kept guest, a participants-only change did not
  // (scripts/probes/calendar-notify-switch.probe.mjs, case 5).
  'told': 'may be told of the change; the server decides',
  'cancelled': 'cancelled',
  'silent': 'silent',
  'not mailed': 'not mailed by this write',
};

const FATE_MAILS: Record<GuestFate, boolean> = {
  'invited': true, 'told': true, 'cancelled': true, 'silent': false, 'not mailed': false,
};

/**
 * Whether a planned write may ask the server to mail anyone. A reply goes to the organizer, who
 * is in no guest's fate, and a guest line this server cannot read has no fate at all.
 */
const planMails = (plan: WritePlan): boolean =>
  plan.role === 'unknown' || (plan.role === 'received' && plan.notify) || plan.unreadableGuests > 0
  || plan.guests.some(g => FATE_MAILS[g.fate]);

const guestList = (guests: GuestPlan[], fate = (g: GuestPlan) => ` (${FATE_TEXT[g.fate]})`) =>
  (guests.length ? joinCapped(guests.map(g => `${person(g)}${fate(g)}`), ', ', LISTED_PEOPLE) : undefined);

/** Reminders in words (#200), undefined for none. */
const reminderList = (reminders: CalendarReminder[]) =>
  (reminders.length ? joinCapped(reminders.map(r => shown(describeReminder(r), TEXT_MAX)), '; ', LISTED_PEOPLE) : undefined);

/** The fields an update or delete adds from the write's own plan (#271), so they say what it sends. */
function planFields(plan: WritePlan, byChange: boolean): Record<string, string | undefined> {
  const { outcome } = plan;
  const email = outcome === undefined ? undefined
    : outcome.source === 'caller'
      ? (outcome.notify ? 'yes: notify is true' : 'no: notify is false')
      : `${outcome.notify ? 'yes' : 'no'} by default: ${REASON_TEXT[outcome.reason!]}`;
  if (plan.role === 'received') {
    const list = guestList(plan.guests, () => '');
    return {
      '3_email': email,
      // Cyrus runs only the reply for an attendee's copy: the list is the organizer's to send.
      '4_guests': list && `${list} (the organizer's list; not mailed by this write)`,
    };
  }
  const of = (change: GuestPlan['change']) => guestList(plan.guests.filter(g => g.change === change));
  return {
    '3_email': email,
    '4_answers_reset': outcome?.answersReset ? `${outcome.answersReset} ${outcome.answersReset === 1 ? 'guest' : 'guests'}, to not answered, because the start changes` : undefined,
    ...(byChange ? { '4_added': of('added'), '4_kept': of('kept'), '4_removed': of('removed'), '4_on_other_occurrences': of('elsewhere') } : { '4_guests': guestList(plan.guests) }),
  };
}

const reminderFields = (plan: WritePlan): Record<string, string | undefined> => ({
  '5_reminders_added': plan.reminders && (describeDefaults(plan.reminders) ?? reminderList(plan.reminders.added)),
  '5_reminders_removed': plan.reminders && reminderList(plan.reminders.removed),
});

type UpdateEventFields = Parameters<CalDAVCalendarClient['updateCalendarEvent']>[1];

/**
 * update_calendar_event's arguments as its handler in index-calendar-calls.ts passes them to the client. Kept in
 * step by hand, which update-event-mapping.test.ts checks: tool-schema-handler-wiring.test.ts reads that
 * handler's own destructure as text.
 */
function updateEventFields(args: any): UpdateEventFields {
  const {
    title, description, start, end, location, timeZone, transparency, notify, reminders, replaceReminders, occurrence, fromOccurrence, series, moveSeriesTo, recurrenceRule,
  } = args;
  return {
    title, description, start, end, location, timeZone, transparency, notify, reminders, replaceReminders, occurrence, fromOccurrence, series, moveSeriesTo, recurrenceRule,
    participants: coerceParticipants(args.participants),
    clearFields: coerceStringArrayStrict(args.clearFields, 'clearFields'),
  };
}

const eventTitle = (event: { title?: string }) => shown(event.title, TEXT_MAX) || 'an event with no title';

function eventWhen(event: CalendarEvent): string {
  const clock = (time: string | undefined, unresolvedZone: string | undefined) =>
    time && shown(time) + (unresolvedZone ? ` (${shown(unresolvedZone)} time)` : '');
  const { start, end, unresolvedTimeZone, unresolvedEndTimeZone } = event;
  // The event does not say whether an unlabelled end shares the start's unresolved zone.
  return [clock(start, unresolvedTimeZone), clock(end, unresolvedEndTimeZone)].filter(Boolean).join(' to ');
}

const occurrenceDate = ({ on, now }: { on: string; now?: string }) => (now === undefined ? on : `${now}, moved from ${on}`);
const occurrenceWhen = (of: { on: string; now?: string }) => `one occurrence, on ${occurrenceDate(of)}`;

const seriesWhen = (series: NonNullable<WritePlan['series']>) => {
  const { firstStart: { before, after }, from } = series;
  const moves = after === before || (from && laterOnesMove(series)) ? '' : `, which moves to ${shown(after)}`;
  return `${from ? `this occurrence and every later one, from ${from.now === undefined ? '' : `${shown(from.now)}, moved from `}` : 'every occurrence, the first on '}${shown(before)}${moves}`;
};

/** Whether a change moves the occurrences after the one it names, which stays at a start of its own. */
const laterOnesMove = ({ firstStart: { before, after }, from }: NonNullable<WritePlan['series']>) =>
  before !== after && from !== undefined && (from.now !== undefined || from.keeps?.what.includes('start') === true);

/** What becomes of the series a write cuts in two (#146), and of the edited and deleted occurrences on the later side. */
function cutFields({ series, unchanged }: WritePlan): Record<string, string | undefined> {
  if (!series?.from || unchanged) return {};
  const { ends, parts, remaining, keeps, bothOn } = series.from;
  const { before, after } = series.firstStart;
  const isDelete = series.dropped !== undefined;
  return {
    '3_original': `keeps the earlier occurrences and ends ${describeEnds(ends)}`,
    '3_new_series': isDelete ? undefined : `the change goes to a new series${remaining === undefined ? '' : ` of the ${remaining} left`}`,
    '3_keeps': keeps && `this occurrence ${describeKeeps(keeps, 'planned')}, and the later ones change`,
    '3_later_ones_move': laterOnesMove(series) ? `the series' start for this occurrence, ${shown(before)}, becomes ${shown(after)}, and the later ones move with it` : undefined,
    '4_on_both_series': bothOn && `an occurrence on ${describeBothOn(bothOn)}`,
    '4_go_to_new_series': isDelete ? undefined : describeDropped(parts),
  };
}

const becomes = (change: { before: string; after: string } | undefined) => change && `${shown(change.before, OPENING_MAX)}, which becomes ${shown(change.after, OPENING_MAX)}`;

/** When a start daylight saving skips really falls (#146), and what the rest of the series does. */
const startWords = ({ falls, clock, zone }: SkippedStart, isOneOccurrence: boolean) => {
  const time = clock.slice(11).replace(/:00$/, '');
  return `${falls}, because daylight saving skips ${time} that day in ${zone}${isOneOccurrence ? '' : `; the others start at ${time} there`}`;
};

/** What a write does to the repeat (#146): the rule it sets, and what it does away with. */
function repeatFields(plan: WritePlan): Record<string, string | undefined> {
  const { series, repeats, unchanged, skippedStart, putOnFloating: floating } = plan;
  const { switched, length, zone, endZone } = series ?? {};
  const { otherDates, retimed, tookAlong, keepStart, undeleted, extra, fewer, more, pastEnd } = describeMoveEffects(series ?? {});
  return {
    '3_becomes': switched && `${series?.from ? 'that occurrence and every later one become' : 'every occurrence becomes'} ${describeKind(switched)}${describeLeft(switched)}`,
    '3_no_change': unchanged && `nothing will be written: ${shown(describeNoChange(unchanged), REFUSAL_MAX)}`,
    '3_repeats': series?.stopsRepeating ? `no longer: one event is left, on ${shown(series.firstStart.after)}` : repeats ? repeatWords(repeats.rule, repeats.untilZone) : becomes(series?.move?.rule ?? switched?.rule),
    '3_starts': skippedStart && startWords(skippedStart, plan.occurrence !== undefined),
    '3_times': floating && `${[floating.start, floating.end].filter(Boolean).join(' to ')} on floating time${floating.losesZone ? ': the time zone is taken off' : ''}`,
    '3_time_zone': zone ? becomes({ before: zoneInWords(zone.before), after: zoneInWords(zone.after) })
      : endZone && `the end is stored in ${zoneInWords(endZone.name)}, which is taken off${describeEndsFreed(endZone)}`,
    '3_own_clock': zone?.clock && `on the series' own clock the first start moves from ${zone.clock.before} to ${zone.clock.after}`,
    '3_length': length && [length.before === length.after ? length.after : becomes(length), length.keepOwn && describeOwnLengths(length.keepOwn)].filter(Boolean).join('; '),
    '3_free_busy': switched && `${switched.transparency}, for ${series?.from ? 'all of them' : 'every occurrence'}${switched.left?.keepsFreeBusy ? ` but those ${describeWhatIsLeft(switched.left)}` : ''}`,
    '3_repeat_end': becomes(series?.ruleEnd),
    '4_after_the_end': pastEnd,
    '4_shared_starts': series?.sharedStarts ? describeSharedStarts(series.sharedStarts) : plan.occurrence?.sharesStart && 'another occurrence of the series starts at that time too',
    '4_edited_times': switched?.edited ? `edited occurrences then start: ${describeStarts(switched.edited)}` : retimed,
    '4_other_dates': otherDates,
    '4_moved_with_it': tookAlong,
    '4_kept_starts': keepStart,
    '4_fewer': fewer,
    '4_more': more,
    '4_no_longer_deleted': undeleted,
    '4_extra': extra,
    '4_drops': series?.dropped && describeDropped(series.dropped),
    '4_event_left': series?.dropped && describeEventLeft(series.dropped, 'is'),
    '5_cannot_be_remade': series?.notRemakeable && 'create_calendar_event cannot make a series with these times and this repeat rule again',
  };
}

async function eventFields(
  verb: string, args: any, sources: PreviewSources,
): Promise<BuiltFields> {
  const calendar = sources.calendar();
  const found = await calendar.findCalendarObjectByUID(args.eventId);
  const { event, scheduling } = await calendar.getCalendarEventById(args.eventId, undefined, found);
  const one = args.occurrence != null;
  const all = coerceBool(args.series, 'series');
  // Beside `series` or `fromOccurrence` it is refused, which the plan finds.
  const from = args.fromOccurrence != null;
  const deletesOne = one && verb === 'delete' && !all && !from;
  let plan: WritePlan | undefined;
  // On a series with no organizer, or with no guest on any occurrence, it mails no one, planned or not.
  const hasGuests = scheduling.mailed.length + scheduling.silent.length > 0 || scheduling.hasOtherGuests;
  const planned = deletesOne && (scheduling.role === 'none' || (scheduling.role === 'organised' && !hasGuests));
  let refused: string | undefined;
  try {
    plan = verb === 'change'
      ? await calendar.planCalendarUpdate(args.eventId, updateEventFields(args), found)
      : await calendar.planCalendarDelete(args.eventId, args.notify, args.series, args.occurrence, args.fromOccurrence, found);
  } catch (err) {
    // The write will refuse as the plan did; the prompt says why when no argument can fix it,
    // and otherwise that it cannot tell what the write would send.
    if (err instanceof UpdateNotOrganisedError) refused = shown(err.why, REFUSAL_MAX);
    if (err instanceof ReminderRemovalError) refused = `would remove ${reminderList(err.wouldRemove)}, and replaceReminders is not set`;
  }
  // Shown whenever the default turns on it, so an event ending after the prompt changes what was approved.
  // An update that moves the event is judged on its new end, while `eventWhen` shows the stored one.
  const moved = verb === 'change' && (args.start !== undefined || args.end !== undefined);
  const ends = plan?.outcome?.source !== 'default' ? undefined
    : !plan.endKnown ? `${moved ? 'the new end is' : 'end'} unreadable, so counted as not ended`
      : `${moved ? 'the new end ' : ''}${plan.ended ? 'has ended' : 'has not ended'}`;
  const whose = scheduling.role === 'organised' ? ' (you)' : scheduling.role === 'unknown' ? ' (cannot tell whether this is you)'
    : ' (not you: an invitation you received)';
  const cannotTell = scheduling.role === 'unknown' ? 'cannot tell: this account\'s calendar addresses could not be read'
    : 'cannot tell: the server could not plan this write now';
  return {
    [`1_${verb}`]: `${deletesOne ? 'one occurrence of ' : ''}${eventTitle(plan?.occurrence ?? event)}`,
    '2_when': deletesOne ? (plan?.occurrence ? occurrenceDate(plan.occurrence) : shown(args.occurrence)) : plan?.series ? seriesWhen(plan.series)
      : from ? `this occurrence and every later one, from ${shown(args.fromOccurrence)}`
      : all ? `every occurrence, the first on ${eventWhen(event)}`
      : one ? occurrenceWhen(plan?.occurrence ?? { on: shown(args.occurrence) }) : [eventWhen(event), ends].filter(Boolean).join(', '),
    ...(plan ? { ...planFields(plan, verb === 'change' && args.participants !== undefined), ...repeatFields(plan), ...cutFields(plan), ...reminderFields(plan) }
      : refused !== undefined ? { '3_refused': refused } : { '3_email': planned ? undefined : cannotTell }),
    '4_unreadable_guests': plan?.unreadableGuests
      ? `${plan.unreadableGuests} this server cannot read, so cannot tell whether the calendar server mails them` : undefined,
    '3_deletes_by': plan?.occurrence?.isDeclined && 'declining it: it stays stored, and list_calendar_events still lists it',
    '4_may_email': (one || all) && plan?.role === 'received' && plan.notify && event.organizer ? `${person(event.organizer)}, the organizer` : undefined,
    // Deleting someone else's event can send them a decline.
    '6_organizer': event.organizer && `${person(event.organizer)}${whose}`,
    // A write to a whole series, or to an occurrence and every later one, reaches many, so it asks whoever is mailed.
    [MAILS_NOBODY]: plan !== undefined && !plan.series && !planMails(plan),
  };
}

/** An answer mails the organizer alone, and only if it is written: a refusal or a no-op mails nobody. */
async function respondFields(args: any, sources: PreviewSources): Promise<Record<string, string | undefined>> {
  const calendar = sources.calendar();
  const found = await calendar.findCalendarObjectByUID(args.eventId);
  const { event } = await calendar.getCalendarEventById(args.eventId, undefined, found);
  const one = args.occurrence != null;
  const all = coerceBool(args.series, 'series');
  // One that fails is refused by the write too, whose own message says why.
  const plan = one || all ? await calendar.planCalendarResponse(args.eventId, args.response, { occurrence: args.occurrence, series: args.series }, found).catch(() => undefined) : undefined;
  const kept = plan?.keptAnswers;
  return {
    '1_answer': eventTitle(plan?.occurrence ?? event),
    '2_when': all ? (plan?.series ? seriesWhen(plan.series) : `every occurrence, the first on ${eventWhen(event)}`)
      : one ? occurrenceWhen(plan?.occurrence ?? { on: shown(args.occurrence) }) : eventWhen(event),
    '3_no_change': plan?.unchanged && 'nothing will be written: that answer is already given',
    '3_sending': shown(String(args.response ?? '').toLowerCase()),
    '4_would_email': plan?.unchanged ? undefined : event.organizer && person(event.organizer),
    '5_keep_their_answer': kept === undefined ? undefined : `${kept} ${kept === 1 ? 'occurrence' : 'occurrences'} you answered separately`,
  };
}

/** Every memo the call would remove, as set_email_memo's own lookup finds them, or why it would refuse. */
async function memoFields(args: any, sources: PreviewSources): Promise<PreviewFields> {
  const text = typeof args.text === 'string' ? args.text : '';
  const state = await memoCallState(await sources.mail().memoAccess(), String(args.emailId).trim(), text);
  const memoText = (value: string) => shown(value.replace(/\s/g, ' '), OPENING_MAX) || '(no text)';
  const fields: PreviewFields = { '1_memo_on': emailLine(state.target) };
  if (state.refusal !== undefined) {
    fields['2_refused'] = shown(state.refusal, OPENING_MAX);
    return fields;
  }
  const { memos } = state;
  if (memos.length === 0) fields['2_removes'] = 'no memo';
  memos.slice(0, LISTED_EMAILS).forEach((m, i) => {
    fields[`2_removes_${i + 1}`] = memoText(m.text);
  });
  if (memos.length > LISTED_EMAILS) fields['3_not_shown'] = `${memos.length - LISTED_EMAILS} more`;
  fields['4_new_memo'] = text.trim() === '' ? 'clear the memo' : memoText(text);
  return fields;
}

/** A rule the write accepts, in words that follow "repeats"; `untilZone` is the clock `until` is on. */
function repeatWords(rule: CalendarRecurrenceRule, untilZone: string | undefined): string {
  const { count, until } = rule;
  const clock = untilZone === undefined ? '' : ` (${untilZone} time${etcGmtOffsetNote(untilZone)})`;
  const end = count !== undefined ? `${count} ${count === 1 ? 'time' : 'times'}` : until !== undefined ? `until ${until}${clock}` : 'with no end';
  return `${ruleInWords(rule)}, ${end}`;
}

async function newEventFields(args: any, sources: PreviewSources): Promise<BuiltFields> {
  const { calendars } = await sources.calendar().getCalendars();
  const wanted = String(args.calendarId).trim();
  const calendar = calendars.find(c => c.id === wanted) ?? calendars.find(c => c.displayName === wanted);
  const listed = coerceParticipants(args.participants) ?? [];
  const notify = coerceBool(args.notify, 'notify') ?? true;
  const fields: BuiltFields = { '1_calendar': calendar ? shown(calendar.displayName, TEXT_MAX) : 'not found' };
  let refused = false;
  try {
    // Times that are wrong without a rule too get no `ask`, with one or without.
    const series = newTimesRefused(args) ? undefined : newSeriesRule(args);
    if (series) fields['3_repeats'] = repeatWords(series.rule, series.untilZone);
    if (series?.skippedStart) fields['3_starts'] = startWords(series.skippedStart, false);
    const reminders = coerceReminders(args.reminders);
    // A date-only start is the one spelling create makes an all-day event from.
    const allDay = /^\d{4}-\d{2}-\d{2}$/.test(String(args.start).trim());
    if (reminders) fields['3_reminders'] = reminderList(newEventReminders(reminders, allDay).map(specReminder)) ?? 'none';
  } catch (err) {
    fields['3_refused'] = shown((err as Error).message, REFUSAL_MAX);
    refused = true;
  }
  if (!calendar) return fields;
  // An email reminder goes to this account alone, so it is not counted.
  if (listed.length === 0) return { ...fields, [MAILS_NOBODY]: !refused };
  try {
    const guests = await sources.calendar().planCalendarCreate(wanted, listed);
    fields[notify ? '2_will_email' : '2_will_not_email'] = people(guests);
    fields[MAILS_NOBODY] = !refused && (!notify || guests.length === 0);
  } catch (err) {
    if (err instanceof AddressSetUnreadableError) fields['2_email'] = 'cannot tell: this account\'s calendar addresses could not be read';
    else fields['2_refused'] = shown(err instanceof Error ? err.message : String(err), REFUSAL_MAX);
  }
  return fields;
}

async function contactFields(
  verb: string, args: any, sources: PreviewSources,
): Promise<Record<string, string | undefined>> {
  const card = await sources.contacts().getContactById(String(args.contactId).trim());
  const { name, organization } = simplifyContact(card);
  return {
    [`1_${verb}`]: shown(name, TEXT_MAX) || shown(organization, TEXT_MAX) || 'a contact with no name',
    '2_emails': people(Object.values(card.emails ?? {}).map((e: any) => ({ email: e.address }))),
  };
}

const WORDED_RULE_PARTS = new Set(['frequency', 'interval', 'byDay', 'count', 'until']);
const WORDED_FREQUENCIES = new Set(['daily', 'weekly', 'monthly', 'yearly']);

/** A stored task's repeat in words. One written by another app can say more than the words do. */
function taskRepeats({ recurrenceRule: rule, timeZone }: TaskRow): string | undefined {
  if (rule === undefined) return undefined;
  if (typeof rule === 'string' || !WORDED_FREQUENCIES.has(rule.frequency) || !Object.keys(rule).every(part => WORDED_RULE_PARTS.has(part))) {
    return 'on a rule these tools cannot put in words';
  }
  return shown(repeatWords(rule, timeZone), OPENING_MAX);
}

async function taskFields(args: any, sources: PreviewSources): Promise<Record<string, string | undefined>> {
  const { task } = await sources.tasks().findTask(args.taskId);
  const read = readTask(task.data);
  const row = read.kind === 'task' ? read.row : undefined;
  const zone = row?.timeZone === undefined ? '' : ` (${shown(row.timeZone)} time)`;
  const noDue = row?.outOfShape === undefined ? 'no due date' : 'none that this server can read';
  const parts = countBlocks(task.data, 'VTODO');
  return {
    '1_delete': row ? shown(row.title, TEXT_MAX) || 'a task with no title' : 'a task this server cannot read',
    '2_list': shown(task.list.name, TEXT_MAX),
    '3_due': row && (row.due === undefined ? noDue : `${shown(row.due)}${zone}`),
    '4_repeats': row && taskRepeats(row),
    '5_may_email': namesPeople(task.data) ? 'the people this task names, which another app put on it' : undefined,
    '6_also_deletes': countBlocks(task.data, 'VEVENT') > 0 ? 'the calendar event stored in the same record' : undefined,
    '7_parts': parts > 1 ? `the record holds ${parts} task parts, all deleted together` : undefined,
  };
}

function mailboxPath(mailboxes: any[], input: string): string {
  const mailbox = resolveMailbox(mailboxes, input);
  return shown(buildMailboxPathMap(mailboxes).paths.get(mailbox.id) ?? mailbox.name, MAILBOX_PATH_MAX)
    || `a mailbox with no name (${shown(mailbox.id)})`;
}

async function moveFields(ids: string[], args: any, sources: PreviewSources): Promise<PreviewFields> {
  return emailFields('move', mailboxPath(await sources.mail().getMailboxes(), args.targetMailbox), ids, sources);
}

const PREVIEWS: Record<string, (args: any, sources: PreviewSources) => Promise<BuiltFields>> = {
  send_draft: sendFields,
  delete_email: (args, sources) => emailFields('delete', 'Trash', [args.emailId], sources),
  bulk_delete: (args, sources) => emailFields('delete', 'Trash', coerceStringArrayStrict(args.emailIds, 'emailIds') ?? [], sources),
  move_email: (args, sources) => moveFields([args.emailId], args, sources),
  bulk_move: (args, sources) => moveFields(coerceStringArrayStrict(args.emailIds, 'emailIds') ?? [], args, sources),
  delete_contact: (args, sources) => contactFields('delete', args, sources),
  update_contact: (args, sources) => contactFields('change', args, sources),
  create_calendar_event: newEventFields,
  delete_calendar_event: (args, sources) => eventFields('delete', args, sources),
  update_calendar_event: (args, sources) => eventFields('change', args, sources),
  respond_to_calendar_event: respondFields,
  delete_task: taskFields,
  set_email_memo: memoFields,
  delete_mailbox: async (args, sources) => (
    { '1_delete': mailboxPath(await sources.mail().getMailboxes(), args.mailbox) }
  ),
};

export const PREVIEWED_TOOLS: readonly string[] = Object.keys(PREVIEWS);

async function buildPreview(
  tool: string, args: any, sources: PreviewSources,
): Promise<{ fields: PreviewFields; mailsNobody: boolean }> {
  const built = await PREVIEWS[tool](args, sources);
  return {
    fields: Object.fromEntries(Object.entries(built).filter((f): f is [string, string] => !!f[1])),
    mailsNobody: ASK_ONLY_WHEN_MAILING.has(tool) && built[MAILS_NOBODY] === true,
  };
}

/** Separates the preview fields from the parameters. Only a previewed tool has any. */
export function splitPreview(
  tool: string, args: Record<string, unknown>,
): { args: Record<string, unknown>; preview?: Record<string, unknown> } {
  if (!Object.hasOwn(PREVIEWS, tool)) return { args };
  const isPreview = ([key]: [string, unknown]) => PREVIEW_KEY.test(key);
  const entries = Object.entries(args);
  if (!entries.some(isPreview)) return { args };
  return {
    args: Object.fromEntries(entries.filter(e => !isPreview(e))),
    preview: Object.fromEntries(entries.filter(isPreview)),
  };
}

/** Refuses a call whose preview fields are not what this server would show for it now. */
export async function assertPreviewMatches(
  tool: string, args: Record<string, unknown>, preview: Record<string, unknown>, sources: PreviewSources,
): Promise<void> {
  const keys = Object.keys(preview);
  if (keys.length === 1 && preview[LOOKUP_FAILED_KEY] === LOOKUP_FAILED) return;
  const { fields: current } = await buildPreview(tool, args, sources);
  if (keys.length === Object.keys(current).length && keys.every(key => preview[key] === current[key])) return;
  throw new InvalidInputError(
    'Nothing was done: the details shown for approval do not match the item now. ' +
    'Call the tool again with its own parameters only; the numbered fields are added by the approval hook.',
  );
}

/**
 * The `approval_preview` tool: answers a PreToolUse hook with the call's input, details first.
 * `input` is the call's input as JSON text, which is how a hook's `${tool_input}` arrives.
 */
export async function approvalPreview(
  request: any, sources: PreviewSources,
): Promise<Array<{ type: 'text'; text: string }>> {
  const tool = String(request.tool).replace(/^mcp__.*__/, '');
  if (!Object.hasOwn(PREVIEWS, tool)) throw new InvalidInputError('approval_preview does not cover this tool.');
  const { args } = splitPreview(tool, JSON.parse(request.input));
  let fields: PreviewFields;
  let mailsNobody = false;
  try {
    ({ fields, mailsNobody } = await buildPreview(tool, args, sources));
  } catch {
    fields = { [LOOKUP_FAILED_KEY]: LOOKUP_FAILED };
  }
  return [{
    type: 'text',
    text: toolJson({
      hookSpecificOutput: {
        hookEventName: 'PreToolUse',
        ...(mailsNobody ? {} : { permissionDecision: 'ask', permissionDecisionReason: 'Check the details above before approving.' }),
        updatedInput: { ...fields, ...args },
      },
    }),
  }];
}
