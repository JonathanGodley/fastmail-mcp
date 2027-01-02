import { displayInstant } from './caldav-display-clock.js';
import { classifyWrittenLine } from './caldav-event-display.js';
import type { WrittenSides } from './caldav-event-times.js';
import { CALENDAR_UID_ECHO_LIMIT, CALENDAR_URL_ECHO_LIMIT, counted, quotedHandle, WRITTEN_ZONE_ECHO_LIMIT } from './caldav-limits.js';
import { describeScheduling } from './caldav-notify.js';
import { UNREADABLE_START } from './caldav-series-request.js';
import type { DateMove, DroppedParts, FromOccurrence, KindSwitch, OtherDates, Recount, ReminderChanges, ReminderOutcome, SeriesEnd, SeriesShift } from './caldav-series-types.js';
import type { CalendarZoneWriteInfo } from './caldav-types.js';
import type { CreateCalendarEventResult, DeleteCalendarEventResult, NoChange, SchedulingOutcome, UpdateCalendarEventResult } from './caldav-write-results.js';
import { zoneNamesEqual } from './caldav-zones.js';
import { describeReminder } from './calendar-reminders.js';
import { describeUntrustedAt, etcGmtOffsetNote, joinCapped, toolJson, ZONE_ECHO_LIMIT } from './coerce.js';

/** `classifyWrittenLine` for a side as given, whose second pass through a repeated hour a repeating event's length can end in. */
export function classifyWrittenSide({ formatted, zone }: WrittenSides[number], configuredZone: string): CalendarZoneWriteInfo {
  if (!formatted.secondPass || zone === undefined) return classifyWrittenLine(formatted.line, configuredZone);
  const time = displayInstant(formatted.ms!, configuredZone);
  return { kind: 'zoned', zone, time, ...(zoneNamesEqual(zone, configuredZone) ? {} : { native: displayInstant(formatted.ms!, zone) }) };
}

/** An excluded occurrence as the caller reads it, then where and as what it was written. */
export function describeExcludedOccurrence(excluded: string, written: CalendarZoneWriteInfo, writtenAs: string | undefined): string {
  if (written.kind === 'allday') return `${excluded} (all-day, no time component)`;
  if (written.kind === 'floating') return `${excluded} (floating, no time zone)`;
  return `${excluded} (written in ${describeCalendarZoneWrite(written)}${writtenAs === undefined ? '' : ` as ${writtenAs}`})`;
}

function describeCalendarZoneWrite(info: CalendarZoneWriteInfo): string {
  switch (info.kind) {
    case 'zoned': return `zone "${describeUntrustedAt(info.zone, WRITTEN_ZONE_ECHO_LIMIT)}"${etcGmtOffsetNote(info.zone ?? '')}`;
    case 'utc': return 'UTC';
    case 'floating': return 'floating (no zone)';
    case 'allday': return 'all-day (no time component)';
  }
}

/** The times a create or update wrote (#257): each as a read shows it, then where it was written. */
function describeWrittenTimes(sides: Array<['start' | 'end', CalendarZoneWriteInfo | undefined]>): string {
  const parts: string[] = [];
  for (const [label, info] of sides) {
    if (!info) continue;
    const time = info.time === undefined ? '' : ` ${info.time}`;
    parts.push(info.kind === 'allday' ? `${label}${time} (all-day, no time component)`
      : info.kind === 'floating' ? `${label}${time} (written floating, with no zone)`
        : `${label}${time} (written in ${describeCalendarZoneWrite(info)}${info.native === undefined ? '' : ` as ${info.native}`})`);
  }
  const text = parts.join('; ');
  return text === '' ? '' : `${text[0].toUpperCase()}${text.slice(1)}.`;
}

// The sentence create_calendar_event appends, from the written result only (#157).
export function describeCreateCalendarEventResult(result: CreateCalendarEventResult): string {
  const scheduling = describeScheduling(result.scheduling);
  return ` ${[describeWrittenTimes([['start', result.start], ['end', result.end]]), scheduling, result.lengthNote].filter(Boolean).join(' ')}`;
}

// As above, for the sides the update wrote.
export function describeUpdateCalendarEventResult(result: UpdateCalendarEventResult): string {
  const { putOnFloating: floating } = result;
  const was = floating && `${floating.losesZone ? 'The time zone was taken off, and the' : 'The'} start was ${floating.was}.`;
  const text = [describeStoppedRepeating(result.stoppedRepeating), describeSeriesShift(result.series, result.stoppedRepeating !== undefined), was, describeWrittenTimes([['start', result.start], ['end', result.end]]), result.sharesStart && 'Another occurrence of the series starts at that time too.', result.lengthNote, result.split ? '' : describeScheduling(result.scheduling), describeReminderOutcome(result.reminders)]
    .filter(Boolean).join(' ');
  if (result.split) return `. ${[describeSplit(result.split), text && `In the new series: ${text}`, describeScheduling(result.scheduling)].filter(Boolean).join(' ')}`;
  return text === '' ? '' : `. ${text}`;
}

export function describeDropped({ exclusions, edited }: DroppedParts): string | undefined {
  const parts = [...(edited ? [counted(edited, 'edited occurrence')] : []), ...(exclusions ? [`${counted(exclusions, 'exclusion')} for deleted occurrences`] : [])];
  return parts.length ? parts.join(' and ') : undefined;
}

export const describeEnds = (ends: SeriesEnd) => ('count' in ends ? `after ${counted(ends.count, 'occurrence')}, deleted ones counted` : `on ${ends.until}`);

/** What an occurrence edited on its own has after a change to it and every later one that did not all reach it. */
export function describeKeeps({ what, now = {} }: NonNullable<FromOccurrence['keeps']>, tense: 'done' | 'planned'): string {
  const [starts, lasts] = tense === 'done' ? ['starts', 'lasts'] : ['start', 'last'];
  const times = [now.start && `${starts} at ${now.start}`, now.length && `${lasts} ${now.length}`].filter(Boolean).join(' and ');
  return `was edited on its own and ${[
    what.length ? `keeps its own ${what.length > 1 ? `${what.slice(0, -1).join(', ')} and ` : ''}${what[what.length - 1]}` : '',
    times && `${tense === 'done' ? 'now' : 'will'} ${times}`,
  ].filter(Boolean).join(', and ')}`;
}

export const describeBothOn = ({ count, first }: NonNullable<FromOccurrence['bothOn']>) => `${first.join(', ')}${count > first.length ? `, …and ${count - first.length} more` : ''}`;

function describeSplit({ at, newEventId, ends, parts, remaining, keeps, bothOn }: NonNullable<UpdateCalendarEventResult['split']>): string {
  const went = describeDropped(parts);
  return `The occurrence of ${at} and every later one are now a series of their own, event ID "${newEventId}"${keeps ? '' : ', which has the change'}. `
    + (keeps ? `The later ones have the change. The one of ${at} ${describeKeeps(keeps, 'done')}. To change it, pass that event ID with occurrence "${keeps.under}". ` : '')
    + `The original series keeps the earlier ones and now ends ${describeEnds(ends)}.`
    + (remaining === undefined ? '' : ` The new series has the ${counted(remaining, 'occurrence')} that were left, deleted ones counted.`)
    + (went === undefined ? '' : ` Moved to the new series: ${went}.`)
    + (bothOn === undefined ? '' : ` Both series now have an occurrence on ${describeBothOn(bothOn)}.`);
}

function describeStoppedRepeating(stopped: UpdateCalendarEventResult['stoppedRepeating']): string {
  if (!stopped) return '';
  const left = describeEventLeft(stopped.dropped, 'was');
  return `One event is left, ${stopped.start === UNREADABLE_START ? 'with a start that cannot be read' : `starting ${stopped.start}`}. Dropped with the repeat rule: ${describeDropped(stopped.dropped) ?? 'no edited or deleted occurrences'}.`
    + (left ? ` ${stopped.dropped.firstWas === 'unknown' ? `${left[0].toUpperCase()}${left.slice(1)}` : `It is ${left}`}.` : '');
}

/** Which occurrence the one event left is, where the calendar did not show it as it now stands. */
export function describeEventLeft({ firstWas }: DroppedParts, is: 'is' | 'was'): string | undefined {
  if (firstWas === undefined) return undefined;
  return {
    deleted: 'the series\' original first occurrence, which had been deleted on its own',
    edited: 'the series\' original first occurrence, not the edited one that stood in its place',
    unknown: `an exclusion or edited occurrence ${is} stored in a form that cannot be read, so whether the first occurrence had been deleted or edited is not known`,
  }[firstWas];
}

/** Why a call writes nothing. An edited occurrence may still hold another value than the series does. */
export const describeNoChange = ({ of, keptZone }: NoChange) => `${{ series: 'the series', occurrence: 'this occurrence', event: 'this event' }[of]} already has every value passed`
  + (keptZone === undefined ? '' : `. It is still stored in time zone "${describeUntrustedAt(keptZone, ZONE_ECHO_LIMIT)}"; to store it in another, pass both start and end with timeZone`);

export const describeOwnLengths = (n: number) => `${counted(n, 'edited occurrence')} ${n === 1 ? 'keeps its' : 'keep their'} own length`;

/**
 * What a move of a series did that its caller may not expect, by the names the approval prompt
 * gives them.
 */
export function describeMoveEffects({ move, recount, ruleEnd, zone, tookAlong, switched, pastEnd }: SeriesShift): { otherDates?: string; retimed?: string; tookAlong?: string; keepStart?: string; undeleted?: string; extra?: string; fewer?: string; more?: string; pastEnd?: string } {
  const { undeleted, extra, fewer, more }: Partial<DateMove> = move ?? recount ?? {};
  const endWas = ruleEnd?.before.slice(0, 10);
  // An end that went to the end of its own day is still on that date.
  const recounted = ({ until, before, after }: Recount) => `The rule ${(endWas ?? until.slice(0, 10)) === until.slice(0, 10) ? 'still' : 'now'} ends on ${endWas === until.slice(0, 10) ? endWas : until}, up to which it now gives ${counted(after, 'occurrence')}, not ${before}`;
  const { retimed, keepStart } = zone ?? {};
  const [one, edited] = [undeleted?.length === 1, pastEnd?.edited];
  const otherDates = ({ count, atLeast, first, isMoved }: OtherDates) => `${atLeast ? 'At least ' : ''}${counted(count, 'occurrence')} `
    + `${isMoved ? 'moved by another number of days than the first' : `${count === 1 ? 'is' : 'are'} now on another date than list_calendar_events showed`}: `
    + `${describeStarts(first)}${count > first.length ? `, …and ${count - first.length} more` : ''}${atLeast ? ', …and later ones' : ''}`;
  return {
    ...(switched?.otherDates && { otherDates: otherDates(switched.otherDates) }),
    ...(retimed && { retimed: `${counted(retimed.length, 'edited occurrence')} now ${retimed.length === 1 ? 'starts' : 'start'} at another time: `
      + describeStarts(retimed) }),
    ...(tookAlong && { tookAlong: `${counted(tookAlong.length, 'edited occurrence')} stored in another time zone than the series, in none, or at the later clock of an hour its zone skips, moved with it: ${describeStarts(tookAlong)}` }),
    ...(keepStart && { keepStart: `${counted(keepStart.length, 'edited occurrence')} ${keepStart.length === 1 ? 'keeps its own start, which is' : 'keep their own starts, which are'} not in the series' old time zone: ${describeStarts(keepStart)}` }),
    ...(undeleted && { undeleted: `${counted(undeleted.length, 'deleted occurrence')} ${one ? 'is' : 'are'} no longer left out, because ${one ? 'its exclusion does' : 'their exclusions do'} not fall on a date the rule now gives: `
      + `${one ? 'it was' : 'they were'} deleted from ${joinCapped(undeleted, ', ', LISTED_OCCURRENCES)}` }),
    ...(extra && { extra: `${counted(extra, 'edited occurrence')} no longer ${extra === 1 ? 'stands in for one the rule gives, so it is an extra one' : 'stand in for ones the rule gives, so they are extra ones'}` }),
    ...(fewer && { fewer: recounted(fewer) }),
    ...(more && { more: recounted(more) }),
    ...(pastEnd && { pastEnd: `The end of the repeat rule, ${pastEnd.until}, is now before the first start. The calendar server lists no occurrence of the series`
      + `${edited ? ` except its ${counted(edited, 'edited one')}` : ''}. The series can still be read by its id${pastEnd.firstGone ? '' : ', and Fastmail shows it once, on its first date'}` }),
  };
}

/** A time zone as a result names it, `quote` marking one that has a name. */
export const zoneInWords = (name: string | null, quote = '') => (name === null ? 'none (floating time)' : `${quote}${describeUntrustedAt(name, ZONE_ECHO_LIMIT)}${quote}`);

export const describeKind = ({ to, zone }: Pick<KindSwitch, 'to' | 'zone'>) => (zone === null ? `${to}, on floating time` : to);

export const describeEndsFreed = ({ edited }: NonNullable<SeriesShift['endZone']>) => (edited ? `, and off the end of ${counted(edited, 'edited occurrence')}` : '');

export const describeWhatIsLeft = ({ isWhole }: NonNullable<KindSwitch['left']>) => (isWhole ? 'left as stored' : 'whose start and end stay as stored');

export const describeLeft = ({ left }: Pick<KindSwitch, 'left'>) => (left ? `, except ${counted(left.count, 'edited occurrence')} ${describeWhatIsLeft(left)}` : '');

export const describeSharedStarts = (count: number) => (count === 1 ? '1 start now has' : `${count} starts now have`) + ' more than one occurrence';

/** Edited occurrences, each by the one it stood for, with where it now starts. */
export const describeStarts = (list: Array<{ of: string; start: string }>) =>
  joinCapped(list.map(({ of, start }) => `the one of ${of} at ${start}`), ', ', LISTED_OCCURRENCES);

/** The most occurrences one sentence names. */
export const LISTED_OCCURRENCES = 20;

/** A length, which a mistaken `end` can make days long, and a rule end the call did not name, each before and after; and what a move did beside. */
function describeSeriesShift(shift: SeriesShift = {}, oneLeft: boolean): string {
  const { length, ruleEnd, move, zone, endZone, switched, sharedStarts } = shift;
  const from = zone?.from ?? switched?.from ?? move?.from;
  const newRule = move?.rule ?? switched?.rule;
  return [
    switched && `Every occurrence is now ${describeKind(switched)}${switched.byDefault ? ` and shown as ${switched.transparency}` : ''}${describeLeft(switched)}.`,
    from && `The first start was ${from}.`,
    zone && `The series' time zone changed from ${zoneInWords(zone.before, '"')} to ${zoneInWords(zone.after, '"')}.`,
    endZone && `The series' end was stored in time zone ${zoneInWords(endZone.name, '"')}, which was taken off${describeEndsFreed(endZone)}.`,
    zone?.clock && `On the series' own clock the first start moved from ${zone.clock.before} to ${zone.clock.after}.`,
    newRule && `The repeat rule changed from ${newRule.before} to ${newRule.after}.`,
    length && (oneLeft ? `The event left runs for ${length.after}; the series' occurrences ran for ${length.before}.`
      : `The series' length changed from ${length.before} to ${length.after}.`),
    length?.keepOwn && `${describeOwnLengths(length.keepOwn)}.`,
    switched?.midnight && `${counted(switched.midnight.length, 'edited occurrence')} now ${switched.midnight.length === 1 ? 'starts' : 'start'} at midnight${switched.zone ? ` in time zone ${zoneInWords(switched.zone, '"')}` : ''}: ${describeStarts(switched.midnight)}.`,
    switched?.redated && `${counted(switched.redated.length, 'edited occurrence')} ${switched.redated.length === 1 ? 'is' : 'are'} now on another date than list_calendar_events showed: ${describeStarts(switched.redated)}.`,
    sharedStarts && `${describeSharedStarts(sharedStarts)}.`,
    ruleEnd && `The end of the repeat rule moved from ${ruleEnd.before} to ${ruleEnd.after}.`,
    ...Object.values(describeMoveEffects(shift)).map(effect => `${effect}.`),
  ].filter(Boolean).join(' ');
}

/** Longer than any reminder in words but for the stored text of one this server cannot write. */
const REMINDER_ECHO_LIMIT = 120;

export function describeDefaults({ defaultsFor, keptTimed, keptOwn }: Pick<ReminderChanges, 'defaultsFor' | 'keptTimed' | 'keptOwn'>): string | undefined {
  if (!defaultsFor) return undefined;
  const but = keptTimed ? ` (for timed events on ${counted(keptTimed, 'edited occurrence')} stored with a time)`
    : keptOwn ? ` (except ${counted(keptOwn, 'edited occurrence')}, which ${keptOwn === 1 ? 'keeps its' : 'keep their'} own)` : '';
  return `the calendar's default reminders for ${defaultsFor} events${but}`;
}

// Only what the caller could not work out: that the calendar's defaults stopped applying, and
// what a removal left behind.
function describeReminderOutcome(outcome: ReminderOutcome | undefined): string {
  if (!outcome) return '';
  const { replaced = [] } = outcome;
  const defaults = describeDefaults(outcome);
  // A reminder this server cannot write is shown with its stored text, which whoever made the event chose.
  const old = joinCapped(replaced.map(reminder => describeUntrustedAt(describeReminder(reminder), REMINDER_ECHO_LIMIT)), '; ');
  return [
    defaults && `Every occurrence now has ${defaults}${old && `, in place of: ${old}`}.`,
    !defaults && old && `The reminders replaced were: ${old}.`,
    !outcome.leftDefaults ? ''
      : `${outcome.of ? { occurrence: 'This occurrence', series: 'The series' }[outcome.of] : 'The event'} no longer follows its calendar\'s default reminders: its reminders are now the ones stored on it.`,
    outcome.unsupportedKept > 0
      ? `${outcome.unsupportedKept === 1 ? 'One reminder' : `${outcome.unsupportedKept} reminders`} this server cannot write ${outcome.unsupportedKept === 1 ? 'was' : 'were'} kept; remove ${outcome.unsupportedKept === 1 ? 'it' : 'them'} in Fastmail.`
      : '',
  ].filter(Boolean).join(' ');
}

/**
 * update_calendar_event's result content: the confirmation sentence with `brokenNote` appended,
 * and for a reminders removal, a repeat rule taken off, or a change to a series, in whole or in part,
 * not shown to have worked, a second item carrying the removed alarms or the pre-write resource raw, as data
 * (docs/conventions.md, "Writing a record the tool can only partly see").
 */
export function updateCalendarEventContent(
  result: UpdateCalendarEventResult,
  brokenNote: string,
): Array<{ type: 'text'; text: string }> {
  const text = `${result.unconfirmed?.failure ?? (result.unchanged ? `Nothing was written: ${describeNoChange(result.unchanged)}.` : 'Calendar event updated.')} Event ID: ${quotedHandle('id', result.eventId, CALENDAR_UID_ECHO_LIMIT, '; get_calendar_event with the eventId passed here returns it as `id`')}${describeUpdateCalendarEventResult(result)}${brokenNote}`;
  const removed = result.reminders?.removed ?? [];
  const before = result.unconfirmed ?? result.stoppedRepeating;
  const extra = {
    ...(removed.length === 0 ? {} : { removedReminders: removed }),
    ...(before && { previousICalendar: before.previousICalendar }),
  };
  return Object.keys(extra).length === 0 ? [{ type: 'text', text }] : [{ type: 'text', text }, { type: 'text', text: toolJson(extra) }];
}

const toldOrganizer = (scheduling: SchedulingOutcome | undefined) => (scheduling?.notify ? ' Its organizer may be mailed that you declined.' : '');

/**
 * delete_calendar_event's result content (#146): the confirmation sentence, with `brokenNote`
 * appended, and for an excluded occurrence or a whole series a second item carrying the pre-write
 * resource raw, as data rather than prose (docs/conventions.md, "Writing a record the tool can only partly see").
 * A write whose outcome was not shown leads with its failure sentence instead of the success one.
 */
export function deleteCalendarEventContent(
  result: DeleteCalendarEventResult,
  brokenNote: string,
): Array<{ type: 'text'; text: string }> {
  const ids = `Event ID: ${quotedHandle('id', result.eventId, CALENDAR_UID_ECHO_LIMIT)}, resource url: ${quotedHandle('url', result.url, CALENDAR_URL_ECHO_LIMIT)}`;
  const scheduling = describeScheduling(result.scheduling);
  const mail = scheduling && ` ${scheduling}`;
  if (result.series) {
    const { previousICalendar, remakeable, failure } = result.series;
    const isReceived = result.scheduling?.role === 'received';
    const lost = isReceived ? ' It was an invitation, which only its organizer can send again.' : remakeable ? '' : ' create_calendar_event cannot make a series with this one\'s times and repeat rule, so it cannot be made again in full from previousICalendar.';
    return [{ type: 'text', text: `${failure ?? 'Repeating event deleted, every occurrence of it.'} ${ids}.${lost}${isReceived && failure === undefined ? toldOrganizer(result.scheduling) : ''}${mail}${brokenNote}` }, { type: 'text', text: toolJson({ previousICalendar }) }];
  }
  if (result.from) {
    const { at, ends, parts, previousICalendar, failure } = result.from;
    const text = failure !== undefined ? `${failure} ${ids}.`
      : `Deleted the occurrence of ${at} and every later one from a repeating event. ${ids}. The series now ends ${describeEnds(ends)}. `
        + `Edited and deleted occurrences dropped with them: ${describeDropped(parts) ?? 'none'}.`;
    return [{ type: 'text', text: `${text}${mail}${brokenNote}` }, { type: 'text', text: toolJson({ previousICalendar }) }];
  }
  if (!result.occurrence) {
    return [{ type: 'text', text: `Calendar event deleted. ${ids}${scheduling ? `. ${scheduling}` : ''}${brokenNote}` }];
  }
  const { excluded, written, writtenAs, wasEdited, isDeclined, previousICalendar, failure } = result.occurrence;
  if (isDeclined) {
    const done = `One occurrence of a repeating invitation declined; the other occurrences and your answer to the series are unchanged. ${ids}. `
      + `Declined occurrence: ${excluded}. It is still stored, so list_calendar_events goes on listing it; the Fastmail app hides it.${toldOrganizer(result.scheduling)}`;
    return [{ type: 'text', text: `${failure === undefined ? done : `${failure} ${ids}.`}${mail}${brokenNote}` }, { type: 'text', text: toolJson({ previousICalendar }) }];
  }
  const lost = wasEdited ? ' It had been edited on its own, and what it had of its own is only in previousICalendar.' : '';
  const text = failure !== undefined
    ? `${failure} ${ids}.${lost}${mail}${brokenNote}`
    : `One occurrence deleted from a repeating event; the rest of the series is unchanged. ${ids}. `
      + `Excluded occurrence: ${describeExcludedOccurrence(excluded, written, writtenAs)}.${lost}${mail}${brokenNote}`;
  return [{ type: 'text', text }, { type: 'text', text: toolJson({ previousICalendar }) }];
}
