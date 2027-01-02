import { asksFloating, hasNoZone } from './caldav-date-frames.js';
import { blockTimes, startsOnADate, withItsDates } from './caldav-series-length.js';
import { shownStart } from './caldav-series-request.js';
import { veventEnd } from './caldav-series-steps.js';
import type { Participant, SchedulingFacts, SchedulingRole } from './caldav-types.js';
import type { PutOnFloating, SeriesMail, UpdateEventFields } from './caldav-write-results.js';
import { echoCallerText, InvalidInputError } from './coerce.js';
import { calendarAddressKey, organizerAddress, paramName, paramValue, parseAttendee } from './ical-attendees.js';
import { calendarObjectTitle, editVEvents, extractVEvent, extractVEventBlocks, normalizeMasterVEventFirst } from './ical-components.js';
import { formatWallClockIso } from './ical-dates.js';
import { foldICalLine } from './ical-fold.js';
import { splitPropertyLine } from './ical-line.js';
import { asciiLower, detectLineEnding, hasICalProperty, parseAllICalProperties, replaceICalProperty } from './ical-properties.js';

/** A property's first SCHEDULE-AGENT parameter, whole: the one Cyrus reads. */
export const firstScheduleAgent = (head: string[]) => head.slice(1).find(p => paramName(p) === 'SCHEDULE-AGENT');

/** Whether a SCHEDULE-AGENT parameter keeps the server from mailing (RFC 6638 §7.1). */
export const agentSilences = (param: string | undefined) => param !== undefined && asciiLower(paramValue(param)) !== 'server';

/**
 * Who a stored event's scheduling reaches and whether it has ended (#271). `isOwn` tests a
 * `calendarAddressKey` against this account's scheduling address set, which Cyrus matches the
 * ORGANIZER against; undefined when the set could not be read, which only a read tolerates.
 * Attendee lines for the organizer and for this account are not guests: the Fastmail web app lists
 * the organizer among the attendees, and the server never mails the organizer about their event.
 */
export function eventSchedulingFacts(
  data: string, isOwn: ((key: string) => boolean) | undefined, configuredZone: string, nowMs: number,
): SchedulingFacts & { isSelf: (key: string) => boolean } {
  const vevent = extractVEvent(normalizeMasterVEventFirst(data)) ?? '';
  const organizerLine = parseAllICalProperties(vevent, 'ORGANIZER')[0];
  const organizerSplit = organizerLine === undefined ? undefined : splitPropertyLine(organizerLine);
  const organizerAt = organizerSplit && organizerAddress(organizerSplit.value);
  const organizerKey = organizerAt === undefined ? undefined : asciiLower(organizerAt);
  const role: SchedulingRole = organizerKey === undefined ? 'none'
    : isOwn === undefined ? 'unknown' : isOwn(organizerKey) ? 'organised' : 'received';
  // Cyrus reads the ORGANIZER's agent only to decide whether to reply (itip_support.c
  // get_organizer); an organiser's own copy schedules whatever it says.
  const organizerSilent = role === 'received' && !!organizerSplit && agentSilences(firstScheduleAgent(organizerSplit.head));
  const own = (key: string) => isOwn?.(key) ?? false;
  const isSelf = (key: string) => key === organizerKey || own(key);
  const guests = [...attendeesByAddress(vevent)].filter(([key]) => !isSelf(key)).map(([, entry]) => entry.guest);
  const scheduled = role !== 'none' && !organizerSilent;
  const { endMs, ended } = veventEnd(withItsDates(vevent), configuredZone, nowMs);
  const blocks = extractVEventBlocks(data);
  const others = guestsOn(blocks, isSelf).length > guests.length || unreadableGuestsOn(blocks) > 0;
  return {
    role,
    mailed: scheduled ? guests.filter(g => !g.silent) : [],
    silent: guests.filter(g => g.silent),
    ...(organizerSilent ? { organizerSilent: true as const } : {}),
    ...(others ? { hasOtherGuests: true as const } : {}),
    ...(endMs === undefined ? {} : { endMs }),
    ended,
    isSelf,
  };
}

/**
 * A VEVENT's attendees, one entry per address (`calendarAddressKey`). Where an address has
 * several lines, a mailed one (no SCHEDULE-AGENT, or SERVER) speaks for it, since the server
 * mails the address through that line; the facts, the write and the plan all read this map.
 */
export function attendeesByAddress(vevent: string): Map<string, { line: string; guest: Participant }> {
  const byAddress = new Map<string, { line: string; guest: Participant }>();
  for (const line of parseAllICalProperties(vevent, 'ATTENDEE')) {
    const split = splitPropertyLine(line);
    if (!split) continue;
    const key = calendarAddressKey(split.value);
    const guest = parseAttendee(line);
    const held = byAddress.get(key);
    if (!held || (held.guest.silent && !guest.silent)) byAddress.set(key, { line, guest });
  }
  return byAddress;
}

export const ONLY_OWN_COPY = 'only its transparency and reminders can be changed, in a call that passes nothing else';

/** The update parameters that change only this account's copy of an invitation someone else organised (#287). */
const OWN_COPY_FIELDS = new Set(['transparency', 'reminders', 'replaceReminders', 'clearFields']);

/**
 * Whether an update passes only what changes this account's copy of an invitation. Judged on the
 * keys passed, so a field added to the tool later is refused there until it is allowed here.
 */
export function changesOwnCopyOnly(fields: UpdateEventFields): boolean {
  const { clearFields = [], transparency, reminders } = fields;
  return Object.entries(fields).every(([key, value]) => value === undefined || OWN_COPY_FIELDS.has(key))
    && clearFields.every(field => field === 'transparency')
    && (transparency !== undefined || reminders !== undefined || clearFields.length > 0);
}

/** `changesOwnCopyOnly`, for a call that names a part of a repeating invitation. */
export const changesOwnCopyOfPart = (fields: UpdateEventFields) => changesOwnCopyOnly({ ...fields, occurrence: undefined, series: undefined });

/**
 * A calendar write refused because this account cannot be shown to organise the event (#278);
 * the approval preview shows `why`.
 */
export class UpdateNotOrganisedError extends InvalidInputError {
  /** The reason without the event's title, which the preview already shows. */
  readonly why: string;
  constructor(message: string, why: string) {
    super(message);
    this.why = why;
  }
}

/**
 * An update writes an event this account organises, or one with neither an ORGANIZER nor an
 * ATTENDEE line, and refuses every field of any other (#278), except that on one whose readable
 * organizer is someone else `ownCopyOnly` is accepted, and true is returned (#287).
 */
export function refuseUpdateNotOrganised(data: string, eventId: string, role: SchedulingRole, ownCopyOnly: boolean): boolean {
  const vevent = extractVEvent(normalizeMasterVEventFirst(data)) ?? '';
  const hasOrganizer = parseAllICalProperties(vevent, 'ORGANIZER').length > 0;
  if (role === 'organised' || (!hasOrganizer && parseAllICalProperties(vevent, 'ATTENDEE').length === 0)) return false;
  const name = `"${echoCallerText(calendarObjectTitle(data, eventId))}"`;
  if (!hasOrganizer) {
    const why = 'has guests but no organizer, so it cannot be edited. Remove it with delete_calendar_event.';
    throw new UpdateNotOrganisedError(`${name} ${why}`, why);
  }
  if (writtenOrganizerKey(vevent) === undefined) {
    const why = 'its organizer cannot be read, so it cannot be edited. Remove it with delete_calendar_event.';
    throw new UpdateNotOrganisedError(`${name}: ${why}`, why);
  }
  if (ownCopyOnly) return true;
  throw notYoursToChange(name);
}

/** The refusal of a change to anything but this account's copy of an invitation, `name` as it is quoted. */
export function notYoursToChange(name: string): UpdateNotOrganisedError {
  const why = `is organised by someone else, so ${ONLY_OWN_COPY}. `
    + 'Answer it with respond_to_calendar_event or remove it with delete_calendar_event.';
  return new UpdateNotOrganisedError(`${name} ${why}`, why);
}

const LOGIN_NOT_ORGANIZER =
  'Guests cannot be added: the CalDAV login is not one of this account\'s calendar addresses, so it cannot be the organizer.';

/**
 * The guests a write puts on an event: one entry per address (`calendarAddressKey`), the first
 * kept, and none of this account's own addresses.
 */
export function invitedGuests<T extends { email: string }>(participants: T[], isOwn: (key: string) => boolean): T[] {
  const seen = new Set<string>();
  return participants.filter(p => {
    const key = calendarAddressKey(p.email);
    if (seen.has(key) || isOwn(key)) return false;
    seen.add(key);
    return true;
  });
}

/** Refuses unless the CalDAV login, which a write with guests makes the organizer, is in `addresses` (#278). */
export function assertLoginIn(addresses: Map<string, string>, username: string | undefined): void {
  const login = organizerAddress(`mailto:${username}`);
  if (login === undefined || !addresses.has(asciiLower(login))) {
    throw new UpdateNotOrganisedError(LOGIN_NOT_ORGANIZER, LOGIN_NOT_ORGANIZER);
  }
}

export function writtenOrganizerKey(data: string): string | undefined {
  const line = parseAllICalProperties(extractVEvent(data) ?? '', 'ORGANIZER')[0];
  const split = line === undefined ? undefined : splitPropertyLine(line);
  const at = split && organizerAddress(split.value);
  return at === undefined ? undefined : asciiLower(at);
}

export function putOnFloating(timeZone: unknown, before: string, after: string, configuredZone: string): PutOnFloating | undefined {
  if (!asksFloating(timeZone) || hasNoZone(before)) return undefined;
  const start = shownStart(after, configuredZone);
  const lengthMs = blockTimes(after)?.lengthMs;
  return {
    start, ...(lengthMs ? { end: formatWallClockIso(Date.parse(`${start}Z`) + lengthMs) } : {}),
    was: shownStart(before, configuredZone), ...(startsOnADate(before) ? {} : { losesZone: true as const }),
  };
}

/** The people lines of `blocks` as one block's, for what reads the people of one. */
export const peopleAsOne = (blocks: string[]) =>
  ['BEGIN:VEVENT', ...blocks.flatMap(block => ['ORGANIZER', 'ATTENDEE'].flatMap(name => parseAllICalProperties(block, name))), 'END:VEVENT'].join('\n');

export const guestsOn = (blocks: string[], isSelf: (key: string) => boolean) => [...attendeesByAddress(peopleAsOne(blocks))].filter(([key]) => !isSelf(key));

export const unreadableGuestsOn = (blocks: string[]) => blocks.flatMap(block => parseAllICalProperties(block, 'ATTENDEE')).filter(line => !splitPropertyLine(line)).length;

export const organizerOn = (blocks: string[]): string | undefined => parseAllICalProperties(peopleAsOne(blocks), 'ORGANIZER')[0];

export const organisedBlocks = (data: string, { organizer }: SeriesMail) => (organizer === undefined ? data
  : editVEvents(data, block => (hasICalProperty(block, 'ORGANIZER') ? block : replaceICalProperty(block, 'ORGANIZER', foldICalLine(organizer, detectLineEnding(data))))));
