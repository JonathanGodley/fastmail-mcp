import { describeDateProperty, zoneState } from './caldav-date-frames.js';
import { startLineOf } from './caldav-occurrence-key.js';
import { guestsOn } from './caldav-scheduling.js';
import { withItsDates } from './caldav-series-length.js';
import type { SeriesPeopleRequest } from './caldav-series-types.js';
import type { Participant } from './caldav-types.js';
import { calendarAddressKey, paramName, paramValue, parseAttendee, withParams } from './ical-attendees.js';
import { splitPropertyLine } from './ical-line.js';
import { asciiLower, mapICalProperties, parseAllICalProperties } from './ical-properties.js';
import { quoteParamValue } from './ical-text.js';

/**
 * The line of a guest new to an event, as the web app stores one (docs/fastmail-action-availability.md,
 * "The guest lines"). NONE keeps a silent one silent through every later write too, which the
 * request header alone would not.
 */
export const newGuestLine = (guest: { email: string; name?: string }, isSilent: boolean) =>
  `ATTENDEE${guest.name ? `;CN=${quoteParamValue(guest.name)}` : ''};RSVP=TRUE;PARTSTAT=NEEDS-ACTION${isSilent ? ';SCHEDULE-AGENT=NONE' : ''}:mailto:${guest.email}`;

/** The line of a guest who stays on an event: as stored, answer included, but for a name that is new. */
export const keptGuestLine = (held: { line: string; guest: Participant }, name: string | undefined) =>
  (name === undefined || name === held.guest.name ? held.line : withCommonName(held.line, name));

/** A silent guest's line with the mark off, or undefined for any other line, one that cannot be read included. */
export function unsilencedLine(line: string, isSelf: (key: string) => boolean): { key: string; line: string } | undefined {
  const split = splitPropertyLine(line);
  const key = split && calendarAddressKey(split.value);
  return split && key !== undefined && parseAttendee(line).silent && !isSelf(key) ? { key, line: withoutScheduleAgent(split) } : undefined;
}

/**
 * Whether a write stores a block's start in another zone, or at another clock or date, or in
 * another form, the same moment included, as the web app counts it.
 */
export function changesStart(was: string, is: string): boolean {
  const [from, to] = [was, is].map(block => startLineOf(withItsDates(block)));
  if (from === undefined) return to !== undefined;
  // No write takes a stored start off.
  const [stored, written] = [from, to!].map(line => `${zoneState(line)}:${describeDateProperty(line).value}`);
  return stored !== written;
}

/**
 * The event with every guest set back to not answered, as the web app stores a change of start
 * (docs/fastmail-action-availability.md, "Which changes reset them"), and who had answered on any
 * line of `was`, the block before the call: a new guest list keeps one line of a guest who has two.
 */
export function withAnswersReset(was: string, data: string, isSelf: (key: string) => boolean): { data: string; answered: Set<string> } {
  const had = new Set(parseAllICalProperties(was, 'ATTENDEE').map(splitPropertyLine).filter((split) => {
    const answer = split?.head.slice(1).find(p => paramName(p) === 'PARTSTAT');
    return answer !== undefined && asciiLower(paramValue(answer)) !== 'needs-action';
  }).map(split => calendarAddressKey(split!.value)));
  const answered = new Set<string>();
  const reset = mapICalProperties(data, 'ATTENDEE', (line) => {
    const split = splitPropertyLine(line);
    if (!split) return line;
    const key = calendarAddressKey(split.value);
    if (isSelf(key)) return line;
    if (had.has(key)) answered.add(key);
    return `${withParams(split.head, { RSVP: 'TRUE', PARTSTAT: 'NEEDS-ACTION' }).join(';')}:${split.value}`;
  });
  return { data: reset, answered };
}

function withCommonName(line: string, name: string): string {
  const split = splitPropertyLine(line)!;
  return `${[split.head[0], ...(name ? [`CN=${quoteParamValue(name)}`] : []), ...split.head.slice(1).filter(p => paramName(p) !== 'CN')].join(';')}:${split.value}`;
}

/** Whether `notify: true` by itself is a change to `blocks`: it invites a guest marked silent. */
export const invitesSilent = ({ notifyArg, own }: SeriesPeopleRequest, blocks: string[]) =>
  notifyArg === true && guestsOn(blocks, key => own?.has(key) ?? false).some(([, { guest }]) => guest.silent);

function withoutScheduleAgent(split: { head: string[]; value: string }): string {
  return `${split.head.filter((p, i) => i === 0 || paramName(p) !== 'SCHEDULE-AGENT').join(';')}:${split.value}`;
}
