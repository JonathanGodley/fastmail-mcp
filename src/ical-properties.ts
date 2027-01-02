import { echoCallerText } from './coerce.js';
import { componentMarker, icalContentLines, isFoldedContinuation, isVEventBegin, markerLine, refuseFoldedComponentMarkers } from './ical-content-lines.js';
import { foldICalLine } from './ical-fold.js';
import { findValueBoundary } from './ical-line.js';
import { unescapeICalText } from './ical-text.js';

/**
 * Whether an iCalendar block contains the named property as a whole logical line. It fronts
 * the recurrence refusal on update/delete/respond and the ORGANIZER/ATTENDEE patch routing.
 *
 * CASE-INSENSITIVE (RFC 5545 §3.1): libical upper-cases names, but a third party can PUT
 * `rrule:`, and missing a real rule lets a delete destroy a series it should refuse. At any
 * depth, a VALARM's included.
 */
export function hasICalProperty(block: string, key: string): boolean {
  return propertiesNamed(block, key).length > 0;
}

/** Each property of the first VEVENT named `key` replaced in place by what `edit` returns, unfolded. */
export function mapICalProperties(icalData: string, key: string, edit: (line: string) => string): string {
  const lineEnding = detectLineEnding(icalData);
  const lines = icalData.split(/\r?\n/);
  const { properties } = firstVEventProperties(lines, key);
  for (const p of [...properties].reverse()) {
    lines.splice(p.first, p.last - p.first + 1, ...foldICalLine(edit(p.text), lineEnding).split(/\r?\n/));
  }
  return lines.join(lineEnding);
}

/** A property's name, upper-cased, read off its unfolded line; undefined for a line that is none. */
export function propertyName(text: string): string | undefined {
  return /^([A-Za-z0-9-]+)[;:]/.exec(text)?.[1].toUpperCase();
}

interface ICalProperty {
  /** Upper-cased; '' for a line that is not blank but has no name `propertyName` can read. */
  name: string;
  /** The logical line: its physical lines unfolded, with no trailing CR. */
  text: string;
  /** Indices of its first and last physical line in the lines read. */
  first: number;
  last: number;
  /** The components it sits in, outermost first. */
  components: string[];
  /**
   * A property of the block itself, not of a component nested in it. A VALARM's DESCRIPTION,
   * ATTENDEE, DURATION or UID is the alarm's; read as the event's, an update writes the alarm's
   * recipient back as a real ATTENDEE. The block may open with its own BEGIN: line or be bare
   * properties.
   */
  own: boolean;
}

/**
 * Every property in a block's content lines, each read on its WHOLE LOGICAL LINE: the name is
 * matched after unfolding, so a name split across a fold (`ORGAN\r\n IZER:`) is found where the
 * server finds it, and an edit replaces every physical line the property spans. Every read and
 * edit in the `caldav-*.ts` and `ical-*.ts` modules that finds a property by name goes through here.
 * Component markers are read on physical lines (see the line model in `ical-content-lines.ts`).
 */
export function icalProperties(lines: string[]): ICalProperty[] {
  const out: ICalProperty[] = [];
  const components: string[] = [];
  let base: number | undefined;
  for (let i = 0; i < lines.length; i++) {
    const marker = markerLine(lines[i]);
    if (marker === null) continue;
    const component = componentMarker(lines[i]);
    if (base === undefined && marker !== '') base = component?.begin ? 1 : 0;
    if (component?.begin) { components.push(component.name); continue; }
    if (component) { components.pop(); continue; }
    let last = i;
    // A lone CR before a fold is part of the value: only a line break and a space or tab fold.
    let text = lines[i];
    while (last + 1 < lines.length && isFoldedContinuation(lines[last + 1])) text += lines[++last].substring(1);
    text = text.replace(/\r$/, '');
    const name = propertyName(text) ?? '';
    if (text !== '') out.push({ name, text, first: i, last, components: [...components], own: components.length <= (base ?? 0) });
    i = last;
  }
  return out;
}

/** The block's properties named `key` (any case), at any depth. */
export function propertiesNamed(block: string, key: string): ICalProperty[] {
  const name = key.toUpperCase();
  return icalProperties(icalContentLines(block).map(l => l.text)).filter(p => p.name === name);
}

/**
 * The first matching property's value in a VEVENT block, unfolded. Whole content lines only
 * (see the line-model comment in `ical-content-lines.ts`): this read decides which record a destroy resolves to.
 *
 * The property name matches in any case (RFC 5545 §3.1), as every write helper matches it, so a
 * read and the write it feeds agree on which line is the property.
 */
export function parseICalValue(vevent: string, key: string): string | undefined {
  const text = parseAllICalProperties(vevent, key)[0];
  const colonIdx = text === undefined ? -1 : findValueBoundary(text);
  // Not trimmed: whitespace inside a value is significant. Callers needing an exact match
  // (a UID equality check) trim at their own call site.
  return colonIdx === -1 ? undefined : text!.substring(colonIdx + 1);
}

/** Every occurrence of the block's own property `key` as its unfolded line (ATTENDEE, EXDATE and others repeat). */
export function parseAllICalProperties(vevent: string, key: string): string[] {
  return propertiesNamed(vevent, key).filter(p => p.own).map(p => p.text);
}

export function detectLineEnding(data: string): string {
  return data.includes('\r\n') ? '\r\n' : '\n';
}

/** A component directly inside the first VEVENT, by the physical lines of its markers. */
interface VEventChild {
  name: string;
  start: number;
  end: number;
  /** It holds a component of its own. */
  nested: boolean;
}

/**
 * The first VEVENT's marker lines in a payload's physical lines, and the components directly
 * inside it, in order. The first of them is where a new property goes, since RFC 5545 puts
 * event properties before alarms.
 */
export function firstVEventSpan(lines: string[]): { start: number; end: number; children: VEventChild[] } {
  const start = lines.findIndex(isVEventBegin);
  if (start === -1) throw new Error('The calendar data cannot be read: it holds no event.');
  const children: VEventChild[] = [];
  let open: VEventChild | undefined;
  let depth = 0;
  for (let i = start; i < lines.length; i++) {
    const marker = componentMarker(lines[i]);
    if (marker === null) continue;
    if (marker.begin) {
      depth++;
      if (depth === 2) open = { name: marker.name, start: i, end: i, nested: false };
      else if (open) open.nested = true;
    } else {
      depth--;
      if (depth === 1 && open) {
        open.end = i;
        children.push(open);
        open = undefined;
      }
      if (depth === 0) return { start, end: i, children };
    }
  }
  const title = calendarTitleOf(lines.slice(start).join('\n')) || 'Untitled';
  throw new Error(`The calendar data of "${echoCallerText(title)}" cannot be read: an event in it, or a part of one such as a reminder, is never closed.`);
}

/** `firstVEventSpan` for a write, which first refuses a marker hidden behind a fold: a physical-line splice cannot place it. */
export function firstVEventBounds(lines: string[]): { start: number; end: number; firstNested: number } {
  refuseFoldedComponentMarkers(lines);
  const { start, end, children } = firstVEventSpan(lines);
  return { start, end, firstNested: children[0]?.start ?? -1 };
}

/** The first VEVENT's own properties named `key`, with physical line indices into `lines`. */
function firstVEventProperties(lines: string[], key: string) {
  const bounds = firstVEventBounds(lines);
  const name = key.toUpperCase();
  const properties = icalProperties(lines.slice(bounds.start, bounds.end + 1))
    .filter(p => p.own && p.name === name)
    .map(p => ({ ...p, first: p.first + bounds.start, last: p.last + bounds.start }));
  return { bounds, properties };
}

/**
 * Replace or insert an iCal property within the first VEVENT block, never inside a nested
 * component (VALARM etc.). The whole logical line is replaced, continuations included.
 * @param newLine Pre-folded replacement line, or null to remove the property.
 */
export function replaceICalProperty(icalData: string, key: string, newLine: string | null): string {
  if (!icalData) throw new Error('replaceICalProperty: empty input');
  const lineEnding = detectLineEnding(icalData);
  const lines = icalData.split(/\r?\n/);
  const { bounds, properties: [found] } = firstVEventProperties(lines, key);
  const newLines = newLine === null ? [] : newLine.split(/\r?\n/);
  if (found) lines.splice(found.first, found.last - found.first + 1, ...newLines);
  else lines.splice(bounds.firstNested !== -1 ? bounds.firstNested : bounds.end, 0, ...newLines);
  return lines.join(lineEnding);
}

/** Remove ALL occurrences of a property within the first VEVENT block, never inside a nested component. */
export function removeAllICalProperties(icalData: string, key: string): string {
  if (!icalData) throw new Error('removeAllICalProperties: empty input');
  const lineEnding = detectLineEnding(icalData);
  const lines = icalData.split(/\r?\n/);
  const { properties } = firstVEventProperties(lines, key);
  for (const p of [...properties].reverse()) lines.splice(p.first, p.last - p.first + 1);
  return lines.join(lineEnding);
}

// ---- answering an invitation (#198), the rest of which is in ical-attendees.ts, caldav-invitation.ts and caldav-respond.ts ----

/** A VEVENT-level property as stored: its unfolded text, and the span of its physical lines. */
export interface StoredProperty {
  text: string;
  start: number;
  end: number;
  /** The ending after the property's first physical line, which a refold reuses. */
  ending: string;
}

/**
 * Every property of the given name directly inside a VEVENT, never inside its VALARM (there an
 * ATTENDEE is the alarm's recipient), with the offsets of the physical lines it spans. The name
 * is matched on the unfolded line, so a fold inside it hides nothing. Assumes a layout
 * `walkICalComponents` accepts.
 */
export function veventProperties(data: string, name: string): StoredProperty[] {
  const lines = icalContentLines(data);
  const key = name.toUpperCase();
  return icalProperties(lines.map(l => l.text))
    .filter(p => p.name === key && p.components[p.components.length - 1] === 'VEVENT')
    .map(p => {
      const after = lines[p.first].end;
      return {
        text: p.text,
        start: lines[p.first].start,
        end: lines[p.last].end,
        ending: data[after] === '\n' ? '\n' : detectLineEnding(data),
      };
    });
}

/** ASCII A-Z case folding only, as Cyrus's strcasecmp: Unicode lowercasing maps the Kelvin sign to k. */
export const asciiLower = (s: string) => s.replace(/[A-Z]/g, c => String.fromCharCode(c.charCodeAt(0) + 32));

export const calendarTitleOf = (block: string) => unescapeICalText(parseICalValue(block, 'SUMMARY') ?? '');
