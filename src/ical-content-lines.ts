import { InvalidInputError } from './coerce.js';
import { trimEnd } from './trim-end.js';

/**
 * ICALENDAR STRUCTURE IS DECIDED ON WHOLE CONTENT LINES, NEVER WITH A `/m`-ANCHORED REGEX.
 *
 * RFC 5545 §3.1 knows one line break, CRLF (a bare LF is tolerated because real servers emit
 * it). JavaScript's `/m` anchors also match after U+2028, U+2029 and a bare CR, all of which
 * are legal unescaped inside a TEXT value, so a `/m` regex lets anyone who writes a SUMMARY or
 * DESCRIPTION forge structure: split a VEVENT so its dates vanish, fabricate a second event,
 * or make a resource report ANOTHER resource's UID, which `findCalendarObjectByUID` would then
 * hand to an irreversible delete. Do not "simplify" any of this back to a `/m` regex.
 *
 * Unfolding happens LATER than the component split (see `parseICalValue`), so a marker at the
 * head of a continuation line is text, not structure.
 */
interface ICalContentLine {
  /** The line's text, with no trailing line break. */
  text: string;
  /** Offset of the line's first character in the original payload. */
  start: number;
  /** Offset one past the line's last character, BEFORE its line break. */
  end: number;
}

/**
 * Split a payload into content lines on CRLF or LF and NOTHING else, keeping each line's
 * character offsets so a component can be sliced back out of the original string verbatim
 * (`normalizeMasterVEventFirst` does a literal substring replace on what it is handed).
 */
export function icalContentLines(data: string): ICalContentLine[] {
  const out: ICalContentLine[] = [];
  let lineStart = 0;
  let i = 0;
  while (i < data.length) {
    const ch = data[i];
    if (ch === '\n') {
      out.push({ text: data.slice(lineStart, i), start: lineStart, end: i });
      i += 1;
      lineStart = i;
    } else if (ch === '\r' && data[i + 1] === '\n') {
      out.push({ text: data.slice(lineStart, i), start: lineStart, end: i });
      i += 2;
      lineStart = i;
    } else {
      i += 1;
    }
  }
  out.push({ text: data.slice(lineStart), start: lineStart, end: data.length });
  return out;
}

/**
 * Whether a line is a FOLDED CONTINUATION of the line above it (RFC 5545 §3.1). Structural
 * scans skip these: libical folds at a fixed octet count, so a fold placing `UID:` at the head
 * of a continuation is deterministic to construct.
 */
export function isFoldedContinuation(line: string): boolean {
  return line.startsWith(' ') || line.startsWith('\t');
}

/**
 * A block's LOGICAL lines, continuations unfolded. Text only, with no offsets: anything that
 * edits the payload uses `icalContentLines` + `structuralLine` instead.
 */
export function unfoldedICalLines(block: string): string[] {
  return unfoldLines(icalContentLines(block).map(l => l.text));
}

/** Physical lines joined into logical ones: each continuation's text, less its lead space or tab, goes onto the line above. */
export function unfoldLines(lines: string[]): string[] {
  const out: string[] = [];
  for (const text of lines) {
    if (isFoldedContinuation(text) && out.length > 0) out[out.length - 1] += text.slice(1);
    else out.push(text);
  }
  return out;
}

/** One property line, written folded or not, as a single logical line. */
export function unfoldedLine(text: string): string {
  return unfoldedICalLines(text).join('\n');
}

/** A BEGIN: or END: line's kind and component name, upper-cased ('' for a bare marker); null for any other line. */
export function componentMarker(text: string): { begin: boolean; name: string } | null {
  const marker = markerLine(text);
  if (marker === null) return null;
  if (marker.startsWith('BEGIN:')) return { begin: true, name: marker.slice('BEGIN:'.length) };
  if (marker.startsWith('END:')) return { begin: false, name: marker.slice('END:'.length) };
  return null;
}

export const isVEventBegin = (line: string) => {
  const marker = componentMarker(line);
  return marker !== null && marker.begin && marker.name === 'VEVENT';
};

/**
 * A line's text for STRUCTURAL comparison, or null if the line is a folded continuation.
 * Trailing whitespace (and a stray CR from `\r\r\n`) is trimmed; leading whitespace is not,
 * because it is what makes a line a continuation.
 */
function structuralLine(text: string): string | null {
  if (isFoldedContinuation(text)) return null;
  return trimEnd(text, (ch) => ch === '\r' || ch === '\t' || ch === ' ');
}

/**
 * `structuralLine` upper-cased, for matching a BEGIN:/END: component marker: RFC 5545 §3.1
 * names are case-insensitive. Every marker test on the read and write paths goes through this,
 * so a `begin:valarm` the reads treat as the alarm's is also the alarm's to the write helpers.
 */
export function markerLine(text: string): string | null {
  return structuralLine(text)?.toUpperCase() ?? null;
}

/**
 * The write paths' component scans read PHYSICAL lines (callers splice physical indices), so a
 * marker split across a fold is invisible to them. Any logical line that unfolds to a marker is
 * refused up front, even a legal fold no producer seen here emits: fails closed with no
 * logical-to-physical mapping. A property whose text merely CONTAINS a marker is unaffected.
 */
export function refuseFoldedComponentMarkers(lines: string[]): void {
  if (hasFoldedComponentMarker(lines)) {
    // Worded generically: a resource with no VTIMEZONE at all can trip this.
    throw new InvalidInputError(
      'Stored calendar resource has a component boundary hidden behind a folded line.'
    );
  }
}

export function hasFoldedComponentMarker(lines: string[]): boolean {
  for (let i = 0; i < lines.length; i++) {
    if (isFoldedContinuation(lines[i])) continue; // only ever reached as part of the group below
    let j = i + 1;
    while (j < lines.length && isFoldedContinuation(lines[j])) j++;
    if (j === i + 1) continue; // this logical line was never folded
    const logical = lines[i] + lines.slice(i + 1, j).map(l => l.slice(1)).join('');
    if (/^(BEGIN|END):/i.test(logical)) return true;
  }
  return false;
}
