// No text a caller sees cites an RFC by number or names an iCalendar property, parameter or
// component: not a tool or parameter description, and not a message. Every string and template
// literal in src/ outside tests is read, since each one is either a description, a message or a
// value a message can carry; comments are not.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import { dirname, join, relative } from 'node:path';
import { fileURLToPath } from 'node:url';

const SRC_DIR = dirname(fileURLToPath(import.meta.url));

// A citation is RFC and a number; a literal ending in RFC counts too, as a number can be joined on.
const CITATION = /RFC[\s-]*(\d|$)/;

// iCalendar's own names for what a caller passes as start, end, participants and the rest. A
// literal holding whitespace is prose; one without is stored data, such as a line being written.
const ICAL_NAME = /\b(UID|DTSTART|DTEND|DTSTAMP|DURATION|VEVENT|VALARM|VCALENDAR|VTIMEZONE|VTODO|VJOURNAL|VFREEBUSY|ORGANIZER|ATTENDEE|SCHEDULE-AGENT|SCHEDULE-STATUS|RRULE|RDATE|EXDATE|EXRULE|TZID|TZOFFSETFROM|TZOFFSETTO|TZNAME|PARTSTAT|RECURRENCE-ID|TRANSP|OPAQUE|TRANSPARENT|SEQUENCE|LAST-MODIFIED|SUMMARY|LOCATION|DESCRIPTION|RSVP|CUTYPE|PRODID|CALSCALE|TRIGGER|DUE|COMPLETED|PERCENT-COMPLETE|STATUS)s?\b|\b(BEGIN|END):/;
const isProse = (text: string) => /\s/.test(text);

// Capitals are not used for emphasis. Three all-caps words in a row are emphasis unless each is
// one of these acronyms; a quoted word ("PST") is a value, not emphasis.
const ACRONYMS = new Set(['JMAP', 'HTML', 'URL', 'UTC', 'IANA', 'ISO', 'MIME', 'ID']);
function shoutedRun(text: string): string | undefined {
  let run: string[] = [];
  for (const raw of text.split(/\s+/)) {
    const word = raw.replace(/^[^A-Za-z0-9]+|[^A-Za-z0-9]+$/g, '');
    if (/^["'`]/.test(raw)) {
      run = [];
    } else if (/[A-Z]/.test(word) && !/[a-z]/.test(word) && !ACRONYMS.has(word)) {
      run.push(word);
      if (run.length >= 3) return run.join(' ');
    } else {
      run = [];
    }
  }
  return undefined;
}

interface Scanned {
  file: string;
  line: number;
  text: string;
}

/**
 * The string and template literals and the comments of one TypeScript file. A `/` is read as
 * a regular expression unless it follows a value (a name that is not a keyword, a number, a
 * literal, `)` or `]`).
 */
function scanSource(source: string): { literals: Scanned[]; comments: Scanned[]; balanced: boolean } {
  const literals: Scanned[] = [];
  const comments: Scanned[] = [];
  const lineAt = (i: number) => source.slice(0, i).split('\n').length;
  const KEYWORDS = new Set(['return', 'typeof', 'case', 'do', 'else', 'in', 'of', 'new', 'delete', 'void', 'throw', 'instanceof', 'yield', 'await']);
  // Each entry is the brace depth at which a template substitution closes.
  const templates: number[] = [];
  let depth = 0;
  let afterValue = false;
  let i = 0;
  const readTemplateChunk = (start: number): number => {
    let j = start;
    let text = '';
    while (j < source.length) {
      const c = source[j];
      if (c === '\\') { text += source.slice(j, j + 2); j += 2; continue; }
      if (c === '`') { literals.push({ file: '', line: lineAt(start), text }); return j + 1; }
      if (c === '$' && source[j + 1] === '{') {
        literals.push({ file: '', line: lineAt(start), text });
        templates.push(depth);
        depth++;
        return j + 2;
      }
      text += c;
      j++;
    }
    return j;
  };
  while (i < source.length) {
    const c = source[i];
    const next = source[i + 1];
    if (c === '/' && next === '/') {
      const end = source.indexOf('\n', i);
      const stop = end === -1 ? source.length : end;
      comments.push({ file: '', line: lineAt(i), text: source.slice(i, stop) });
      i = stop;
      continue;
    }
    if (c === '/' && next === '*') {
      const end = source.indexOf('*/', i + 2);
      const stop = end === -1 ? source.length : end + 2;
      comments.push({ file: '', line: lineAt(i), text: source.slice(i, stop) });
      i = stop;
      continue;
    }
    if (c === '\'' || c === '"') {
      let j = i + 1;
      while (j < source.length && source[j] !== c && source[j] !== '\n') j += source[j] === '\\' ? 2 : 1;
      literals.push({ file: '', line: lineAt(i), text: source.slice(i + 1, j) });
      i = j + 1;
      afterValue = true;
      continue;
    }
    if (c === '`') {
      i = readTemplateChunk(i + 1);
      afterValue = true;
      continue;
    }
    if (c === '}' && templates.length > 0 && templates[templates.length - 1] === depth - 1) {
      templates.pop();
      depth--;
      i = readTemplateChunk(i + 1);
      afterValue = true;
      continue;
    }
    if (c === '/' && !afterValue) {
      let j = i + 1;
      let inClass = false;
      while (j < source.length && source[j] !== '\n' && (inClass || source[j] !== '/')) {
        if (source[j] === '\\') j++;
        else if (source[j] === '[') inClass = true;
        else if (source[j] === ']') inClass = false;
        j++;
      }
      i = j + 1;
      while (i < source.length && /[a-z]/i.test(source[i])) i++;
      afterValue = true;
      continue;
    }
    if (/[A-Za-z0-9_$]/.test(c)) {
      let j = i;
      while (j < source.length && /[A-Za-z0-9_$]/.test(source[j])) j++;
      afterValue = !KEYWORDS.has(source.slice(i, j));
      i = j;
      continue;
    }
    if (c === '{') depth++;
    if (c === '}') depth--;
    if (!/\s/.test(c)) afterValue = c === ')' || c === ']';
    i++;
  }
  return { literals, comments, balanced: depth === 0 && templates.length === 0 };
}

function sourceFiles(): string[] {
  return readdirSync(SRC_DIR, { recursive: true })
    .map(String)
    .filter(f => f.endsWith('.ts') && !f.endsWith('.test.ts') && !f.split(/[\\/]/).includes('testing'))
    .map(f => join(SRC_DIR, f));
}

function scanAll() {
  const literals: Scanned[] = [];
  const comments: Scanned[] = [];
  const unbalanced: string[] = [];
  const files = sourceFiles();
  for (const path of files) {
    const file = relative(SRC_DIR, path);
    const scanned = scanSource(readFileSync(path, 'utf8'));
    if (!scanned.balanced) unbalanced.push(file);
    literals.push(...scanned.literals.map(l => ({ ...l, file })));
    comments.push(...scanned.comments.map(l => ({ ...l, file })));
  }
  return { files, literals, comments, unbalanced };
}

describe('no caller-visible text cites an RFC or names an iCalendar property', () => {
  const { files, literals, comments, unbalanced } = scanAll();

  it('reads every source file to its end, and sees its literals and comments apart', () => {
    assert.deepEqual(unbalanced, [], 'these files were not read to a balanced end, so their literals cannot be trusted');
    assert.ok(files.length >= 40, `only ${files.length} source files were read`);
    assert.ok(literals.length >= 5000, `only ${literals.length} literals were read`);
    // Comments cite RFCs freely; finding them there shows comments were read and set aside.
    const cited = comments.filter(c => CITATION.test(c.text)).length;
    assert.ok(cited >= 50, `only ${cited} comments cite an RFC, so comments were not told apart from code`);
    // The data the writes build names iCalendar properties; finding it shows the pattern matches.
    const data = literals.filter(l => !isProse(l.text) && ICAL_NAME.test(l.text)).length;
    assert.ok(data >= 100, `only ${data} data literals name an iCalendar property`);
    const prose = literals.filter(l => isProse(l.text)).length;
    assert.ok(prose >= 2000, `only ${prose} prose literals were read`);
  });

  it('reads a description for every tool', () => {
    let tools = 0;
    for (const file of readdirSync(SRC_DIR).filter(f => /^(index(-[\w-]+)?|snooze)\.ts$/.test(f))) {
      const text = readFileSync(join(SRC_DIR, file), 'utf8');
      // A tool entry: its name, then everything up to its inputSchema.
      for (const m of text.matchAll(/^\s*name: '([a-z_]+)',\n([\s\S]*?)^\s*inputSchema:/gm)) {
        tools++;
        assert.match(m[2], /^\s*description:/m, `${m[1]} in src/${file} has no description`);
      }
    }
    assert.ok(tools >= 54, `only ${tools} tools were found`);
  });

  it('finds no citation in any literal', () => {
    const offenders = literals.filter(l => CITATION.test(l.text)).map(l => `src/${l.file}:${l.line}: ${l.text.slice(0, 120)}`);
    assert.deepEqual(offenders, []);
  });

  it('finds no iCalendar name in any prose literal', () => {
    assert.match('lists RDATEs here', ICAL_NAME);
    const offenders = literals.filter(l => isProse(l.text) && ICAL_NAME.test(l.text)).map(l => `src/${l.file}:${l.line}: ${l.text.slice(0, 120)}`);
    assert.deepEqual(offenders, []);
  });

  it('finds no run of three all-caps words in any prose literal', () => {
    assert.equal(shoutedRun('a rule WRITTEN IN CAPITALS here'), 'WRITTEN IN CAPITALS');
    assert.equal(shoutedRun('the JMAP HTML URL, in UTC IANA ISO form'), undefined);
    assert.equal(shoutedRun('abbreviations ("NZ", "PST", "GMT") are ambiguous'), undefined);
    const offenders = literals.filter(l => isProse(l.text) && shoutedRun(l.text) !== undefined).map(l => `src/${l.file}:${l.line}: ${shoutedRun(l.text)}`);
    assert.deepEqual(offenders, []);
  });
});
