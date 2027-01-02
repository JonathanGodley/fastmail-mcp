// The JSON.stringify call-site scan shared by tool-schema-compact-payloads.test.ts and
// tool-schema-compact-scan.test.ts. Test-only, and in src/testing/ for the reasons given in
// mock-calls.ts.

import { readdirSync } from 'node:fs';
import { join } from 'node:path';
import { SRC_DIR } from './tool-schema-source-helpers.js';

// Directories under src/ that hold no shipped code. Named, not inferred, so a new
// subdirectory is scanned by default and excluding one is a deliberate edit.
const NON_SHIPPED_DIRS = new Set(['testing']);

// Every shipped source file, recursively: any handler or formatter can serialise a payload,
// wherever it lives. Paths come back relative to src/ ('coerce.ts', 'sub/thing.ts').
export function collectSourceFiles(dir: string = SRC_DIR, prefix = ''): string[] {
  return readdirSync(dir, { withFileTypes: true })
    .flatMap((entry) => {
      if (entry.isDirectory()) {
        return NON_SHIPPED_DIRS.has(entry.name)
          ? []
          : collectSourceFiles(join(dir, entry.name), `${prefix}${entry.name}/`);
      }
      const shipped = entry.name.endsWith('.ts') && !entry.name.endsWith('.test.ts');
      return shipped ? [`${prefix}${entry.name}`] : [];
    })
    .sort();
}

// The start of a JSON.stringify CALL. `JSON?.stringify(...)` reaches exactly the same
// function, and optional chaining is used throughout this codebase, so a pattern matching
// only the plain dot would report an indented `JSON?.stringify(v, null, 2)` neither as a
// three-argument call nor as an unlisted bare one - invisible to both assertions at once.
// Shared with blankLiterals, which uses it to refuse to blank a span that contains a call.
const CALL_START = String.raw`\bJSON\s*\??\.\s*stringify\s*\(`;

// A reference to JSON.stringify that is NOT a call: `const j = JSON.stringify` and then
// `j(v, null, 2)` later. Aliasing defeats both assertions, and the fix is cheap because a
// bare reference has no legitimate use here - nothing in src/ passes JSON.stringify as a
// callback - so the reference itself is the thing to report.
const BARE_REFERENCE = new RegExp(String.raw`\bJSON\s*\??\.\s*stringify\b(?!\s*\()`, 'g');

// Blank every comment and every string / template / regex literal in `source`, preserving
// both length and newlines so offsets and line numbers still match the original text.
//
// Blanking first lets the scan below count a call's arguments by walking brackets: after
// this pass every comma, quote and paren left in the text is syntax, so a comma inside a
// string, a comment or a regex cannot be mistaken for an argument separator, and a
// JSON.stringify quoted in prose cannot be mistaken for a call. Text inside a `${}`
// interpolation is deliberately left intact, because a real call site can live there.
function blankLiterals(source: string): string {
  const out = [...source];
  const blankAt = (i: number) => {
    if (i < out.length && out[i] !== '\n') out[i] = ' ';
  };
  // Consume template-literal TEXT from `i` (just past a backtick or the `}` closing an
  // interpolation), blanking it. Reports where to resume and whether a `${` was entered.
  const scanTemplateText = (start: number): { next: number; entersExpression: boolean } => {
    let i = start;
    while (i < source.length) {
      if (source[i] === '\\') {
        blankAt(i);
        blankAt(i + 1);
        i += 2;
        continue;
      }
      if (source[i] === '`') return { next: i + 1, entersExpression: false };
      if (source[i] === '$' && source[i + 1] === '{') return { next: i + 2, entersExpression: true };
      blankAt(i);
      i++;
    }
    return { next: i, entersExpression: false };
  };
  // A `/` opens a regex only where a value cannot already have ended; after an identifier,
  // a number, `)`, `]` or a closing backtick it is division. `}` counts as a statement end,
  // so a regex may open after it.
  //
  // The single character in front of the `/` does not settle it: `a++ / b` ends in `+` yet
  // is division, and `return /re/` ends in an identifier character yet is a regex.
  // Misreading a division as a regex is the dangerous one, because blanking it swallows
  // everything up to the next `/` on the line, a real call site can vanish, and the scan
  // passes by finding nothing. So look at the whole preceding TOKEN, and see the second
  // defence at the blanking site below.
  const REGEX_MAY_FOLLOW_KEYWORD = new Set([
    'await', 'case', 'delete', 'do', 'else', 'in', 'instanceof', 'new', 'of', 'return',
    'throw', 'typeof', 'void', 'yield',
  ]);
  // Reads backwards through `out`, not `source`: everything behind the cursor has already
  // been blanked, so a comment or a string in the way is whitespace and the token in front of
  // it is what we land on. Both delimiters of a blanked string / template / regex survive, so
  // a value that ended in one is still recognisable as a value.
  const regexCanOpen = (at: number): boolean => {
    let j = at - 1;
    while (j >= 0 && /\s/.test(out[j])) j--;
    if (j < 0) return true;
    // `++` and `--` end a value, so what follows one is division.
    if ((out[j] === '+' || out[j] === '-') && out[j - 1] === out[j]) return false;
    if (/[A-Za-z0-9_$]/.test(out[j])) {
      let k = j;
      while (k >= 0 && /[A-Za-z0-9_$]/.test(out[k])) k--;
      return REGEX_MAY_FOLLOW_KEYWORD.has(out.slice(k + 1, j + 1).join(''));
    }
    return !/[)\]`]/.test(out[j]);
  };

  // Brace depth of each open `${`, so the `}` that closes one is not read as an object's.
  const templateExpressions: number[] = [];
  let braceDepth = 0;
  let i = 0;
  while (i < source.length) {
    const ch = source[i];
    const next = source[i + 1];
    if (ch === '/' && next === '/') {
      while (i < source.length && source[i] !== '\n') blankAt(i++);
      continue;
    }
    if (ch === '/' && next === '*') {
      const end = source.indexOf('*/', i + 2);
      const stop = end < 0 ? source.length : end + 2;
      while (i < stop) blankAt(i++);
      continue;
    }
    if (ch === '"' || ch === "'") {
      i++;
      // Bounded at a newline, because a `'`/`"` literal cannot contain a raw one: an odd
      // quote that is NOT opening a string - an apostrophe in a comment the comment scan
      // never saw, or one inside a regex this walk left unblanked - would otherwise open a
      // scan that runs to the next quote ANYWHERE in the file and blanks every line between,
      // deleting real call sites so the scan passes by finding nothing.
      // The escape branch is bounded at the newline TOO: it blanks the escaped character as
      // well as the backslash, and `blankAt` refuses to blank a newline but still advances
      // past it, so a `\`-newline line continuation would carry the scan onto the next line
      // in string mode.
      while (i < source.length && source[i] !== ch && source[i] !== '\n') {
        if (source[i] === '\\' && source[i + 1] !== '\n') blankAt(i++);
        blankAt(i++);
      }
      i++;
      continue;
    }
    if (ch === '`' || (ch === '}' && templateExpressions.length > 0 && braceDepth - 1 === templateExpressions[templateExpressions.length - 1])) {
      if (ch === '}') {
        braceDepth--;
        templateExpressions.pop();
      }
      const scan = scanTemplateText(i + 1);
      if (scan.entersExpression) {
        templateExpressions.push(braceDepth);
        braceDepth++;
      }
      i = scan.next;
      continue;
    }
    if (ch === '{') {
      braceDepth++;
      i++;
      continue;
    }
    if (ch === '}') {
      braceDepth--;
      i++;
      continue;
    }
    if (ch === '/' && regexCanOpen(i)) {
      let j = i + 1;
      let inClass = false;
      while (j < source.length) {
        const c = source[j];
        if (c === '\\') {
          j += 2;
          continue;
        }
        if (c === '\n') break;
        if (c === '[') inClass = true;
        else if (c === ']') inClass = false;
        else if (c === '/' && !inClass) break;
        j++;
      }
      // Second defence, and the one that does not depend on getting the token test right.
      // No regex literal in this codebase contains a JSON.stringify call, so a candidate
      // span holding one is a division the token test could not settle - `arr[0]! / b` and
      // anything else where the character in front is genuinely ambiguous. Blanking it would
      // delete the very call site this scan exists to find, and delete it silently. Treat it
      // as division. Being wrong that way leaves a regex unblanked, which the argument walk
      // survives only because the string scan above stops at a newline. Being wrong the
      // other way is silent unconditionally.
      if (j < source.length && source[j] === '/' && !new RegExp(CALL_START).test(source.slice(i + 1, j))) {
        for (let k = i + 1; k < j; k++) blankAt(k);
        i = j + 1;
        continue;
      }
      // No closing delimiter on this line: it was division after all.
    }
    i++;
  }
  return out.join('');
}

export type StringifyCall = { line: number; args: number; snippet: string };

// Every JSON.stringify call site in `source`, with the number of arguments it passes.
// Arguments are counted by walking the bracket depth from the opening paren, so a call
// spread over several lines is one site, and a comma inside a replacer's parameter list,
// an array or an object literal is not counted.
export function findStringifyCalls(source: string): StringifyCall[] {
  const code = blankLiterals(source);
  const calls: StringifyCall[] = [];
  const callStart = new RegExp(CALL_START, 'g');
  let match: RegExpExecArray | null;
  while ((match = callStart.exec(code)) !== null) {
    const open = match.index + match[0].length - 1;
    let depth = 0;
    let commas = 0;
    let end = code.length - 1;
    for (let i = open; i < code.length; i++) {
      const c = code[i];
      if (c === '(' || c === '[' || c === '{') depth++;
      else if (c === ')' || c === ']' || c === '}') {
        depth--;
        if (depth === 0) {
          end = i;
          break;
        }
      } else if (depth === 1 && c === ',') commas++;
    }
    // Literals are blanked, but their delimiters are not, so an argument list holding
    // nothing but a string still reads as non-empty here - only a genuinely empty call
    // has no arguments.
    const empty = code.slice(open + 1, end).trim() === '';
    calls.push({
      line: code.slice(0, match.index).split('\n').length,
      args: empty ? 0 : commas + 1,
      snippet: source.slice(match.index, end + 1).replace(/\s+/g, ' ').slice(0, 120),
    });
  }
  return calls;
}

// Every line holding a JSON.stringify that is referenced rather than called - the aliasing
// escape, `const j = JSON.stringify`. Reported as a problem in its own right, because the
// alias's later invocation is invisible to the argument walk above.
export function findStringifyAliases(source: string): number[] {
  const code = blankLiterals(source);
  const lines: number[] = [];
  BARE_REFERENCE.lastIndex = 0;
  let match: RegExpExecArray | null;
  while ((match = BARE_REFERENCE.exec(code)) !== null) {
    lines.push(code.slice(0, match.index).split('\n').length);
  }
  return lines;
}
