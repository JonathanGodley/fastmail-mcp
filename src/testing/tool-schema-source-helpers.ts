// Readers shared by the tool-schema-*.test.ts files: they read the tool arrays, the case bodies and
// the handler modules under src/ as text. Test-only, and in src/testing/ for the reasons given in
// mock-calls.ts.

import assert from 'node:assert/strict';
import { readFileSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

export const SRC_DIR = join(dirname(fileURLToPath(import.meta.url)), '..');

// index.ts and the modules carved out of it: the tool arrays are in index-*-tools.ts, the
// handlers' cases in index-*-calls.ts.
export const INDEX_FILES = readdirSync(SRC_DIR).filter((f) => /^index(-[\w-]+)?\.ts$/.test(f));

// The files that read tool arguments. The formatters and the JMAP client take already-
// coerced values, and email-formatter.ts uses `raw` as the name of a JMAP object, so
// scanning them would only generate false positives.
export const HANDLER_FILES = [
  ...INDEX_FILES,
  'thread-handler.ts',
  'draft-email-handler.ts',
  'edit-draft-handler.ts',
  'send-draft-handler.ts',
  'mailbox-handler.ts',
  'contacts-handler.ts',
  'calendar-list-handler.ts',
  'email-list-handler.ts',
  'email-get-handler.ts',
  'task-tools.ts',
];

export function readLines(file: string): string[] {
  return readFileSync(join(SRC_DIR, file), 'utf8').split('\n').map((l) => l.replace(/\r$/, ''));
}

// Every line of INDEX_FILES in one list, with the file and line number each came from.
export function readIndexLines(): { lines: string[]; site: (i: number) => string } {
  const all = INDEX_FILES.flatMap((file) => readLines(file).map((text, i) => ({ text, site: `src/${file}:${i + 1}` })));
  return { lines: all.map((l) => l.text), site: (i) => all[i].site };
}

// The groups TOOL_GROUPS in src/index.ts joins into TOOLS, in that order: the function paired with
// each tool array, and the lines inside the array. A check that reads the tools through here misses
// one added to TOOLS past TOOL_GROUPS, so tool-schema-handler-wiring.test.ts pins that TOOLS adds
// nothing to the groups.
export function readToolGroups(): { call: string; lines: string[] }[] {
  const { lines } = readIndexLines();
  const literal = (opening: string): string[] => {
    const start = lines.findIndex((l) => l.trim() === opening);
    assert.notEqual(start, -1, `could not find the \`${opening}\` literal in src/index*.ts`);
    const end = lines.findIndex((l, i) => i > start && l.trim() === '];');
    assert.notEqual(end, -1, `could not find the end of the \`${opening}\` literal in src/index*.ts`);
    return lines.slice(start + 1, end);
  };
  return literal('const TOOL_GROUPS = [').map((entry) => {
    const group = /^\s*\{ tools: ([A-Z_]+), call: (\w+) \},$/.exec(entry);
    assert.ok(group, `cannot read the tool array named in TOOL_GROUPS at: ${entry.trim()}`);
    return { call: group[2], lines: literal(`export const ${group[1]} = [`) };
  });
}

export function readToolLines(): string[] {
  return readToolGroups().flatMap((group) => group.lines);
}

// The parameter names each tool declares, keyed by tool name, read off the tool arrays.
// Property keys sit one indent level inside `properties: {`, and every nested shape (an
// array's `items`, an object property's own keys) is indented deeper, so the fixed-depth
// match cannot pick one up. Both declaration forms count: `mailbox: {` and the shared
// helpers, `position: positionSchemaProperty(),`.
export function collectToolParams(): Map<string, Set<string>> {
  const params = new Map<string, Set<string>>();
  let current: string | undefined;
  let inProperties = false;
  for (const line of readToolLines()) {
    const name = /^ {8}name: '([a-z][a-z0-9_]*)',$/.exec(line);
    if (name) {
      current = name[1];
      params.set(current, new Set());
      inProperties = false;
      continue;
    }
    if (!current) continue;
    if (line === '          properties: {') {
      inProperties = true;
      continue;
    }
    if (inProperties) {
      if (line === '          },') {
        inProperties = false;
        continue;
      }
      const key = /^ {12}([A-Za-z_][A-Za-z0-9_]*):/.exec(line);
      if (key) params.get(current)!.add(key[1]);
    }
  }
  return params;
}

// A source line and where it sits, so a line two cases reach is still one site.
interface SourceLine {
  site: string;
  text: string;
}

// The `case '<tool>':` bodies of src/index*.ts, one per tool. A case runs until the next case
// label or the end of its file, which is exact here because no case in those switches falls
// through into another (the label-only ones are single-line delegations to a handler
// module). Comment lines are dropped, so prose quoting a call is never mistaken for one.
//
// Attribution is by POSITION: logic in a handler module leaves no line under the case
// label. An assertion that must see such logic reads collectResolvedCaseBodies instead, and
// every assertion carries a floor on how many sites it matched.
function collectCaseLines(): Map<string, SourceLine[]> {
  const bodies = new Map<string, SourceLine[]>();
  for (const file of INDEX_FILES) {
    let current: string | undefined;
    readLines(file).forEach((line, i) => {
      const trimmed = line.trim();
      if (trimmed.startsWith('//')) return;
      const caseLabel = /^case '([a-z][a-z0-9_]*)':/.exec(trimmed);
      if (caseLabel) {
        current = caseLabel[1];
        if (!bodies.has(current)) bodies.set(current, []);
        return;
      }
      if (current) bodies.get(current)!.push({ site: `src/${file}:${i + 1}`, text: trimmed });
    });
  }
  return bodies;
}

export function collectCaseBodies(): Map<string, string[]> {
  return new Map([...collectCaseLines()].map(([tool, lines]) => [tool, lines.map((l) => l.text)]));
}

// Each exported top-level function in the handler modules other than INDEX_FILES, by name: from
// its `export function` line to the first `}` in column 0, comment lines dropped.
function collectHandlerFunctions(): Map<string, SourceLine[]> {
  const functions = new Map<string, SourceLine[]>();
  for (const file of HANDLER_FILES) {
    if (INDEX_FILES.includes(file)) continue;
    let current: SourceLine[] | undefined;
    readLines(file).forEach((line, i) => {
      const start = /^export (?:async )?function ([A-Za-z_][A-Za-z0-9_]*)\(/.exec(line);
      if (start) functions.set(start[1], (current = []));
      if (!current) return;
      if (!line.trimStart().startsWith('//')) current.push({ site: `src/${file}:${i + 1}`, text: line.trim() });
      if (line === '}') current = undefined;
    });
  }
  return functions;
}

// Each case body plus the body of every handler-module function the case calls by name. One
// level only: a function that calls on into another is not followed.
export function collectResolvedCaseBodies(): Map<string, SourceLine[]> {
  const functions = collectHandlerFunctions();
  const resolved = new Map<string, SourceLine[]>();
  for (const [tool, lines] of collectCaseLines()) {
    const body = [...lines];
    for (const [name, fnLines] of functions) {
      // A bare call only: `client.listMailboxes(` is a method, not mailbox-handler's function.
      if (lines.some((l) => new RegExp(`(?<![.\\w$])${name}\\(`).test(l.text))) body.push(...fnLines);
    }
    resolved.set(tool, body);
  }
  return resolved;
}
