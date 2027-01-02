// Three drift guards over what this server's tools present to a caller: the lenient-boolean
// convention (#54), the rule that a tool emitting a recovery note has to expose every
// parameter that note prescribes, and the rule that every JSON result payload goes out
// compact (#40). The first two read the schemas and handlers in src/index*.ts; the third
// scans every non-test source file, since any of them can serialise a payload.
//
// Lenient booleans (#54).
//
// Every boolean tool parameter has to satisfy BOTH halves of that convention, and each
// half fails silently on its own:
//
//   1. The schema declares `type: ['boolean', 'string']`. A narrow `type: 'boolean'`
//      makes a validating client reject "true"/"false" before the request is dispatched,
//      so whatever coercion the handler runs is unreachable.
//   2. The handler reads the value through coerceBool, not `!!`. Under `!!`, the string
//      "false" is truthy — the parameter silently inverts.
//
// This asserts against src/index*.ts and the handler modules as TEXT: that needs no server
// spawn and no build, and tsc does not rewrite string literals, so the source and the
// shipped schema cannot disagree on these. The array-side guard (#98, in
// src/built-server.test.ts) reads tools/list instead; for an on-demand check against a built
// server, `node scripts/mcp-harness.mjs --list`. The snooze tools are declared in
// src/snooze.ts, which the src/index*.ts scan does not read: src/snooze.test.ts pins their
// schemas, and the snooze block below pins the coerceBool reads in their handler.
//
// Recovery notes name only parameters the emitting tool has.
//
// The Trash/Spam exclusion note ends with a runnable recovery - "set includeTrash:true
// (or mailbox:"trash") to include them". Naming a parameter the tool does not declare is
// worse than saying nothing: the retry is rejected by the unknown-parameter guard, and the
// caller is left believing the withheld messages are unreachable.
//
// Nothing else enforces the pair. The note text is the same string on every tool that emits
// it, while the parameters are declared per tool, so both halves can look correct in
// isolation. The assertion is derived from both sides at once: which tools emit a note is
// read out of the handlers, and which parameters a note names is read out of the real
// emitter's output rather than a copy of its wording.
//
// Compact result payloads (#40).
//
// Every JSON result item goes out through one of two seams in coerce.ts - toolJson, or
// redactedJson where the values may carry credentials. Neither takes an indent argument, and
// TypeScript rejects a second argument to either. What nothing else catches is a new handler
// reaching past them for a bare JSON.stringify with an indent: the cost is invisible at the
// call site and only shows up in the response. The number of sites is deliberately not
// written down here - it moves whenever a handler is refactored, and the scan below pins it.
//
// So the scan finds JSON.stringify CALL SITES — every shipped .ts under src/, recursively,
// with comments and string/template/regex literals blanked first so only real syntax is left
// — and asserts two things about each: that it passes no third argument (an indent, whatever
// the replacer looks like), and that it is one of the listed non-payload uses.
//
// What that second half buys is NOT redaction ("the seam is what redacts" is false):
// toolJson is a bare JSON.stringify with no replacer, and it is nearly every seam call site.
// It buys serialisation in ONE place: neither seam accepts an indent, so "no payload can be
// pretty-printed" becomes a property of two function signatures rather than of a text scan
// that has to keep finding every call site forever.
//
// Where redaction does run: redactedJson is the only serialiser that redacts, and it has one
// call site (the archive_email result in index-email-change-calls.ts). Success payloads on every
// other path are not redacted. Every error reply is redacted centrally in index.ts's CallTool
// catch, so a registered credential in a server error description is caught there, not here.
//
// It is not a small cost. Indentation is bytes the reader pays for that nothing parses, and
// it scales with the number of JSON tokens rather than with the content, so it varies with a
// payload's shape rather than its size — measured live against one real account when the
// change landed (2026-08): 17.3% of a 25-message list page, 24.9% of that same page under
// raw:true, 28.5% of a mailbox listing (many small flat objects, the most delimiters per byte
// of content) and 6.5% of a single get_email (one long body string, which has no delimiters
// to indent). A point-in-time measurement, not a rate: the full table is on issue #106.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { buildExclusionNote } from './response-formatters.js';
import { SNOOZE_TOOLS } from './snooze.js';

const SRC_DIR = dirname(fileURLToPath(import.meta.url));

// index.ts and the modules carved out of it: the tool arrays are in index-*-tools.ts, the
// handlers' cases in index-*-calls.ts.
const INDEX_FILES = readdirSync(SRC_DIR).filter((f) => /^index(-[\w-]+)?\.ts$/.test(f));

// The files that read tool arguments. The formatters and the JMAP client take already-
// coerced values, and email-formatter.ts uses `raw` as the name of a JMAP object, so
// scanning them would only generate false positives.
const HANDLER_FILES = [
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

function readLines(file: string): string[] {
  return readFileSync(join(SRC_DIR, file), 'utf8').split('\n').map((l) => l.replace(/\r$/, ''));
}

// Every line of INDEX_FILES in one list, with the file and line number each came from.
function readIndexLines(): { lines: string[]; site: (i: number) => string } {
  const all = INDEX_FILES.flatMap((file) => readLines(file).map((text, i) => ({ text, site: `src/${file}:${i + 1}` })));
  return { lines: all.map((l) => l.text), site: (i) => all[i].site };
}

// The groups TOOL_GROUPS in src/index.ts joins into TOOLS, in that order: the function paired with
// each tool array, and the lines inside the array.
function readToolGroups(): { call: string; lines: string[] }[] {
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

function readToolLines(): string[] {
  return readToolGroups().flatMap((group) => group.lines);
}

// Every handler function has the same type, so the compiler accepts any pairing in TOOL_GROUPS; a
// tool paired with a function that has no case for it is listed, and answers "Unknown tool".
describe('every listed tool is answered by the function its group names', () => {
  const caseNames = (lines: string[]) => lines.flatMap((l) => /^\s*case '([^']+)':/.exec(l)?.[1] ?? []);

  it('has a case for each tool in the function paired with its array, and no case for any other tool', () => {
    const toolsByModule = new Map<string, string[]>();
    const missing: string[] = [];
    for (const { call, lines } of readToolGroups()) {
      const importLine = new RegExp(`^import \\{ ${call} \\} from '\\./([\\w-]+)\\.js';$`);
      const module = readLines('index.ts').flatMap((l) => importLine.exec(l)?.[1] ?? [])[0];
      assert.ok(module, `could not find the import of ${call} in src/index.ts`);
      const file = `${module}.ts`;
      const source = readLines(file);
      const start = source.findIndex((l) => l.startsWith(`export async function ${call}(`));
      assert.notEqual(start, -1, `could not find ${call} in src/${file}`);
      const cases = caseNames(source.slice(start, source.indexOf('}', start)));
      const tools = lines.flatMap((l) => /^ {8}name: '([a-z][a-z0-9_]*)',$/.exec(l)?.[1] ?? []);
      missing.push(...tools.filter((tool) => !cases.includes(tool)).map((tool) => `${tool} (${call})`));
      toolsByModule.set(file, [...(toolsByModule.get(file) ?? []), ...tools]);
    }
    assert.deepEqual(missing, [], 'these tools are listed, but the function their group names has no case for them');

    const callsModules = INDEX_FILES.filter((f) => /-calls\.ts$/.test(f));
    assert.deepEqual(
      callsModules.sort(),
      [...toolsByModule.keys()].sort(),
      'the index-*-calls.ts modules scanned are not the modules TOOL_GROUPS takes its functions from',
    );
    const extra = callsModules.flatMap((file) => caseNames(readLines(file))
      .filter((tool) => !toolsByModule.get(file)!.includes(tool)).map((tool) => `${tool} (src/${file})`));
    assert.deepEqual(extra, [], 'these cases are for tools that no group paired with their module lists');
  });

  it('has a case in index.ts for each snooze tool, and for no other', () => {
    assert.deepEqual(caseNames(readLines('index.ts')).sort(), SNOOZE_TOOLS.map((t) => t.name).sort());
  });

  // The checks in this file read the tools through TOOL_GROUPS, so one added past it goes unchecked.
  it('joins the groups into TOOLS and adds nothing to them', () => {
    assert.deepEqual(
      readLines('index.ts').filter((l) => l.startsWith('const TOOLS =')),
      ['const TOOLS = TOOL_GROUPS.flatMap(group => group.tools);'],
    );
  });
});

// Collect the boolean parameters by scanning every line of src/index*.ts as text (not by
// parsing the tool arrays), matching the declaration line exactly (leading whitespace,
// trailing comma) so the prose in nearby comments — which quotes both forms — is not picked
// up.
function collectBooleanParams(): { unionNames: string[]; narrow: string[] } {
  const { lines, site } = readIndexLines();
  const unionNames = new Set<string>();
  const narrow: string[] = [];
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i].trim();
    const isUnion = line === "type: ['boolean', 'string'],";
    const isNarrow = line === "type: 'boolean',";
    if (!isUnion && !isNarrow) continue;
    // The property name is the line that opened this block: the nearest line above that is
    // indented less than `type:`, so a comment or a sibling key inside the block is skipped.
    const indent = lines[i].search(/\S/);
    let open = i - 1;
    while (open >= 0 && !(lines[open].trim() && lines[open].search(/\S/) < indent)) open--;
    const name = (lines[open] ?? '').trim().replace(/:\s*\{$/, '');
    // A block opened by anything but `key: {` (a helper's `return {`) has no name here.
    assert.match(name, /^[A-Za-z_$][\w$]*$/, `no property name for the boolean at ${site(i)}`);
    if (isUnion) unionNames.add(name);
    else narrow.push(`${name} (${site(i)})`);
  }
  return { unionNames: [...unionNames], narrow };
}

describe('lenient-boolean convention', () => {
  it('declares every boolean tool parameter as type: [boolean, string]', () => {
    const { unionNames, narrow } = collectBooleanParams();
    // A sanity floor: if the scan ever matches nothing (the schema literal is reformatted,
    // the tool arrays move to files this does not read) the assertion below would pass vacuously.
    assert.ok(
      unionNames.length >= 15,
      `found only ${unionNames.length} boolean parameters; the schema scan has probably stopped matching`,
    );
    assert.deepEqual(
      narrow,
      [],
      `these boolean parameters declare a narrow type: 'boolean', which makes their coerceBool ` +
        `unreachable from a validating client. Widen to type: ['boolean', 'string'] and wrap the ` +
        `description in lenientBool(): ${narrow.join(', ')}`,
    );
  });

  it('reads every boolean tool parameter through coerceBool, never bare !!', () => {
    const { unionNames } = collectBooleanParams();
    const offenders: string[] = [];
    for (const file of HANDLER_FILES) {
      const lines = readLines(file);
      for (const name of unionNames) {
        // `!!name`, `!!(args as any).name` and `!!args?.name`. The negative lookahead
        // keeps `!!raw.hasAttachment` (a property read off a JMAP object that happens to
        // be called `raw`) from matching.
        //
        // THIS IS NARROWER THAN IT LOOKS. Only the bare name and the `args`-shaped receivers
        // above are matched, so a handler that aliases its arguments reads green whatever it
        // does with them: a `!!a.someFlag` behind a `const a = args ?? {}` is invisible here,
        // and adding a file to HANDLER_FILES buys less than it appears to.
        // Do not widen the pattern to any `!!<identifier>.<name>` to close it: that re-admits
        // the `raw.hasAttachment` false positive, and exempting `raw` by name would make this
        // a list of blessed identifiers rather than a rule. The fix is to derive what to look
        // FOR from the schema: new machinery, not a longer regex.
        const patterns = [
          new RegExp(`!!\\s*${name}\\b(?![.\\[])`),
          new RegExp(`!!\\s*\\(\\s*args\\s+as\\s+any\\s*\\)\\.${name}\\b`),
          new RegExp(`!!\\s*args\\?\\.${name}\\b`),
        ];
        lines.forEach((line, i) => {
          if (line.trimStart().startsWith('//')) return;
          if (patterns.some((p) => p.test(line))) offenders.push(`${name} (src/${file}:${i + 1})`);
        });
      }
    }
    assert.deepEqual(
      offenders,
      [],
      `these boolean parameters are read with bare !!, so a lenient client's "false" reads as ` +
        `true. Use coerceBool(...) ?? <default>: ${offenders.join(', ')}`,
    );
  });

  // Here rather than in snooze.test.ts because this file is kept out of mutation runs: the
  // copy of snooze.ts a mutation run reads is instrumented, and no longer has this text (#255).
  it('reads every snooze boolean parameter through coerceBool(args?.x, \'x\')', () => {
    const source = readFileSync(join(SRC_DIR, 'snooze.ts'), 'utf8');
    const calls = [...source.matchAll(/coerceBool\(/g)].length;
    const coerced = [...source.matchAll(/coerceBool\(args\?\.(\w+), '\1'\)/g)].map((m) => m[1]);
    assert.equal(coerced.length, calls, "a coerceBool call in src/snooze.ts does not have the coerceBool(args?.x, 'x') shape this test reads");
    const declared = SNOOZE_TOOLS.flatMap((t) =>
      Object.entries(t.inputSchema.properties as Record<string, any>)
        .filter(([, prop]) => Array.isArray(prop.type) ? prop.type.includes('boolean') : prop.type === 'boolean')
        .map(([p]) => p));
    assert.ok(declared.length > 0, 'the snooze tools declare no boolean parameter; the schema read has stopped matching');
    assert.deepEqual(coerced.sort(), declared.sort(), 'the snooze handlers coerce a different set of booleans from the one their schemas declare');
  });
});

// The recipient lists say on their own surface that they FAIL CLOSED.
//
// coerceRecipients puts to/cc/bcc/replyTo through coerceStringArrayStrict on both compose
// tools, so a value that cannot be read as a list is a refusal naming the parameter rather
// than a silent undefined. A caller learns that from the description or nowhere: every one
// of these eight parameters also carries LENIENT_LIST_DESC, which lists the SHAPES accepted
// and would otherwise read as a promise that anything else is quietly ignored. The rule is
// stated once per tool, on `to`; cc, bcc and replyTo point to `to` for it. The failure this
// guards is a `to` that drops the strict sentence, a sibling that drops its pointer, or a
// ninth recipient parameter.
//
// The set is ENUMERATED rather than sampled: four fields on draft_email and four on
// edit_draft.
const RECIPIENT_POINTER = /accepted forms (and an empty value )?as `to`\./;
function collectRecipientParamDescriptions(): { withStrict: string[]; missing: string[]; siblings: string[] } {
  const { lines, site: siteOf } = readIndexLines();
  const withStrict: string[] = [];
  const missing: string[] = [];
  const siblings: string[] = [];
  for (let i = 0; i < lines.length; i++) {
    // A schema property block opening for one of the four recipient names. Matched on the
    // whole trimmed line so prose mentioning them is not picked up.
    const name = /^(to|cc|bcc|replyTo): \{$/.exec(lines[i].trim())?.[1];
    if (!name) continue;
    // The description follows within the block; read to its closing brace so a reformatted
    // block (type/items on either side of it) still finds it.
    let description = '';
    let isList = false;
    for (let j = i + 1; j < lines.length && lines[j].trim() !== '},'; j++) {
      if (lines[j].trim().startsWith('description:')) description = lines[j];
      if (lines[j].trim() === "type: ['array', 'string'],") isList = true;
    }
    // search_emails declares to/cc/bcc as SCALAR address filters (`type: 'string'`) — one
    // address to match against, not a recipient list — so they are a different parameter
    // that happens to share a name, and none of this applies to them.
    if (!description || !isList) continue;
    const site = `${name} (${siteOf(i)})`;
    if (name === 'to') {
      if (description.includes('RECIPIENT_LIST_STRICT_DESC')) withStrict.push(site);
      else missing.push(site);
    } else {
      siblings.push(site);
      if (!RECIPIENT_POINTER.test(description)) missing.push(`${site}, no pointer to \`to\``);
    }
  }
  return { withStrict, missing, siblings };
}

describe('the recipient lists document their fail-closed reading', () => {
  it('appends RECIPIENT_LIST_STRICT_DESC to `to` on both compose tools, and points cc, bcc and replyTo there', () => {
    const { withStrict, missing, siblings } = collectRecipientParamDescriptions();
    assert.deepEqual(
      missing,
      [],
      'these recipient parameters do not say that an unreadable value is refused rather than ' +
        'ignored: append RECIPIENT_LIST_STRICT_DESC to a `to`, or give a sibling its pointer ' +
        `("... accepted forms ... as \`to\`."): ${missing.join(', ')}`,
    );
    // Counts rather than floors, because this set is closed: another recipient parameter
    // should be looked at, not waved through.
    assert.equal(
      withStrict.length,
      2,
      `expected \`to\` on draft_email and edit_draft to carry the constant; found ${withStrict.length}: ${withStrict.join(', ')}`,
    );
    assert.equal(
      siblings.length,
      6,
      `expected cc, bcc and replyTo on draft_email and edit_draft; found ${siblings.length}: ${siblings.join(', ')}`,
    );
  });

  it('says both halves of the rule: a value refused by name, an entry refused by index', () => {
    // Read off the constant itself, so re-wording it cannot quietly drop one half while the
    // call sites above still look correct.
    // Read line by line rather than with a multiline regex over the file: in a CRLF
    // checkout a pattern spelling its line breaks as `\n` matches nothing, and the guard
    // passes vacuously.
    const { lines } = readIndexLines();
    const start = lines.findIndex((l) => l.startsWith('const RECIPIENT_LIST_STRICT_DESC ='));
    let declaration = '';
    for (let i = start + 1; start !== -1 && i < lines.length; i++) {
      declaration += lines[i];
      if (lines[i].trimEnd().endsWith(';')) break;
    }
    assert.ok(declaration, 'RECIPIENT_LIST_STRICT_DESC is no longer declared as a single const');
    assert.match(declaration, /rejects the whole call naming this parameter/);
    assert.match(declaration, /never ignored/);
    assert.match(declaration, /rejected by index/);
    // Deliberately NOT pinned: what an empty whole value MEANS. This string is appended to
    // both tools and the answer differs between them (a reply's defaults still run; every
    // edit_draft recipient field refuses an empty value outright), so a shared sentence can
    // only say that the coercion reads it, never what it does.
  });
});

// timeZone accepts null as a real, deliberately-rejected input (#157), not as absence:
// `null` is a caller asking to force a floating write, which validateCallerTimezone rejects
// with a tailored message. The schema has to say `type: ['string', 'null']` for that message
// to be reached: narrowed to `type: 'string'`, a validating client rejects `timeZone: null`
// with a generic type-mismatch error first, the lenient-boolean failure one union over.
function collectTimeZoneNullableParams(): { nullable: string[]; narrow: string[] } {
  const { lines, site } = readIndexLines();
  const nullable: string[] = [];
  const narrow: string[] = [];
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i].trim();
    const isNullable = line === "type: ['string', 'null'],";
    const isNarrow = line === "type: 'string',";
    if (!isNullable && !isNarrow) continue;
    // The property name is the nearest non-comment, non-blank line above this one — timeZone's
    // own declaration carries an explanatory comment between the property name and its type.
    let j = i - 1;
    while (j >= 0 && (lines[j].trim() === '' || lines[j].trim().startsWith('//'))) j--;
    const name = lines[j].trim().replace(/:\s*\{$/, '');
    if (name !== 'timeZone') continue;
    if (isNullable) nullable.push(`${name} (${site(i)})`);
    else narrow.push(`${name} (${site(i)})`);
  }
  return { nullable, narrow };
}

describe('timeZone parameter accepts null (#157)', () => {
  it('declares every timeZone parameter as type: [string, null], not narrowed to string', () => {
    const { nullable, narrow } = collectTimeZoneNullableParams();
    // A sanity floor matching the four tools that declare timeZone today (create_calendar_event,
    // update_calendar_event, create_task, update_task): if the scan ever matches nothing, this
    // would pass vacuously.
    assert.ok(
      nullable.length >= 4,
      `found only ${nullable.length} timeZone parameters declared type: ['string', 'null']; ` +
        'the schema scan has probably stopped matching.',
    );
    assert.deepEqual(
      narrow,
      [],
      `these timeZone parameters declare a narrow type: 'string', dropping 'null' from the union — ` +
        `a validating client would then reject timeZone: null with a generic type-mismatch error ` +
        `before this server's own tailored rejection is ever reached: ${narrow.join(', ')}`,
    );
  });
});

// The parameter names each tool declares, keyed by tool name, read off the tool arrays.
// Property keys sit one indent level inside `properties: {`, and every nested shape (an
// array's `items`, an object property's own keys) is indented deeper, so the fixed-depth
// match cannot pick one up. Both declaration forms count: `mailbox: {` and the shared
// helpers, `position: positionSchemaProperty(),`.
function collectToolParams(): Map<string, Set<string>> {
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

// The `required` array each tool declares, keyed by tool name. Every tool writes its
// required list on one line (`required: ['emailId', 'mailboxes'],`), so no brace-tracking
// is needed.
function collectRequiredParams(): Map<string, Set<string>> {
  const required = new Map<string, Set<string>>();
  let current: string | undefined;
  for (const line of readToolLines()) {
    const name = /^ {8}name: '([a-z][a-z0-9_]*)',$/.exec(line);
    if (name) {
      current = name[1];
      continue;
    }
    if (!current) continue;
    const req = /^\s*required: \[(.*)\],$/.exec(line);
    if (req) {
      const names = [...req[1].matchAll(/'([^']*)'/g)].map((m) => m[1]);
      required.set(current, new Set(names));
    }
  }
  return required;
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

function collectCaseBodies(): Map<string, string[]> {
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
function collectResolvedCaseBodies(): Map<string, SourceLine[]> {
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

// The tools whose handler appends buildExclusionNote to its response. Read from the source
// rather than listed here so a tool that starts emitting notes is covered the moment it
// does.
function collectNoteEmittingTools(): string[] {
  return [...collectResolvedCaseBodies()]
    .filter(([, body]) => body.some((line) => line.text.includes('buildExclusionNote(')))
    .map(([tool]) => tool);
}

// The parameter names the note actually prescribes, taken from the emitter's own output
// over every state it can report — a hidden count, the degraded count, an unresolved role,
// and the mixed case — rather than from a copy of its wording here. `includeTrash:true`,
// `includeSpam:true` and `mailbox:"trash"` all match; ordinary prose colons ("Note: 3 …")
// do not, because the lookahead requires a value straight after the colon.
function collectNoteParams(): string[] {
  const states: NonNullable<Parameters<typeof buildExclusionNote>[0]>[] = [
    { hidden: 3, excludedRoles: ['Trash', 'Spam'], unresolvedRoles: [] },
    { hidden: 2, excludedRoles: ['Trash'], unresolvedRoles: [] },
    { hidden: 1, excludedRoles: ['Spam'], unresolvedRoles: [] },
    { hidden: null, excludedRoles: ['Trash', 'Spam'], unresolvedRoles: [] },
    { hidden: 0, excludedRoles: [], unresolvedRoles: ['Trash', 'Spam'] },
    { hidden: 4, excludedRoles: ['Spam'], unresolvedRoles: ['Trash'] },
  ];
  const names = new Set<string>();
  for (const state of states) {
    for (const match of buildExclusionNote(state).matchAll(/\b([A-Za-z_][A-Za-z0-9_]*):(?=true|false|")/g)) {
      names.add(match[1]);
    }
  }
  return [...names];
}

describe('recovery notes name only parameters the tool has', () => {
  it('declares every parameter the Trash/Spam exclusion note prescribes', () => {
    const emitters = collectNoteEmittingTools();
    // Stops a scan that has silently stopped matching from passing against an empty set. With
    // exactly two emitters it also fires when one is lost; the includeTrash test names which.
    assert.ok(
      emitters.length >= 2,
      `found only ${emitters.length} tools appending buildExclusionNote; either the handler ` +
        `scan has stopped matching, or an emitter was lost (see the includeTrash test below)`,
    );
    const noteParams = collectNoteParams();
    assert.ok(
      noteParams.length >= 3,
      `extracted only ${noteParams.length} parameter names from the exclusion note; the note ` +
        `wording or the extraction has drifted`,
    );

    const params = collectToolParams();
    const missing: string[] = [];
    for (const tool of emitters) {
      const declared = params.get(tool);
      assert.ok(declared, `${tool} appends an exclusion note but is not in the tool arrays`);
      for (const name of noteParams) {
        if (!declared.has(name)) missing.push(`${tool}.${name}`);
      }
    }
    assert.deepEqual(
      missing,
      [],
      `this tool emits a note prescribing a parameter it does not declare, so following the ` +
        `note is rejected as an unknown parameter: ${missing.join(', ')}. Declare the ` +
        `parameter, or stop the tool emitting the note`,
    );
  });

  // A tool that declares includeTrash hides Trash by default, and the note is how it says so.
  // This is also what notices an emitter the scan has lost: emitters are found in a case body
  // and the handler-module functions it calls by name (see collectResolvedCaseBodies), so a
  // note appended in a module missing from HANDLER_FILES, or one call further down, drops out
  // of `emitters`, and the test above would then hold vacuously for it.
  it('appends the exclusion note in every tool that declares includeTrash', () => {
    const emitters = collectNoteEmittingTools();
    const declaring = [...collectToolParams()].filter(([, declared]) => declared.has('includeTrash')).map(([tool]) => tool);
    assert.ok(
      declaring.length >= 2,
      `found only ${declaring.length} tools declaring includeTrash; the schema scan has probably stopped matching`,
    );
    const silent = declaring.filter((tool) => !emitters.includes(tool));
    assert.deepEqual(
      silent,
      [],
      `these tools declare includeTrash but no buildExclusionNote call was found for them: ` +
        `${silent.join(', ')}. Either the tool hides Trash without saying so, or its note is ` +
        `appended where this scan cannot see it`,
    );
  });
});

// A tool's entry in docs/reference/tools.md: the indented lines under its `- **<name>**: …`
// bullet, up to the next unindented list item. The entry LINE follows the structural contract at the top
// of readme-inventory.test.ts; the `- Parameters: …` line sits in the bullets beneath it.
function collectReadmeToolEntries(): Map<string, string> {
  const lines = readFileSync(join(SRC_DIR, '..', 'docs', 'reference', 'tools.md'), 'utf8')
    .split('\n').map((l) => l.replace(/\r$/, ''));
  const heading = lines.findIndex((l) => /^## Available Tools \(\d+ Total\)\s*$/.test(l));
  assert.notEqual(heading, -1, 'could not find a `## Available Tools (N Total)` heading in docs/reference/tools.md');

  const entries = new Map<string, string[]>();
  let current: string | undefined;
  for (let i = heading + 1; i < lines.length; i++) {
    const line = lines[i];
    if (/^## /.test(line)) break;
    const entry = /^- \*\*([a-z][a-z0-9_]*)\*\*:/.exec(line);
    if (entry) {
      current = entry[1];
      entries.set(current, [line]);
      continue;
    }
    if (!current) continue;
    if (/^- /.test(line)) { current = undefined; continue; } // a bullet that is not an entry
    entries.get(current)!.push(line);
  }
  return new Map([...entries].map(([tool, body]) => [tool, body.join('\n')]));
}

// docs/reference/tools.md documents every parameter, not just every tool.
//
// readme-inventory.test.ts asserts set equality on tool NAMES; it says nothing about an
// entry's contents, so a parameter added to an existing tool (the far commoner change) would
// pass it while invisible to anyone reading the docs instead of the schema.
//
// Matched on the backticked name anywhere in the entry, deliberately loosely: the point is
// that the parameter is MENTIONED, and a stricter shape (a position in the `- Parameters:`
// line, a required/optional tag) would make ordinary prose edits fail for no gain.
describe('docs/reference/tools.md documents every tool parameter', () => {
  it('mentions each declared parameter in the tool entry that has it', () => {
    const params = collectToolParams();
    const entries = collectReadmeToolEntries();
    // A floor on both scans, so a restructured tool reference or tool array fails here
    // rather than passing vacuously against an empty set on either side.
    assert.ok(params.size >= 30, `found only ${params.size} tools in the tool arrays; the schema scan has probably stopped matching`);
    assert.ok(entries.size >= 30, `found only ${entries.size} docs/reference/tools.md tool entries; the scan has probably stopped matching`);

    const missing: string[] = [];
    for (const [tool, declared] of params) {
      const entry = entries.get(tool);
      // A tool with no entry at all is readme-inventory.test.ts's failure to report, not
      // this one's — reporting it twice would just make one fix look like two problems.
      if (entry === undefined) continue;
      for (const name of [...declared].sort()) {
        if (!entry.includes(`\`${name}\``)) missing.push(`${tool}.${name}`);
      }
    }
    assert.deepEqual(
      missing,
      [],
      `this parameter is declared in the tool's schema but named nowhere in its docs/reference/tools.md ` +
        `entry: ${missing.join(', ')}. Add it to that entry's \`- Parameters:\` line (and ` +
        `anywhere else the entry describes behaviour it changes), so a reader of the docs ` +
        `sees the same surface a reader of the schema does`,
    );
  });
});

// What a tool's `limit` schema advertises: the `default:` keyword and the "max: N" its
// description states. Both are read per tool out of the tool arrays.
function collectLimitSchemas(): Map<string, { fallback?: number; max?: number }> {
  const schemas = new Map<string, { fallback?: number; max?: number }>();
  let current: string | undefined;
  let inLimit = false;
  for (const line of readToolLines()) {
    const name = /^ {8}name: '([a-z][a-z0-9_]*)',$/.exec(line);
    if (name) {
      current = name[1];
      inLimit = false;
      continue;
    }
    if (!current) continue;
    if (/^ {12}limit: \{$/.test(line)) {
      inLimit = true;
      schemas.set(current, {});
      continue;
    }
    if (!inLimit) continue;
    if (/^ {12}\},$/.test(line)) {
      inLimit = false;
      continue;
    }
    const fallback = /^ {14}default: (\d+),$/.exec(line);
    if (fallback) schemas.get(current)!.fallback = Number(fallback[1]);
    const max = /max: (\d+)\)/.exec(line);
    if (max) schemas.get(current)!.max = Number(max[1]);
  }
  return schemas;
}

// `clampLimit(<value>, <fallback>, <max>)` inside a handler case body, one entry per tool.
function collectClamps(): Map<string, { fallback: number; max: number }> {
  const clamps = new Map<string, { fallback: number; max: number }>();
  for (const [tool, body] of collectCaseBodies()) {
    for (const line of body) {
      const match = /clampLimit\([^,]+,\s*(\d+),\s*(\d+)\)/.exec(line);
      if (match) clamps.set(tool, { fallback: Number(match[1]), max: Number(match[2]) });
    }
  }
  return clamps;
}

// The limit bound belongs to the handler, not to the JMAP client (#29). getEmails passes
// `limit` to JMAP exactly as given, and searchEmails bounds only a numeric one (`"abc" || 20`
// is still "abc"), so every caller must clamp BEFORE calling in, and it is asserted at the
// call sites.
//
// An unclamped non-numeric limit reaches JMAP as `"limit": null`, which is no bound at all:
// a whole-mailbox metadata dump. The client-level tests deliberately assert the unclamped
// passthrough, so they would stay green through exactly this regression.
describe('the limit bound is owned by the handlers', () => {
  it('clamps in every handler that calls getEmails or searchEmails', () => {
    // Every call site, across the files that read tool arguments, not INDEX_FILES alone. A site
    // no case reaches through collectResolvedCaseBodies has no case to clamp in, so it shows
    // up as a failure rather than as a site this scan never looked at.
    const queryCall = /\.(?:getEmails|searchEmails)\(/;
    const callSites: string[] = [];
    for (const file of HANDLER_FILES) {
      readLines(file).forEach((line, i) => {
        if (line.trimStart().startsWith('//')) return;
        if (queryCall.test(line)) callSites.push(`src/${file}:${i + 1}`);
      });
    }
    assert.ok(
      callSites.length >= 3,
      `found only ${callSites.length} getEmails/searchEmails call sites; the scan has ` +
        `probably stopped matching`,
    );

    // A site is clamped when some case reaches it and every case that reaches it clamps. That
    // the clamped value is what reaches the call is not checked here; for the email tools,
    // email-list-handler.test.ts pins the passed limit reaching the client verbatim.
    const clamps = collectClamps();
    const reachedBy = new Map<string, string[]>();
    for (const [tool, body] of collectResolvedCaseBodies()) {
      for (const line of body) {
        if (queryCall.test(line.text)) reachedBy.set(line.site, [...(reachedBy.get(line.site) ?? []), tool]);
      }
    }
    const unclamped = callSites.filter((site) => {
      const tools = reachedBy.get(site) ?? [];
      return tools.length === 0 || tools.some((tool) => !clamps.has(tool));
    });

    assert.deepEqual(
      unclamped,
      [],
      `these getEmails/searchEmails call sites are not reached only from cases that call ` +
        `clampLimit: ${unclamped.map((site) => `${site} (from ${(reachedBy.get(site) ?? ['no case']).join(', ')})`).join('; ')}. ` +
        `The client does not fully bound its own limit, so an unclamped call can send ` +
        `"limit": null, no bound at all. Clamp with clampLimit(value, default, max) in the case`,
    );
  });

  // The clamp holds the tool's real limit default and cap; the schema is what a client
  // reads. Nothing else ties the two together, so a mismatch advertises one default and
  // applies another.
  it('clamps to the default and cap each tool advertises', () => {
    const clamps = collectClamps();
    const schemas = collectLimitSchemas();
    assert.ok(clamps.size >= 4, `found only ${clamps.size} clampLimit call sites; the scan has probably stopped matching`);

    const mismatches: string[] = [];
    for (const [tool, clamp] of clamps) {
      const schema = schemas.get(tool);
      if (!schema) continue; // a clamp on a tool with no `limit` parameter has nothing to agree with
      if (schema.fallback !== undefined && schema.fallback !== clamp.fallback) {
        mismatches.push(`${tool}: schema default ${schema.fallback} vs clamp fallback ${clamp.fallback}`);
      }
      if (schema.max !== undefined && schema.max !== clamp.max) {
        mismatches.push(`${tool}: schema says max ${schema.max} vs clamp max ${clamp.max}`);
      }
    }
    assert.deepEqual(
      mismatches,
      [],
      `a tool's limit clamp disagrees with what its schema advertises, so it applies a bound ` +
        `it never told the caller about: ${mismatches.join('; ')}`,
    );
  });

  // The email tools' cap; `position` reaches the rest.
  for (const tool of ['list_calendar_events', 'list_tasks']) {
    it(`caps ${tool} at 100`, () => {
      assert.deepEqual(collectClamps().get(tool), { fallback: 50, max: 100 });
    });
  }
});

// Handler wiring in the untested index-*-calls.ts cases. archive_email's contract says `notFound`
// means the server did not know the id; the LENIENT coerceStringArray maps every element
// through String(), so `emailIds: [null]` would reach Email/get as the literal id "null" and
// come back in that bucket, reporting a message the caller never asked about.
//
// coerce.test.ts pins the strict COERCER's rejection, not which coercer the handler calls:
// swap the call here for the lenient one and every other test still passes.
describe('archive_email is wired to the strict string-array coercer', () => {
  it('reads emailIds through coerceStringArrayStrict', () => {
    const { lines } = readIndexLines();
    const start = lines.findIndex((l) => l.includes("case 'archive_email':"));
    assert.ok(start >= 0, "could not find the archive_email case in src/index*.ts");
    // The handler is short; scanning to the next `case '` keeps this from reading a
    // neighbouring tool's coercion and calling it a pass.
    const end = lines.findIndex((l, i) => i > start && /^\s*case '/.test(l));
    const body = lines.slice(start, end > start ? end : start + 40).join('\n');
    assert.match(
      body,
      /const emailIds = coerceStringArrayStrict\(/,
      'archive_email must coerce emailIds with coerceStringArrayStrict; the lenient ' +
        'coerceStringArray would turn a non-string element into a literal id string and ' +
        'report it as notFound',
    );
    assert.doesNotMatch(
      body,
      // `coerceStringArrayStrict(` does not match this: the pattern requires the open
      // paren immediately after the lenient name.
      /coerceStringArray\(/,
      'archive_email must not use the lenient coerceStringArray for any argument',
    );
  });

  it('serialises counts alongside results, which both descriptions promise', () => {
    // The tool description and docs/reference/tools.md both tell a caller the counts sum to
    // the number of distinct ids they passed. A bucket with no entries produces no line, so `counts`
    // has to be in the JSON item; serialising `result.results` alone passes every other
    // test in the repo.
    const { lines } = readIndexLines();
    const start = lines.findIndex((l) => l.includes("case 'archive_email':"));
    assert.ok(start !== -1, "src/index*.ts has no case 'archive_email'");
    const end = lines.findIndex((l, i) => i > start && /^\s*case '/.test(l));
    const body = lines.slice(start, end > start ? end : start + 60).join('\n');
    assert.match(
      body,
      /redactedJson\(\{\s*counts: result\.counts,\s*results: result\.results\s*\}/,
      'the archive_email JSON content item must carry counts as well as results',
    );
    // And it must go through redactedJson rather than redacting the finished document, where
    // a secret carrying a quote or backslash is escaped and no longer matches. See redactedJson
    // in coerce.ts. The name checked below must be the redaction function's real name, or the
    // negative match passes whatever the code does.
    assert.match(readLines('coerce.ts').join('\n'), /export function redactSecrets\(/, 'coerce.ts no longer exports redactSecrets');
    // Comment lines are stripped first: the code carries a comment naming the wrong form in
    // order to warn against it, and a negative match over the raw text would fire on the
    // warning rather than on a real regression.
    const code = body.split('\n').filter((l) => !l.trimStart().startsWith('//')).join('\n');
    assert.doesNotMatch(
      code,
      /redactSecrets\(\s*JSON\.stringify/,
      'the archive_email JSON item must not be redacted after serialisation',
    );
  });
});

// No test of a handler notices a site reverting to the lenient coercer, and src/index*.ts is
// never mutated.
describe('no source file outside coerce.ts calls the lenient string-array coercer', () => {
  const files = readdirSync(SRC_DIR).filter((f) => f.endsWith('.ts') && !f.endsWith('.test.ts') && f !== 'coerce.ts');
  const code = (file: string) => readLines(file).filter((l) => !/^\s*(\/\/|\*|\/\*)/.test(l));

  it('still finds the strict reader at each file\'s known call sites', () => {
    // The floor: a scan that reads the wrong files, or a site deleted outright, would otherwise pass.
    const known: Record<string, number> = {
      'index-calendar-calls.ts': 1, 'index-email-change-calls.ts': 11, 'approval-preview.ts': 3, 'field-projection.ts': 1, 'email-list-handler.ts': 2,
      'draft-email-handler.ts': 2, 'edit-draft-handler.ts': 2, 'contacts-handler.ts': 1,
    };
    for (const [file, min] of Object.entries(known)) {
      assert.ok(files.includes(file), `${file} is not among the scanned files`);
      const calls = code(file).join('\n').match(/coerceStringArrayStrict\(/g)?.length ?? 0;
      assert.ok(calls >= min, `${file} calls coerceStringArrayStrict ${calls} times, fewer than its ${min} known sites`);
    }
  });

  it('finds no bare coerceStringArray( call', () => {
    const offenders = files.flatMap((file) => code(file)
      .filter((l) => /\bcoerceStringArray\(/.test(l))
      .map((l) => `${file}: ${l.trim()}`));
    assert.deepEqual(offenders, [], 'read a list of strings with coerceStringArrayStrict');
  });
});

// A caller may address the event by its resource url; the confirmation reports the event's
// UID, which updateCalendarEvent returns, not the caller's own argument. The record's author
// wrote that UID, so it is quoted through describeUntrustedAt.
describe('update_calendar_event echoes the resolved event id', () => {
  // The sentence lives in updateCalendarEventContent, whose echo of result.eventId is pinned in
  // caldav-reminders-update.test.ts; this pins that the case hands it the client's result.
  it('reports its result through updateCalendarEventContent', () => {
    const body = collectCaseBodies().get('update_calendar_event');
    assert.ok(body, 'could not find the update_calendar_event case in src/index*.ts');
    const code = body.join('\n');
    assert.match(code, /const result = await davClient\.updateCalendarEvent\(eventId, fields\);/);
    assert.match(code, /content: updateCalendarEventContent\(result, buildBrokenCollectionNote\(result\.brokenCollections, 'write'\)\)/);
  });

  // One read and then left out of `fields` would be accepted and silently ignored.
  it('passes on every parameter it reads', () => {
    const code = collectCaseBodies().get('update_calendar_event')!.join('\n');
    const names = (match: RegExpMatchArray | null) => (match?.[1] ?? '').split(',').map(n => n.trim()).filter(Boolean);
    const read = names(code.match(/const \{ ([^}]*) \} = args as any;/)).filter(n => n !== 'eventId');
    assert.ok(read.length > 10, `read only ${read.length} parameters out of the case`);
    const passed = names(code.match(/const fields = \{ ([^}]*) \};/));
    assert.deepEqual([...read, 'participants', 'clearFields'].sort(), passed.sort());
  });

  // A record in a thrown error would never reach the caller, whose client shows the message alone.
  it('and a whole-series write that failed is returned with its record, not thrown', () => {
    const source = readFileSync(join(SRC_DIR, 'index.ts'), 'utf8').replace(/\r\n/g, '\n');
    const branch = source.indexOf('if (error instanceof SeriesWriteError) {\n      return seriesWriteErrorResult(redactSecrets(error.message), error);\n    }');
    const generic = source.indexOf('Tool execution failed: ');
    assert.ok(branch > source.indexOf('  } catch (error) {\n    // EVERY branch below') && branch < generic, 'the shared catch returns it before the generic error');
  });

  // The sentences live in deleteCalendarEventContent, whose echo of deleted.eventId and the url
  // is pinned in caldav-client-delete-occurrence-told.test.ts; this pins that the case hands it the client's result.
  it('and delete_calendar_event reports its result through deleteCalendarEventContent', () => {
    const body = collectCaseBodies().get('delete_calendar_event');
    assert.ok(body, 'could not find the delete_calendar_event case in src/index*.ts');
    const code = body.join('\n');
    assert.match(code, /const deleted = await davClient\.deleteCalendarEvent\(eventId, occurrence, notify, \{ series, fromOccurrence \}\);/);
    assert.match(
      code,
      /return \{ content: deleteCalendarEventContent\(deleted, buildBrokenCollectionNote\(deleted\.brokenCollections, 'write'\)\) \};/,
    );
  });
});

// A falsy guard would refuse `eventId: 0` or `false` as "required" before the client's
// type refusal could name the real problem; only an absent id is "required".
describe('the calendar event handlers require eventId by presence, not truthiness', () => {
  for (const tool of ['get_calendar_event', 'update_calendar_event', 'delete_calendar_event', 'respond_to_calendar_event']) {
    it(tool, () => {
      const body = collectCaseBodies().get(tool);
      assert.ok(body, `could not find the ${tool} case in src/index*.ts`);
      const code = body.join('\n');
      assert.match(code, /if \(eventId == null\) \{/, `${tool} must guard eventId with == null`);
    });
  }
});

// Each scope/status flag has to be read from the argument of the SAME name. The handlers
// read them positionally into an options object
// (`includeTrash: coerceBool((args as any).includeTrash)`), where swapping two names is a
// one-character edit that type-checks, runs, and silently inverts which folder is hidden.
//
// This covers the wiring only. The DEFAULT each list_emails/search_emails flag falls back
// to, and the append of the exclusion note, are pinned in email-list-handler.test.ts.
describe('scope flags are wired to their own argument', () => {
  it('reads every coerceBool flag from the argument of the same name', () => {
    // `const raw = coerceBool((args as any).raw, 'raw')`, `raw: coerceBool(args?.raw, 'raw')`
    // and the `a.` receiver the compose handlers use. The second argument is the name a
    // refusal reports, so it is held to the same rule. A coerceBool over a bare identifier (an
    // already-destructured or renamed local) has no argument name to compare against and
    // is deliberately not matched.
    const pattern =
      /(?:const\s+([A-Za-z_][A-Za-z0-9_]*)\s*=|([A-Za-z_][A-Za-z0-9_]*)\s*:)\s*coerceBool\(\s*(?:\(args as any\)|args\?|args|a)\.([A-Za-z_][A-Za-z0-9_]*)\s*,\s*'([A-Za-z_][A-Za-z0-9_]*)'\s*\)/;
    const pairs: string[] = [];
    const mismatches: string[] = [];
    for (const file of HANDLER_FILES) {
      readLines(file).forEach((line, i) => {
        if (line.trimStart().startsWith('//')) return;
        const match = pattern.exec(line);
        if (!match) return;
        const target = match[1] ?? match[2];
        const argument = match[3];
        const reported = match[4];
        pairs.push(`${target}<-${argument}`);
        if (target !== argument) mismatches.push(`src/${file}:${i + 1} assigns ${target} from ${argument}`);
        if (reported !== argument) mismatches.push(`src/${file}:${i + 1} reads ${argument} but names ${reported} in its refusal`);
      });
    }
    assert.ok(
      pairs.length >= 20,
      `matched only ${pairs.length} coerceBool argument reads; the scan has probably stopped matching`,
    );
    assert.deepEqual(
      mismatches,
      [],
      `a boolean is read from an argument of a different name, which silently applies the ` +
        `caller's answer to the wrong parameter: ${mismatches.join(', ')}`,
    );
  });
});

// Directories under src/ that hold no shipped code. Named, not inferred, so a new
// subdirectory is scanned by default and excluding one is a deliberate edit.
const NON_SHIPPED_DIRS = new Set(['testing']);

// Every shipped source file, recursively: any handler or formatter can serialise a payload,
// wherever it lives. Paths come back relative to src/ ('coerce.ts', 'sub/thing.ts').
function collectSourceFiles(dir: string = SRC_DIR, prefix = ''): string[] {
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

type StringifyCall = { line: number; args: number; snippet: string };

// Every JSON.stringify call site in `source`, with the number of arguments it passes.
// Arguments are counted by walking the bracket depth from the opening paren, so a call
// spread over several lines is one site, and a comma inside a replacer's parameter list,
// an array or an object literal is not counted.
function findStringifyCalls(source: string): StringifyCall[] {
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
function findStringifyAliases(source: string): number[] {
  const code = blankLiterals(source);
  const lines: number[] = [];
  BARE_REFERENCE.lastIndex = 0;
  let match: RegExpExecArray | null;
  while ((match = BARE_REFERENCE.exec(code)) !== null) {
    lines.push(code.slice(0, match.index).split('\n').length);
  }
  return lines;
}

// The JSON.stringify calls that are NOT payload serialisation, keyed by file with an exact
// count, so ADDING one to an already-listed file still has to be justified here. The count
// catches an addition and not a substitution: swapping contact-card.ts's prose-quoting call
// for a payload serialisation leaves the count at 1 and passes. Everything else has to go
// through toolJson / redactedJson (see the header for what that does and does not buy).
const NON_PAYLOAD_STRINGIFY: Record<string, { count: number; why: string }> = {
  'caldav-comparison.ts': { count: 2, why: 'the last-resort sort key for calendar rows, and comparisonState, the form calendar records and their parts are compared in; neither is emitted' },
  'coerce.ts': { count: 2, why: 'the seams themselves - toolJson and redactedJson' },
  'contact-card.ts': { count: 1, why: 'echoEntry, which quotes a dropped/added entry into a prose sentence' },
  'jmap-session.ts': { count: 1, why: 'the HTTP request body POSTed to the JMAP endpoint' },
  'response-formatters.ts': { count: 1, why: 'builds a Map key from a value tuple, never emitted' },
  'snooze.ts': { count: 1, why: 'the HTTP request body POSTed to the JMAP endpoint on the web session' },
  'task-record.ts': { count: 1, why: 'contentOf, the form two versions of a task are compared in, never emitted' },
};

describe('result payloads are serialised compact', () => {
  const sourceFiles = collectSourceFiles();

  it('no JSON.stringify passes an indent argument', () => {
    const offenders: string[] = [];
    for (const file of sourceFiles) {
      const source = readFileSync(join(SRC_DIR, file), 'utf8');
      for (const call of findStringifyCalls(source)) {
        // Three arguments means an indent was passed, whatever the replacer looks like:
        // `null`, `undefined`, a named function or an inline arrow all reach the same
        // pretty-printed output, and only the third argument decides.
        if (call.args >= 3) offenders.push(`src/${file}:${call.line} (${call.snippet})`);
      }
    }
    assert.deepEqual(
      offenders,
      [],
      `a result payload is pretty-printed. Indentation is bytes the caller pays for that ` +
        `nothing parses (6.5-28.5% of a real payload depending on its shape, measured live ` +
        `on one account in 2026-08 - see the header comment). Serialise through ` +
        `toolJson - or redactedJson where a value could carry a credential - both in ` +
        `coerce.ts: ${offenders.join(', ')}`,
    );
  });

  it('every JSON.stringify outside the seam is a listed non-payload use', () => {
    const counts = new Map<string, StringifyCall[]>();
    for (const file of sourceFiles) {
      const calls = findStringifyCalls(readFileSync(join(SRC_DIR, file), 'utf8'));
      if (calls.length > 0) counts.set(file, calls);
    }
    const problems: string[] = [];
    // Aliasing first: `const j = JSON.stringify` then `j(v, null, 2)` passes both the
    // argument walk and the per-file count, because neither ever sees the invocation.
    for (const file of sourceFiles) {
      const aliases = findStringifyAliases(readFileSync(join(SRC_DIR, file), 'utf8'));
      if (aliases.length > 0) {
        problems.push(
          `src/${file} references JSON.stringify without calling it (${aliases.map((l) => `:${l}`).join(', ')}); ` +
            `an alias is invoked somewhere this scan cannot see it`,
        );
      }
    }
    for (const [file, calls] of counts) {
      const allowed = NON_PAYLOAD_STRINGIFY[file];
      if (!allowed) {
        problems.push(
          `src/${file} has ${calls.length} bare JSON.stringify call(s) ` +
            `(${calls.map((c) => `:${c.line}`).join(', ')})`,
        );
      } else if (calls.length !== allowed.count) {
        problems.push(
          `src/${file} has ${calls.length} bare JSON.stringify call(s), expected ${allowed.count} ` +
            `(${allowed.why}); the extra one is at ${calls.map((c) => `:${c.line}`).join(', ')}`,
        );
      }
    }
    // An entry that matches nothing means the scan has stopped seeing a site it used to see,
    // which is the failure mode a text scan rots into. Caught here so a broken scanner cannot
    // pass by finding nothing.
    for (const file of Object.keys(NON_PAYLOAD_STRINGIFY)) {
      if (!counts.has(file)) problems.push(`src/${file} is listed as a non-payload use but no JSON.stringify was found in it`);
    }
    assert.deepEqual(
      problems,
      [],
      `What is checked: every JSON.stringify call written literally in a shipped src/ file ` +
        `(recursively, excluding *.test.ts and src/testing/), spelled with either a plain dot ` +
        `or an optional one, must either serialise something that is not a tool result ` +
        `payload - and be listed in NON_PAYLOAD_STRINGIFY with the reason and an exact ` +
        `per-file count - or go through toolJson / redactedJson in coerce.ts. Referencing ` +
        `JSON.stringify without calling it is reported too, since an alias would be invoked ` +
        `out of sight. What is NOT checked, and this list is meant to be exhaustive: that ` +
        `the value handed to a seam is the whole payload; a per-file count catching a ` +
        `SUBSTITUTION rather than an addition; serialisation reached indirectly through some ` +
        `other helper that itself calls a seam; a destructured \`const { stringify } = JSON\` ` +
        `or a computed \`JSON['stringify']\`; arguments supplied by a spread ` +
        `(\`JSON.stringify(...[v, null, 2])\` walks as ONE argument, so the indent is invisible ` +
        `to the count); and anything in dist/. ` +
        `Findings: ${problems.join('; ')}`,
    );
  });
});

describe('the compact-serialisation scan sees the forms that used to escape it', () => {
  // Each offender case below is a real way a scan could be defeated while shipping a
  // pretty-printed payload; each allowed case is a form that must NOT be reported, so the
  // guard cannot be "fixed" into firing on prose.
  const offenders: [string, string][] = [
    ['a null replacer with an indent', 'const s = JSON.stringify(v, null, 2);'],
    ['no spaces at all', 'const s=JSON.stringify(v,null,2);'],
    ['a tab indent', "const s = JSON.stringify(v, null, '\\t');"],
    ['an indent held in a constant', 'const s = JSON.stringify(v, null, INDENT);'],
    ['a named replacer function', 'const s = JSON.stringify(v, redact, 2);'],
    ['an inline arrow replacer, whose parameter list contains a comma', 'const s = JSON.stringify(v, (k, val) => val, 2);'],
    ['the exact shape redactedJson had before the indent was removed', 'return JSON.stringify(value, (_key, v) => (typeof v === "string" ? redactSecrets(v) : v), 2);'],
    ['a call wrapped across several lines', 'const s = JSON.stringify(\n  payload,\n  null,\n  2\n);'],
    ['an object argument whose own commas are nested', 'const s = JSON.stringify({ a: 1, b: [2, 3] }, null, 2);'],
    ['a call inside a template interpolation', 'const s = `x ${JSON.stringify(v, null, 2)} y`;'],
    ['a call after a regex literal containing a quote and a paren', 'const re = /["(]/g;\nconst s = JSON.stringify(v, null, 2);'],
    // Each case below is invisible to BOTH assertions if the scan gets it wrong, not merely
    // miscounted: the guard reports nothing and looks healthy.
    ['an optional call, which reaches the same function', 'const s = JSON?.stringify(v, null, 2);'],
    [
      // A `/` after `a++` is division, though the character in front of it is `+`.
      'a call on a line whose earlier division could be misread as a regex',
      'const r = a++ / b; const s = JSON.stringify(v, null, 2) / c;',
    ],
    [
      // A `/` after `return` opens a regex, though the character in front of it is a letter;
      // read as division, its `"` opens a string scan that eats the call on the next line.
      'a call after a regex that follows a keyword rather than an operator',
      'function f() { return /["(]/g; }\nconst s = JSON.stringify(v, null, 2);',
    ],
    [
      // The case the token test CANNOT settle: after `)` a `/` is usually division, so a
      // regex there is deliberately left unblanked, and only the newline bound on the string
      // scan stops its `"` from blanking every call below it.
      'a call below an unblanked regex whose quote would otherwise swallow the rest of the file',
      'for (const a of b) /["(]/.test(a);\nconst s = JSON.stringify(v, null, 2);\nconst t = toolJson(w);',
    ],
    [
      // The escape branch of the string scan, which could step over that newline bound: a
      // single trailing backslash would carry the scan onto the next line in string mode.
      'a call below a line whose trailing backslash would otherwise carry the string scan onto it',
      "const doc = 'x \\\nconst s = JSON.stringify(v, null, 2);\nconst t = toolJson(w);",
    ],
  ];
  for (const [label, source] of offenders) {
    it(`reports ${label}`, () => {
      const calls = findStringifyCalls(source);
      assert.equal(calls.length, 1, `expected one call site in: ${source}`);
      assert.ok(calls[0].args >= 3, `counted ${calls[0].args} argument(s) in: ${source}`);
    });
  }

  const allowed: [string, string, number][] = [
    ['one argument', 'const s = JSON.stringify(payload);', 1],
    ['a replacer and no indent, which is what redactedJson does', 'return JSON.stringify(value, (_key, v) => v);', 2],
    ['nested commas but a single argument', 'const s = JSON.stringify({ a: [1, 2], b: f(3, 4) });', 1],
  ];
  for (const [label, source, args] of allowed) {
    it(`counts ${label} correctly`, () => {
      assert.deepEqual(findStringifyCalls(source).map((c) => c.args), [args]);
    });
  }

  const invisible: [string, string][] = [
    ['a line comment naming the forbidden form', '// never write JSON.stringify(v, null, 2) here\nconst s = toolJson(v);'],
    ['a block comment naming it', '/* JSON.stringify(v, null, 2) */\nconst s = toolJson(v);'],
    ['a string literal containing it', "const doc = 'JSON.stringify(v, null, 2)';"],
    ['a template literal containing it', 'const doc = `JSON.stringify(v, null, 2)`;'],
  ];
  for (const [label, source] of invisible) {
    it(`does not report ${label}`, () => {
      assert.deepEqual(findStringifyCalls(source), []);
    });
  }

  it('reports the line a multi-line call starts on', () => {
    const source = 'const a = 1;\nconst b = 2;\nconst s = JSON.stringify(\n  v,\n  null,\n  2\n);';
    assert.equal(findStringifyCalls(source)[0].line, 3);
  });

  // An alias is a reference, not a call site, so the argument walk never sees the indent;
  // the reference itself has to be the thing reported.
  it('reports an aliased JSON.stringify, which no argument count can see', () => {
    const source = 'const j = JSON.stringify;\nconst s = j(v, null, 2);';
    assert.deepEqual(findStringifyCalls(source), []);
    assert.deepEqual(findStringifyAliases(source), [1]);
  });

  it('reports an optionally-chained alias too', () => {
    assert.deepEqual(findStringifyAliases('const j = JSON?.stringify;'), [1]);
  });

  const notAliases: [string, string][] = [
    ['an ordinary call', 'const s = JSON.stringify(v);'],
    ['an optional call', 'const s = JSON?.stringify(v);'],
    ['a call with the paren on the next line', 'const s = JSON.stringify\n  (v);'],
    ['the name quoted in prose', "const doc = 'JSON.stringify';"],
    ['the name in a comment', '// JSON.stringify\nconst s = toolJson(v);'],
  ];
  for (const [label, source] of notAliases) {
    it(`does not read ${label} as an alias`, () => {
      assert.deepEqual(findStringifyAliases(source), []);
    });
  }
});

describe('the compact-serialisation scan reaches every shipped file', () => {
  it('descends into subdirectories and excludes src/testing by name', () => {
    // Built in a temp tree because src/ has no shipped subdirectory today, so asserting
    // against src/ itself would pass for a flat scan that skips every subdirectory.
    const root = mkdtempSync(join(tmpdir(), 'srcscan-'));
    try {
      mkdirSync(join(root, 'sub'));
      mkdirSync(join(root, 'testing'));
      writeFileSync(join(root, 'shipped.ts'), '');
      writeFileSync(join(root, 'shipped.test.ts'), '');
      writeFileSync(join(root, 'notes.md'), '');
      writeFileSync(join(root, 'sub', 'nested.ts'), '');
      writeFileSync(join(root, 'sub', 'nested.test.ts'), '');
      writeFileSync(join(root, 'testing', 'mock-calls.ts'), '');
      assert.deepEqual(collectSourceFiles(root), ['shipped.ts', 'sub/nested.ts']);
    } finally {
      rmSync(root, { recursive: true, force: true });
    }
  });

  it('scans the shipped files that exist today', () => {
    const files = collectSourceFiles();
    assert.ok(files.includes('index.ts') && files.includes('coerce.ts'), files.join(', '));
    assert.ok(!files.some((f) => f.endsWith('.test.ts') || f.startsWith('testing/')), files.join(', '));
  });
});

// The label tools' array parameter is `mailboxes`, not `mailboxIds` (#91), pinned on all
// four label tools in both the SCHEMA and the HANDLER half. A handler-only revert would
// advertise `mailboxes` while reading `mailboxIds`, rejecting every correct call as if the
// required array were missing.
describe('label tools take mailboxes, not mailboxIds (#91)', () => {
  it('declares mailboxes (required) and never mailboxIds on every label tool', () => {
    const params = collectToolParams();
    const labelTools = ['add_labels', 'remove_labels', 'bulk_add_labels', 'bulk_remove_labels'];
    const required = collectRequiredParams();
    for (const tool of labelTools) {
      const declared = params.get(tool);
      assert.ok(declared, `${tool} is missing from the tool arrays - the schema scan has drifted`);
      assert.ok(declared.has('mailboxes'), `${tool} no longer declares 'mailboxes' - has the parameter been renamed again?`);
      assert.ok(!declared.has('mailboxIds'), `${tool} still declares the old 'mailboxIds' name alongside (or instead of) 'mailboxes' - #91 renamed it, with no alias`);
      const requiredSet = required.get(tool);
      assert.ok(requiredSet, `${tool} has no 'required' array in its schema`);
      assert.ok(requiredSet.has('mailboxes'), `${tool}'s 'required' list does not name 'mailboxes' - it should still be required, just under the new name`);
      assert.ok(!requiredSet.has('mailboxIds'), `${tool}'s 'required' list still names the old 'mailboxIds' key`);
    }
  });

  it('reads (args as any).mailboxes, never .mailboxIds, in every label tool handler', () => {
    const bodies = collectCaseBodies();
    const labelTools = ['add_labels', 'remove_labels', 'bulk_add_labels', 'bulk_remove_labels'];
    for (const tool of labelTools) {
      const body = bodies.get(tool);
      assert.ok(body, `${tool} has no case body in src/index*.ts - the handler scan has drifted`);
      assert.ok(
        body.some((l) => l.includes('(args as any).mailboxes')),
        `${tool}'s handler never reads (args as any).mailboxes - the schema may advertise ` +
          `'mailboxes' while the handler still reads a different key, which would reject every ` +
          `correct call as if the required array were missing`,
      );
      assert.ok(
        !body.some((l) => l.includes('(args as any).mailboxIds')),
        `${tool}'s handler still reads (args as any).mailboxIds - #91 renamed the parameter to ` +
          `'mailboxes' with no alias, so this key is never sent by a caller`,
      );
    }
  });
});

// get_recent_emails was deleted (#92); list_emails with a small `limit` covers it. Pinned so
// a revert, or a copy-pasted tool that reintroduces the name, fails here.
describe('get_recent_emails is gone (#92)', () => {
  it('is absent from the TOOLS literal', () => {
    const params = collectToolParams();
    assert.ok(
      !params.has('get_recent_emails'),
      'get_recent_emails is still declared in the tool arrays - #92 deleted this tool with ' +
        'no replacement; list_emails with a small limit covers the same need',
    );
  });
});

// The handler half of the transparency wiring (#194). built-server.test.ts proves the
// parameter is ADVERTISED; this proves each tool's case reads it and hands it on. A
// schema with no handler silently ignores a value the caller sent, and the caldav-client
// tests, which call the client directly, cannot see that.
describe('the calendar write handlers read transparency and pass it on (#194)', () => {
  const CALENDAR_WRITE_TOOLS = ['create_calendar_event', 'update_calendar_event'];

  it('destructures transparency out of args in both handlers', () => {
    const bodies = collectCaseBodies();
    for (const tool of CALENDAR_WRITE_TOOLS) {
      const body = bodies.get(tool);
      assert.ok(body, `${tool} has no case body in src/index*.ts - the handler scan has drifted`);
      const destructure = body.find((l) => l.includes('} = args as any;'));
      assert.ok(destructure, `${tool}'s handler no longer destructures args - the handler scan has drifted`);
      assert.ok(
        /\btransparency\b/.test(destructure),
        `${tool}'s handler never reads transparency out of args, so a caller that sets busy/free ` +
          'has it dropped between the schema and the CalDAV client with no error',
      );
    }
  });

  it('forwards transparency into the object it hands the CalDAV client', () => {
    const bodies = collectCaseBodies();
    for (const tool of CALENDAR_WRITE_TOOLS) {
      // Destructuring alone would satisfy the test above while the value went nowhere. A
      // forwarding site is a line where the name sits as an object-literal member — excluding
      // the destructure itself and the McpError lines, where `transparency` appears in the
      // required-a-field guard and in that error's own prose.
      const forwarding = bodies.get(tool)!.filter((l) =>
        !l.includes('args as any') && !l.includes('McpError') && /\btransparency\s*[,}]/.test(l));
      assert.ok(
        forwarding.length > 0,
        `${tool}'s handler destructures transparency but never passes it on: the value reaches ` +
          'the case and stops there',
      );
    }
  });
});

// The six bulk email tools' success text has to route through one of the two shared
// formatters (#185): formatBulkEmailResult for five of them, or formatLabelRemoval (which
// keeps its own and is NOT folded into the new one) for bulk_remove_labels. Otherwise a
// duplicated id collapses to one write while the reported count still claims every
// submitted id changed.
//
// Pinned by ENUMERATING every `case 'bulk_…':` handler, not by banning the inline
// `emailIds.length` string: a seventh bulk tool that aliased the length to a local, or
// inlined `new Set(emailIds).size` and skipped the formatter, would ship the #185 defect
// while reading green against a ban on one string.
describe('bulk email tools return their success text via a shared formatter (#185)', () => {
  it('every case whose name starts with bulk_ calls formatBulkEmailResult or formatLabelRemoval', () => {
    const bodies = collectCaseBodies();
    const bulkTools = [...bodies.keys()].filter((name) => name.startsWith('bulk_'));
    // A floor, not an exact count: test_bulk_operations is excluded because its name does
    // not start with bulk_ - it counts server-derived distinct ids from its own results,
    // not caller-supplied emailIds, so #185 does not apply to it. Raise this number when a
    // seventh bulk_* tool is added; a scan that has stopped matching at all would otherwise
    // pass the assertion below vacuously.
    assert.ok(
      bulkTools.length >= 6,
      `found only ${bulkTools.length} bulk_* cases; the case-body scan has probably stopped matching`,
    );
    // EVERY `text:` line in the case body, not just the first: a case with two return paths
    // (an early one through the formatter, a later inline one on some other branch) must not
    // read as conforming just because the first line found happens to route correctly.
    const offenders: string[] = [];
    for (const tool of bulkTools) {
      const body = bodies.get(tool)!;
      const textLines = body.filter((l) => l.startsWith('text:'));
      if (textLines.length === 0) {
        offenders.push(`${tool} (no text: line found in its case body)`);
        continue;
      }
      const nonConforming = textLines.filter((l) =>
        !(/text:\s*formatBulkEmailResult\(/.test(l) || /text:\s*formatLabelRemoval\(/.test(l))
      );
      if (nonConforming.length > 0) {
        offenders.push(`${tool} (${nonConforming.join(' | ')})`);
      }
    }
    assert.deepEqual(
      offenders,
      [],
      'these bulk_* tools do not return their success text via formatBulkEmailResult or ' +
        `formatLabelRemoval, so a change to either could reintroduce #185 with nothing here ` +
        `to catch it: ${offenders.join('; ')}`,
    );
  });
});

describe('check_function_availability lists every tool', () => {
  it('names each tool the server declares in one of its functions lists', () => {
    const declared = [...collectToolParams().keys()];
    assert.ok(declared.length >= 40, `expected the tool arrays to yield every tool, got ${declared.length}`);
    const body = collectCaseBodies().get('check_function_availability');
    assert.ok(body, 'could not find the check_function_availability case in src/index*.ts');
    const listed = new Set<string>();
    for (const m of body.join('\n').matchAll(/functions:\s*\[([^\]]*)\]/g)) {
      for (const n of m[1].matchAll(/'([a-z_]+)'/g)) listed.add(n[1]);
    }
    assert.deepEqual(declared.filter((t) => !listed.has(t)), []);
  });
});

// The tools that render through a paged summary, listed by hand: each offers a
// `nextPosition` to pass back as `position`, and assertKnownParams rejects any key the
// schema does not declare. A newly paged tool is added to this list.
describe('the listed paged tools declare position', () => {
  it('declares position on list_emails, search_emails, list_contacts, search_contacts, list_calendar_events and list_tasks', () => {
    const params = collectToolParams();
    const missing = ['list_emails', 'search_emails', 'list_contacts', 'search_contacts', 'list_calendar_events', 'list_tasks']
      .filter((tool) => !params.get(tool)?.has('position'));
    assert.deepEqual(
      missing,
      [],
      `these tools offer a nextPosition but do not declare position, so following it is ` +
        `rejected as an unknown parameter: ${missing.join(', ')}`,
    );
  });
});

const KEYWORD_FLAGS = ['isUnread', 'isPinned', 'isAnswered', 'isForwarded'];
const KEYWORD_FLAG_TOOLS = ['list_emails', 'search_emails'];

describe('list_emails and search_emails take the same keyword filters', () => {
  it('declares all four on both tools', () => {
    const params = collectToolParams();
    const missing = KEYWORD_FLAG_TOOLS.flatMap((tool) =>
      KEYWORD_FLAGS.filter((flag) => !params.get(tool)?.has(flag)).map((flag) => `${tool}.${flag}`));
    assert.deepEqual(missing, [], `these keyword filters are missing from the schema: ${missing.join(', ')}`);
  });
});

// The isAnswered/isForwarded descriptions say the mark is per stored copy "(see the tool
// description)", so every tool declaring them has to carry KEYWORD_MARK_CAVEAT in its own.
describe('the per-stored-copy caveat is in every tool description that points to it', () => {
  it('appends KEYWORD_MARK_CAVEAT to list_emails and search_emails, and it still says so', () => {
    const { lines } = readIndexLines();
    const def = lines.findIndex((l) => l === 'const KEYWORD_MARK_CAVEAT =');
    assert.notEqual(def, -1, 'could not find `const KEYWORD_MARK_CAVEAT =` in src/index*.ts');
    assert.match(
      lines[def + 1],
      /isAnswered\/isForwarded test a mark kept per stored copy/,
      'KEYWORD_MARK_CAVEAT no longer says the mark is kept per stored copy, which is what the ' +
        'isAnswered/isForwarded parameter descriptions send a caller to the tool description for',
    );

    const declaring = [...collectToolParams()]
      .filter(([, declared]) => declared.has('isAnswered') || declared.has('isForwarded'))
      .map(([tool]) => tool)
      .sort();
    assert.deepEqual(declaring, KEYWORD_FLAG_TOOLS, 'the tools declaring isAnswered/isForwarded changed; check each carries the caveat');

    const missing: string[] = [];
    for (const tool of declaring) {
      const nameLine = lines.findIndex((l) => l === `        name: '${tool}',`);
      let description: string | undefined;
      for (let i = nameLine + 1; i < lines.length && !lines[i].includes('inputSchema:'); i++) {
        if (lines[i].trim().startsWith('description:')) { description = lines[i]; break; }
      }
      assert.ok(description, `could not find the tool description of ${tool} in src/index*.ts`);
      if (!description.includes('+ KEYWORD_MARK_CAVEAT +')) missing.push(tool);
    }
    assert.deepEqual(missing, [], `these tool descriptions do not carry KEYWORD_MARK_CAVEAT: ${missing.join(', ')}`);
  });
});

// No surface says a {{signature}} expansion withholds the body hash (#214); one that did would
// send a caller to a read it does not need. Each row is checked to carry `bodyHash` at all, so
// a wrong path cannot pass empty.
describe('no surface says a signature expansion withholds the body hash', () => {
  const STALE = [
    /expands anything (gets|returns) \**NO/i,
    /block you have not read/,
    /an edit that expanded the body/,
    /AFTER_EXPANSION/,
  ];
  const REFERENCE_DIR = join(SRC_DIR, '..', 'docs', 'reference');
  const SURFACES: [string, string[]][] = [
    ['tool descriptions', INDEX_FILES.map((f) => join(SRC_DIR, f))],
    ['README and docs/reference', [
      join(SRC_DIR, '..', 'README.md'),
      ...readdirSync(REFERENCE_DIR).filter((f) => f.endsWith('.md')).map((f) => join(REFERENCE_DIR, f)),
    ]],
    ['inline-notes.ts', [join(SRC_DIR, 'inline-notes.ts')]],
    ['jmap-client.ts', readdirSync(SRC_DIR)
      .filter((f) => /^jmap-.*\.ts$/.test(f) && !f.endsWith('.test.ts')).map((f) => join(SRC_DIR, f))],
  ];
  for (const [name, files] of SURFACES) {
    it(name, () => {
      if (name === 'jmap-client.ts') {
        assert.ok(files.includes(join(SRC_DIR, 'jmap-update-draft.ts')), 'the row does not reach the module that edits a draft');
      }
      const text = files.map((file) => readFileSync(file, 'utf8')).join('\n');
      assert.ok(text.includes('bodyHash'), `${name} does not mention bodyHash, so it was not the file meant`);
      for (const re of STALE) assert.equal(re.test(text), false, `${name} still matches ${re}`);
    });
  }
});
