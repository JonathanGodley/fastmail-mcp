// Drift guards keeping docs/reference/tools.md's tool reference, the README's tool list and
// the `check_function_availability` report in step with the `TOOLS` array. All three are
// hand-maintained lists of tool names, and all go stale when a tool is added and its entry
// is never written.
//
// A count-only check passes when the "Available Tools (N Total)" heading is bumped but the
// entry is missing, so the assertion is SET EQUALITY between TOOLS and the reference, in both
// directions (the reverse catches an entry left behind by a removed tool), and the heading
// number is derived from the set rather than checked on its own.
//
// Both sides are read as source TEXT: that needs no build or server spawn, and tsc does not
// rewrite a tool's name or description literal, so the read is accurate whether or not
// dist/ is current.
//
// TOOL REFERENCE CONTRACT - what counts as a tool's entry in docs/reference/tools.md:
//
//   An UNINDENTED list item whose first content is the tool name in bold, immediately
//   followed by a colon:  `- **send_draft**: Send an existing draft email …`
//   living under a `###` subsection of the `## Available Tools (N Total)` section.
//
// Everything else that names a tool is a mention, and is deliberately not counted: prose
// names tools in backticks (`send_draft`); a bullet of the same shape above the first `###`
// is not counted, so a tool listed only there is still reported as undocumented. Nested
// detail bullets are indented, so they never match.
//
// If you restructure that part of docs/reference/tools.md, keep the shape above or real
// entries will stop counting here and this guard will report them as missing.
//
// AVAILABILITY REPORT CONTRACT - what `check_function_availability` has to list:
//
//   Every tool the server ships appears in exactly ONE of the report's `functions: [...]`
//   arrays (email / identity / contacts / calendar / tasks), so a caller planning off the report
//   sees the whole surface and no tool claimed by two groups. The two meta-tools are
//   exempt: they report on the server rather than acting on an account.
//
// README TOOL LIST CONTRACT - what counts as a tool listed in README.md:
//
//   A backticked tool name inside a table row (a line starting with `|`) under the
//   `## Tools` heading, before the next `## ` heading. Names in a prose line there and
//   backticked names anywhere else in the README are mentions, and are not counted. The
//   line stating "has N tools" under the same heading is checked against the TOOLS count.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const SRC_DIR = dirname(fileURLToPath(import.meta.url));
const INDEX_FILES = readdirSync(SRC_DIR).filter((f) => /^index(-[\w-]+)?\.ts$/.test(f)).map((f) => join(SRC_DIR, f));
const TOOLS_REFERENCE_FILE = join(SRC_DIR, '..', 'docs', 'reference', 'tools.md');
const README_FILE = join(SRC_DIR, '..', 'README.md');

const TOOLS_HEADING = /^## Available Tools \((\d+) Total\)\s*$/;

function readLines(file: string): string[] {
  return readFileSync(file, 'utf8').split('\n').map((l) => l.replace(/\r$/, ''));
}

// The tool names the server ships, read off the array literals that TOOL_GROUPS in
// src/index.ts joins into TOOLS. Scoped to those literals so the server's own
// `name: 'fastmail-mcp'` cannot leak in. A tool parameter called `name` would be written
// `name: {`, so the string-valued form is unambiguous.
function collectShippedToolNames(): string[] {
  const lines = INDEX_FILES.flatMap(readLines);
  const literal = (opening: string): string[] => {
    const start = lines.findIndex((l) => l.trim() === opening);
    assert.notEqual(start, -1, `could not find the \`${opening}\` literal in src/index*.ts`);
    const end = lines.findIndex((l, i) => i > start && l.trim() === '];');
    assert.notEqual(end, -1, `could not find the end of the \`${opening}\` literal in src/index*.ts`);
    return lines.slice(start + 1, end);
  };

  const names: string[] = [];
  for (const entry of literal('const TOOL_GROUPS = [')) {
    const group = /^\s*\{ tools: ([A-Z_]+), call: \w+ \},$/.exec(entry);
    assert.ok(group, `cannot read the tool array named in TOOL_GROUPS at: ${entry.trim()}`);
    for (const line of literal(`export const ${group[1]} = [`)) {
      const match = /^\s*name: '([a-z][a-z0-9_]*)',$/.exec(line);
      if (match) names.push(match[1]);
    }
  }
  return names;
}

// The tools that deliberately appear in no capability group of the availability report:
// check_function_availability reports on the server itself, and test_bulk_operations is a
// self-test harness. Adding a name here excuses a tool from the coverage assertion below,
// so only a tool that genuinely acts on no account capability belongs in it.
const AVAILABILITY_EXEMPT_TOOLS = new Set(['check_function_availability', 'test_bulk_operations']);

// The `functions: [...]` arrays of the availability report, one entry per capability
// group, read out of the `const availability = {` literal in src/index-account-calls.ts. Kept
// as groups rather than flattened so a name listed under two groups is detectable.
function collectAvailabilityGroups(): string[][] {
  const lines = INDEX_FILES.flatMap(readLines);
  const start = lines.findIndex((l) => l.trim() === 'const availability = {');
  assert.notEqual(start, -1, 'could not find the `const availability = {` literal in src/index*.ts');
  const end = lines.findIndex((l, i) => i > start && l.trim() === '};');
  assert.notEqual(end, -1, 'could not find the end of the availability literal in src/index*.ts');

  const groups: string[][] = [];
  for (const array of lines.slice(start, end).join('\n').matchAll(/functions:\s*\[([^\]]*)\]/g)) {
    groups.push([...array[1].matchAll(/'([a-z][a-z0-9_]*)'/g)].map((m) => m[1]));
  }
  return groups;
}

function collectDocumentedToolNames(): { names: string[]; headingCount: number } {
  const lines = readLines(TOOLS_REFERENCE_FILE);
  const headingIndex = lines.findIndex((l) => TOOLS_HEADING.test(l));
  assert.notEqual(
    headingIndex,
    -1,
    'could not find a `## Available Tools (N Total)` heading in docs/reference/tools.md',
  );
  const headingCount = Number(TOOLS_HEADING.exec(lines[headingIndex])![1]);

  const names: string[] = [];
  let inSubsection = false;
  for (let i = headingIndex + 1; i < lines.length; i++) {
    const line = lines[i];
    if (/^## /.test(line)) break; // the next top-level section ends the tool reference
    if (/^### /.test(line)) {
      inSubsection = true;
      continue;
    }
    if (!inSubsection) continue; // a bullet above the first `###` is not an entry
    const match = /^- \*\*([a-z][a-z0-9_]*)\*\*:/.exec(line);
    if (match) names.push(match[1]);
  }
  return { names, headingCount };
}

describe('docs/reference/tools.md tool inventory', () => {
  it('documents every tool the server ships', () => {
    const shipped = collectShippedToolNames();
    // A floor, so a scan that has stopped matching fails here rather than passing
    // vacuously against an equally empty documented set.
    assert.ok(
      shipped.length >= 30,
      `found only ${shipped.length} tools in the tool arrays; the source scan has ` +
        `probably stopped matching`,
    );

    const documented = new Set(collectDocumentedToolNames().names);
    const undocumented = shipped.filter((name) => !documented.has(name));
    assert.deepEqual(
      undocumented,
      [],
      `this tool ships with no docs/reference/tools.md entry: ${undocumented.join(', ')}. Add a ` +
        `\`- **<name>**: …\` entry under the matching \`###\` subsection of ` +
        `"## Available Tools", alongside the other tools of its kind`,
    );
  });

  it('documents no tool the server does not ship', () => {
    const shipped = new Set(collectShippedToolNames());
    const { names: documented } = collectDocumentedToolNames();
    const phantom = documented.filter((name) => !shipped.has(name));
    assert.deepEqual(
      phantom,
      [],
      `docs/reference/tools.md documents a tool that does not exist: ${phantom.join(', ')}. It was ` +
        `removed from TOOLS (or renamed) and its entry was left behind — delete the entry`,
    );
  });

  it('reports every tool in check_function_availability, in exactly one group', () => {
    const shipped = collectShippedToolNames();
    const groups = collectAvailabilityGroups();
    // A floor on the scan itself, so a reformatted availability literal fails here rather
    // than passing against an empty set of groups.
    assert.ok(
      groups.length >= 4,
      `found only ${groups.length} capability groups in the availability report; the ` +
        `source scan has probably stopped matching`,
    );

    const listed = groups.flat();
    const unreported = shipped.filter(
      (name) => !AVAILABILITY_EXEMPT_TOOLS.has(name) && !listed.includes(name),
    );
    assert.deepEqual(
      unreported,
      [],
      `this tool ships but check_function_availability never reports it: ` +
        `${unreported.join(', ')}. Add it to the \`functions\` array of the capability ` +
        `group it belongs to, so a caller planning off that report can see it`,
    );

    const repeated = listed.filter((name, i) => listed.indexOf(name) !== i);
    assert.deepEqual(
      repeated,
      [],
      `these tools are reported under more than one capability group: ` +
        `${repeated.join(', ')}. A tool's availability then depends on which group the ` +
        `caller read`,
    );

    const shippedNames = new Set(shipped);
    const phantom = listed.filter((name) => !shippedNames.has(name));
    assert.deepEqual(
      phantom,
      [],
      `check_function_availability reports a tool that does not exist: ` +
        `${phantom.join(', ')}. It was removed from TOOLS (or renamed) and the report was ` +
        `left behind`,
    );
  });

  it('counts the documented tools in the Available Tools heading', () => {
    const { names, headingCount } = collectDocumentedToolNames();
    const unique = new Set(names);
    assert.equal(
      unique.size,
      names.length,
      `two docs/reference/tools.md entries document the same tool: ${
        names.filter((n, i) => names.indexOf(n) !== i).join(', ')
      }`,
    );
    assert.equal(
      headingCount,
      unique.size,
      `the "## Available Tools (${headingCount} Total)" heading disagrees with the ` +
        `${unique.size} tools documented below it`,
    );
  });
});

function collectReadmeToolList(): { names: string[]; statedCount: number | undefined } {
  const lines = readLines(README_FILE);
  const heading = lines.findIndex((l) => /^## Tools\s*$/.test(l));
  assert.notEqual(heading, -1, 'could not find a `## Tools` heading in README.md');

  const names: string[] = [];
  let statedCount: number | undefined;
  for (let i = heading + 1; i < lines.length; i++) {
    const line = lines[i];
    if (/^## /.test(line)) break; // the next top-level section ends the tool list
    const count = /has (\d+) tools/.exec(line);
    if (count && statedCount === undefined) statedCount = Number(count[1]);
    if (!line.startsWith('|')) continue;
    for (const match of line.matchAll(/`([a-z][a-z0-9_]*)`/g)) names.push(match[1]);
  }
  return { names, statedCount };
}

describe('README tool list', () => {
  it('lists every tool the server ships', () => {
    const { names } = collectReadmeToolList();
    // A floor, so a scan that has stopped matching fails here rather than reporting
    // every tool as missing for a reason that is not the table's.
    assert.ok(
      names.length >= 30,
      `found only ${names.length} tool names in the README's \`## Tools\` table; the scan ` +
        `has probably stopped matching`,
    );

    const listed = new Set(names);
    const unlisted = collectShippedToolNames().filter((name) => !listed.has(name));
    assert.deepEqual(
      unlisted,
      [],
      `this tool ships but is not in the README's \`## Tools\` table: ${unlisted.join(', ')}. ` +
        `Add it, in backticks, to the row of the group it belongs to`,
    );
  });

  it('lists no tool the server does not ship', () => {
    const shipped = new Set(collectShippedToolNames());
    const phantom = collectReadmeToolList().names.filter((name) => !shipped.has(name));
    assert.deepEqual(
      phantom,
      [],
      `the README's \`## Tools\` table lists a tool that does not exist: ${phantom.join(', ')}. ` +
        `It was removed from TOOLS (or renamed) and the table was left behind`,
    );
  });

  it('lists each tool once, and states how many there are', () => {
    const { names, statedCount } = collectReadmeToolList();
    const repeated = names.filter((name, i) => names.indexOf(name) !== i);
    assert.deepEqual(
      repeated,
      [],
      `the README's \`## Tools\` table lists these tools more than once: ${repeated.join(', ')}`,
    );
    const shippedCount = collectShippedToolNames().length;
    assert.equal(
      statedCount,
      shippedCount,
      `the README's \`## Tools\` section says it has ${statedCount} tools, but the server ` +
        `ships ${shippedCount}`,
    );
  });
});
