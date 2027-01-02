import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import { SRC_DIR, INDEX_FILES, readIndexLines, collectToolParams } from './testing/tool-schema-source-helpers.js';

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
