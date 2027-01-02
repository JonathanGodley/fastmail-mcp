import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { HANDLER_FILES, readLines, readIndexLines, readToolLines, collectToolParams, collectCaseBodies, collectResolvedCaseBodies } from './testing/tool-schema-source-helpers.js';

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
