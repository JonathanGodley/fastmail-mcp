// Drift guard for the env-resolution convention.
//
// Every env-derived setting is resolved through findEnvValue() in src/index-env.ts, which
// tries a list of names in order so that a DXT extension's user_config key reaches the
// server, and which rejects an unsubstituted "${...}" placeholder rather than passing the
// literal through. A module that reads process.env directly gets none of that: it sees one
// spelling, so a DXT install silently fails to configure the setting, and a placeholder is
// taken as a real value.
//
// The sources are read as TEXT: that needs no build, and tsc does not rewrite a
// `process.env` read into a different shape, so the read is accurate whether or not dist/
// is current.
//
// Test files are deliberately out of scope: a test may set or stub process.env for a
// fixture, and the server-spawning tests copy the whole environment.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const SRC_DIR = dirname(fileURLToPath(import.meta.url));

// Every direct process.env read the shipped sources are allowed to contain. Each entry is
// one exact expression in one file with the reason it is not a convention violation; a
// loose pattern would re-admit the whole class of bypasses this guard exists to catch.
const ALLOWED_READS: Array<{ file: string; expression: string; reason: string }> = [
  {
    file: 'index-env.ts',
    expression: 'process.env[key]',
    reason:
      'The single lookup inside findEnvValue that every setting goes through. Only ' +
      'permitted within that function body, which is asserted separately below.',
  },
  {
    file: 'index.ts',
    expression: 'process.env.DEBUG',
    reason:
      "Not a server setting: the debug package's own switch, re-read at module load to " +
      'silence tsdav request logging before any configuration is resolved.',
  },
];

const INDEX_FILES = readdirSync(SRC_DIR).filter((f) => /^index(-[\w-]+)?\.ts$/.test(f));

function sourceFiles(): string[] {
  return readdirSync(SRC_DIR)
    .filter((f) => f.endsWith('.ts') && !f.endsWith('.test.ts') && !f.endsWith('.d.ts'))
    .sort();
}

// Drop comments so prose that quotes a process.env expression (including the comments in
// this convention's own code) is not mistaken for a read. A "//" inside a string literal
// would blank the rest of that line, so protocol-relative "://" is left alone; the residual
// risk is a missed read sitting after a string literal on the same line, which is a far
// smaller hole than counting every comment as a violation.
function stripComments(source: string): string {
  return source
    .replace(/\/\*[\s\S]*?\*\//g, '')
    .split('\n')
    .map((line) => line.replace(/(^|[^:])\/\/.*$/, '$1'))
    .join('\n');
}

interface EnvRead {
  file: string;
  line: number;
  expression: string;
}

function collectEnvReads(): EnvRead[] {
  const reads: EnvRead[] = [];
  for (const file of sourceFiles()) {
    const lines = stripComments(readFileSync(join(SRC_DIR, file), 'utf8')).split('\n');
    lines.forEach((line, i) => {
      const pattern = /process\.env\s*(?:\.\s*[A-Za-z_$][\w$]*|\[[^\]]*\])/g;
      for (const match of line.matchAll(pattern)) {
        reads.push({ file, line: i + 1, expression: match[0].replace(/\s+/g, '') });
      }
    });
  }
  return reads;
}

// The inclusive line range of findEnvValue's body in index-env.ts, located by its declaration
// and the first closing brace at column 0 after it.
function findEnvValueRange(): { start: number; end: number } {
  const lines = readFileSync(join(SRC_DIR, 'index-env.ts'), 'utf8').split('\n');
  const start = lines.findIndex((l) => l.startsWith('export function findEnvValue('));
  assert.notEqual(start, -1, 'findEnvValue() was not found in src/index-env.ts');
  const end = lines.findIndex((l, i) => i > start && l.startsWith('}'));
  assert.notEqual(end, -1, 'the end of findEnvValue() was not found in src/index-env.ts');
  return { start: start + 1, end: end + 1 };
}

describe('env-resolution convention', () => {
  it('resolves every setting through findEnvValue rather than reading process.env', () => {
    const reads = collectEnvReads();
    // A floor, so a regex that silently stops matching cannot make this pass vacuously.
    assert.ok(
      reads.length >= ALLOWED_READS.length,
      `expected at least the ${ALLOWED_READS.length} known process.env reads, found ${reads.length}`,
    );

    const unexpected = reads.filter(
      (r) => !ALLOWED_READS.some((a) => a.file === r.file && a.expression === r.expression),
    );
    assert.deepEqual(
      unexpected,
      [],
      'Direct process.env reads outside findEnvValue: ' +
        unexpected.map((r) => `${r.expression} (src/${r.file}:${r.line})`).join(', ') +
        '. Resolve the setting through findEnvValue in index-env.ts with the full name list ' +
        "(FASTMAIL_X, USER_CONFIG_FASTMAIL_X, USER_CONFIG_fastmail_x, fastmail_x) and pass " +
        'the value into the module, or add an entry to ALLOWED_READS stating why it is exempt.',
    );

    // Every listed exception must still exist, or the list is stale and is quietly widening
    // what the guard permits.
    for (const allowed of ALLOWED_READS) {
      assert.ok(
        reads.some((r) => r.file === allowed.file && r.expression === allowed.expression),
        `ALLOWED_READS lists ${allowed.expression} in src/${allowed.file}, which no longer exists — remove the entry`,
      );
    }
  });

  it("keeps the process.env[key] lookup inside findEnvValue's own body", () => {
    const { start, end } = findEnvValueRange();
    const bracketReads = collectEnvReads().filter((r) => r.expression.startsWith('process.env['));
    assert.ok(bracketReads.length > 0, 'the computed process.env lookup was not found');
    for (const read of bracketReads) {
      assert.ok(
        read.file === 'index-env.ts' && read.line >= start && read.line <= end,
        `computed process.env lookup at src/${read.file}:${read.line} is outside findEnvValue (src/index-env.ts:${start}-${end})`,
      );
    }
  });

  it('resolves the CalDAV settings and the blob-attach opt-in under all four configuration spellings', () => {
    // The four-name list is what carries a DXT user_config key through to the server, so
    // every declared manifest key needs all four. Missing one, a DXT install's answer never
    // arrives; for CalDAV, the calendar tools then report themselves unavailable with
    // nothing to say why.
    const source = INDEX_FILES.map((f) => readFileSync(join(SRC_DIR, f), 'utf8')).join('\n');
    // The base-URL kill switch is deliberately NOT in this list: it resolves one name on
    // purpose and is not in the manifest; see getAuthConfig.
    for (const setting of ['caldav_username', 'caldav_password', 'caldav_display_name', 'allow_blob_attach']) {
      const upper = setting.toUpperCase();
      for (const name of [
        `'FASTMAIL_${upper}'`,
        `'USER_CONFIG_FASTMAIL_${upper}'`,
        `'USER_CONFIG_fastmail_${setting}'`,
        `'fastmail_${setting}'`,
      ]) {
        assert.ok(source.includes(name), `src/index*.ts does not resolve ${name}`);
      }
    }
  });
});

// Drift guards over the broken-collection disclosure's two halves, in src/index-calendar-calls.ts and
// src/index-calendar-tools.ts (#136).
//
// Read as TEXT because the calendar cases have no test harness, and an imported description
// does not show whether its phrase came from the constant.
describe('broken-collection disclosure in the tool surface', () => {
  // Which consequence sentence each calendar handler's note must carry. The three differ in
  // what they claim was checked, and a swap is invisible: the note still prints and names
  // the path, but tells a caller an availability answer is complete when it is not, or that
  // a copy of their event was looked for when nothing looked.
  const CONTEXT_BY_TOOL: Record<string, 'read' | 'create' | 'write'> = {
    list_calendars: 'read',
    list_calendar_events: 'read',
    get_calendar_event: 'read',
    create_calendar_event: 'create',
    update_calendar_event: 'write',
    delete_calendar_event: 'write',
    respond_to_calendar_event: 'write',
  };

  it('passes each calendar handler the consequence its own call actually supports', () => {
    const found = new Map<string, string>();
    for (const file of INDEX_FILES) {
      let currentTool: string | undefined;
      for (const line of readFileSync(join(SRC_DIR, file), 'utf8').split('\n')) {
        const label = /^\s*case '([a-z_]+)':/.exec(line);
        if (label) currentTool = label[1];
        const call = /buildBrokenCollectionNote\([^,)]+,\s*'([a-z]+)'\)/.exec(line);
        if (!call) continue;
        assert.ok(currentTool !== undefined, `buildBrokenCollectionNote outside any case: ${line.trim()}`);
        assert.ok(!found.has(currentTool!), `${currentTool} calls buildBrokenCollectionNote twice`);
        found.set(currentTool!, call[1]);
      }
    }

    // ENUMERATED, not sampled: the claim is about every calendar tool, so every one of them
    // has to be present and matched. list_calendar_events builds its note in
    // formatCalendarEventList instead; calendar-list-handler.test.ts pins its consequence.
    const BUILT_IN_CASE_BODY = ['create_calendar_event', 'delete_calendar_event', 'get_calendar_event', 'list_calendars', 'respond_to_calendar_event', 'update_calendar_event'];
    assert.deepEqual(
      [...found.keys()].sort(),
      BUILT_IN_CASE_BODY,
      'a calendar tool either lost its broken-collection note or gained one this guard does not know about',
    );
    for (const [tool, context] of found) {
      assert.equal(context, CONTEXT_BY_TOOL[tool], `${tool} passes the wrong consequence to buildBrokenCollectionNote`);
    }
  });

  it('quotes the disclosure phrase from the constant, never as a hand-typed sentence', () => {
    // The descriptions tell a caller what line to look for. Typed out, the natural thing to
    // write is the SINGULAR sentence — which never prints when two collections fail, so a
    // model hunting for it concludes there is no note, the one conclusion this disclosure
    // exists to prevent. Interpolating the constant makes the quoted text follow the emitted
    // text by construction.
    const sources = INDEX_FILES.map((f) => readFileSync(join(SRC_DIR, f), 'utf8'));
    // ENUMERATED per tool, not counted across the file: the claim is that each of the seven
    // calendar descriptions quotes it, and a total would stay green while one description
    // dropped the phrase and another gained a second mention of it.
    for (const tool of Object.keys(CONTEXT_BY_TOOL)) {
      const source = sources.find((s) => s.includes(`name: '${tool}',`));
      assert.ok(source !== undefined, `src/index*.ts declares no tool named ${tool}`);
      const start = source.indexOf(`name: '${tool}',`);
      const next = source.indexOf("\n        name: '", start + 1);
      const block = source.slice(start, next === -1 ? undefined : next);
      assert.ok(
        block.includes('+ BROKEN_COLLECTION_PHRASE +'),
        `${tool}'s description no longer quotes the broken-collection phrase from its constant`,
      );
    }
    assert.ok(
      !sources.some((s) => s.includes('a collection in the calendar list failed to list')),
      'a tool description hard-codes the SINGULAR broken-collection sentence, which does not print when more than one collection fails',
    );
  });
});
