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
// src/built-server-array-schema.test.ts) reads tools/list instead; for an on-demand check against a built
// server, `node scripts/mcp-harness.mjs --list`. The snooze tools are declared in
// src/snooze.ts, which the src/index*.ts scan does not read: src/snooze.test.ts pins their
// schemas, and the snooze block below pins the coerceBool reads in their handler.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import { SNOOZE_TOOLS } from './snooze.js';
import { SRC_DIR, HANDLER_FILES, readLines, readIndexLines } from './testing/tool-schema-source-helpers.js';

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
