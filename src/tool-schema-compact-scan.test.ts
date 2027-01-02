import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { collectSourceFiles, findStringifyCalls, findStringifyAliases } from './testing/tool-schema-stringify-helpers.js';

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
