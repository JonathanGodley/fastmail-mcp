/**
 * Tests for scripts/recheck-mutants.mjs: the pure helpers directly, and whole runs of the script
 * in a throwaway directory holding a tiny module and a fixture test. No real source file is
 * ever mutated.
 */

import { test, after } from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { anchorShifts, applyMutant, isTimeout, locate, parseArgs, selectMutants, shiftNear, testSite, verdict } from '../scripts/recheck-mutants.mjs';

const SCRIPT = join(dirname(fileURLToPath(import.meta.url)), '..', 'scripts', 'recheck-mutants.mjs');

const at = (line: number, column: number, endLine: number, endColumn: number) =>
  ({ start: { line, column }, end: { line: endLine, column: endColumn } });

function placed(hit: ReturnType<typeof locate>) {
  assert.ok('at' in hit, JSON.stringify(hit));
  return hit as { at: number; length: number; line: number };
}

test('parseArgs takes a report, optional --ids and at least one test file', () => {
  assert.deepEqual(parseArgs(['r.json', 'a.test.ts']), { report: 'r.json', ids: undefined, tests: ['a.test.ts'] });
  assert.deepEqual(parseArgs(['r.json', '--ids', '3,7', 'a.test.ts', 'b.test.ts']),
    { report: 'r.json', ids: ['3', '7'], tests: ['a.test.ts', 'b.test.ts'] });
  for (const argv of [[], ['r.json'], ['r.json', '--ids'], ['r.json', '--ids', '3'], ['--ids', '3', 'a.test.ts'], ['r.json', '--all']]) {
    assert.ok('error' in parseArgs(argv), argv.join(' '));
  }
});

test('selectMutants takes every Survived mutant by default, and named ids in their order otherwise', () => {
  const m = (id: string, status: string) => ({ id, status, mutatorName: 'StringLiteral', replacement: '""', location: at(1, 1, 1, 2) });
  const report = { files: { 'src/a.ts': { source: 'x', mutants: [m('1', 'Survived'), m('2', 'Killed')] }, 'src/b.ts': { mutants: [m('3', 'Survived'), m('4', 'NoCoverage')] } } };
  assert.deepEqual(selectMutants(report).map((s) => s.mutant?.id), ['1', '3']);
  const named = selectMutants(report, ['4', '9', '2']);
  assert.deepEqual(named.map((s) => s.mutant?.id ?? `missing ${'id' in s ? s.id : ''}`), ['4', 'missing 9', '2']);
  assert.equal(named[0].file, 'src/b.ts');
  assert.equal(named[0].source, '');
});

test('locate finds a span that has moved lines, and reports the line it is on now', () => {
  const source = "const a = 'x';\nconst b = 'y';\n";
  const current = "// added\n\nconst a = 'x';\nconst b = 'y';\n";
  const hit = locate(source, at(2, 11, 2, 14), current);
  assert.deepEqual(hit, { at: current.indexOf("'y'"), length: 3, line: 4 });
});

test('locate flags a lone occurrence whose line differs from the report\'s', () => {
  const source = 'const a = true;\nconst b = true;\n';
  // b's `true` is gone; the one left is a's, which the caller must be told may be other code.
  const current = 'const a = true;\nconst b = 1;\n';
  assert.deepEqual(locate(source, at(2, 11, 2, 15), current), { at: 10, length: 4, line: 1, lineChanged: true });
});

test('locate compares a multi-line span in the current file\'s line endings, whichever the report had', () => {
  const lf = 'if (x) {\n  run();\n}\n';
  const crlf = lf.replaceAll('\n', '\r\n');
  for (const [source, current] of [[lf, crlf], [crlf, lf], [crlf, crlf]]) {
    const hit = placed(locate(source, at(1, 8, 3, 2), current));
    assert.equal(current.slice(hit.at, hit.at + hit.length), current.includes('\r\n') ? '{\r\n  run();\r\n}' : '{\n  run();\n}');
    assert.equal(hit.line, 1);
  }
});

test('locate picks among repeated spans by the report\'s column and whole line, else reports the count', () => {
  const source = 'const a = true;\nconst b = true && true;\n';
  // Moved down a line; `true` occurs three times, but only once at column 11 of `const b = true && true;`.
  const current = `\n${source}`;
  const hit = placed(locate(source, at(2, 11, 2, 15), current));
  assert.equal(hit.line, 3);
  assert.equal(hit.at, current.indexOf('const b') + 10);
  // The line was edited: the repeated span no longer has a line to match.
  assert.deepEqual(locate(source, at(2, 11, 2, 15), 'const a = true;\nconst b = true || true;\n'), { count: 3 });
});

test('locate tells a recurring line apart by the report\'s line, moved by the shift it is given', () => {
  const source = 'f();\nx = true;\nx = true;\n';
  // Unchanged: each of the two identical lines is placed on its own line.
  assert.equal(placed(locate(source, at(2, 5, 2, 9), source)).line, 2);
  assert.equal(placed(locate(source, at(3, 5, 3, 9), source)).line, 3);
  // Moved down three lines: unplaceable without a shift, placed with the right one.
  const moved = `\n\n\n${source}`;
  assert.deepEqual(locate(source, at(3, 5, 3, 9), moved), { count: 2 });
  assert.equal(placed(locate(source, at(3, 5, 3, 9), moved, 3)).line, 6);
  // A shift that lands on neither falls back to the report's own line.
  assert.equal(placed(locate(source, at(2, 5, 2, 9), source, 7)).line, 2);
  // null uses no line number at all.
  assert.deepEqual(locate(source, at(2, 5, 2, 9), source, null), { count: 2 });
});

test('anchorShifts records how far each uniquely placed mutant moved, and shiftNear takes the nearest', () => {
  const source = 'f();\nx = true;\nx = true;\ng();\nh(1);\n';
  const current = `\n\n${source.replace('g();', '\ng();').replace('h(1);', 'h(1); // edited')}`;
  const anchors = anchorShifts(source, [
    { location: at(1, 1, 1, 4) }, // f(): moved 2
    { location: at(2, 5, 2, 9) }, // a recurring line: no anchor
    { location: at(4, 1, 4, 4) }, // g(): moved 3
    { location: at(5, 1, 5, 5) }, // found once, but its line changed: no anchor
  ], current);
  assert.deepEqual(anchors, [[1, 2], [4, 3]]);
  assert.equal(shiftNear(anchors, 2), 2);
  assert.equal(shiftNear(anchors, 3), 3);
  assert.equal(shiftNear([], 3), 0);
});

test('locate reports a span that is gone, empty, or outside the report\'s copy as missing', () => {
  assert.deepEqual(locate("x = 'a';\n", at(1, 5, 1, 8), "x = 'b';\n"), { missing: true });
  assert.deepEqual(locate("x = 'a';\n", at(1, 5, 1, 5), "x = 'a';\n"), { missing: true });
  assert.deepEqual(locate("x = 'a';\n", at(5, 1, 5, 2), "x = 'a';\n"), { missing: true });
});

test('applyMutant parenthesises an expression and leaves a block or a switch case bare', () => {
  const current = 'f(a && b);\n';
  const hit = { at: 2, length: 6 };
  assert.equal(applyMutant(current, hit, { mutatorName: 'LogicalOperator', replacement: 'a || b' }), 'f((a || b));\n');
  const fn = 'const g = () => { run(); };\n';
  assert.equal(applyMutant(fn, { at: 16, length: '{ run(); }'.length }, { mutatorName: 'BlockStatement', replacement: '{}' }), 'const g = () => {};\n');
  const sw = "switch (k) { case 'a': go(); break; }";
  const clause = "case 'a': go(); break;";
  assert.equal(applyMutant(sw, { at: sw.indexOf(clause), length: clause.length }, { mutatorName: 'ConditionalExpression', replacement: "case 'a':" }),
    "switch (k) { case 'a': }");
  const call = 'g(); out.push(text); h();';
  assert.equal(applyMutant(call, { at: 5, length: 'out.push(text);'.length }, { mutatorName: 'CallExpression', replacement: ';' }), 'g(); ; h();');
  const loop = 'for (;;) {\n  step();\n}\n';
  assert.equal(applyMutant(loop, { at: 0, length: loop.length - 1 }, { mutatorName: 'ConditionalExpression', replacement: 'for (; false;) {\n  step();\n}' }),
    'for (; false;) {\n  step();\n}\n');
  // `{}` from any mutator but BlockStatement is an object literal, so it is an expression.
  assert.equal(applyMutant('f({ a: 1 });', { at: 2, length: 8 }, { mutatorName: 'ObjectLiteral', replacement: '{}' }), 'f(({}));');
});

test('applyMutant writes a multi-line replacement in the current file\'s line endings', () => {
  const current = 'x = [1];\r\nend\r\n';
  const out = applyMutant(current, { at: 4, length: 3 }, { mutatorName: 'ArrayDeclaration', replacement: '[\n  2\n]' });
  assert.equal(out, 'x = ([\r\n  2\r\n]);\r\nend\r\n');
});

test('testSite names the first frame in a test file, from Windows, POSIX and file: URL stacks', () => {
  const cwd = process.platform === 'win32' ? 'C:\\repo' : '/repo';
  const win = 'AssertionError: x\n    at f (C:\\repo\\src\\a.ts:3:9)\n    at TestContext.<anonymous> (C:\\repo\\src\\a.test.ts:41:12)';
  const posix = 'AssertionError: x\n    at f (/repo/src/a.ts:3:9)\n    at async TestContext.<anonymous> (/repo/src/a.test.ts:41:12)';
  const url = 'Error\n    at file:///repo/src/a.ts:3:9\n    at file:///repo/src/a.test.ts:41:12';
  const winUrl = 'Error\n    at file:///C:/repo/src/a.ts:3:9\n    at file:///C:/repo/src/a.test.ts:41:12';
  for (const stack of process.platform === 'win32' ? [win, winUrl] : [posix, url]) {
    assert.equal(testSite(stack, cwd), 'src/a.test.ts:41', stack);
  }
  assert.equal(testSite('Error: no frames', cwd), null);
});

test('verdict names a file that did not load relative to the cwd, from an absolute path, a relative one or a file: URL', () => {
  const cwd = process.platform === 'win32' ? 'C:\\repo' : '/repo';
  const abs = process.platform === 'win32' ? 'C:\\repo\\src\\a.test.ts' : '/repo/src/a.test.ts';
  const url = process.platform === 'win32' ? 'file:///C:/repo/src/a.test.ts' : 'file:///repo/src/a.test.ts';
  const rel = process.platform === 'win32' ? 'src\\a.test.ts' : 'src/a.test.ts';
  for (const [name, file] of [[abs, abs], [url, url], [url, abs], [rel, abs]]) {
    const load = { failed: true, name, file, stack: 'test failed' };
    assert.equal(verdict({ code: 1, events: [load], stderr: 'SyntaxError: x\n' }, cwd), 'ERROR - src/a.test.ts did not load: SyntaxError: x', name);
  }
  // A test whose name merely looks like a file URL, one Node cannot turn into a path on POSIX.
  const odd = { failed: true, name: 'file://example.invalid/x', file: abs, stack: '' };
  assert.equal(verdict({ code: 1, events: [odd], stderr: '' }, cwd), 'RED - "file://example.invalid/x" at no frame in a test file');
});

test('verdict sorts a run into RED, GREEN, ERROR and TIMEOUT', () => {
  const pass = { failed: false, name: 'ok', file: '/r/a.test.ts', stack: '' };
  const fail = { failed: true, name: 'adds', file: '/r/a.test.ts', stack: 'AssertionError\n    at /r/a.test.ts:9:3' };
  // What the runner reports for a file that does not load, and that file's stderr.
  const load = { failed: true, name: '/r/a.test.ts', file: '/r/a.test.ts', stack: 'test failed' };
  const loadStderr = 'file:///r/lib.mjs:1\nexport const greet = (n) => (") + n;\n        ^^^^^^^\n\nSyntaxError: Invalid or unexpected token\n    at compileSourceTextModule (node:internal/modules/esm/utils:355:16)\n\nNode.js v26.13.1\n';
  assert.match(verdict({ code: 1, events: [pass, fail], stderr: '' }), /^RED - "adds" at .*a\.test\.ts:9$/);
  assert.equal(verdict({ code: 0, events: [pass], stderr: '' }), 'GREEN - every test passed');
  assert.equal(verdict({ code: 1, events: [load], stderr: loadStderr }, '/r'), 'ERROR - a.test.ts did not load: SyntaxError: Invalid or unexpected token');
  assert.match(verdict({ code: 1, events: [], stderr: 'boom\nmore' }), /^ERROR - the run exited 1 with no failing test: boom$/);
  assert.match(verdict({ timedOut: true }), /^TIMEOUT/);
  const limit = 'test run passed its 600000 ms limit (TEST_RUN_LIMIT_MS) and was killed with its processes';
  assert.equal(isTimeout(1, limit), true);
  // The message alone, as a test could print it, is not a timeout.
  assert.equal(isTimeout(0, limit), false);
  assert.equal(isTimeout(1, 'boom'), false);
});

// The module and its fixture test, in a directory of their own. The report's copy of lib.mjs is
// LF and starts one line higher; the file on disk is CRLF, so the restore must give back bytes,
// not a normalised copy.
const LIB_REPORTED = "export const greet = (n) => 'hi ' + n;\nexport const flag = true;\nexport const other = true;\n"
  + 'export const collect = () => { const out = []; out.push(1); return out; };\n';
const PUSH_COLUMN = LIB_REPORTED.split('\n')[3].indexOf('out.push(1);') + 1;
const LIB_NOW = Buffer.from(`// moved down\n${LIB_REPORTED}`.replaceAll('\n', '\r\n'));
// Lines 4 and 5 are the assertions a RED mutant must be reported at.
const FIXTURE_TEST = [
  "import { test } from 'node:test';",
  "import assert from 'node:assert/strict';",
  "import { collect, greet } from './lib.mjs';",
  "test('greets', () => { assert.equal(greet('x'), 'hi x'); });",
  "test('collects', () => { assert.deepEqual(collect(), [1]); });",
  '',
].join('\n');

const workDirs: string[] = [];
after(() => {
  for (const dir of workDirs) rmSync(dir, { recursive: true, force: true });
});

function workDir(fixture = FIXTURE_TEST) {
  const work = mkdtempSync(join(tmpdir(), 'recheck-mutants-'));
  workDirs.push(work);
  writeFileSync(join(work, 'lib.mjs'), LIB_NOW);
  writeFileSync(join(work, 'lib.test.mjs'), fixture);
  const mutant = (id: string, mutatorName: string, replacement: string, loc: ReturnType<typeof at>, status = 'Survived') =>
    ({ id, mutatorName, replacement, status, location: loc });
  writeFileSync(join(work, 'report.json'), JSON.stringify({
    files: {
      'lib.mjs': {
        source: LIB_REPORTED,
        mutants: [
          mutant('1', 'StringLiteral', '""', at(1, 29, 1, 34)),
          mutant('2', 'BooleanLiteral', 'false', at(2, 21, 2, 25)),
          mutant('3', 'StringLiteral', '""', at(3, 1, 3, 7)),
          mutant('4', 'BooleanLiteral', 'false', at(3, 22, 3, 26), 'NoCoverage'),
          mutant('5', 'CallExpression', ';', at(4, PUSH_COLUMN, 4, PUSH_COLUMN + 'out.push(1);'.length)),
        ],
      },
    },
  }));
  return work;
}

function run(work: string, ...args: string[]) {
  const r = spawnSync(process.execPath, [SCRIPT, 'report.json', ...args, 'lib.test.mjs'], { cwd: work, encoding: 'utf8' });
  return { status: r.status, out: `${r.stdout ?? ''}${r.stderr ?? ''}` };
}

test('a run sorts each surviving mutant and puts the file back byte for byte', () => {
  const work = workDir();
  // Mutant 3's span, `export`, occurs four times, and this edit changes the line it was on.
  writeFileSync(join(work, 'lib.mjs'), LIB_NOW.toString('utf8').replace('other = true;', 'other = true; // edited'));
  const before = readFileSync(join(work, 'lib.mjs'));
  const { status, out } = run(work);
  assert.equal(status, 1, out);
  const rows = out.trim().split('\n');
  assert.deepEqual(rows, [
    '1 lib.mjs:2 StringLiteral: RED - "greets" at lib.test.mjs:4',
    '2 lib.mjs:3 BooleanLiteral: GREEN - every test passed',
    '3 lib.mjs:3 StringLiteral: AMBIGUOUS - the span occurs 4 times',
    '5 lib.mjs:5 CallExpression: RED - "collects" at lib.test.mjs:5',
  ]);
  assert.ok(readFileSync(join(work, 'lib.mjs')).equals(before), 'lib.mjs is not byte-identical after the run');
});

test('--ids checks only the named mutants, a moved one included, whatever their status', () => {
  const work = workDir();
  writeFileSync(join(work, 'lib.mjs'), Buffer.from(LIB_NOW.toString('utf8').replaceAll('= true', '= 1')));
  const before = readFileSync(join(work, 'lib.mjs'));
  const { status, out } = run(work, '--ids', '4,1');
  assert.equal(status, 1, out);
  assert.deepEqual(out.trim().split('\n'), [
    '4 lib.mjs:3 BooleanLiteral: MOVED - the span is no longer in the file',
    '1 lib.mjs:2 StringLiteral: RED - "greets" at lib.test.mjs:4',
  ]);
  assert.ok(readFileSync(join(work, 'lib.mjs')).equals(before));
});

test('a kill of a lone match on a changed line is CHANGED, and not counted as a kill', () => {
  const work = workDir();
  writeFileSync(join(work, 'lib.mjs'), LIB_NOW.toString('utf8').replace("'hi ' + n;", "'hi ' + n; // edited"));
  const { status, out } = run(work, '--ids', '1');
  assert.equal(status, 1, out);
  assert.equal(out.trim(), '1 lib.mjs:2 StringLiteral: CHANGED - its line differs from the report\'s; RED - "greets" at lib.test.mjs:4');
});

test('a mutant that stops the module loading is an ERROR, not RED', () => {
  const work = workDir();
  writeFileSync(join(work, 'report.json'), JSON.stringify({
    files: { 'lib.mjs': { source: LIB_REPORTED, mutants: [{ id: '9', mutatorName: 'StringLiteral', replacement: '"', status: 'Survived', location: at(1, 29, 1, 34) }] } },
  }));
  const { status, out } = run(work);
  assert.equal(status, 1, out);
  assert.match(out.trim(), /^9 lib\.mjs:2 StringLiteral: ERROR - lib\.test\.mjs did not load: SyntaxError: /);
  assert.ok(readFileSync(join(work, 'lib.mjs')).equals(LIB_NOW));
});

test('it refuses to start when the tests fail unmodified', () => {
  const work = workDir(FIXTURE_TEST.replace("'hi x'", "'bye'"));
  const { status, out } = run(work);
  assert.equal(status, 2, out);
  assert.match(out, /the tests do not pass unmodified: RED - "greets"/);
  assert.ok(readFileSync(join(work, 'lib.mjs')).equals(LIB_NOW));
});
