/**
 * A local `npm test` must leave the machine usable (scripts/test-load.mjs says why): the pure
 * choice of arguments directly, then priority in a child process, since lowering it cannot be
 * undone, then scripts/run-tests.mjs over fixtures in a temp directory.
 */

import { test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import os from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { LOCAL_TEST_FILES, concurrencyArgs } from '../scripts/test-load.mjs';

const REPO = join(dirname(fileURLToPath(import.meta.url)), '..');
const BELOW_NORMAL = os.constants.priority.PRIORITY_BELOW_NORMAL;
const FILES = LOCAL_TEST_FILES + 2;

// Each file marks itself running, waits, and records how many were running with it.
const overlapFixture = (n: number): string => `import { test } from 'node:test';
import { readdirSync, rmSync, writeFileSync } from 'node:fs';
import os from 'node:os';
const dir = ${JSON.stringify('DIR')};
test('overlap ${n}', async () => {
  writeFileSync(dir + '/running-${n}', '');
  await new Promise((r) => setTimeout(r, 3000));
  const running = readdirSync(dir).filter((f) => f.startsWith('running-')).length;
  writeFileSync(dir + '/seen-${n}', JSON.stringify({ running, priority: os.getPriority() }));
  rmSync(dir + '/running-${n}');
});
`;

let dir: string;
before(() => {
  dir = mkdtempSync(join(os.tmpdir(), 'test-load-'));
  for (let n = 0; n < FILES; n++) {
    writeFileSync(join(dir, `overlap-${n}.test.mjs`), overlapFixture(n).replace('"DIR"', JSON.stringify(dir.replaceAll('\\', '/'))));
  }
});
after(() => rmSync(dir, { recursive: true, force: true }));

function envWith(ci: string | undefined): NodeJS.ProcessEnv {
  // NODE_TEST_CONTEXT would make an inner runner report to this one in its own protocol.
  const { NODE_TEST_CONTEXT: _context, CI: _ci, ...env } = process.env;
  return ci === undefined ? env : { ...env, CI: ci };
}

/** Runs the fixtures through run-tests.mjs and returns what each one recorded. */
function runFixtures(ci: string | undefined, extra: string[] = []): { running: number; priority: number }[] {
  for (const f of readdirSync(dir)) if (!f.endsWith('.test.mjs')) rmSync(join(dir, f));
  const files = readdirSync(dir).filter((f) => f.endsWith('.test.mjs')).map((f) => join(dir, f));
  const run = spawnSync(process.execPath, [join(REPO, 'scripts', 'run-tests.mjs'), ...extra, ...files], { cwd: REPO, env: envWith(ci), encoding: 'utf8' });
  assert.equal(run.status, 0, run.stdout + run.stderr);
  const seen = readdirSync(dir).filter((f) => f.startsWith('seen-')).map((f) => JSON.parse(readFileSync(join(dir, f), 'utf8')));
  assert.equal(seen.length, FILES);
  return seen;
}

test('concurrencyArgs caps a local run, and leaves CI, a caller\'s own number and a small machine alone', () => {
  const cap = [`--test-concurrency=${LOCAL_TEST_FILES}`];
  assert.deepEqual(concurrencyArgs({ args: ['src/a.test.ts'], ci: undefined, cores: 12 }), cap);
  assert.deepEqual(concurrencyArgs({ args: [], ci: '', cores: LOCAL_TEST_FILES + 2 }), cap);
  assert.deepEqual(concurrencyArgs({ args: [], ci: 'true', cores: 12 }), []);
  assert.deepEqual(concurrencyArgs({ args: ['--test-concurrency=9', 'src/a.test.ts'], ci: undefined, cores: 12 }), []);
  assert.deepEqual(concurrencyArgs({ args: ['--test-concurrency', '9'], ci: undefined, cores: 12 }), []);
  assert.deepEqual(concurrencyArgs({ args: [], ci: undefined, cores: LOCAL_TEST_FILES + 1 }), []);
  assert.deepEqual(concurrencyArgs({ args: [], ci: undefined, cores: 1 }), []);
});

test('yieldToOtherPrograms lowers the process below normal priority, and leaves it alone in CI', () => {
  const lib = pathToFileURL(join(REPO, 'scripts', 'test-load.mjs')).href;
  const after = (ci: string | undefined): { done: boolean; priority: number } => {
    const script = `import(${JSON.stringify(lib)}).then(async (m) => { const os = await import('node:os'); const done = m.yieldToOtherPrograms({ ci: ${JSON.stringify(ci)} }); console.log(JSON.stringify({ done, priority: os.getPriority() })); });`;
    return JSON.parse(spawnSync(process.execPath, ['-e', script], { encoding: 'utf8' }).stdout);
  };
  assert.deepEqual(after(undefined), { done: true, priority: BELOW_NORMAL });
  // A child starts at this process's priority, which is already lowered under a local `npm test`.
  assert.deepEqual(after('true'), { done: false, priority: os.getPriority() });
});

const opts = { timeout: 120_000 };
const defaultIsHigher = os.availableParallelism() - 1 > LOCAL_TEST_FILES;

test('a local run has at most the cap of test files in progress, each below normal priority', { ...opts, skip: !defaultIsHigher && 'Node\'s own default is at or under the cap on this machine' }, () => {
  const seen = runFixtures(undefined);
  // The next test shows these fixtures do overlap past the cap when nothing holds them to it.
  assert.ok(Math.max(...seen.map((s) => s.running)) <= LOCAL_TEST_FILES, JSON.stringify(seen));
  assert.deepEqual(seen.map((s) => s.priority), seen.map(() => BELOW_NORMAL));
});

test('a --test-concurrency the caller passes is used as given', { ...opts, skip: !defaultIsHigher && 'Node\'s own default is at or under the cap on this machine' }, () => {
  const seen = runFixtures(undefined, [`--test-concurrency=${FILES}`]);
  assert.ok(Math.max(...seen.map((s) => s.running)) > LOCAL_TEST_FILES, JSON.stringify(seen));
});

test('with CI set, a run keeps the priority it was started at', opts, () => {
  const seen = runFixtures('true');
  assert.deepEqual(seen.map((s) => s.priority), seen.map(() => os.getPriority()));
});
