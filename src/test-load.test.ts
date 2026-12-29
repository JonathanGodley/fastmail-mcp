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
import { LOCAL_TEST_FILES, runnerArgs } from '../scripts/test-load.mjs';

const REPO = join(dirname(fileURLToPath(import.meta.url)), '..');
const BELOW_NORMAL = os.constants.priority.PRIORITY_BELOW_NORMAL;
const FILES = LOCAL_TEST_FILES + 2;
const RUN_LIMIT_MS = 100_000;

// Each file marks itself running and records the most files it saw running with it.
const overlapFixture = (n: number): string => `import { test } from 'node:test';
import { readdirSync, rmSync, writeFileSync } from 'node:fs';
import os from 'node:os';
const dir = "DIR";
test('overlap ${n}', async () => {
  writeFileSync(dir + '/running-${n}', '');
  let running = 0;
  for (const end = Date.now() + 3000; Date.now() < end;) {
    running = Math.max(running, readdirSync(dir).filter((f) => f.startsWith('running-')).length);
    await new Promise((r) => setTimeout(r, 50));
  }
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
  const { NODE_TEST_CONTEXT: _context, CI: _ci, TEST_RUN_PRIORITY: _priority, ...env } = process.env;
  return ci === undefined ? env : { ...env, CI: ci };
}

/** Runs the fixtures through run-tests.mjs, `last` after the files as npm places it, and returns what each recorded. */
function runFixtures(ci: string | undefined, last: string[] = [], more: NodeJS.ProcessEnv = {}): { running: number; priority: number }[] {
  for (const f of readdirSync(dir)) if (!f.endsWith('.test.mjs')) rmSync(join(dir, f));
  const files = readdirSync(dir).filter((f) => f.endsWith('.test.mjs')).map((f) => join(dir, f));
  const run = spawnSync(process.execPath, [join(REPO, 'scripts', 'run-tests.mjs'), ...files, ...last],
    { cwd: REPO, env: { ...envWith(ci), ...more }, encoding: 'utf8', timeout: RUN_LIMIT_MS });
  assert.equal(run.status, 0, run.stdout + run.stderr);
  const seen = readdirSync(dir).filter((f) => f.startsWith('seen-')).map((f) => JSON.parse(readFileSync(join(dir, f), 'utf8')));
  assert.equal(seen.length, FILES);
  return seen;
}

test('runnerArgs caps a local run, and leaves CI and a small machine alone', () => {
  const cap = `--test-concurrency=${LOCAL_TEST_FILES}`;
  assert.deepEqual(runnerArgs({ args: ['src/a.test.ts'], ci: undefined, cores: 12 }), [cap, 'src/a.test.ts']);
  assert.deepEqual(runnerArgs({ args: [], ci: '', cores: LOCAL_TEST_FILES + 2 }), [cap]);
  assert.deepEqual(runnerArgs({ args: ['src/a.test.ts'], ci: 'true', cores: 12 }), ['src/a.test.ts']);
  assert.deepEqual(runnerArgs({ args: [], ci: undefined, cores: LOCAL_TEST_FILES + 1 }), []);
  assert.deepEqual(runnerArgs({ args: [], ci: undefined, cores: 1 }), []);
});

test('runnerArgs moves a caller\'s --test-concurrency ahead of the files, where the runner reads it, and adds no cap', () => {
  for (const ci of [undefined, 'true']) {
    assert.deepEqual(runnerArgs({ args: ['src/a.test.ts', '--test-concurrency=9'], ci, cores: 12 }), ['--test-concurrency=9', 'src/a.test.ts']);
    assert.deepEqual(runnerArgs({ args: ['--watch', 'src/a.test.ts', '--test-concurrency', '9', 'src/b.test.ts'], ci, cores: 12 }),
      ['--test-concurrency=9', '--watch', 'src/a.test.ts', 'src/b.test.ts']);
  }
  // With no number after it, the option stays where it was, and the runner there ignores it.
  assert.deepEqual(runnerArgs({ args: ['src/a.test.ts', '--test-concurrency'], ci: 'true', cores: 12 }), ['src/a.test.ts', '--test-concurrency']);
});

test('yieldToOtherPrograms lowers the process below normal priority, unless CI or TEST_RUN_PRIORITY=normal says not to', () => {
  const lib = pathToFileURL(join(REPO, 'scripts', 'test-load.mjs')).href;
  const after = (options: { ci?: string; priority?: string }): { done: boolean; priority: number } => {
    const script = `import(${JSON.stringify(lib)}).then(async (m) => { const os = await import('node:os'); const done = m.yieldToOtherPrograms(${JSON.stringify(options)}); console.log(JSON.stringify({ done, priority: os.getPriority() })); });`;
    return JSON.parse(spawnSync(process.execPath, ['-e', script], { encoding: 'utf8', timeout: RUN_LIMIT_MS }).stdout);
  };
  // A child starts at this process's priority. Under a local `npm test` that is already below
  // normal, so the two "left alone" cases can only fail in CI or when this file is run directly.
  const here = os.getPriority();
  assert.deepEqual(after({}), { done: true, priority: Math.max(here, BELOW_NORMAL) });
  assert.deepEqual(after({ ci: 'true' }), { done: false, priority: here });
  assert.deepEqual(after({ priority: 'normal' }), { done: false, priority: here });
});

const opts = { timeout: RUN_LIMIT_MS + 20_000 };
const skip = os.availableParallelism() - 1 > LOCAL_TEST_FILES ? false : 'Node\'s own default is at or under the cap on this machine';

test('a local run has at most the cap of test files in progress, each below normal priority', { ...opts, skip }, () => {
  const seen = runFixtures(undefined);
  const most = Math.max(...seen.map((s) => s.running));
  assert.ok(most <= LOCAL_TEST_FILES, JSON.stringify(seen));
  assert.ok(most > 1, `the fixtures never overlapped, so the cap was not exercised: ${JSON.stringify(seen)}`);
  assert.deepEqual(seen.map((s) => s.priority), seen.map(() => Math.max(os.getPriority(), BELOW_NORMAL)));
});

test('npm test -- --test-concurrency=<n> sets the number of files in progress', { ...opts, skip }, () => {
  const seen = runFixtures(undefined, ['--test-concurrency=2']);
  assert.ok(Math.max(...seen.map((s) => s.running)) <= 2, JSON.stringify(seen));
});

// Like the "left alone" cases above, these two can only fail in CI or when this file is run directly.
test('with CI set, a run keeps the priority it was started at', opts, () => {
  const seen = runFixtures('true');
  assert.deepEqual(seen.map((s) => s.priority), seen.map(() => os.getPriority()));
});

test('with TEST_RUN_PRIORITY=normal, a run keeps the priority it was started at', opts, () => {
  const seen = runFixtures(undefined, [], { TEST_RUN_PRIORITY: 'normal' });
  assert.deepEqual(seen.map((s) => s.priority), seen.map(() => os.getPriority()));
});
