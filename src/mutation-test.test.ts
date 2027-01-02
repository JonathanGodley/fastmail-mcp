/**
 * Tests for scripts/mutation-test.mjs: the pure helpers directly, and the refusals that run
 * before Stryker by spawning a committed copy of the script in a throwaway git repo. Stryker
 * itself is never started.
 */

import { test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import {
  copyFileSync, mkdirSync, mkdtempSync, readdirSync, rmSync, statSync, unlinkSync, writeFileSync,
} from 'node:fs';
import { availableParallelism, tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  EXCLUDED_TESTS, MUTATE_ALL, TEST_HEAP_MB, diffToRanges, excludedBy, isMutable, parseArgs, partition, pruneIncremental, reportOutputs, testFiles,
  workerCount,
} from '../scripts/mutation-test.mjs';

const REPO = join(dirname(fileURLToPath(import.meta.url)), '..');

test('parseArgs accepts one commit, --all or --base <ref>, and nothing else', () => {
  assert.deepEqual(parseArgs(['abc123']), { commit: 'abc123' });
  assert.deepEqual(parseArgs(['--all']), { all: true });
  assert.deepEqual(parseArgs(['--base', 'main']), { base: 'main' });
  for (const argv of [[], [''], ['a', 'b'], ['--all', 'a'], ['--tests=x'], ['--help']]) {
    assert.ok('error' in parseArgs(argv), argv.join(' '));
  }
});

test('parseArgs rejects --base without one ref, or combined with anything else', () => {
  for (const argv of [
    ['--base'], ['--base', ''], ['--base', '-x'], ['--base', '--all'], ['--base', 'a', 'b'], ['--all', '--base', 'a'],
    ['--base', 'a', '--all'], ['--base', 'a', '--shard', '1/4'], ['a', '--base', 'b'],
  ]) {
    assert.ok('error' in parseArgs(argv), argv.join(' '));
  }
});

test('parseArgs accepts --all --shard i/n and rejects a bad i/n', () => {
  assert.deepEqual(parseArgs(['--all', '--shard', '2/4']), { all: true, shard: { i: 2, n: 4 } });
  assert.deepEqual(parseArgs(['--all', '--shard', '1/1']), { all: true, shard: { i: 1, n: 1 } });
  for (const s of ['0/4', '5/4', '1/0', '0/0', '-1/4', '2', '2/', '/4', 'a/b', '1.5/4', '2/4/6', '']) {
    assert.ok('error' in parseArgs(['--all', '--shard', s]), s);
  }
  for (const argv of [['--shard', '1/4'], ['abc', '--shard', '1/4'], ['--all', '--shard'], ['--shard', '1/4', '--all']]) {
    assert.ok('error' in parseArgs(argv), argv.join(' '));
  }
});

test('parseArgs accepts --concurrency n after every form', () => {
  assert.deepEqual(parseArgs(['abc123', '--concurrency', '4']), { commit: 'abc123', concurrency: 4 });
  assert.deepEqual(parseArgs(['--base', 'main', '--concurrency', '1']), { base: 'main', concurrency: 1 });
  assert.deepEqual(parseArgs(['--all', '--concurrency', '12']), { all: true, concurrency: 12 });
  assert.deepEqual(parseArgs(['--all', '--shard', '1/4', '--concurrency', '4']),
    { all: true, shard: { i: 1, n: 4 }, concurrency: 4 });
});

test('parseArgs refuses a --concurrency that is not a whole number of 1 or more, naming what it got', () => {
  const refusal = (argv: string[]) => {
    const r = parseArgs(argv);
    return 'error' in r ? r.error : `accepted: ${JSON.stringify(r)}`;
  };
  for (const n of ['0', '-1', '1.5', '4x', '1e3', '0x4', ' 4', '50%', 'four', '', '9'.repeat(400)]) {
    assert.equal(refusal(['HEAD', '--concurrency', n]), `--concurrency takes a whole number, 1 or more, got ${JSON.stringify(n)}`);
  }
  assert.equal(refusal(['--all', '--concurrency']), '--concurrency takes a whole number, 1 or more, got nothing');
});

test('parseArgs refuses --concurrency before, without or repeated after a form', () => {
  for (const argv of [
    ['--concurrency', '4'], ['--concurrency', '4', 'HEAD'], ['--base', '--concurrency', '4'],
    ['--all', '--concurrency', '4', '--shard', '1/4'], ['HEAD', '--concurrency', '4', '--concurrency', '5'],
    ['a', 'b', '--concurrency', '4'],
  ]) {
    assert.ok('error' in parseArgs(argv), argv.join(' '));
  }
});

test('workerCount takes the option first, then leaves CI to Stryker, then takes a third of the cores', () => {
  assert.deepEqual(workerCount({ concurrency: 6, ci: 'true', cores: 4 }), { concurrency: 6, source: '6 (--concurrency)' });
  assert.deepEqual(workerCount({ concurrency: 6, ci: undefined, cores: 4 }), { concurrency: 6, source: '6 (--concurrency)' });
  for (const ci of ['true', '1', 'false']) {
    assert.deepEqual(workerCount({ ci, cores: 16 }), { source: "Stryker's default (CI is set)" });
  }
  for (const ci of [undefined, '']) {
    assert.deepEqual(workerCount({ ci, cores: 16 }), { concurrency: 5, source: '5 (default: a third of 16 logical cores)' });
  }
  for (const [cores, expected] of [[0, 1], [1, 1], [2, 1], [3, 1], [5, 1], [6, 2], [8, 2], [12, 4]]) {
    assert.equal(workerCount({ ci: undefined, cores }).concurrency, expected, `${cores} cores`);
  }
});

test('every mode writes a json report under its own tag, and only a shard writes html', () => {
  const commit = reportOutputs({ commit: 'abc123' });
  assert.ok(commit.reporters.includes('json'), commit.reporters.join());
  assert.ok(!commit.reporters.includes('html'), commit.reporters.join());
  assert.equal(commit.tag, '-commit');
  const base = reportOutputs({ base: 'main' });
  assert.deepEqual(base, commit);
  const all = reportOutputs({ all: true });
  assert.ok(all.reporters.includes('json'), all.reporters.join());
  assert.ok(!all.reporters.includes('html'), all.reporters.join());
  assert.equal(all.tag, '');
  const shard = reportOutputs({ all: true, shard: { i: 2, n: 4 } });
  assert.ok(shard.reporters.includes('json') && shard.reporters.includes('html'), shard.reporters.join());
  assert.equal(shard.tag, '-2-of-4');
});

test('partition covers every file exactly once, balanced by size, deterministically', () => {
  const files: [string, number][] = [['src/a.ts', 900], ['src/b.ts', 500], ['src/c.ts', 400], ['src/d.ts', 300], ['src/e.ts', 100], ['src/f.ts', 100]];
  const shards = partition(files, 3);
  assert.deepEqual(shards, [['src/a.ts'], ['src/b.ts', 'src/e.ts', 'src/f.ts'], ['src/c.ts', 'src/d.ts']]);
  assert.deepEqual(shards.flat().sort(), files.map(([f]) => f).sort());
  assert.deepEqual(partition([...files].reverse(), 3), shards, 'input order must not matter');
  assert.deepEqual(partition(files, 1), [files.map(([f]) => f)]);
  assert.deepEqual(partition(files.slice(0, 2), 3), [['src/a.ts'], ['src/b.ts'], []]);
  for (const n of [0, -1, 1.5, NaN]) assert.throws(() => partition(files, n), /positive integer/);
});

test('partition over the real src tree keeps every mutable file in exactly one shard', () => {
  const real = readdirSync(join(REPO, 'src')).map((n) => `src/${n}`).filter(isMutable);
  const shards = partition(real.map((f) => [f, statSync(join(REPO, f)).size] as [string, number]), 4);
  assert.equal(shards.flat().length, real.length);
  assert.deepEqual(new Set(shards.flat()), new Set(real));
  assert.ok(shards.every((s) => s.length > 0));
});

test('pruneIncremental keeps only the files this run mutates, and every other field as it was', () => {
  const report = {
    schemaVersion: '2',
    files: { 'src/a.ts': { mutants: [{ id: '1' }] }, 'src/b.ts': { mutants: [{ id: '2' }] }, 'src/gone.ts': { mutants: [] } },
    testFiles: { 'src/a.test.ts': { tests: [{ id: 't1' }] } },
  };
  const pruned = pruneIncremental(report, ['src/a.ts', 'src/new.ts']);
  assert.deepEqual(Object.keys(pruned.files), ['src/a.ts']);
  assert.deepEqual(pruned.files['src/a.ts'], report.files['src/a.ts']);
  assert.deepEqual(pruned.testFiles, report.testFiles);
  assert.equal(pruned.schemaVersion, '2');
  assert.equal(Object.keys(report.files).length, 3, 'the input report must not be modified');
  assert.deepEqual(pruneIncremental({ schemaVersion: '2' }, ['src/a.ts']), { schemaVersion: '2', files: {} });
});

test('the test-process heap cap leaves four runners room on a 16 GB CI runner', () => {
  assert.ok(Number.isInteger(TEST_HEAP_MB) && TEST_HEAP_MB >= 256, String(TEST_HEAP_MB));
  assert.ok(TEST_HEAP_MB * 4 <= 8 * 1024, String(TEST_HEAP_MB));
});

test('isMutable keeps src/*.ts and drops index.ts, index-*.ts, tests, testing/ and non-src files', () => {
  for (const f of ['src/coerce.ts', 'src/api/x.ts', 'src/indexes.ts']) assert.ok(isMutable(f), f);
  for (const f of ['src/index.ts', 'src/index-env.ts', 'src/index-calendar-tools.ts', 'src/coerce.test.ts', 'src/testing/mock.ts', 'scripts/a.ts', 'src/a.js', 'README.md']) {
    assert.ok(!isMutable(f), f);
  }
});

test('MUTATE_ALL excludes the same files isMutable does', () => {
  assert.deepEqual(MUTATE_ALL, ['src/**/*.ts', '!src/index.ts', '!src/index-*.ts', '!src/**/*.test.ts', '!src/testing/**']);
});

test('testFiles keeps every src test except the ten excluded ones and the pieces split from them, sorted', () => {
  const names = [
    'b.test.ts', 'a.test.ts', 'a.ts', 'index-env.test.ts', 'built-server.test.ts', 'payload-sizes.test.ts', 'testing',
    'tool-schema-lenient-input.test.ts', 'built-server-env.test.ts', 'tool-schema-x.ts',
    'tool-schemas.test.ts', 'built-serverx.test.ts', 'x-tool-schema.test.ts',
  ];
  assert.deepEqual(testFiles(names), [
    'src/a.test.ts', 'src/b.test.ts', 'src/built-serverx.test.ts', 'src/tool-schemas.test.ts', 'src/x-tool-schema.test.ts',
  ]);
  assert.ok(EXCLUDED_TESTS.includes('src/no-rfc-citation.test.ts'), 'no-rfc-citation.test.ts reads src/ as text');
  assert.equal(EXCLUDED_TESTS.length, 10);
});

// How many files in src/ each entry excludes. A piece renamed out of its family, or a new file
// that starts with an entry's name and a hyphen, changes a count; change it here in the same
// change that splits, merges or adds an excluded file.
const EXCLUDED_FILE_COUNTS: Record<string, number> = {
  'src/index-env.test.ts': 1,
  'src/readme-inventory.test.ts': 1,
  'src/tool-schema.test.ts': 7,
  'src/config-surface.test.ts': 1,
  'src/built-server.test.ts': 7,
  'src/server-lifecycle.test.ts': 1,
  'src/payload-sizes.test.ts': 1,
  'src/vtimezone-every-zone.test.ts': 1,
  'src/no-rfc-citation.test.ts': 1,
  'src/test-load.test.ts': 1,
};

test('every excluded entry matches a test file, so a rename cannot silently re-include it', () => {
  const names = readdirSync(join(REPO, 'src'));
  const files = names.map((n) => `src/${n}`);
  const real = testFiles(names);
  assert.ok(real.length > 20, `only ${real.length} test files selected`);
  for (const entry of EXCLUDED_TESTS) {
    const matched = files.filter((f) => excludedBy(entry, f));
    assert.ok(matched.length > 0, `${entry} matches no file`);
    assert.equal(
      matched.length,
      EXCLUDED_FILE_COUNTS[entry],
      `${entry} matches ${matched.length} files in src/, expected ${EXCLUDED_FILE_COUNTS[entry]}: ${matched.join(', ')}`,
    );
    for (const f of matched) assert.ok(!real.includes(f), f);
  }
});

test('diffToRanges turns zero-context hunks into mutate ranges for mutable files only', () => {
  const diff = [
    'diff --git a/src/a.ts b/src/a.ts',
    '--- a/src/a.ts',
    '+++ b/src/a.ts',
    '@@ -3,0 +4,2 @@ context',
    '+one',
    '+++ two, an added line whose own text starts with "++ "',
    '@@ -10 +12 @@',
    '-old',
    '+new',
    '@@ -20,3 +21,0 @@',
    '-pure',
    '-deletion',
    '-skipped',
    'diff --git a/src/gone.ts b/src/gone.ts',
    '--- a/src/gone.ts',
    '+++ /dev/null',
    '@@ -1,2 +0,0 @@',
    'diff --git a/src/index.ts b/src/index.ts',
    '+++ b/src/index.ts',
    '@@ -1 +1 @@',
    '+++ b/src/index-env.ts',
    '@@ -1 +1 @@',
    '+++ b/src/a.test.ts',
    '@@ -1 +1,4 @@',
    '+++ b/src/b.ts',
    '@@ -7,2 +7,3 @@',
  ].join('\n');
  assert.deepEqual(diffToRanges(diff), ['src/a.ts:4-5', 'src/a.ts:12-12', 'src/b.ts:7-9']);
});

let root: string;
let work: string;
let rootOnly: string;
const env = () => ({ ...process.env, GIT_CONFIG_GLOBAL: join(root, 'no-global-gitconfig'), GIT_CONFIG_NOSYSTEM: '1' });

function git(cwd: string, args: string[]) {
  const r = spawnSync('git', ['-c', 'user.email=t@example.invalid', '-c', 'user.name=T', '-c', 'commit.gpgsign=false', ...args], {
    cwd, encoding: 'utf8', env: env(),
  });
  assert.equal(r.status, 0, `git ${args.join(' ')} failed:\n${r.stdout}${r.stderr}`);
  return r.stdout.trim();
}

function run(cwd: string, args: string[], extraEnv: Record<string, string> = {}) {
  const r = spawnSync(process.execPath, [join(cwd, 'scripts', 'mutation-test.mjs'), ...args], {
    cwd, encoding: 'utf8', env: { ...env(), ...extraEnv },
  });
  return { status: r.status, out: `${r.stdout ?? ''}${r.stderr ?? ''}` };
}

// The script copy is committed, since an untracked copy would make every tree dirty.
function initRepo(dir: string) {
  mkdirSync(join(dir, 'src'), { recursive: true });
  mkdirSync(join(dir, 'scripts'), { recursive: true });
  copyFileSync(join(REPO, 'scripts', 'mutation-test.mjs'), join(dir, 'scripts', 'mutation-test.mjs'));
  writeFileSync(join(dir, 'src', 'foo.ts'), 'export const foo = 1;\n');
  git(dir, ['init', '-b', 'main']);
  git(dir, ['add', '.']);
  git(dir, ['commit', '-m', 'root']);
}

before(() => {
  root = mkdtempSync(join(tmpdir(), 'mutation-test-'));
  work = join(root, 'work');
  initRepo(work);
  writeFileSync(join(work, 'src', 'foo.ts'), 'export const foo = 1;\nexport const bar = 2;\n');
  git(work, ['commit', '-am', 'second']);
  rootOnly = join(root, 'root-only');
  initRepo(rootOnly);
});

after(() => rmSync(root, { recursive: true, force: true, maxRetries: 3 }));

test('the script refuses bad arguments with its usage line', () => {
  const r = run(work, ['a', 'b']);
  assert.equal(r.status, 2, r.out);
  assert.match(r.out, /Usage: node scripts\/mutation-test\.mjs/);
});

test('the script refuses a commit that is not HEAD, an unresolvable rev and a root commit', () => {
  assert.match(run(work, ['HEAD~1']).out, /is not HEAD/);
  const bad = run(work, ['no-such-ref-xyz']);
  assert.equal(bad.status, 2, bad.out);
  assert.match(bad.out, /no-such-ref-xyz does not resolve/);
  assert.doesNotMatch(bad.out, /fatal:/);
  assert.match(run(rootOnly, ['HEAD']).out, /root commit/);
});

test('the script refuses a dirty tree, including an untracked file', () => {
  writeFileSync(join(work, 'untracked.txt'), 'scratch\n');
  try {
    const r = run(work, ['HEAD']);
    assert.equal(r.status, 2, r.out);
    assert.match(r.out, /not clean[\s\S]*untracked\.txt/);
  } finally {
    unlinkSync(join(work, 'untracked.txt'));
  }
});

test('a clean HEAD commit passes every refusal and reaches the dependency check', () => {
  const r = run(work, ['main']);
  assert.equal(r.status, 2, r.out);
  assert.match(r.out, /No node_modules/);
});

// `feature` (checked out in `branch`): a first commit changing a mutable src/ line, then a tip
// changing only a non-src file. `lonely` shares no history with it; `tipref` is its tip and
// `ahead` one commit past it. `docs-only` (checked out in `diverged`) changes only a non-src
// file and forked from `main` before `main` changed a mutable src/ line.
let branch: string;
let diverged: string;

function commitNotes(dir: string, text: string) {
  writeFileSync(join(dir, 'notes.txt'), text);
  git(dir, ['add', 'notes.txt']);
  git(dir, ['commit', '-m', 'change notes']);
}

before(() => {
  branch = join(root, 'branch');
  initRepo(branch);
  git(branch, ['checkout', '--orphan', 'lonely']);
  git(branch, ['commit', '-m', 'unrelated root']);
  git(branch, ['checkout', '-b', 'docs-only', 'main']);
  commitNotes(branch, 'docs\n');
  git(branch, ['checkout', 'main']);
  writeFileSync(join(branch, 'src', 'foo.ts'), 'export const foo = 3;\n');
  git(branch, ['commit', '-am', 'main moves on']);
  git(branch, ['checkout', '-b', 'feature', 'main~1']);
  writeFileSync(join(branch, 'src', 'foo.ts'), 'export const foo = 2;\n');
  git(branch, ['commit', '-am', 'change src']);
  commitNotes(branch, 'notes\n');
  git(branch, ['branch', 'tipref']);
  git(branch, ['checkout', '-b', 'ahead']);
  commitNotes(branch, 'more notes\n');
  git(branch, ['checkout', 'feature']);
  diverged = join(root, 'diverged');
  git(branch, ['worktree', 'add', diverged, 'docs-only']);
});

test('--base mutates lines an earlier commit on the branch changed, which commit mode at the tip misses', () => {
  const tip = run(branch, ['HEAD']);
  assert.equal(tip.status, 2, tip.out);
  assert.match(tip.out, /changed no mutable src\/ lines/);
  const r = run(branch, ['--base', 'main']);
  assert.equal(r.status, 2, r.out);
  assert.match(r.out, /No node_modules/);
});

test('--base refuses a ref that does not resolve to a commit', () => {
  const r = run(branch, ['--base', 'no-such-ref-xyz']);
  assert.equal(r.status, 2, r.out);
  assert.match(r.out, /no-such-ref-xyz does not resolve/);
  assert.doesNotMatch(r.out, /fatal:/);
});

test('--base refuses a ref that shares no history with HEAD, naming the ref', () => {
  const r = run(branch, ['--base', 'lonely']);
  assert.equal(r.status, 2, r.out);
  assert.match(r.out, /lonely/);
  assert.match(r.out, /merge base/);
  assert.doesNotMatch(r.out, /fatal:|No node_modules/);
});

test('--base refuses a dirty tree, naming HEAD', () => {
  writeFileSync(join(branch, 'untracked.txt'), 'scratch\n');
  try {
    const r = run(branch, ['--base', 'main']);
    assert.equal(r.status, 2, r.out);
    assert.match(r.out, /not clean, so it would not describe HEAD[\s\S]*untracked\.txt/);
  } finally {
    unlinkSync(join(branch, 'untracked.txt'));
  }
});

test('--base refuses a ref whose merge base with HEAD leaves no mutable src/ lines, naming the ref', () => {
  const r = run(branch, ['--base', 'tipref']);
  assert.equal(r.status, 2, r.out);
  assert.match(r.out, /no mutable src\/ lines since its merge base with tipref\./);
});

test('--base diffs from the merge base, not from the ref, so lines the ref changed since are left out', () => {
  const r = run(diverged, ['--base', 'main']);
  assert.equal(r.status, 2, r.out);
  assert.match(r.out, /no mutable src\/ lines since its merge base with main\./);
});

test('--base refuses a ref that is ahead of HEAD, saying the arguments look swapped', () => {
  const r = run(branch, ['--base', 'ahead']);
  assert.equal(r.status, 2, r.out);
  assert.match(r.out, /ahead is ahead of HEAD; check out the branch to measure and pass the branch it forked from\./);
});

test('both diff modes find their lines whatever the user\'s diff.noprefix says', () => {
  const noprefix = { GIT_CONFIG_COUNT: '1', GIT_CONFIG_KEY_0: 'diff.noprefix', GIT_CONFIG_VALUE_0: 'true' };
  const commit = run(work, ['main'], noprefix);
  assert.equal(commit.status, 2, commit.out);
  assert.match(commit.out, /No node_modules/);
  const base = run(branch, ['--base', 'main'], noprefix);
  assert.equal(base.status, 2, base.out);
  assert.match(base.out, /No node_modules/);
});

test('the worker count reaches the config Stryker is started with, and is printed', () => {
  // A stand-in for Stryker that prints the config file it is given.
  const stubbed = join(root, 'stubbed');
  initRepo(stubbed);
  const core = join(stubbed, 'node_modules', '@stryker-mutator', 'core');
  mkdirSync(core, { recursive: true });
  writeFileSync(join(core, 'package.json'), JSON.stringify({ name: '@stryker-mutator/core', bin: { stryker: 'stub.cjs' } }));
  writeFileSync(join(core, 'stub.cjs'),
    "console.log('CONFIG ' + JSON.stringify(JSON.parse(require('fs').readFileSync(process.argv[3], 'utf8'))));\n");
  const start = (args: string[], CI: string) => {
    const r = run(stubbed, args, { CI });
    assert.equal(r.status, 0, r.out);
    const config = /^CONFIG (.*)$/m.exec(r.out);
    assert.ok(config, r.out);
    return { out: r.out, config: JSON.parse(config[1]) };
  };

  const option = start(['--all', '--concurrency', '3'], 'true');
  assert.equal(option.config.concurrency, 3);
  assert.match(option.out, /^workers: 3 \(--concurrency\)$/m);

  const third = Math.max(1, Math.floor(availableParallelism() / 3));
  const local = start(['--all'], '');
  assert.equal(local.config.concurrency, third);
  assert.match(local.out, new RegExp(`^workers: ${third} \\(`, 'm'));

  const ci = start(['--all'], 'true');
  assert.ok(!('concurrency' in ci.config), JSON.stringify(ci.config));
  assert.match(ci.out, /^workers: Stryker's default/m);
});
