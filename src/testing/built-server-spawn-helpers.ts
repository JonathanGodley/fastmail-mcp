// Setup shared by the built-server-*.test.ts files, which spawn the built server (dist/index.js):
// where it is, the environment each spawn gets, and the check that the build is current.
// Test-only, and in src/testing/ for the reasons given in mock-calls.ts.

import { after } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, readdirSync, rmSync, statSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const SRC_DIR = join(dirname(fileURLToPath(import.meta.url)), '..');
export const REPO_ROOT = join(SRC_DIR, '..');
export const SERVER_ENTRY = join(REPO_ROOT, 'dist', 'index.js');

// A synthetic API credential, registered for redaction when the server reads it.
export const FAKE_API_VALUE = 'probe-value-not-a-real-credential';

// Each spawned server gets an empty home of its own, so the ~/.fastmail-mcp/.env of the
// machine running the tests is never read.
const HOMES_ROOT = mkdtempSync(join(tmpdir(), 'fastmail-mcp-test-homes-'));
after(() => rmSync(HOMES_ROOT, { recursive: true, force: true, maxRetries: 3 }));

export function freshHome(): string {
  return mkdtempSync(join(HOMES_ROOT, 'home-'));
}

// The ambient environment minus every FASTMAIL_* name, so a developer's real settings can
// never be the thing under test, with HOME and USERPROFILE at `home`.
export function testEnv(home: string = freshHome()): Record<string, string> {
  const env: Record<string, string> = {};
  for (const [k, v] of Object.entries(process.env)) {
    if (v !== undefined && !/fastmail/i.test(k)) env[k] = v;
  }
  env.HOME = home;
  env.USERPROFILE = home;
  return env;
}

// `npm test`'s `pretest` builds first, but `tsx --test src/built-server-*.test.ts` run
// directly skips it, and a stale dist/ would then pass these tests using the previous
// build's code. So refuse to run against a stale artifact. It throws inside before() hooks,
// so a stale dist reports those suites as CANCELLED, not failed.
export function assertDistIsCurrent(): void {
  let built: number;
  try {
    built = statSync(SERVER_ENTRY).mtimeMs;
  } catch {
    assert.fail(`${SERVER_ENTRY} does not exist. Run "npm run build" before npm test.`);
  }
  const newest = readdirSync(SRC_DIR)
    .filter((f) => f.endsWith('.ts') && !f.endsWith('.test.ts'))
    .map((f) => ({ f, m: statSync(join(SRC_DIR, f)).mtimeMs }))
    .reduce((a, b) => (b.m > a.m ? b : a));
  assert.ok(
    built >= newest.m,
    `dist/index.js is older than src/${newest.f}. These tests assert against the built ` +
      `server, so a stale dist would report a pass for code that is not running. ` +
      `Run "npm run build".`,
  );
}
