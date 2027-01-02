import { describe, it, before } from 'node:test';
import assert from 'node:assert/strict';
import { spawn, spawnSync } from 'node:child_process';
import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
// The reusable JSON-RPC client, rather than a hand-rolled one: it matches responses
// by JSON-RPC id and settles every failure path, which a fresh client re-bugs.
import { createClient } from '../scripts/mcp-harness.mjs';
import { SERVER_ENTRY, FAKE_API_VALUE, freshHome, testEnv, assertDistIsCurrent } from './testing/built-server-spawn-helpers.js';

// ---------------------------------------------------------------------------
// 1b. The capability flag as the real process parses it
// ---------------------------------------------------------------------------
//
// FASTMAIL_ALLOW_BLOB_ATTACH opens a send capability, so its parse is a security property:
// under a truthy-string test, "false" would enable it. The flag is resolved at module load,
// before any exported function is called, so the check spawns the built server and reads
// the clause it advertises in tools/list, derived from the same value the handlers use.

describe('FASTMAIL_ALLOW_BLOB_ATTACH is parsed strictly', () => {
  before(() => assertDistIsCurrent());

  // The advertised attachments description of draft_email, from a server started with the
  // given flag value. Every FASTMAIL_* name is stripped from the child environment first, so
  // an ambient setting cannot be what the assertion sees.
  async function attachmentsClause(value: string | undefined): Promise<string> {
    const env = testEnv();
    env.FASTMAIL_API_TOKEN = FAKE_API_VALUE;
    if (value !== undefined) env.FASTMAIL_ALLOW_BLOB_ATTACH = value;

    const client = createClient({ env });
    try {
      await client.init();
      const result: any = await client.list();
      const tool = result.tools.find((t: any) => t.name === 'draft_email');
      return String(tool.inputSchema.properties.attachments.description);
    } finally {
      client.close();
    }
  }

  it('treats "false" as disabled — the parse this strictness exists for', async () => {
    const clause = await attachmentsClause('false');
    assert.match(clause, /blobId and emailId\+attachmentId are disabled until FASTMAIL_ALLOW_BLOB_ATTACH=true/);
  });

  it('leaves the capability off when the variable is unset', async () => {
    const clause = await attachmentsClause(undefined);
    assert.match(clause, /disabled until FASTMAIL_ALLOW_BLOB_ATTACH=true/);
  });

  it('enables it on "true" and on "1"', async () => {
    for (const value of ['true', '1']) {
      const clause = await attachmentsClause(value);
      assert.match(clause, /blobId and emailId\+attachmentId are enabled/, `value ${value} did not enable it`);
    }
  });

  // The values an operator reaching for "on" actually types. They fail CLOSED on purpose, so
  // accepting more spellings has to be a deliberate edit here, and cannot arrive by accident
  // and drag "FALSE"/"False" in with it.
  it('leaves every other spelling disabled, including the ones that look like yes', async () => {
    for (const value of ['TRUE', 'True', 'yes', 'on', '0', '2', ' ', '']) {
      const clause = await attachmentsClause(value);
      assert.match(
        clause,
        /blobId and emailId\+attachmentId are disabled until FASTMAIL_ALLOW_BLOB_ATTACH=true/,
        `value ${JSON.stringify(value)} unexpectedly enabled the capability`,
      );
    }
  });
});

// ---------------------------------------------------------------------------
// 1c. FASTMAIL_TIMEZONE refuses to start the real process (#157 amendment)
// ---------------------------------------------------------------------------
//
// coerce.test.ts covers resolveConfiguredTimezone's throw; this proves runServer() really
// calls process.exit(1) with the message on stderr rather than starting in the wrong zone.
// Importing src/index.ts would run runServer() for real and open a stdio transport, so only
// a spawned process can prove that wiring.

describe('an unusable FASTMAIL_TIMEZONE refuses to start the built server', () => {
  before(() => assertDistIsCurrent());

  // No FASTMAIL_API_TOKEN in either env helper below: the timezone gate runs before any
  // credential is needed, so a startup failure here must not be mistaken for a missing-token
  // failure.
  function envWithTimezone(value: string | undefined): Record<string, string> {
    const env = testEnv();
    if (value !== undefined) env.FASTMAIL_TIMEZONE = value;
    return env;
  }

  function spawnWithTimezone(value: string | undefined) {
    // A rejected config exits on its own almost immediately, so spawnSync (blocking until
    // exit) is safe here — unlike the "starts normally" cases below, which never exit by
    // themselves.
    return spawnSync(process.execPath, [SERVER_ENTRY], { encoding: 'utf8', env: envWithTimezone(value), timeout: 10_000 });
  }

  it('exits non-zero and names the value and the rule for a shorthand configured zone', () => {
    const result = spawnWithTimezone('EST');
    assert.equal(result.status, 1, `expected exit 1, got ${result.status}; stderr: ${result.stderr}`);
    assert.match(result.stderr, /FASTMAIL_TIMEZONE is set to "EST"/);
    assert.match(result.stderr, /"EST" resolves to a fixed-offset zone with no daylight saving, not US Eastern/);
    assert.doesNotMatch(result.stdout, /running on stdio/);
  });

  it('exits non-zero for an offset-shaped configured zone', () => {
    const result = spawnWithTimezone('+10:00');
    assert.equal(result.status, 1, `expected exit 1, got ${result.status}; stderr: ${result.stderr}`);
    assert.match(result.stderr, /FASTMAIL_TIMEZONE is set to "\+10:00"/);
  });

  it('exits non-zero for an unresolvable configured zone', () => {
    const result = spawnWithTimezone('Not/AZone');
    assert.equal(result.status, 1, `expected exit 1, got ${result.status}; stderr: ${result.stderr}`);
    assert.match(result.stderr, /FASTMAIL_TIMEZONE is set to "Not\/AZone"/);
    assert.match(result.stderr, /is not a time zone this server can resolve/);
  });

  // A server that starts successfully never exits on its own, so spawnSync would hang until
  // its timeout. These spawn asynchronously, wait for the "running on stdio" line on stderr
  // (or a timeout), then kill the process.
  function spawnAndCaptureStartupLine(env: Record<string, string>): Promise<{ stderr: string; exited: boolean }> {
    return new Promise((resolve) => {
      const child = spawn(process.execPath, [SERVER_ENTRY], { env });
      let stderr = '';
      let settled = false;
      child.stderr.setEncoding('utf8');
      child.stderr.on('data', (chunk) => {
        stderr += chunk;
        if (!settled && /running on stdio/.test(stderr)) {
          settled = true;
          clearTimeout(timer);
          child.kill();
          resolve({ stderr, exited: false });
        }
      });
      child.on('exit', () => {
        if (!settled) {
          settled = true;
          clearTimeout(timer);
          resolve({ stderr, exited: true });
        }
      });
      const timer = setTimeout(() => {
        if (!settled) {
          settled = true;
          child.kill();
          resolve({ stderr, exited: false });
        }
      }, 5_000);
    });
  }

  it('starts normally with a valid configured zone', async () => {
    const { stderr, exited } = await spawnAndCaptureStartupLine(envWithTimezone('Australia/Sydney'));
    assert.match(stderr, /running on stdio/, `server did not report starting; exited early: ${exited}; stderr: ${stderr}`);
  });

  it('starts normally with FASTMAIL_TIMEZONE unset (host zone)', async () => {
    const { stderr, exited } = await spawnAndCaptureStartupLine(envWithTimezone(undefined));
    assert.match(stderr, /running on stdio/, `server did not report starting; exited early: ${exited}; stderr: ${stderr}`);
  });

  it('advertises in the calendar tool descriptions the zone it runs with, for a leading-slash configured zone', async () => {
    // Chosen to differ from the host zone, which is what a description that ignored the
    // configured value would fall back to.
    const host = Intl.DateTimeFormat().resolvedOptions().timeZone;
    const zone = host === 'Pacific/Auckland' ? 'America/New_York' : 'Pacific/Auckland';
    const env = envWithTimezone(`/${zone}`);
    env.FASTMAIL_API_TOKEN = FAKE_API_VALUE;
    const client = createClient({ env });
    try {
      await client.init();
      const result: any = await client.list();
      const create = result.tools.find((t: any) => t.name === 'create_calendar_event');
      const described = String(create.inputSchema.properties.timeZone.description);
      assert.ok(described.includes(`configured zone (${zone})`), `expected ${zone} in: ${described.slice(0, 200)}`);
    } finally {
      client.close();
    }
  });
});

// ---------------------------------------------------------------------------
// 6. ~/.fastmail-mcp/.env, read by the real process
// ---------------------------------------------------------------------------
//
// An unusable FASTMAIL_TIMEZONE in the file is the observable: the server refuses to start
// and names the value only if it read the file, and needs no credential or network to do so.

describe('the home .env file', () => {
  before(() => assertDistIsCurrent());

  const BAD_ZONE_FILE = 'FASTMAIL_TIMEZONE=Not/AZone\n';

  function homeWithEnvFile(content: string): string {
    const home = freshHome();
    mkdirSync(join(home, '.fastmail-mcp'));
    writeFileSync(join(home, '.fastmail-mcp', '.env'), content);
    return home;
  }

  // Empty stdin: a server that starts reads EOF and exits 0 on its own, so this never hangs.
  function runServer(env: Record<string, string>) {
    return spawnSync(process.execPath, [SERVER_ENTRY], { encoding: 'utf8', env, input: '', timeout: 10_000 });
  }

  it('is read from the home the server runs with', () => {
    const result = runServer(testEnv(homeWithEnvFile(BAD_ZONE_FILE)));
    assert.equal(result.status, 1, `expected exit 1, got ${result.status}; stderr: ${result.stderr}`);
    assert.match(result.stderr, /FASTMAIL_TIMEZONE is set to "Not\/AZone"/);
  });

  it('is not read from any other home', () => {
    homeWithEnvFile(BAD_ZONE_FILE);
    const result = runServer(testEnv());
    assert.equal(result.status, 0, `expected exit 0, got ${result.status}; stderr: ${result.stderr}`);
    assert.match(result.stderr, /running on stdio/);
  });

  it('never overrides a variable the environment sets, even to an empty string', () => {
    for (const value of ['Australia/Sydney', '']) {
      const env = testEnv(homeWithEnvFile(BAD_ZONE_FILE));
      env.FASTMAIL_TIMEZONE = value;
      const result = runServer(env);
      assert.equal(result.status, 0, `FASTMAIL_TIMEZONE=${JSON.stringify(value)}: exit ${result.status}; stderr: ${result.stderr}`);
    }
  });

  it('stops the server with one stderr line naming the path when it cannot be loaded', () => {
    const home = freshHome();
    const path = join(home, '.fastmail-mcp', '.env');
    mkdirSync(path, { recursive: true });
    const result = runServer(testEnv(home));
    assert.equal(result.status, 1, `expected exit 1, got ${result.status}; stderr: ${result.stderr}`);
    const lines = result.stderr.trim().split(/\r?\n/);
    assert.equal(lines.length, 1, `expected one line, got: ${result.stderr}`);
    assert.equal(lines[0], `Fastmail MCP server failed to start: ${path} is a directory, not a file`);
  });

  it('is kept from a harness client unless it asks for the home its env names', async () => {
    const env = testEnv(homeWithEnvFile(BAD_ZONE_FILE));

    const isolated = createClient({ env });
    try {
      await isolated.init();
    } finally {
      isolated.close();
    }

    const inheriting = createClient({ env, inheritHome: true });
    try {
      await assert.rejects(inheriting.init(), /server exited/);
    } finally {
      inheriting.close();
    }
  });
});
