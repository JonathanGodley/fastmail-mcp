import { describe, it, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
// The reusable JSON-RPC client, rather than a hand-rolled one: it matches responses
// by JSON-RPC id and settles every failure path, which a fresh client re-bugs.
import { createClient } from '../scripts/mcp-harness.mjs';
import { SERVER_ENTRY, FAKE_API_VALUE, testEnv, assertDistIsCurrent } from './testing/built-server-spawn-helpers.js';

// ---------------------------------------------------------------------------
// 4. A tools/call that carries no `arguments` at all
// ---------------------------------------------------------------------------
//
// MCP makes `arguments` optional, and mcp-harness always sends an object, so this drives the
// raw protocol: a handler that destructures `args` must read an absent value as {} and give
// its own required-parameter error, not a TypeError from destructuring undefined.

describe('a tools/call with no arguments object', () => {
  it('is read as empty arguments, so a required parameter is named', async () => {
    assertDistIsCurrent();
    const env = testEnv();
    env.FASTMAIL_API_TOKEN = FAKE_API_VALUE;

    const child = spawn(process.execPath, [SERVER_ENTRY], { env, stdio: ['pipe', 'pipe', 'pipe'] });
    try {
      const response = await new Promise<any>((resolvePromise, reject) => {
        const timer = setTimeout(() => reject(new Error('no response to tools/call within 15s')), 15_000);
        let buffer = '';
        child.stdout.on('data', (chunk) => {
          buffer += chunk.toString('utf8');
          let newline: number;
          while ((newline = buffer.indexOf('\n')) >= 0) {
            const line = buffer.slice(0, newline).trim();
            buffer = buffer.slice(newline + 1);
            if (!line) continue;
            const message = JSON.parse(line);
            if (message.id === 2) {
              clearTimeout(timer);
              resolvePromise(message);
            }
          }
        });
        child.on('error', reject);
        const send = (message: object) => child.stdin.write(`${JSON.stringify(message)}\n`);
        send({
          jsonrpc: '2.0', id: 1, method: 'initialize',
          params: { protocolVersion: '2024-11-05', capabilities: {}, clientInfo: { name: 'no-args-test', version: '1.0.0' } },
        });
        send({ jsonrpc: '2.0', method: 'notifications/initialized', params: {} });
        send({ jsonrpc: '2.0', id: 2, method: 'tools/call', params: { name: 'mark_email_read' } });
      });

      const text = JSON.stringify(response);
      assert.doesNotMatch(text, /Cannot (destructure|read properties)/, `crashed on absent arguments: ${text}`);
      assert.match(text, /emailId is required/);
    } finally {
      child.kill();
    }
  });
});

// ---------------------------------------------------------------------------
// 5b. The label and bulk tools refuse an id list they cannot read as strings
// ---------------------------------------------------------------------------
//
// The reads sit in index-email-change-calls.ts, whose handler makes its own client and is never
// mutated, so this table is the only guard on them. The base URL is one that cannot resolve,
// so a read that lets a bad value through fails on the network rather than writing anything;
// a plain-HTTP URL cannot stand in, because its refusal comes before the handler runs.

describe('the label and bulk tools read their id lists strictly', () => {
  const SITES: Array<{ tool: string; param: string; base: Record<string, unknown> }> = [
    { tool: 'add_labels', param: 'mailboxes', base: { emailId: 'M1' } },
    { tool: 'remove_labels', param: 'mailboxes', base: { emailId: 'M1' } },
    { tool: 'bulk_mark_read', param: 'emailIds', base: {} },
    { tool: 'bulk_pin', param: 'emailIds', base: {} },
    { tool: 'bulk_move', param: 'emailIds', base: { targetMailbox: 'MB1' } },
    { tool: 'bulk_delete', param: 'emailIds', base: {} },
    { tool: 'bulk_add_labels', param: 'emailIds', base: { mailboxes: ['MB1'] } },
    { tool: 'bulk_add_labels', param: 'mailboxes', base: { emailIds: ['M1'] } },
    { tool: 'bulk_remove_labels', param: 'emailIds', base: { mailboxes: ['MB1'] } },
    { tool: 'bulk_remove_labels', param: 'mailboxes', base: { emailIds: ['M1'] } },
  ];

  let client: ReturnType<typeof createClient>;
  before(async () => {
    assertDistIsCurrent();
    const env = testEnv();
    env.FASTMAIL_API_TOKEN = FAKE_API_VALUE;
    env.FASTMAIL_BASE_URL = 'https://localhost.invalid';
    env.FASTMAIL_ALLOW_UNSAFE_BASE_URL = '1';
    client = createClient({ env });
    await client.init();
  });
  after(() => client?.close());

  async function errorOf(tool: string, args: object): Promise<string> {
    try {
      await client.call(tool, args);
    } catch (e: any) {
      return String(e?.message ?? e);
    }
    assert.fail(`${tool} unexpectedly succeeded`);
  }

  for (const { tool, param, base } of SITES) {
    it(`${tool}.${param}: a null entry is refused by its index`, async () => {
      const message = await errorOf(tool, { ...base, [param]: ['X1', null] });
      assert.match(message, new RegExp(`${param}\\[1\\] must be a string; received null`), message);
    });

    it(`${tool}.${param}: a value that is not a list is refused with its type, not called missing`, async () => {
      const message = await errorOf(tool, { ...base, [param]: 5 });
      assert.match(message, new RegExp(`${param} must be an array of strings .*received number`), message);
    });
  }
});
