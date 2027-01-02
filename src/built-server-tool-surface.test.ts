import { describe, it, before, after } from 'node:test';
import assert from 'node:assert/strict';
// The reusable JSON-RPC client, rather than a hand-rolled one: it matches responses
// by JSON-RPC id and settles every failure path, which a fresh client re-bugs.
import { createClient } from '../scripts/mcp-harness.mjs';
import { MEMO_FIELD_DESC } from './memo.js';
import { FAKE_API_VALUE, testEnv, assertDistIsCurrent } from './testing/built-server-spawn-helpers.js';

// The approval preview's wiring in index.ts (#265). A calendar tool is the vehicle: with no CalDAV
// credentials its lookup fails before any request leaves the process.
describe('approval preview wiring', () => {
  let client: ReturnType<typeof createClient>;

  before(async () => {
    assertDistIsCurrent();
    const env = testEnv();
    env.FASTMAIL_API_TOKEN = FAKE_API_VALUE;
    client = createClient({ env });
    await client.init();
  });
  after(() => client?.close());

  it('answers the hook without being listed as a tool', async () => {
    const { tools } = await client.list() as any;
    assert.ok(tools.length >= 51);
    assert.ok(!tools.some((t: any) => t.name === 'approval_preview'));
    // A declared parameter that starts with a digit would be taken for a preview field.
    const params = tools.flatMap((t: any) => Object.keys(t.inputSchema.properties ?? {}));
    assert.ok(params.length > 100);
    assert.deepEqual(params.filter((p: string) => /^\d/.test(p)), []);
    const result = await client.call('approval_preview', {
      tool: 'mcp__fastmail__delete_calendar_event', input: '{"eventId":"e1"}',
    }) as any;
    const { updatedInput } = JSON.parse(result.content[0].text).hookSpecificOutput;
    assert.deepEqual(Object.keys(updatedInput), ['1_lookup_failed', 'eventId']);
  });

  it('checks preview fields before the tool acts, and acts when they are the lookup-failed line', async () => {
    const forged = { eventId: 'e1', '1_delete': 'nothing important' };
    // The check's own lookup fails first; the tool's version of this error names the settings to set.
    await assert.rejects(client.call('delete_calendar_event', forged), /CalDAV not configured\."/);
    const marked = { eventId: 'e1', '1_lookup_failed': 'Could not look this up, so nothing here says what it affects.' };
    await assert.rejects(client.call('delete_calendar_event', marked), /CalDAV not configured\. Set FASTMAIL_CALDAV_USERNAME/);
  });

  it('looks a task up before delete_task acts', async () => {
    // The check's own error, not the tool's, and not the one a missing lookup gives.
    await assert.rejects(client.call('delete_task', { taskId: 't1', '1_delete': 'nothing important' }), /CalDAV not configured\."/);
    await assert.rejects(client.call('delete_task', { taskId: 't1' }), /CalDAV not configured\. Set FASTMAIL_CALDAV_USERNAME/);
  });

  it('still refuses a numbered field on a tool with no preview', async () => {
    await assert.rejects(client.call('get_email', { emailId: 'e1', '1_to': 'x' }), /Unknown parameter\(s\): \\"1_to\\"/);
  });
});

// The snooze tools run on a web login's cookie, so they must not appear unless asked for.
describe('experimental snooze flag', () => {
  const SNOOZE_NAMES = ['list_snoozed_emails', 'snooze_email', 'unsnooze_email'];

  async function withServer<T>(flag: string | undefined, fn: (client: any) => Promise<T>): Promise<T> {
    assertDistIsCurrent();
    const env = testEnv();
    env.FASTMAIL_API_TOKEN = FAKE_API_VALUE;
    if (flag !== undefined) env.FASTMAIL_EXPERIMENTAL_SNOOZE = flag;
    const client = createClient({ env });
    try {
      await client.init();
      return await fn(client);
    } finally {
      client.close();
    }
  }
  const listed = (client: any) => client.list().then((r: any) => r.tools.map((t: any) => t.name));

  it('hides the snooze tools when the flag is unset or not "1"', async () => {
    for (const flag of [undefined, 'true']) {
      const names: string[] = await withServer(flag, listed);
      assert.ok(names.length >= 51, `tools/list returned only ${names.length} tools`);
      assert.deepEqual(names.filter((n) => SNOOZE_NAMES.includes(n)), [], `flag ${flag}`);
    }
  });

  // Claude Code cuts a description loaded upfront at 4,096 characters.
  it('ends the memo clause within the first 4,096 characters of every read tool\'s description', async () => {
    await withServer('1', async (client) => {
      const { tools } = await client.list();
      for (const name of ['get_email', 'list_emails', 'search_emails', 'get_thread', 'list_snoozed_emails']) {
        const description: string = tools.find((t: any) => t.name === name)?.description ?? '';
        const at = description.indexOf(MEMO_FIELD_DESC);
        assert.ok(at >= 0, `${name} does not carry the memo clause`);
        assert.ok(at + MEMO_FIELD_DESC.length <= 4096, `${name}'s memo clause ends at character ${at + MEMO_FIELD_DESC.length}`);
      }
    });
  });

  it('lists them with the flag, and asks for the cookie when it is missing', async () => {
    await withServer('1', async (client) => {
      const names: string[] = await listed(client);
      assert.deepEqual(names.filter((n) => SNOOZE_NAMES.includes(n)), SNOOZE_NAMES);
      await assert.rejects(client.call('list_snoozed_emails', {}), /FASTMAIL_WEB_COOKIE/);
    });
  });
});

// Claude Code cuts a tool description at 4,096 characters when it loads tools upfront, so a
// rule past that point never reaches the model (#268).
describe('every tool description fits in 4,096 characters', () => {
  it('holds with the snooze tools listed and a long configured zone interpolated', async () => {
    assertDistIsCurrent();
    const env = testEnv();
    env.FASTMAIL_API_TOKEN = FAKE_API_VALUE;
    env.FASTMAIL_EXPERIMENTAL_SNOOZE = '1';
    // The zone label is written into the calendar descriptions, and CI runs in another zone
    // than a developer's machine, so the test fixes the longest label form: an Etc/GMT name
    // is shown with its real offset beside it.
    env.FASTMAIL_TIMEZONE = 'Etc/GMT+10';
    const client = createClient({ env });
    try {
      await client.init();
      const { tools }: any = await client.list();
      assert.ok(tools.some((t: any) => t.name === 'snooze_email'), 'the snooze tools are not listed, so they went unmeasured');
      const over = tools
        .filter((t: any) => t.description.length > 4096)
        .map((t: any) => `${t.name} (${t.description.length})`);
      assert.deepEqual(over, [], `these descriptions run past 4,096 characters: ${over.join(', ')}`);
    } finally {
      client.close();
    }
  });
});
