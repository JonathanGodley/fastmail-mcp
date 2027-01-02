import { describe, it, before } from 'node:test';
import assert from 'node:assert/strict';
// The reusable JSON-RPC client, rather than a hand-rolled one: it matches responses
// by JSON-RPC id and settles every failure path, which a fresh client re-bugs.
import { createClient } from '../scripts/mcp-harness.mjs';
import { FAKE_API_VALUE, testEnv, assertDistIsCurrent } from './testing/built-server-spawn-helpers.js';
import { arrayItems } from './testing/built-server-schema-helpers.js';

// ---------------------------------------------------------------------------
// 1b-bis. The calendar tools advertise `transparency` (#194)
// ---------------------------------------------------------------------------
//
// A parameter the handler threads but the schema never declares is rejected by a validating
// client before any handler runs, and the caldav-client tests, which call the client
// directly, cannot tell that apart from a wired-up parameter. This is the one assertion that
// spans the `TOOLS` literal, the build, and the real process's tools/list response.

describe('the calendar write tools advertise transparency with its closed value set', () => {
  before(() => assertDistIsCurrent());

  // Both tools off ONE listing: the fact under test is that each declares the parameter, and
  // spawning the server twice to learn it would double the cost for nothing.
  async function listedTools(): Promise<any[]> {
    const env = testEnv();
    env.FASTMAIL_API_TOKEN = FAKE_API_VALUE;

    const client = createClient({ env });
    try {
      await client.init();
      const result: any = await client.list();
      return result.tools;
    } finally {
      client.close();
    }
  }

  it('declares transparency as a string enumerating exactly busy and free, on both tools', async () => {
    const tools = await listedTools();
    // Enumerated, not sampled: the claim is about the pair of tools that write an event, and
    // a parameter on only one of them is the failure this exists to catch.
    for (const name of ['create_calendar_event', 'update_calendar_event']) {
      const tool = tools.find((t: any) => t.name === name);
      assert.ok(tool, `${name} is not in tools/list`);
      const declared = tool.inputSchema.properties.transparency;
      assert.ok(declared, `${name} does not advertise transparency, so a validating client cannot send it`);
      assert.equal(declared.type, 'string', name);
      // The caller vocabulary, and nothing else. `OPAQUE`/`TRANSPARENT` are the iCalendar
      // spellings and stay inside caldav-transparency.ts; finding either here would mean the storage
      // format had reached the tool surface.
      assert.deepEqual(declared.enum, ['busy', 'free'], name);
    }
  });

  it('lists every clearable field on update_calendar_event', async () => {
    // The enum is what turns a bad field name into an error naming the valid ones, so a
    // missing entry here refuses a documented call rather than silently ignoring it.
    const tools = await listedTools();
    const update = tools.find((t: any) => t.name === 'update_calendar_event');
    assert.deepEqual(arrayItems(update.inputSchema.properties.clearFields).enum, [
      'description', 'location', 'transparency', 'recurrenceRule',
    ]);
  });
});

// ---------------------------------------------------------------------------
// 1b-ter. The calendar tools advertise `reminders` and say what breaks silently (#200)
// ---------------------------------------------------------------------------
//
// Each pinned sentence is a rule whose breach succeeds: a reminder with no `when` is before the
// start, a create with no list takes the calendar's defaults, and a change to a
// default-following event fixes its reminders for good.

describe('the calendar write tools advertise reminders with their silent-failure rules', () => {
  before(() => assertDistIsCurrent());

  let tools: any[];
  before(async () => {
    const env = testEnv();
    env.FASTMAIL_API_TOKEN = FAKE_API_VALUE;
    const client = createClient({ env });
    try {
      await client.init();
      tools = ((await client.list()) as any).tools;
    } finally {
      client.close();
    }
  });

  const property = (tool: string, name: string) => tools.find((t: any) => t.name === tool)?.inputSchema.properties[name];
  const declaredTrigger = (tool: string): string => property(tool, 'reminders').items.properties.trigger.description;

  for (const name of ['create_calendar_event', 'update_calendar_event']) {
    it(`${name} declares reminders as a lenient list of the timed and all-day forms, none of whose keys is required`, () => {
      const declared = property(name, 'reminders');
      assert.ok(declared, `${name} does not advertise reminders, so a validating client cannot send it`);
      assert.deepEqual(declared.type, ['array', 'string']);
      assert.deepEqual(Object.keys(declared.items.properties), ['amount', 'unit', 'when', 'daysBefore', 'at', 'action', 'relativeTo', 'unsupported', 'trigger']);
      assert.deepEqual(declared.items.properties.amount.type, ['integer', 'string']);
      assert.deepEqual(declared.items.properties.daysBefore.type, ['integer', 'string']);
      assert.deepEqual(declared.items.properties.unit.enum, ['minutes', 'hours', 'days', 'weeks']);
      assert.deepEqual(declared.items.properties.when.enum, ['before', 'after']);
      assert.deepEqual(declared.items.properties.action.enum, ['display', 'email']);
      assert.equal(declared.items.required, undefined);
    });

    it(`${name} says a reminder with no \`when\` is before the start, which form each event takes, and that email is server-sent`, () => {
      const { description } = property(name, 'reminders');
      assert.match(description, /On a timed event each is \{ amount, unit, when\? \}: \{ amount: 30, unit: "minutes" \} is 30 minutes before the start/i);
      assert.match(description, /\{ amount: 1, unit: "days" \} or 24 hours the same clock time the day before/);
      assert.match(description, /\{ amount: 10, unit: "minutes", when: "after" \} 10 minutes after it/);
      assert.match(description, /adding `relativeTo: "end"` to that one makes it 10 minutes after the end/);
      assert.match(description, /On an all-day event each is \{ daysBefore, at \}, both required: \{ daysBefore: 1, at: "09:00" \} is 9am the day before/i);
      assert.match(description, /The form for the other kind of event is refused\./);
      assert.match(description, /the server emails this account at that time, with no send_draft call/);
      assert.match(declaredTrigger(name), /It cannot set a reminder/);
    });
  }

  it('create says that leaving reminders out takes the calendar\'s defaults, on the parameter and the tool', () => {
    assert.match(property('create_calendar_event', 'reminders').description, /Omitted, the event follows its calendar's default reminders, if the calendar has any/);
    assert.match(tools.find((t: any) => t.name === 'create_calendar_event').description, /With no `reminders`, the event follows its calendar's default reminders/);
  });

  it('update says the list is whole, what a removal needs, and that a change ends the defaults', () => {
    const { description } = property('update_calendar_event', 'reminders');
    assert.match(description, /The whole list: a stored reminder left out is removed, which is refused unless replaceReminders is true/);
    assert.match(description, /Any change to an event that follows its calendar's defaults ends that/);
    assert.match(description, /nothing else here puts it back/);
    assert.deepEqual(property('update_calendar_event', 'replaceReminders').type, ['boolean', 'string']);
  });

  it('get_calendar_event says what the two marks on a reminder mean', () => {
    const { description } = tools.find((t: any) => t.name === 'get_calendar_event');
    assert.match(description, /`default: true` marks one the calendar's default reminders supply/);
    assert.match(description, /`unsupported: true` one this server cannot write, shown with its stored `trigger`/);
    assert.match(description, /\{ amount, unit, when \} timed and \{ daysBefore, at \} all-day/);
  });
});

// ---------------------------------------------------------------------------
// 5. update_calendar_event refuses a clearFields it cannot read as a list
// ---------------------------------------------------------------------------
//
// The read sits in index-calendar-calls.ts, whose handler makes its own client. The refusal
// comes before the CalDAV configuration check, so an unconfigured server is enough.

describe('update_calendar_event clearFields', () => {
  for (const clearFields of [{ location: true }, 42, false]) {
    it(`refuses a clearFields of ${JSON.stringify(clearFields)} rather than ignoring it`, async () => {
      assertDistIsCurrent();
      const env = testEnv();
      env.FASTMAIL_API_TOKEN = FAKE_API_VALUE;
      const client = createClient({ env });
      try {
        await client.init();
        await assert.rejects(
          client.call('update_calendar_event', { eventId: 'evt-1', title: 'x', clearFields }),
          (e: any) => /clearFields must be an array of strings/.test(String(e?.message)),
        );
      } finally {
        client.close();
      }
    });
  }

  it('refuses a call whose only field is an empty recurrenceRule as one with nothing to update', async () => {
    assertDistIsCurrent();
    const env = testEnv();
    env.FASTMAIL_API_TOKEN = FAKE_API_VALUE;
    const client = createClient({ env });
    try {
      await client.init();
      for (const recurrenceRule of ['', '  ']) {
        await assert.rejects(
          client.call('update_calendar_event', { eventId: 'evt-1', recurrenceRule }),
          (e: any) => /At least one field to update must be provided/.test(String(e?.message)),
        );
      }
    } finally {
      client.close();
    }
  });
});
