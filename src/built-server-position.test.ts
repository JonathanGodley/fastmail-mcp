import { describe, it, before } from 'node:test';
import assert from 'node:assert/strict';
// The reusable JSON-RPC client, rather than a hand-rolled one: it matches responses
// by JSON-RPC id and settles every failure path, which a fresh client re-bugs.
import { createClient } from '../scripts/mcp-harness.mjs';
import { listContactsTool, searchContactsTool } from './contacts-handler.js';
import type { ContactsReadClient } from './contacts-handler.js';
import { listCalendarEventsTool } from './calendar-list-handler.js';
import type { CalendarListClient } from './calendar-list-handler.js';
import { listTasksTool } from './task-tools.js';
import type { TaskToolsClient } from './task-tools.js';
import { listEmailsTool, searchEmailsTool } from './email-list-handler.js';
import type { EmailListClient } from './email-list-handler.js';
import type { QueryResult } from './jmap-protocol.js';
import { FAKE_API_VALUE, testEnv, assertDistIsCurrent } from './testing/built-server-spawn-helpers.js';

// ---------------------------------------------------------------------------
// 7. Every tool that declares `position` offers nextPosition (#212)
// ---------------------------------------------------------------------------
//
// The declaring set is read from tools/list, so a tool that gains `position` with no runner
// below fails by name. Each runner renders a stub page in-process. The converse (each paged
// tool declares `position`) is pinned in tool-schema-list-params.test.ts.

// The number of tools that declare `position`, pinned exact so a dropped or added declaration
// trips it. Change it in the same change that pages or unpages a tool.
const DECLARING_COUNT = 6;

// Each page holds 2 of 10 results, so every page below leaves more to fetch.
const POSITIONS = [0, 4];
const TOTAL = 10;

function emailClient(position: number): EmailListClient {
  const page = (): QueryResult => ({ items: [{ id: 'M1' }, { id: 'M2' }], total: TOTAL, position });
  // No item carries $hasmemo, so the memo lookup is never asked for.
  return { getEmails: async () => page(), searchEmails: async () => page(), memoAccess: async () => { throw new Error('unexpected memo lookup'); } };
}

function contactsClient(position: number): ContactsReadClient {
  const page = (): QueryResult => ({ items: [{ id: 'C1' }, { id: 'C2' }], total: TOTAL, position });
  return { getContacts: async () => page(), searchContacts: async () => page() };
}

function calendarClient(position: number): CalendarListClient {
  return {
    getCalendarEvents: async () => ({
      events: [
        { id: 'a@cal.example', url: '/cal/a.ics', title: 'A', start: '2027-03-02T09:00:00Z' },
        { id: 'b@cal.example', url: '/cal/b.ics', title: 'B', start: '2027-03-03T09:00:00Z' },
      ],
      total: TOTAL,
      position,
    }),
  };
}

/** Pages its own rows, so it gives all of them. */
function tasksClient(): TaskToolsClient {
  const list = { name: 'Reminders', url: 'https://cal.example/reminders/' };
  const tasks = Array.from({ length: TOTAL }, (_, i) => ({ list, url: `${list.url}${i}.ics` }));
  return { readTasks: async () => ({ lists: [list], tasks }) } as Partial<TaskToolsClient> as TaskToolsClient;
}

type Runner = (position: number) => Promise<string>;

const emailRunners = (run: typeof listEmailsTool): Record<string, Runner> => ({
  simplified: async (position) => (await run({ position }, 2, emailClient(position)))[0].text,
  raw: async (position) => (await run({ position, raw: true }, 2, emailClient(position)))[0].text,
});

const contactRunners = (run: typeof listContactsTool): Record<string, Runner> => ({
  simplified: async (position) => (await run({ query: 'q', position }, 2, contactsClient(position)))[0].text,
  raw: async (position) => (await run({ query: 'q', position, raw: true }, 2, contactsClient(position)))[0].text,
});

const RUNNERS: Record<string, Record<string, Runner>> = {
  list_emails: emailRunners(listEmailsTool),
  search_emails: emailRunners(searchEmailsTool),
  list_contacts: contactRunners(listContactsTool),
  search_contacts: contactRunners(searchContactsTool),
  list_calendar_events: {
    default: async (position) => (await listCalendarEventsTool({ position }, 2, calendarClient(position)))[0].text,
  },
  list_tasks: { default: async (position) => (await listTasksTool({ position }, 2, tasksClient()))[0].text },
};

describe('every tool that declares position offers nextPosition (#212)', () => {
  let declaring: string[] = [];
  let bootError: unknown;

  // Stored and asserted in the first test, as in the #98 block.
  before(async () => {
    assertDistIsCurrent();
    const env = testEnv();
    env.FASTMAIL_API_TOKEN = FAKE_API_VALUE;

    try {
      const client = createClient({ env });
      try {
        await client.init();
        const result: any = await client.list();
        declaring = result.tools
          .filter((t: any) => Object.hasOwn(t.inputSchema?.properties ?? {}, 'position'))
          .map((t: any) => t.name);
      } finally {
        client.close();
      }
    } catch (err) {
      bootError = err;
    }
  });

  it(`reads ${DECLARING_COUNT} position-declaring tools from the built server`, () => {
    assert.equal(bootError, undefined, `the built server failed to boot or answer tools/list: ${bootError}`);
    assert.equal(
      declaring.length,
      DECLARING_COUNT,
      `found ${declaring.length} tools declaring position (expected ${DECLARING_COUNT}): ${declaring.join(', ')}`,
    );
  });

  it('has a runner for every declaring tool, and each offers nextPosition', async () => {
    const failures: string[] = [];
    for (const tool of declaring) {
      const runners = RUNNERS[tool];
      if (!runners) {
        failures.push(`${tool}: declares position but has no runner in built-server-position.test.ts`);
        continue;
      }
      for (const [label, run] of Object.entries(runners)) {
        for (const position of POSITIONS) {
          const text = await run(position);
          if (!text.includes(`nextPosition: ${position + 2}`)) {
            failures.push(`${tool} (${label}, position ${position}): no nextPosition in "${text.split('\n')[0]}"`);
          }
        }
      }
    }
    assert.deepEqual(failures, []);
  });

  it('has no runner for a tool that no longer declares position', () => {
    assert.deepEqual(Object.keys(RUNNERS).filter((tool) => !declaring.includes(tool)), []);
  });
});
