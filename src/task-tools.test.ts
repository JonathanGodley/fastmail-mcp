// The task tool handlers over a stub client (#197). The stored record is the task-record-*.test.ts
// files', and the client's own calls are in caldav-tasks.test.ts and caldav-wire-tasks.test.ts.

import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { SeriesWriteError, seriesWriteErrorResult } from './caldav-record-write.js';
import type { TaskList, TaskRecord } from './caldav-task-records.js';
import { InvalidInputError, resolveUsableTimezone } from './coerce.js';
import type { ToolContent } from './contacts-handler.js';
import { getDefaultTimezone } from './email-formatter.js';
import { readTask } from './task-record.js';
import type { TaskClock, TaskRow } from './task-record.js';
import {
  completeTaskTool, createTaskListTool, createTaskTool, deleteTaskTool, listTaskListsTool, listTasksTool, updateTaskTool,
} from './task-tools.js';
import type { TaskToolsClient } from './task-tools.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';

const CLOCK: TaskClock = { now: Date.UTC(2036, 0, 20, 1, 2, 3), configuredZone: 'Australia/Sydney' };
const LIST: TaskList = { name: 'Reminders', url: 'https://caldav.example.invalid/reminders/' };
const BROKEN = ['https://caldav.example.invalid/lost/'];
const BROKEN_NOTE = /\n\nNote: a collection in the account failed to list: "https:\/\/caldav\.example\.invalid\/lost\/"/;

const record = (uid: string, ...lines: string[]) => [
  'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VTODO', `UID:${uid}`, ...lines, 'END:VTODO', 'END:VCALENDAR', '',
].join('\r\n');
const OPEN = 'STATUS:NEEDS-ACTION';
const DONE = ['STATUS:COMPLETED', 'COMPLETED:20360102T030405Z', 'PERCENT-COMPLETE:100'];
const both = (value: string) => [`DTSTART${value}`, `DUE${value}`];
const MONDAY = both(';TZID=Australia/Sydney:20360121T090000');

const MILK = record('milk', 'SUMMARY:Milk', OPEN);
const BINS = record('bins', 'SUMMARY:Bins', ...MONDAY, 'RRULE:FREQ=WEEKLY;COUNT=3', OPEN);
const TAX = record('tax', 'SUMMARY:Tax', ...both(';VALUE=DATE:20360110'), ...DONE);
const FOREIGN = record('foreign', 'SUMMARY:Call Sam', 'DUE:20360105T000000Z', OPEN);
const DAMAGED = 'BEGIN:VCALENDAR\r\nBEGIN:VTODO\r\nUID:damaged\r\n';

const at = (name: string, data?: string): TaskRecord => ({ list: LIST, url: `${LIST.url}${name}.ics`, version: '"v1"', ...(data !== undefined && { data }) });

interface Stub { lists?: TaskList[]; tasks?: TaskRecord[]; brokenCollections?: string[]; replace?: () => Promise<void> }

function stub({ lists = [LIST], tasks = [], brokenCollections, replace = async () => {} }: Stub = {}) {
  return {
    listTaskLists: mock.fn(async () => ({ lists, brokenCollections })),
    resolveTaskList: mock.fn(async (_id: unknown) => ({ list: LIST, brokenCollections })),
    createTaskList: mock.fn(async (name: unknown) => ({ list: { name: String(name), url: `${LIST.url}new/` }, brokenCollections })),
    readTasks: mock.fn(async (_id?: unknown) => ({ lists, tasks, brokenCollections })),
    findTask: mock.fn(async (_id: unknown) => ({ task: tasks[0], brokenCollections })),
    createTask: mock.fn(async (_list: TaskList, uid: string, _data: string) => ({ url: `${LIST.url}${uid}.ics` })),
    replaceTask: mock.fn(async (_task: TaskRecord, _data: string) => replace()),
    deleteTask: mock.fn(async (task: TaskRecord) => ({ previousICalendar: task.data! })),
  } satisfies TaskToolsClient;
}
type StubClient = ReturnType<typeof stub>;

function parsed(content: ToolContent): { value: any; notes: string } {
  assert.deepEqual(content.map(({ type }) => type), ['text']);
  const [json, ...notes] = content[0].text.split('\n\n');
  return { value: JSON.parse(json), notes: notes.join('\n\n') };
}
function listed(content: ToolContent): { summary: string; rows: any[]; notes: string } {
  assert.deepEqual(content.map(({ type }) => type), ['text']);
  const [summary, ...rest] = content[0].text.split('\n');
  const [json, ...notes] = rest.join('\n').split('\n\n');
  return { summary, rows: JSON.parse(json), notes: notes.join('\n\n') };
}
const written = (client: StubClient) => client.replaceTask.mock.calls.map(c => c.arguments[1]);
const rowOf = (data: string) => (readTask(data) as { row: object }).row;

describe('list_task_lists and create_task_list (#197)', () => {
  it('gives each list\'s name and url', async () => {
    assert.deepEqual(parsed(await listTaskListsTool(stub())), { value: [LIST], notes: '' });
  });

  it('with none, is empty and names create_task_list', async () => {
    assert.deepEqual(parsed(await listTaskListsTool(stub({ lists: [] }))), { value: [], notes: 'Note: no task list was found. create_task_list makes one.' });
  });

  it('gives a new list as the server shows it, and refuses a missing name', async () => {
    const client = stub();
    assert.deepEqual(parsed(await createTaskListTool({ name: 'Garden' }, client)).value, { name: 'Garden', url: `${LIST.url}new/` });
    for (const args of [undefined, {}, { name: null }]) await assert.rejects(createTaskListTool(args, client), /^InvalidInputError: name is required; pass a name for the task list\.$/);
    assert.equal(client.createTaskList.mock.callCount(), 1);
  });
});

describe('list_tasks (#197)', () => {
  const tasks = [at('milk', MILK), at('damaged', DAMAGED), at('tax', TAX), at('bins', BINS), at('foreign', FOREIGN), at('empty')];
  const list = async (args: object, limit = 50, from: Stub = { tasks }) => listed(await listTasksTool(args, limit, stub(from), CLOCK));
  const names = ({ rows }: { rows: any[] }) => rows.map(row => row.title ?? row.unreadable);

  it('shows what is open, soonest due first, an out-of-shape or unreadable one among them', async () => {
    const { summary, rows, notes } = await list({});
    assert.equal(summary, 'Showing 5 of 5 results.');
    assert.equal(notes, '');
    assert.deepEqual(rows.slice(0, 2), [
      { id: 'foreign', title: 'Call Sam', due: '2036-01-05T00:00:00Z', status: 'open', outOfShape: 'its due is a time in UTC, with no time zone named', url: `${LIST.url}foreign.ics`, list: 'Reminders' },
      { id: 'bins', title: 'Bins', due: '2036-01-21T09:00:00', timeZone: 'Australia/Sydney', recurrenceRule: { frequency: 'weekly', count: 3 }, status: 'open', url: `${LIST.url}bins.ics`, list: 'Reminders' },
    ]);
    assert.deepEqual([...rows.slice(2)].sort((a, b) => a.url.localeCompare(b.url)), [
      { unreadable: 'its record is damaged', url: `${LIST.url}damaged.ics`, list: 'Reminders' },
      { unreadable: 'the server gave no record for it', url: `${LIST.url}empty.ics`, list: 'Reminders' },
      { id: 'milk', title: 'Milk', status: 'open', url: `${LIST.url}milk.ics`, list: 'Reminders' },
    ]);
  });

  it('shows the completed ones, or all, when asked', async () => {
    const { rows } = await list({ status: 'completed' });
    assert.deepEqual(rows, [{ id: 'tax', title: 'Tax', due: '2036-01-10', status: 'completed', completedAt: '2036-01-02T03:04:05Z', url: `${LIST.url}tax.ics`, list: 'Reminders' }]);
    assert.equal((await list({ status: 'all' })).rows.length, 6);
    assert.deepEqual(names(await list({ status: 'open' })), names(await list({ status: null })));
  });

  it('refuses another status before the read', async () => {
    const client = stub();
    for (const status of ['done', '', 5]) await assert.rejects(listTasksTool({ status }, 50, client, CLOCK), /^InvalidInputError: status must be "open", "completed" or "all"/);
    await assert.rejects(listTasksTool({ position: -1 }, 50, client, CLOCK), InvalidInputError);
    assert.equal(client.readTasks.mock.callCount(), 0);
  });

  it('pages through one order', async () => {
    const first = await list({}, 2);
    assert.match(first.summary, /^Showing 2 of 5 results\. nextPosition: 2 /);
    const rest = [first, await list({ position: 2 }, 2), await list({ position: '4' }, 2)];
    assert.deepEqual(rest.flatMap(names), names(await list({})));
    assert.equal(rest[2].summary, 'Showing 1 of 5 results from position 4.');
  });

  it('passes the listId on as given, so that the client refuses an empty one', async () => {
    const client = stub();
    await listTasksTool({ listId: '' }, 50, client, CLOCK);
    await listTasksTool(undefined, 50, client, CLOCK);
    assert.deepEqual(client.readTasks.mock.calls.map(c => c.arguments), [[''], [undefined]]);
  });

  it('with no list, is empty and names create_task_list; a list with no task has no such note', async () => {
    assert.deepEqual(await list({}, 50, { lists: [] }), { summary: 'Showing 0 of 0 results.', rows: [], notes: 'Note: no task list was found. create_task_list makes one.' });
    assert.equal((await list({}, 50, {})).notes, '');
  });
});

describe('create_task (#197)', () => {
  it('stores the task under a new id, and gives the id and url', async () => {
    const client = stub();
    const args = { listId: 'Reminders', title: 'Bins', due: '2036-01-21T09:00:00', notes: 'Green one', recurrenceRule: { frequency: 'weekly' } };
    const { value } = parsed(await createTaskTool(args, client, CLOCK));
    const [list, id, data] = client.createTask.mock.calls[0].arguments;
    assert.deepEqual([client.resolveTaskList.mock.calls[0].arguments, list], [['Reminders'], LIST]);
    assert.match(id, /@fastmail-mcp$/);
    assert.deepEqual(value, { id, url: `${LIST.url}${id}.ics` });
    assert.deepEqual(rowOf(data), { id, title: 'Bins', notes: 'Green one', due: '2036-01-21T09:00:00', timeZone: 'Australia/Sydney', recurrenceRule: { frequency: 'weekly' }, status: 'open' });
  });

  it('gives every task its own id', async () => {
    const client = stub();
    for (let i = 0; i < 2; i++) await createTaskTool({ listId: 'Reminders', title: 'Milk' }, client, CLOCK);
    const [a, b] = client.createTask.mock.calls.map(c => c.arguments[1]);
    assert.notEqual(a, b);
  });

  it('reads a due in the timeZone passed, and says when one daylight saving skips really falls', async () => {
    const client = stub();
    const { value } = parsed(await createTaskTool({ listId: 'Reminders', title: 'Early', due: '2036-03-09T02:30:00', timeZone: 'America/New_York' }, client, CLOCK));
    assert.match(value.skipped, /Daylight saving skips .*"America\/New_York", so the task falls at 2036-03-09T03:30:00 there/);
  });

  it('refuses a task it cannot make, and a missing listId, before asking the server', async () => {
    const client = stub();
    for (const args of [undefined, { title: 'Milk' }, { listId: null, title: 'Milk' }, { listId: 'Reminders' }, { listId: 'Reminders', title: 'Milk', recurrenceRule: { frequency: 'daily' } }]) {
      await assert.rejects(createTaskTool(args, client, CLOCK), InvalidInputError);
    }
    await assert.rejects(createTaskTool({ title: 'Milk' }, client, CLOCK), /: listId is required; pass a task list's url or name from list_task_lists\.$/);
    assert.equal(client.resolveTaskList.mock.callCount(), 0);
  });
});

describe('update_task (#197)', () => {
  it('writes the change to the task found, and gives the task as it then is', async () => {
    const client = stub({ tasks: [at('bins', BINS)] });
    const { value } = parsed(await updateTaskTool({ taskId: 'bins', title: 'Both bins', clearFields: ['recurrenceRule'] }, client, CLOCK));
    assert.deepEqual(client.findTask.mock.calls[0].arguments, ['bins']);
    assert.equal(client.replaceTask.mock.calls[0].arguments[0].version, '"v1"');
    assert.deepEqual(value, { task: { id: 'bins', title: 'Both bins', due: '2036-01-21T09:00:00', timeZone: 'Australia/Sydney', status: 'open', url: `${LIST.url}bins.ics`, list: 'Reminders' } });
    assert.deepEqual(rowOf(written(client)[0]), { id: 'bins', title: 'Both bins', due: '2036-01-21T09:00:00', timeZone: 'Australia/Sydney', status: 'open' });
  });

  it('takes every field', async () => {
    const client = stub({ tasks: [at('milk', MILK)] });
    const args = { taskId: 'milk', title: 'Oat milk', notes: 'Two', due: '2036-10-05T02:30:00', timeZone: 'Australia/Sydney', recurrenceRule: '{"frequency":"weekly"}' };
    const { value } = parsed(await updateTaskTool(args, client, CLOCK));
    assert.deepEqual(value.task, { id: 'milk', title: 'Oat milk', notes: 'Two', due: '2036-10-05T02:30:00', timeZone: 'Australia/Sydney', recurrenceRule: { frequency: 'weekly' }, status: 'open', url: `${LIST.url}milk.ics`, list: 'Reminders' });
    assert.match(value.skipped, /falls at 2036-10-05T03:30:00 there/);
  });

  it('writes nothing where the task already has every value', async () => {
    const client = stub({ tasks: [at('milk', MILK)] });
    const { value } = parsed(await updateTaskTool({ taskId: 'milk', title: 'Milk' }, client, CLOCK));
    assert.equal(value.unchanged, 'The task already has every value given, so nothing was changed.');
    assert.equal(value.task.title, 'Milk');
    assert.deepEqual(written(client), []);
  });
});

describe('complete_task (#197)', () => {
  const tick = async (data: string, args: object = {}, clock = CLOCK) => {
    const client = stub({ tasks: [at('t', data)] });
    return { ...parsed(await completeTaskTool({ taskId: 't', ...args }, client, clock)), client };
  };

  it('completes a task that does not repeat', async () => {
    const { value, client } = await tick(MILK);
    assert.deepEqual(value, { task: { id: 'milk', title: 'Milk', status: 'completed', completedAt: '2036-01-20T01:02:03Z', url: `${LIST.url}t.ics`, list: 'Reminders' } });
    assert.equal((rowOf(written(client)[0]) as any).status, 'completed');
  });

  it('moves a repeating one on, and says from when to when and what is left of its count', async () => {
    const { value, client } = await tick(BINS, { completed: 'true' });
    assert.deepEqual({ ...value, task: value.task.due }, { task: '2036-01-28T09:00:00', moved: { from: '2036-01-21T09:00:00', to: '2036-01-28T09:00:00' }, count: { before: 3, after: 2 } });
    assert.equal(written(client).length, 1);
  });

  it('says when a date daylight saving skips really falls', async () => {
    const data = record('t', 'SUMMARY:Early', ...both(';TZID=Australia/Sydney:20360928T023000'), 'RRULE:FREQ=WEEKLY', OPEN);
    const { value } = await tick(data);
    assert.equal(value.moved.to, '2036-10-05T02:30:00');
    assert.match(value.skipped, /falls at 2036-10-05T03:30:00 there/);
    assert.ok(!('count' in value));
  });

  it('says that a repeating one is finished', async () => {
    const { value } = await tick(BINS.replace('COUNT=3', 'COUNT=1'));
    assert.equal(value.finished, 'This repeating task has no occurrence left, so it is now completed.');
    assert.equal(value.task.status, 'completed');
    assert.ok(!('moved' in value));
  });

  it('unticks with completed false, in each spelling', async () => {
    for (const completed of [false, 'false']) {
      const { value } = await tick(TAX, { completed });
      assert.deepEqual(value, { task: { id: 'tax', title: 'Tax', due: '2036-01-10', status: 'open', url: `${LIST.url}t.ics`, list: 'Reminders' } });
    }
  });

  it('writes nothing where the task already is as asked', async () => {
    for (const [data, args, said] of [[TAX, {}, 'completed'], [MILK, { completed: false }, 'open']] as const) {
      const { value, client } = await tick(data, args);
      assert.equal(value.unchanged, `The task is already ${said}, so nothing was changed.`);
      assert.deepEqual(written(client), []);
    }
  });

  it('refuses a completed that is neither true nor false, before asking the server', async () => {
    const client = stub({ tasks: [at('milk', MILK)] });
    await assert.rejects(completeTaskTool({ taskId: 'milk', completed: 'maybe' }, client, CLOCK), /^InvalidInputError: completed must be true or false/);
    assert.equal(client.findTask.mock.callCount(), 0);
  });

  it('answers nothing where the write failed', async () => {
    const client = stub({ tasks: [at('bins', BINS)], replace: async () => { throw new Error('may have been changed'); } });
    await assert.rejects(completeTaskTool({ taskId: 'bins' }, client, CLOCK), /may have been changed/);
  });
});

describe('delete_task (#197)', () => {
  it('gives the task and its stored record', async () => {
    const client = stub({ tasks: [at('milk', MILK)] });
    const { value } = parsed(await deleteTaskTool({ taskId: 'milk' }, client));
    assert.deepEqual(value, { deletedTask: { id: 'milk', title: 'Milk', status: 'open', url: `${LIST.url}milk.ics`, list: 'Reminders' }, previousICalendar: MILK });
    assert.equal(client.deleteTask.mock.calls[0].arguments[0].version, '"v1"');
  });

  it('takes one out of shape, and one that cannot be read, whose record alone it gives', async () => {
    const foreign = parsed(await deleteTaskTool({ taskId: 'x' }, stub({ tasks: [at('foreign', FOREIGN)] }))).value;
    assert.match(foreign.deletedTask.outOfShape, /UTC/);
    assert.equal(foreign.previousICalendar, FOREIGN);
    assert.deepEqual(parsed(await deleteTaskTool({ taskId: 'x' }, stub({ tasks: [at('damaged', DAMAGED)] }))).value, { previousICalendar: DAMAGED });
  });

  it('says that a calendar event in the same record went with it, readable or not', async () => {
    const alsoDeleted = 'the calendar event stored in the same record';
    const mixed = MILK.replace('END:VCALENDAR', 'BEGIN:VEVENT\r\nUID:milk\r\nEND:VEVENT\r\nEND:VCALENDAR');
    const { value } = parsed(await deleteTaskTool({ taskId: 'x' }, stub({ tasks: [at('mixed', mixed)] })));
    assert.deepEqual([value.alsoDeleted, value.deletedTask.outOfShape], [alsoDeleted, 'its record also holds a calendar event']);
    const damaged = `${DAMAGED}BEGIN:VEVENT\r\n`;
    assert.deepEqual(parsed(await deleteTaskTool({ taskId: 'x' }, stub({ tasks: [at('damaged', damaged)] }))).value, { alsoDeleted, previousICalendar: damaged });
  });
});

describe('every task tool (#197)', () => {
  const NOT_FOR_TASKS = /\bevents?\b|\bseries\b|\bstart(s|ing)?\b|\bend(s|ing)?\b|\battendee|calendarId|eventId|list_calendar|\b(DTSTART|DUE|RRULE|VTODO|UNTIL|COUNT|TZID|SEQUENCE|SUMMARY|DESCRIPTION|UID|STATUS|COMPLETED|ETag|If-Match)\b|RFC/;
  const ON_ONE_TASK: Array<[string, (args: any, client: StubClient) => Promise<ToolContent>]> = [
    ['update_task', (args, client) => updateTaskTool({ title: 'New', ...args }, client, CLOCK)],
    ['complete_task', (args, client) => completeTaskTool(args, client, CLOCK)],
    ['delete_task', (args, client) => deleteTaskTool(args, client)],
  ];
  const ALL: Array<[string, (client: StubClient) => Promise<ToolContent>]> = [
    ['list_task_lists', client => listTaskListsTool(client)],
    ['create_task_list', client => createTaskListTool({ name: 'Garden' }, client)],
    ['list_tasks', client => listTasksTool({ status: 'all' }, 50, client, CLOCK)],
    ['create_task', client => createTaskTool({ listId: 'Reminders', title: 'New' }, client, CLOCK)],
    ...ON_ONE_TASK.map(([name, run]) => [name, (client: StubClient) => run({ taskId: 'x' }, client)] as [string, (client: StubClient) => Promise<ToolContent>]),
  ];

  const [READ, CREATE, WRITE] = ['Any task in it is missing from this answer.', 'its name was not compared with the name given here.', 'checked for another copy of this task.'];
  const LEFT_UNDONE: Record<string, string> = {
    list_task_lists: READ, create_task_list: CREATE, list_tasks: READ, create_task: CREATE, update_task: WRITE, complete_task: WRITE, delete_task: WRITE,
  };

  it('reads the clock and the configured zone for itself', async () => {
    const zone = resolveUsableTimezone(getDefaultTimezone());
    const client = stub({ tasks: [at('milk', MILK)] });
    await createTaskTool({ listId: 'Reminders', title: 'New', due: '2036-02-05T09:00:00' }, client);
    assert.equal((rowOf(client.createTask.mock.calls[0].arguments[2]) as TaskRow).timeZone, zone);
    const before = Math.floor(Date.now() / 1000) * 1000;
    const { value } = parsed(await completeTaskTool({ taskId: 'milk' }, client));
    const completedAt = Date.parse(value.task.completedAt);
    assert.ok(completedAt >= before && completedAt <= Date.now(), value.task.completedAt);
  });

  for (const [name, run] of ALL) {
    it(`${name} names a collection that failed to list, and what that leaves undone, and only then`, async () => {
      const [{ text }] = await run(stub({ tasks: [at('milk', MILK)], brokenCollections: BROKEN }));
      assert.match(text, BROKEN_NOTE);
      assert.ok(text.includes(LEFT_UNDONE[name]), text);
      assert.doesNotMatch((await run(stub({ tasks: [at('milk', MILK)] })))[0].text, /Note:/);
    });
  }

  for (const [name, run] of ON_ONE_TASK) {
    it(`${name} needs a taskId`, async () => {
      const client = stub();
      for (const args of [{}, { taskId: null }]) await assert.rejects(run(args, client), /^InvalidInputError: taskId is required; pass a task's id or url from list_tasks\.$/);
      assert.equal(client.findTask.mock.callCount(), 0);
    });
  }

  for (const [name, run] of ON_ONE_TASK.filter(([name]) => name !== 'delete_task')) {
    it(`${name} refuses a task out of shape or unreadable, and writes nothing`, async () => {
      for (const [task, why] of [[at('foreign', FOREIGN), /not in the form these tools write/], [at('damaged', DAMAGED), /cannot be read \(its record is damaged\)/], [at('empty'), /cannot be read/]] as const) {
        const client = stub({ tasks: [task] });
        await assert.rejects(run({ taskId: 'x' }, client), (err: Error) => err instanceof InvalidInputError && why.test(err.message));
        assert.deepEqual(written(client), []);
      }
    });
  }

  it('answers and refuses in the words of a task', async () => {
    const texts: string[] = [];
    const keep = async (call: Promise<ToolContent>) => {
      try {
        const [{ text }] = await call;
        // The stored record is data, not something the server says.
        texts.push(text.replace(/"previousICalendar":"(\\.|[^"\\])*"/, ''));
      } catch (error) {
        texts.push((error as Error).message);
      }
    };
    const records = [MILK, BINS, BINS.replace('COUNT=3', 'COUNT=1'), TAX, FOREIGN, DAMAGED];
    for (const data of records) {
      for (const [, run] of ALL) await keep(run(stub({ tasks: [at('x', data)], brokenCollections: BROKEN })));
      await keep(updateTaskTool({ taskId: 'x' }, stub({ tasks: [at('x', data)] }), CLOCK));
      await keep(updateTaskTool({ taskId: 'x', due: '2036-10-05T02:30:00' }, stub({ tasks: [at('x', data)] }), CLOCK));
      await keep(completeTaskTool({ taskId: 'x', completed: false }, stub({ tasks: [at('x', data)] }), CLOCK));
    }
    for (const run of [
      listTaskListsTool(stub({ lists: [] })), listTasksTool({ status: 'x' }, 50, stub(), CLOCK), listTasksTool({ position: 'x' }, 50, stub(), CLOCK),
      createTaskListTool({}, stub()), createTaskTool({}, stub(), CLOCK), createTaskTool({ listId: 'x' }, stub(), CLOCK), deleteTaskTool({}, stub()),
      completeTaskTool({ taskId: 'x', completed: 'x' }, stub(), CLOCK),
    ]) await keep(run);
    assert.ok(new Set(texts).size > 30, `only ${new Set(texts).size} texts were read`);
    for (const text of texts) assert.doesNotMatch(text, NOT_FOR_TASKS);
  });

  it('a delete that fails once sent answers with the stored record, in the words of a task', async () => {
    const dav = makeMockDAVClient([{ displayName: LIST.name, url: LIST.url, components: ['VTODO'] }], {
      fetchCalendarObjects: async () => [{ url: `${LIST.url}milk.ics`, etag: '"v1"', data: MILK }],
      deleteCalendarObject: async () => ({ ok: false, status: 503, statusText: '', headers: new Headers() }),
    });
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    (client as any).client = dav;
    const error = await deleteTaskTool({ taskId: 'milk' }, client).catch((err: unknown) => err);
    assert.ok(error instanceof SeriesWriteError);
    const { isError, content } = seriesWriteErrorResult(error.message, error);
    assert.equal(isError, true);
    assert.match(content[0].text, /may have been deleted all the same/);
    assert.doesNotMatch(content[0].text, NOT_FOR_TASKS);
    assert.deepEqual(JSON.parse(content[1].text), { previousICalendar: MILK });
  });
});
