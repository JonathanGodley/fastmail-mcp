// The calendar client's task calls, over stubbed library output (#197). What they put on the wire
// is in caldav-wire-tasks.test.ts.

import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { SeriesWriteError } from './caldav-record-write.js';
import type { TaskList, TaskRecord } from './caldav-task-records.js';
import { InvalidInputError } from './coerce.js';
import { buildBrokenTaskListNote } from './response-formatters.js';
import { makeFakeCalDAVServer, makeFakeServerDAVClient, multistatus, resp } from './testing/caldav-fake-server.js';
import type { FakeOverride, FakeRequest } from './testing/caldav-fake-server.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';

const HOME = 'https://caldav.example.invalid/dav/calendars/user/probe/';
type Collection = { displayName?: unknown; url: string; components?: string[] };
const PERSONAL: Collection = { displayName: 'Personal', url: `${HOME}personal/`, components: ['VEVENT'] };
const REMINDERS: Collection = { displayName: 'Reminders', url: `${HOME}reminders/`, components: ['VTODO'] };
const ERRANDS: Collection = { displayName: 'Errands', url: `${HOME}errands/`, components: ['VTODO'] };
const REMINDERS_LIST: TaskList = { name: 'Reminders', url: REMINDERS.url };

const vtodo = (uid: string) => ['BEGIN:VCALENDAR', 'BEGIN:VTODO', `UID:${uid}`, 'SUMMARY:Water the plants', 'END:VTODO', 'END:VCALENDAR'].join('\r\n');
const vevent = (uid: string) => vtodo(uid).replaceAll('VTODO', 'VEVENT');
const TASK: TaskRecord = { list: REMINDERS_LIST, url: `${REMINDERS.url}a.ics`, version: '"v1"', data: vtodo('a') };

type Stored = { url: string; etag?: unknown; data?: unknown };
const stored = (list: Collection, name: string, data: unknown = vtodo(name), etag: unknown = '"v1"'): Stored => ({ url: `${list.url}${name}.ics`, etag, data });

const NOT_THERE = 'Collection query failed: 404 Not Found';
const ACCOUNT = { principalUrl: `${HOME}me/`, rootUrl: HOME, homeUrl: HOME };

/** A client whose lists answer a query with those of `objects` that hold no event, and a read of one url with whichever has it. */
function clientOver(collections: Collection[], objects: Stored[] = [], rest: Record<string, unknown> = {}) {
  const answers = (p: { calendar: { url: string }; objectUrls?: string[]; filters?: unknown }) => {
    if (!p.objectUrls) return objects.filter(o => o.url.startsWith(p.calendar.url) && !String(o.data).includes('BEGIN:VEVENT'));
    const found = objects.filter(o => p.objectUrls!.includes(o.url));
    if (found.length === 0) throw new Error(NOT_THERE);
    return found;
  };
  const dav = makeMockDAVClient(collections, { fetchCalendarObjects: mock.fn(async (p: Parameters<typeof answers>[0]) => answers(p)), account: ACCOUNT, ...rest });
  const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
  (client as any).client = dav;
  return { client, dav };
}

async function thrown(call: Promise<unknown>): Promise<Error> {
  try {
    await call;
  } catch (error) {
    return error as Error;
  }
  assert.fail('not refused');
}
const said = async (call: Promise<unknown>) => (await thrown(call)).message;
const status = (code: number, statusText = '') => ({ ok: code >= 200 && code < 300, status: code, statusText, headers: new Headers() });

describe('the task lists (#197)', () => {
  it('are the collections that declare tasks, whatever they are called', async () => {
    const both = { displayName: 'Mixed', url: `${HOME}mixed/`, components: ['VEVENT', 'VTODO'] };
    const hidden = { displayName: 'DEFAULT_TASK_CALENDAR_NAME', url: `${HOME}default/`, components: ['VTODO'] };
    const undeclared = { displayName: 'Undeclared', url: `${HOME}undeclared/` };
    const { client } = clientOver([PERSONAL, REMINDERS, both, hidden, undeclared, { url: `${HOME}nameless/`, components: ['VTODO'] }]);
    assert.deepEqual(await client.listTaskLists(), {
      lists: [REMINDERS_LIST, { name: 'Mixed', url: both.url }, { name: 'DEFAULT_TASK_CALENDAR_NAME', url: hidden.url }, { name: `${HOME}nameless/`, url: `${HOME}nameless/` }],
      brokenCollections: undefined,
    });
  });

  it('are an empty answer where there are none', async () => {
    const { client } = clientOver([PERSONAL]);
    assert.deepEqual((await client.listTaskLists()).lists, []);
    assert.deepEqual(await client.readTasks(), { lists: [], tasks: [], brokenCollections: undefined });
  });

  it('are found by url or by name, the url first', async () => {
    const decoy = { displayName: REMINDERS.url, url: `${HOME}decoy/`, components: ['VTODO'] };
    const { client } = clientOver([decoy, REMINDERS, PERSONAL]);
    assert.deepEqual((await client.resolveTaskList(REMINDERS.url)).list, REMINDERS_LIST);
    assert.deepEqual((await client.resolveTaskList(' Reminders ')).list, REMINDERS_LIST);
  });

  it('are the only thing a listId can name', async () => {
    const { client } = clientOver([PERSONAL, REMINDERS, ERRANDS]);
    for (const listId of ['Personal', PERSONAL.url, 'reminders', '', '  ', 7]) {
      const error = await thrown(client.resolveTaskList(listId));
      assert.ok(error instanceof InvalidInputError);
      assert.match(error.message, /^Task list not found: .*list_task_lists.* The task lists are: "Reminders", "Errands"\.$/);
    }
    assert.match(await said(clientOver([PERSONAL]).client.resolveTaskList('Reminders')), /There are no task lists; create_task_list makes one\.$/);
  });

  it('are refused by a name two share, naming each url', async () => {
    const twin = { ...REMINDERS, url: `${HOME}twin/` };
    const message = await said(clientOver([REMINDERS, twin]).client.resolveTaskList('Reminders'));
    assert.equal(message, 'The listId "Reminders" names 2 task lists, and this server will not guess which one you mean: '
      + `"Reminders" ("${REMINDERS.url}"), "Reminders" ("${twin.url}"). Pass the url of the one you mean as listId.`);
  });

  it('are offered by url where one has no name, and not at all where it has neither', async () => {
    const nameless = [undefined, '  ', ` ${HOME}nameless/ `].map(url => ({ url, components: ['VTODO'] })) as Collection[];
    assert.match(await said(clientOver([...nameless, REMINDERS]).client.resolveTaskList('nope')), new RegExp(` The task lists are: "${HOME}nameless/", "Reminders"\\.$`));
  });

  it('are offered twenty at a time, saying how many more there are', async () => {
    const lists = (count: number, name = (i: number) => `L${i}`) => Array.from({ length: count }, (_, i) => ({ displayName: name(i), url: `${HOME}l${i}/`, components: ['VTODO'] }));
    const offered = lists(20).map(l => `"${l.displayName}"`).join(', ');
    const refused = async (collections: Collection[], id: string) => said(clientOver(collections).client.resolveTaskList(id));
    assert.ok((await refused(lists(20), 'nope')).endsWith(` The task lists are: ${offered}.`));
    assert.ok((await refused(lists(22), 'nope')).endsWith(` The task lists are: ${offered}, …and 2 more.`));

    const twins = lists(20, () => 'Twin').map(l => `"Twin" ("${l.url}")`).join(', ');
    assert.ok((await refused(lists(20, () => 'Twin'), 'Twin')).includes(` which one you mean: ${twins}. Pass the url`));
    assert.ok((await refused(lists(22, () => 'Twin'), 'Twin')).includes(` which one you mean: ${twins}, …and 2 more. Pass the url`));
  });
});

describe('making a task list (#197)', () => {
  const made = (url: string, displayname: unknown = 'Garden') => [{ ...status(207), href: new URL(url).pathname, props: { displayname } }];
  const making = (makeCalendar: () => Promise<unknown>, propfind: (p: { url: string }) => Promise<unknown> = async p => made(p.url), collections = [PERSONAL, REMINDERS]) =>
    clientOver(collections, [], { makeCalendar: mock.fn(makeCalendar), propfind: mock.fn(propfind) });

  it('gives the name and url the server shows for it', async () => {
    const { client, dav } = making(async () => [status(201)], async p => made(p.url, 'Garden (2)'));
    const { list } = await client.createTaskList('  Garden ');
    const [sent] = (dav as any).makeCalendar.mock.calls[0].arguments;
    assert.equal(sent.props.displayname, 'Garden');
    assert.ok(sent.url.startsWith(HOME) && sent.url.endsWith('/'));
    assert.deepEqual(list, { name: 'Garden (2)', url: sent.url });
    assert.deepEqual((dav as any).propfind.mock.calls.map((c: any) => [c.arguments[0].url, c.arguments[0].depth]), [[sent.url, '0']], 'it alone is read back');
  });

  it('gives the url the server answers with, else the one sent, and the url as the name where it has none', async () => {
    const answered = `${HOME}elsewhere/`;
    assert.deepEqual((await making(async () => [status(201)], async () => made(answered)).client.createTaskList('Garden')).list, { name: 'Garden', url: answered });
    const { client, dav } = making(async () => [status(201)], async () => [{ ...status(207), props: {} }]);
    const { list } = await client.createTaskList('Garden');
    const { url } = (dav as any).makeCalendar.mock.calls[0].arguments[0];
    assert.deepEqual(list, { name: url, url });
  });

  it('refuses a name already taken by any calendar or task list, and sends nothing', async () => {
    const hidden = { displayName: 'DEFAULT_TASK_CALENDAR_NAME', url: `${HOME}default/`, components: ['VTODO'] };
    const { client, dav } = making(async () => [status(201)], undefined, [PERSONAL, REMINDERS, hidden]);
    for (const name of ['Personal', ' Reminders', 'DEFAULT_TASK_CALENDAR_NAME']) {
      const error = await thrown(client.createTaskList(name));
      assert.ok(error instanceof InvalidInputError);
      assert.match(error.message, /is already there.*Pass another name\.$/);
    }
    assert.equal((dav as any).makeCalendar.mock.callCount(), 0);
  });

  it('refuses a name that is not text a list can have, before asking anything', async () => {
    const { client, dav } = making(async () => [status(201)]);
    for (const [name, why] of [
      ['', /^name cannot be empty; pass a name for the task list$/], ['  ', /^name cannot be empty; pass a name for the task list$/], ['\u202e', /^name cannot be empty; pass a name for the task list$/],
      [5, /^name must be a string/], ['a\u202eb', /control or invisible/], ['a\nb', /control or invisible/], ['a\tb', /control or invisible/], ['a\u0007b', /control or invisible/], ['x'.repeat(64 * 1024 + 1), /too large: 65537 bytes/]] as const) {
      assert.match((await thrown(client.createTaskList(name))).message, why);
    }
    assert.equal(dav.fetchCalendars.mock.callCount(), 0);
    await client.createTaskList('x'.repeat(64 * 1024));
    assert.equal((dav as any).makeCalendar.mock.callCount(), 1);
  });

  it('says whether one may have been made', async () => {
    assert.match(await said(making(async () => [status(403, 'Forbidden')]).client.createTaskList('Garden')), /^Failed to make the task list "Garden": server returned 403 "Forbidden"\. No task list was made\.$/);
    for (const account of [undefined, { ...ACCOUNT, homeUrl: undefined }]) {
      assert.equal(await said(clientOver([], [], { account }).client.createTaskList('Garden')), 'The task list was not made: the account names no place to make one.');
    }
    const unread = making(async () => [status(201)], async () => [{ ...status(404), props: {} }]);
    assert.match(await said(unread.client.createTaskList('Garden')), /read the new task list back: server returned 404\. The task list may have been made/);
    const unsure = /may have been made all the same: call list_task_lists/;
    for (const { client } of [
      making(async () => [status(503)]),
      making(async () => [status(201), status(207)]),
      making(async () => { throw new Error('socket hang up'); }),
      making(async () => [status(201)], async () => { throw new Error('socket hang up'); }),
      making(async () => [status(201)], async () => [status(207)]),
    ]) assert.match(await said(client.createTaskList('Garden')), unsure);
  });
});

describe('reading tasks (#197)', () => {
  it('reads every list, or the one named', async () => {
    const { client } = clientOver([PERSONAL, REMINDERS, ERRANDS], [stored(REMINDERS, 'a'), stored(ERRANDS, 'b')]);
    assert.deepEqual((await client.readTasks()).tasks, [TASK, { list: { name: 'Errands', url: ERRANDS.url }, url: `${ERRANDS.url}b.ics`, version: '"v1"', data: vtodo('b') }]);
    assert.equal((await client.readTasks(null)).tasks.length, 2);
    const one = await client.readTasks('Errands');
    assert.deepEqual([one.lists.map(l => l.name), one.tasks.map(t => t.url)], [['Errands'], [`${ERRANDS.url}b.ics`]]);
  });

  it('refuses an empty listId instead of reading every list', async () => {
    assert.match(await said(clientOver([REMINDERS]).client.readTasks('')), /^Task list not found/);
  });

  it('keeps a task that came without its data or its version', async () => {
    const { client } = clientOver([REMINDERS], [stored(REMINDERS, 'a', {}), stored(REMINDERS, 'b', undefined, ' '), { url: `${REMINDERS.url}c.ics` }]);
    assert.deepEqual((await client.readTasks()).tasks, [
      { list: REMINDERS_LIST, url: `${REMINDERS.url}a.ics`, version: '"v1"' },
      { list: REMINDERS_LIST, url: `${REMINDERS.url}b.ics`, data: vtodo('b') },
      { list: REMINDERS_LIST, url: `${REMINDERS.url}c.ics` },
    ]);
  });

  it('fails when one list fails', async () => {
    const { client } = clientOver([REMINDERS, ERRANDS], [], {
      fetchCalendarObjects: async (p: { calendar: { url: string } }) => { if (p.calendar.url === ERRANDS.url) throw new Error('Collection query failed: 503 x'); return []; },
    });
    assert.match(await said(client.readTasks()), /503/);
    const gone = clientOver([REMINDERS], [], { fetchCalendarObjects: async () => { throw new Error(NOT_THERE); } });
    assert.match(await said(gone.client.readTasks()), /404/, 'a list that is not there is not an empty one');
  });
});

describe('finding one task (#197)', () => {
  it('finds it by url, or by id in whichever list has it', async () => {
    const { client } = clientOver([PERSONAL, ERRANDS, REMINDERS], [stored(REMINDERS, 'a')]);
    for (const taskId of [TASK.url, 'a', ' a ']) assert.deepEqual((await client.findTask(taskId)).task, TASK);
  });

  it('does not take an id that differs in case, which the server matches', async () => {
    const { client } = clientOver([REMINDERS], [stored(REMINDERS, 'A')]);
    assert.match(await said(client.findTask('a')), /^Task not found: "a"/);
  });

  it('finds no event, and no url outside a task list', async () => {
    const { client } = clientOver([PERSONAL, REMINDERS], [stored(REMINDERS, 'x', vevent('x')), stored(PERSONAL, 'y')]);
    for (const taskId of [`${REMINDERS.url}x.ics`, `${PERSONAL.url}y.ics`, `${REMINDERS.url}gone.ics`]) {
      const error = await thrown(client.findTask(taskId));
      assert.ok(error instanceof InvalidInputError);
      assert.match(error.message, /^Task not found/);
    }
  });

  it('refuses an id several tasks have, naming each url, one that came without its data included', async () => {
    const { client } = clientOver([REMINDERS, ERRANDS], [stored(REMINDERS, 'a'), stored(ERRANDS, 'other', vtodo('a')), { url: `${ERRANDS.url}blank.ics` }]);
    const message = await said(client.findTask('a'));
    assert.equal(message, 'The taskId "a" names 3 tasks, and this server will not guess which one you mean: '
      + `"Reminders" ("${TASK.url}"), "Errands" ("${ERRANDS.url}other.ics"), "Errands" ("${ERRANDS.url}blank.ics"). Pass the url of the one you mean as taskId.`);
  });

  it('finds one by its url in a list that lies inside another', async () => {
    const inner: Collection = { displayName: 'Inner', url: `${REMINDERS.url}inner/`, components: ['VTODO'] };
    const { client } = clientOver([REMINDERS, inner], [], {
      fetchCalendarObjects: async (p: { calendar: { url: string }; objectUrls?: string[] }) => {
        if (p.calendar.url === inner.url && p.objectUrls) return [stored(inner, 'a')];
        if (p.objectUrls) throw new Error(NOT_THERE);
        return [];
      },
    });
    const { task } = await client.findTask(`${inner.url}a.ics`);
    assert.deepEqual([task.url, task.list.name], [`${inner.url}a.ics`, 'Inner']);
  });

  it('refuses a taskId that is no text, and fails where the read of its url does', async () => {
    const { client, dav } = clientOver([REMINDERS]);
    const from = 'pass a task\'s id or url from list_tasks';
    const blank = `taskId cannot be empty; ${from}`;
    for (const [taskId, message] of [
      [undefined, blank], ['', blank], [' ', blank], [5, 'taskId must be a string; received number.'], ['a\u0001', `taskId holds a character that no task's id or url has; ${from}.`],
    ]) {
      const error = await thrown(client.findTask(taskId));
      assert.ok(error instanceof InvalidInputError);
      assert.equal(error.message, message);
    }
    assert.equal(dav.fetchCalendars.mock.callCount(), 0);
    const failing = clientOver([REMINDERS], [], {
      fetchCalendarObjects: async (p: { objectUrls?: string[] }) => { if (p.objectUrls) throw new Error('Collection query failed: 503 x'); return []; },
    });
    assert.match(await said(failing.client.findTask(TASK.url)), /503/);
  });
});

describe('writing a task (#197)', () => {
  const writing = (answer: () => unknown) => {
    const send = mock.fn(async (_p: any) => answer());
    return { send, client: clientOver([REMINDERS], [], { createCalendarObject: send, updateCalendarObject: send, deleteCalendarObject: send }).client };
  };
  const drop = () => { throw new Error('socket hang up'); };

  it('stores a new one under its id, and gives its url', async () => {
    const { client, send } = writing(() => status(201));
    assert.deepEqual(await client.createTask(REMINDERS_LIST, 'new-task', vtodo('new-task')), { url: `${REMINDERS.url}new-task.ics` });
    assert.deepEqual(send.mock.calls[0].arguments, [{ calendar: { url: REMINDERS.url }, filename: 'new-task.ics', iCalString: vtodo('new-task') }]);
  });

  it('a failed create gives the id to look for, unless nothing was stored', async () => {
    for (const answer of [drop, () => status(500), () => status(412), () => undefined]) {
      assert.match(await said(writing(answer).client.createTask(REMINDERS_LIST, 'new-task', '')), /look for the id "new-task" with list_tasks/);
    }
    assert.match(await said(writing(() => status(403)).client.createTask(REMINDERS_LIST, 'new-task', '')), /returned 403\. Nothing was stored\.$/);
  });

  it('sends nothing for a task read without its version', async () => {
    const { client, send } = writing(() => status(204));
    // `*` is a condition that every record meets.
    for (const version of [undefined, '', ' ', '*', ' * ']) {
      for (const call of [client.replaceTask({ ...TASK, version }, 'x'), client.deleteTask({ ...TASK, version })]) assert.match(await said(call), /read without the version/);
    }
    assert.match(await said(client.deleteTask({ ...TASK, data: undefined })), /read without its contents/);
    assert.equal(send.mock.callCount(), 0);
  });

  it('replaces and deletes on the version read, a delete giving the record back', async () => {
    const { client, send } = writing(() => status(204));
    await client.replaceTask(TASK, vtodo('new'));
    assert.deepEqual(await client.deleteTask(TASK), { previousICalendar: `${TASK.data}\r\n` });
    assert.deepEqual(send.mock.calls.map(c => c.arguments[0].calendarObject), [{ url: TASK.url, etag: '"v1"', data: `${vtodo('new')}\r\n` }, { url: TASK.url, etag: '"v1"' }]);
  });

  it('says what became of a replace or a delete that failed', async () => {
    const named = `The task at "${TASK.url}"`;
    for (const [code, replaced, deleted] of [
      [412, `${named} has changed since it was read, so nothing was changed. Read it again with list_tasks, then repeat the call.`,
        `${named} has changed since it was read, so it was not deleted. Read it again with list_tasks, then repeat the call.`],
      ...[404, 410].map((gone): [number, string, string] => [gone,
        `${named} is no longer there, so nothing was changed. List the tasks again.`, `${named} is no longer there, so it was not deleted. List the tasks again.`]),
      [403, 'Failed to change the task: server returned 403. Nothing was changed.', 'Failed to delete the task: server returned 403. It was not deleted.'],
      [300, 'Failed to change the task: server returned 300. Nothing was changed.', 'Failed to delete the task: server returned 300. It was not deleted.'],
    ] as Array<[number, string, string]>) {
      const { client } = writing(() => status(code));
      assert.deepEqual([await said(client.replaceTask(TASK, 'x')), await said(client.deleteTask(TASK))], [replaced, deleted]);
    }
    for (const [answer, message] of [
      [() => ({ ...status(200), ok: false }), /rejected the request\. The task may have been (changed|deleted) all the same/],
      [() => status(412), /has changed since it was read/],
      [() => status(503), /may have been (changed|deleted) all the same/], [drop, /may have been (changed|deleted) all the same/],
    ] as const) {
      assert.match(await said(writing(answer).client.replaceTask(TASK, 'x')), message);
      const error = await thrown(writing(answer).client.deleteTask(TASK));
      assert.match(error.message, message);
      assert.ok(error instanceof SeriesWriteError);
      assert.equal(error.previousICalendar, `${TASK.data}\r\n`);
    }
  });
});

describe('what the task calls say (#197)', () => {
  // task-record-change.test.ts's pattern, and the event tools' own parameter and tool names.
  const NOT_FOR_TASKS = /\bevents?\b|\bseries\b|\bstart(s|ing)?\b|\bend(s|ing)?\b|\battendee|calendarId|eventId|list_calendar|\b(DTSTART|DUE|RRULE|VTODO|UNTIL|COUNT|TZID|SEQUENCE|SUMMARY|DESCRIPTION|UID|ETag|If-Match)\b|RFC/;

  /** Each way a write can fail, for every write; a list's read-back failing two ways besides. */
  function failedWrites(): Promise<unknown>[] {
    const answers = [() => { throw new Error('socket hang up'); }, ...[207, 403, 404, 410, 412, 503].map(code => () => status(code)), () => undefined];
    return answers.flatMap((answer) => {
      const send = async () => answer();
      const { client } = clientOver([REMINDERS], [], { createCalendarObject: send, updateCalendarObject: send, deleteCalendarObject: send, makeCalendar: send });
      const unread = clientOver([REMINDERS], [], { makeCalendar: async () => [status(201)], propfind: send }).client;
      return [client.createTask(REMINDERS_LIST, 'n', ''), client.replaceTask(TASK, ''), client.deleteTask(TASK), client.createTaskList('Garden'), unread.createTaskList('Garden')];
    }).concat(clientOver([], [], { makeCalendar: async () => [status(201)], propfind: async () => [status(207)] }).client.createTaskList('Garden'));
  }

  /** Each way the home or a list can answer badly, and the refusals made while a collection is broken. */
  function badAnswers(): Promise<unknown>[] {
    const over = (names: string[], override: (request: FakeRequest) => FakeOverride | undefined) => {
      const collections = names.map(name => ({ href: `${HOME}${name}/`, displayName: 'Reminders', components: ['VTODO'] }));
      const task = (name: string) => ({ href: `${HOME}${name}/a.ics`, data: vtodo('a'), etag: '"v1"' });
      const server = makeFakeCalDAVServer(Object.fromEntries(names.map(name => [`${HOME}${name}/`, [task(name)]])), override, { href: HOME, collections });
      const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
      (client as any).client = makeFakeServerDAVClient([], server, {});
      return client;
    };
    const failed = (name: string) => `<d:response><d:href>/dav/calendars/user/probe/${name}</d:href><d:status>HTTP/1.1 500 Internal Server Error</d:status></d:response>`;
    const listed = (name: string) => resp(`/dav/calendars/user/probe/${name}/`, '<d:resourcetype><d:collection/><c:calendar/></d:resourcetype>'
      + '<d:displayname>Reminders</d:displayname><c:supported-calendar-component-set><c:comp name="VTODO"/></c:supported-calendar-component-set>');
    const homes: FakeOverride[] = [{ status: 503, body: 'down' }, { status: 200, body: '<html>Sign in</html>' }, { body: multistatus(failed('')) }];
    const cut = over(['one'], r => (r.kind === 'propfind' ? undefined : { body: '<?xml version="1.0"?><d:multistatus xmlns:d="DAV:">' }));
    const broken = over(['one', 'two'], r => (r.url === HOME ? { body: multistatus(listed('one') + listed('two') + failed('lost/')) } : undefined));
    return [
      ...homes.map(answer => over([], () => answer).listTaskLists()),
      cut.readTasks(), cut.findTask(`${HOME}one/a.ics`),
      broken.resolveTaskList('nope'), broken.resolveTaskList('Reminders'), broken.findTask('nope'), broken.findTask('a'),
    ];
  }

  it('is about tasks', async () => {
    const twin = { ...REMINDERS, url: `${HOME}twin/` };
    const { client } = clientOver([REMINDERS]);
    const refusals = [
      ...failedWrites(), ...badAnswers(),
      client.resolveTaskList('nope'), clientOver([]).client.resolveTaskList('nope'), clientOver([REMINDERS, twin]).client.resolveTaskList('Reminders'),
      client.createTaskList(''), client.createTaskList(5), client.createTaskList('a\nb'), client.createTaskList('x'.repeat(70_000)), client.createTaskList('Reminders'), client.createTaskList('1.0'),
      clientOver([REMINDERS], [], { fetchCalendarObjects: async () => [stored(ERRANDS, 'a')] }).client.readTasks(),
      clientOver([], [], { account: { ...ACCOUNT, homeUrl: undefined } }).client.createTaskList('Garden'),
      client.findTask(''), client.findTask(5), client.findTask('a\u0001'), client.findTask('nope'),
      clientOver([REMINDERS, twin], [stored(REMINDERS, 'a'), stored(twin, 'a')]).client.findTask('a'),
      clientOver([REMINDERS], [], { fetchCalendarObjects: async () => [stored(REMINDERS, 't~1'), stored(REMINDERS, 't%7E1')] }).client.findTask(`${REMINDERS.url}%74~1.ics`),
      client.replaceTask({ ...TASK, version: undefined }, ''), client.deleteTask({ ...TASK, data: undefined }),
    ];
    const texts = await Promise.all(refusals.map(said));
    for (const text of texts) assert.doesNotMatch(text, NOT_FOR_TASKS);
    assert.equal(texts.filter(text => text.includes('Separately, a collection in the account')).length, 4);
  });

  it('names a collection that did not list, in the note and in the count of it', () => {
    assert.equal(buildBrokenTaskListNote(undefined, 'read'), '');
    assert.equal(buildBrokenTaskListNote([], 'read'), '');
    const one = '\n\nNote: a collection in the account failed to list: "/a/". The failure destroyed its name and its type, so it cannot be said whether it was a task list. ';
    const again = ' Every task tool asks the server for the task lists again, so another call may find it.';
    assert.equal(buildBrokenTaskListNote(['/a/'], 'read'), `${one}Any task in it is missing from this answer.${again}`);
    assert.equal(buildBrokenTaskListNote(['/a/'], 'create'), `${one}Nothing in it was read or written, and its name was not compared with the name given here.${again}`);
    assert.equal(buildBrokenTaskListNote(['/a/'], 'write'), `${one}Nothing in it was read, written or checked for another copy of this task.${again}`);
    const two = buildBrokenTaskListNote(['/a/', '/b/'], 'create');
    assert.match(two, /2 collections in the account failed to list: "\/a\/", "\/b\/"\. .*whether they were task lists\. Nothing in them .*their names were not compared.*may find them\.$/);
    for (const context of ['read', 'create', 'write'] as const) assert.doesNotMatch(buildBrokenTaskListNote(['/a/'], context), NOT_FOR_TASKS);
  });
});
