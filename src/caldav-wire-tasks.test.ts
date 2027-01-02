// The CalDAV client against tsdav's real request and parse code, behind a fake server answering
// raw multistatus XML (src/testing/caldav-fake-server.ts). The caldav-client-*.test.ts files stub what
// tsdav returns; these tests cover what tsdav makes of the bytes a server sends.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { SeriesWriteError } from './caldav-record-write.js';
import { readTask } from './task-record.js';
import { completeTaskTool, createTaskTool, deleteTaskTool, updateTaskTool } from './task-tools.js';
import {
  dataProp,
  etagProp,
  makeFakeCalDAVServer,
  makeFakeServerDAVClient,
  multistatus,
  resp,
  type FakeOverride,
  type FakeRequest,
  type FakeResource,
} from './testing/caldav-fake-server.js';
import { ical, ORIGIN, outcomeOf, PERSONAL, WORK } from './testing/caldav-wire-helpers.js';

describe('the task calls on the wire (#197)', () => {
  const HOME = `${ORIGIN}/dav/calendars/user/probe/`;
  const REMINDERS = `${HOME}reminders/`;
  const ERRANDS = `${HOME}errands/`;
  const task = (uid: string) => ical(uid).replaceAll('VEVENT', 'VTODO');

  /** An event calendar and a task list, each holding both an event and a task. */
  function taskSetup(override?: (request: FakeRequest, n: number) => FakeOverride | undefined) {
    const both = (list: string) => [{ href: `${list}t.ics`, data: task('t@fm'), etag: '"t1"' }, { href: `${list}e.ics`, data: ical('e@fm'), etag: '"e1"' }];
    const store: Record<string, FakeResource[]> = { [PERSONAL]: both(PERSONAL), [REMINDERS]: both(REMINDERS) };
    const home = {
      href: HOME,
      collections: [{ href: PERSONAL, displayName: 'Personal', components: ['VEVENT'] }, { href: REMINDERS, displayName: 'Reminders', components: ['VTODO'] }],
    };
    const server = makeFakeCalDAVServer(store, override, home);
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    (client as any).client = makeFakeServerDAVClient([], server, {});
    return { client, server, store, home };
  }
  const queries = (requests: FakeRequest[]) => requests.filter(r => r.kind === 'query').map(r => [r.url, r.component, r.uid]);

  it('a read and an id lookup ask the task lists for tasks', async () => {
    const { client, server } = taskSetup();
    const { tasks } = await client.readTasks();
    const found = await client.findTask('t@fm').catch(() => undefined);
    assert.deepEqual(queries(server.requests), [[REMINDERS, 'VTODO', undefined], [REMINDERS, 'VTODO', 't@fm']]);
    const stored = { list: { name: 'Reminders', url: REMINDERS }, url: `${REMINDERS}t.ics`, version: '"t1"', data: task('t@fm') };
    assert.deepEqual([tasks, found?.task], [[stored], stored]);
  });

  it('a task is found by its url, and an event is not', async () => {
    const { client } = taskSetup();
    assert.equal((await client.findTask(`${REMINDERS}t.ics`)).task.version, '"t1"');
    await assert.rejects(client.findTask(`${REMINDERS}e.ics`), /^InvalidInputError: Task not found/);
  });

  it('a list added after the first call is found by the next', async () => {
    const { client, store, home } = taskSetup();
    assert.deepEqual((await client.listTaskLists()).lists.map(l => l.name), ['Reminders']);
    home.collections.push({ href: ERRANDS, displayName: 'Errands', components: ['VTODO'] });
    store[ERRANDS] = [{ href: `${ERRANDS}new.ics`, data: task('new@fm'), etag: '"n1"' }];
    assert.deepEqual((await client.readTasks()).tasks.map(t => t.url), [`${REMINDERS}t.ics`, `${ERRANDS}new.ics`]);
  });

  it('neither fills nor reads the list the event tools keep', async () => {
    const { client, server, home } = taskSetup();
    const listings = () => server.requests.filter(r => r.kind === 'propfind' && r.url === HOME).length;
    const names = async () => (await client.getCalendars()).calendars.map(c => c.displayName);
    await client.listTaskLists();
    assert.deepEqual([await names(), listings()], [['Personal'], 2], 'a task call kept nothing for the event tools');
    home.collections.push({ href: WORK, displayName: 'Work', components: ['VEVENT'] }, { href: ERRANDS, displayName: 'Errands', components: ['VTODO'] });
    assert.deepEqual([(await client.listTaskLists()).lists.length, listings()], [2, 3], 'a task call asked for itself');
    assert.deepEqual([await names(), listings()], [['Personal'], 3], 'the event tools still hold their own');
  });

  it('a new list is asked for as a collection of tasks alone, and is there to use', async () => {
    const { client, server } = taskSetup();
    const { list } = await client.createTaskList('Bills & <rent>');
    const sent = server.requests.find(r => r.kind === 'mkcalendar')!;
    assert.deepEqual([...sent.body!.matchAll(/<([a-z]+:[a-z-]+)/g)].map(m => m[1]),
      ['c:mkcalendar', 'd:set', 'd:prop', 'd:displayname', 'c:supported-calendar-component-set', 'c:comp']);
    assert.match(sent.body!, /<c:comp name="VTODO"\/>/);
    assert.deepEqual(list, { name: 'Bills & <rent>', url: sent.url });
    assert.deepEqual((await client.resolveTaskList('Bills & <rent>')).list, list);
  });

  it('a new task is sent on condition that nothing is there', async () => {
    const { client, server } = taskSetup();
    const list = { name: 'Reminders', url: REMINDERS };
    const { url } = await client.createTask(list, 'n@fm', task('n@fm'));
    assert.equal(server.requests.at(-1)!.ifNoneMatch, '*');
    assert.equal((await client.findTask('n@fm')).task.url, url);
    await assert.rejects(client.createTask(list, 'n@fm', task('n@fm')), /already stored.*look for the id "n@fm"/);
  });

  it('a replace and a delete go only on the version read', async () => {
    const { client, server, store } = taskSetup();
    const { task: read } = await client.findTask('t@fm');
    const changed = task('t@fm').replace('Meeting', 'Changed');
    await client.replaceTask(read, changed);
    assert.equal(server.requests.at(-1)!.ifMatch, '"t1"');
    for (const stale of [() => client.replaceTask(read, 'x'), () => client.deleteTask(read)]) await assert.rejects(stale, /has changed since it was read.*Read it again/);
    assert.equal(store[REMINDERS][0].data, `${changed}\r\n`, 'with the last line break the library took off the read');

    const { task: again } = await client.findTask('t@fm');
    const before = server.requests.length;
    for (const unversioned of [() => client.replaceTask({ ...again, version: '' }, 'x'), () => client.deleteTask({ ...again, version: '' })]) await assert.rejects(unversioned, /without the version/);
    assert.equal(server.requests.length, before, 'refused before any request');

    assert.deepEqual(await client.deleteTask(again), { previousICalendar: `${changed}\r\n` });
    assert.equal(server.requests.at(-1)!.ifMatch, again.version);
    assert.deepEqual((await client.readTasks()).tasks, []);
    await assert.rejects(client.replaceTask(again, 'x'), /has changed since it was read/);
  });

  it('a delete that fails once sent still gives the record back', async () => {
    const { client } = taskSetup(r => (r.kind === 'delete' ? { status: 502, body: '' } : undefined));
    const { task: read } = await client.findTask('t@fm');
    await assert.rejects(client.deleteTask(read), (error: unknown) => {
      assert.ok(error instanceof SeriesWriteError);
      assert.equal(error.previousICalendar, `${task('t@fm')}\r\n`);
      assert.match(error.message, /returned 502.*may have been deleted all the same/);
      return true;
    });
  });

  it('a home that fails, or answers in part, is no answer that there are no task lists', async () => {
    const own = (body: string) => ({ body: multistatus(body) });
    const listed = resp('/dav/calendars/user/probe/reminders/',
      '<d:resourcetype><d:collection/><c:calendar/></d:resourcetype><d:displayname>Reminders</d:displayname>'
      + '<c:supported-calendar-component-set><c:comp name="VTODO"/></c:supported-calendar-component-set>');
    const failedEntry = (name: string) => `<d:response><d:href>/dav/calendars/user/probe/${name}</d:href><d:status>HTTP/1.1 500 Internal Server Error</d:status></d:response>`;
    for (const [answer, message] of [
      [{ status: 503, body: 'down' }, /could not be listed: the server returned 503/],
      [{ status: 200, body: '<html>Sign in</html>' }, /could not be listed/],
      [{ body: multistatus(listed).replace(/<\/d:multistatus>\s*$/, '') }, /not with a whole answer/],
      [own(failedEntry('')), /could not list them/],
      [{ status: 300, ...own(listed) }, /could not be listed: the server returned 300\.$/],
      [{ contentType: 'text/plain', ...own(listed) }, /not with a whole answer/],
    ] as Array<[FakeOverride, RegExp]>) {
      const { client } = taskSetup(r => (r.url === HOME ? answer : undefined));
      await assert.rejects(client.listTaskLists(), message);
    }
    const { client: bare, home } = taskSetup();
    home.collections = [];
    assert.deepEqual((await bare.listTaskLists()).lists, [], 'a home with nothing in it is an answer');
    for (const answer of [{ status: 200, ...own(listed) }, own(failedEntry('') + listed)]) {
      const { client: whole } = taskSetup(r => (r.url === HOME ? answer : undefined));
      assert.deepEqual(await whole.listTaskLists(), { lists: [{ name: 'Reminders', url: REMINDERS }], brokenCollections: undefined });
    }
    const { client } = taskSetup(r => (r.url === HOME ? own(listed + failedEntry('lost/')) : undefined));
    assert.deepEqual(await client.listTaskLists(), { lists: [{ name: 'Reminders', url: REMINDERS }], brokenCollections: [`${HOME}lost/`] });
    for (const call of [client.readTasks(), client.findTask('t@fm'), client.resolveTaskList('Reminders')]) assert.deepEqual((await call).brokenCollections, [`${HOME}lost/`]);
    for (const refused of [client.resolveTaskList('nope'), client.findTask('nope')]) {
      await assert.rejects(refused, /not found.* Separately, a collection in the account failed to list.*whether it was a task list/);
    }
  });

  it('the calendar tools name a calendar the server failed to describe beside a task list', async () => {
    const props = '<d:resourcetype><d:collection/><c:calendar/></d:resourcetype><d:displayname>Reminders</d:displayname>'
      + '<c:supported-calendar-component-set><c:comp name="VTODO"/></c:supported-calendar-component-set>';
    const body = multistatus(resp(new URL(REMINDERS).pathname, props) + resp(new URL(PERSONAL).pathname, '<d:resourcetype/>', '500 Internal Server Error'));
    const { client } = taskSetup(r => (r.url === HOME ? { body } : undefined));
    for (const call of [client.getCalendars(), client.getCalendarEvents()]) {
      await assert.rejects(call, (error: Error) => {
        assert.match(error.message, /listed no calendar these tools can use/);
        assert.ok(error.message.includes(` Separately, a collection in the calendar list failed to list, so nothing in it could be read: "${PERSONAL}"`), error.message);
        return true;
      });
    }
  });

  it('a read cut short is an error in task words, not a short list', async () => {
    const { client } = taskSetup(r => (r.kind === 'query' ? { body: '<?xml version="1.0"?><d:multistatus xmlns:d="DAV:">' } : undefined));
    await assert.rejects(client.readTasks(), (error: Error) => {
      assert.match(error.message, /a read of the task list "Reminders".*what the list holds is unknown/);
      assert.doesNotMatch(error.message, /calendar|event/);
      return true;
    });
  });

  /** The blocks of several records, as one record. */
  const together = (...records: string[]) => ['BEGIN:VCALENDAR', 'VERSION:2.0', ...records.flatMap(r => r.split('\r\n').slice(2, -1)), 'END:VCALENDAR'].join('\r\n');
  const foundAt = (client: CalDAVCalendarClient, id: string) => client.findTask(id).then(({ task: { url } }) => url, (error: Error) => error.message);
  const sent = (requests: FakeRequest[]) => requests.filter(r => ['put', 'delete', 'mkcalendar'].includes(r.kind)).map(r => `${r.kind} ${r.url}`);

  it('a record with an event beside its task is found by id and by url, and an event alone by neither', async () => {
    const { client, server, store } = taskSetup();
    store[REMINDERS] = [{ href: `${REMINDERS}b.ics`, data: together(task('b1'), ical('b1')), etag: '"b1"' }, { href: `${REMINDERS}e.ics`, data: ical('e@fm'), etag: '"e1"' }];
    for (const id of ['b1', `${REMINDERS}b.ics`]) assert.equal(await foundAt(client, id), `${REMINDERS}b.ics`);
    const shown = readTask((await client.findTask('b1')).task.data);
    assert.equal(shown.kind === 'task' && shown.row.outOfShape, 'its record also holds a calendar event');
    for (const change of [completeTaskTool, updateTaskTool]) await assert.rejects(change({ taskId: 'b1', title: 'New' }, client), /its record also holds a calendar event/);
    assert.deepEqual(sent(server.requests), []);
    for (const id of ['e@fm', `${REMINDERS}e.ics`]) await assert.rejects(client.findTask(id), /^InvalidInputError: Task not found/);
    const [{ text }] = await deleteTaskTool({ taskId: `${REMINDERS}b.ics` }, client);
    assert.match(text, /"alsoDeleted":"the calendar event stored in the same record"/);
    assert.deepEqual(sent(server.requests), [`delete ${REMINDERS}b.ics`]);
  });

  it('a record answered from an address not asked for fails the read, and nothing is written', async () => {
    for (const href of ['/dav/calendars/user/probe/reminders/other.ics', '/dav/calendars/user/probe/personal/t.ics', 'https://elsewhere.example.invalid/dav/calendars/user/probe/reminders/t.ics']) {
      for (const taskId of ['t@fm', `${REMINDERS}t.ics`]) {
        const { client, server } = taskSetup(r => (r.kind === 'multiget' ? { body: multistatus(resp(href, etagProp('"t1"') + dataProp(task('t@fm')))) } : undefined));
        for (const write of [deleteTaskTool, completeTaskTool]) await assert.rejects(write({ taskId }, client), /with an address it was not asked for, so nothing was changed/);
        await assert.rejects(client.readTasks(), /with an address it was not asked for/);
        assert.deepEqual(sent(server.requests), [], `${taskId} answered as ${href}`);
      }
    }
  });

  it('a query that names a record outside the list fails the read, though the record is then the one asked for', async () => {
    const outside = '/dav/calendars/user/probe/personal/t.ics';
    const body = multistatus(resp(outside, etagProp('"t1"') + dataProp(task('t@fm'))));
    const { client, server } = taskSetup(r => (r.kind === 'propfind' ? undefined : { body }));
    await assert.rejects(client.findTask('t@fm'), /with an address it was not asked for/);
    assert.deepEqual(server.requests.at(-1)!.hrefs, [outside]);
  });

  it('a query that names a record by an address that cannot be read fails, saying so', async () => {
    const body = multistatus(resp('http://[bad', etagProp('"t1"')));
    const { client } = taskSetup(r => (r.kind === 'query' ? { body } : undefined));
    for (const call of [client.readTasks(), client.findTask('t@fm')]) await assert.rejects(call, /^Error: CalDAV request failed: "Invalid URL"$/);
  });

  it('a task answered under another spelling of the address asked for is found, and written where it was answered', async () => {
    for (const [asked, answered] of [
      ['t@fm', 't%40fm'], ['t%40fm', 't@fm'], ['t~1', 't%7e1'], ['t+1', 't%2B1'], ['t%2f1', 't%2F1'],
    ]) {
      const href = `${REMINDERS}${answered}`;
      const { client, server, store } = taskSetup(r => (r.kind === 'multiget'
        ? { body: multistatus(resp(new URL(href).pathname, etagProp('"t1"') + dataProp(task('t1')))) } : undefined));
      store[REMINDERS] = [{ href, data: task('t1'), etag: '"t1"' }];
      assert.equal(await foundAt(client, `${REMINDERS}${asked}`), href);
      await deleteTaskTool({ taskId: `${REMINDERS}${asked}` }, client);
      assert.deepEqual([sent(server.requests), store[REMINDERS]], [[`delete ${href}`], []]);
    }
  });

  /** A task in the form these tools write, which they can therefore change. */
  const editableTask = (uid: string) => ['BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VTODO', `UID:${uid}`, 'SUMMARY:Task', 'STATUS:NEEDS-ACTION', 'END:VTODO', 'END:VCALENDAR'].join('\r\n');

  const taskWrites = [
    ['delete', 'delete', (client: CalDAVCalendarClient, taskId: string) => deleteTaskTool({ taskId }, client)],
    ['complete', 'put', (client: CalDAVCalendarClient, taskId: string) => completeTaskTool({ taskId }, client)],
    ['update', 'put', (client: CalDAVCalendarClient, taskId: string) => updateTaskTool({ taskId, title: 'New' }, client)],
  ] as const;

  const stored = (href: string, data = editableTask('a1')): FakeResource => ({ href, data, etag: '"t1"' });
  const answerOf = (...records: FakeResource[]) => ({ body: multistatus(records.map(({ href, data, etag }) =>
    resp(new URL(href).pathname, (etag === undefined ? '' : etagProp(etag)) + dataProp(data))).join('')) });
  const [plain, encoded] = [stored(`${REMINDERS}t@fm`, editableTask('p1')), stored(`${REMINDERS}t%40fm`, editableTask('n1'))];

  /** A server that holds `held` in Reminders and answers every read by url with `answered`, in that order. */
  function answeringUrlWith(answered: FakeResource[], held = answered) {
    const setup = taskSetup(r => (r.kind === 'multiget' ? answerOf(...answered) : undefined));
    setup.store[REMINDERS] = [...held];
    return setup;
  }

  const SUB = `${REMINDERS}sub/`;
  /** Task lists one inside the other, the inner holding `held`; `answers` is what each answers a read by url with. */
  function nestedSetup(listed: string[], held: FakeResource[], answers: Record<string, FakeOverride>) {
    const setup = taskSetup(r => (r.kind === 'multiget' ? answers[r.url] : undefined));
    setup.home.collections = listed.map(href => ({ href, displayName: href === SUB ? 'Sub' : 'Reminders', components: ['VTODO'] }));
    // A write goes to the store of the innermost folder.
    setup.store[SUB] = [...held];
    return setup;
  }
  const NESTED_ORDERS = [[REMINDERS, SUB], [SUB, REMINDERS]];

  for (const [what, verb, write] of taskWrites) {
    it(`${what} by url reaches the task at the url as passed, where the server answers with one at another spelling too`, async () => {
      const outcomes: unknown[] = [];
      const wanted: unknown[] = [];
      for (const [asked, other] of [[plain, encoded], [encoded, plain]]) {
        for (const answered of [[other, asked], [asked, other]]) {
          const { client, server, store } = answeringUrlWith(answered);
          const { message } = await outcomeOf(write(client, asked.href));
          const cell = { asked: asked.href, answeredFirst: answered[0].href };
          outcomes.push({ ...cell, message, sent: sent(server.requests), other: store[REMINDERS].find(o => o.href === other.href) });
          wanted.push({ ...cell, message: undefined, sent: [`${verb} ${asked.href}`], other });
        }
      }
      assert.deepEqual(outcomes, wanted);
    });

    it(`${what} by url is refused where the server answers at several other spellings, and the url is not looked up as an id`, async () => {
      // One of the two addresses is answered twice.
      const { client, server } = answeringUrlWith([plain, encoded, encoded], [plain, encoded]);
      const { message } = await outcomeOf(write(client, `${REMINDERS}%74@fm`));
      assert.deepEqual(sent(server.requests), []);
      assert.equal(server.requests.at(-1)!.kind, 'multiget', 'no query after the read');
      assert.equal(message, 'Error: The server answered the read of the url passed as taskId with tasks or other records at 2 addresses, none of them the address as it was passed, '
        + 'so nothing was changed. Try the call again with the task\'s url spelled as list_tasks gives it; a failure that persists is the server, not this request.');
    });

    it(`${what} by the url of an event writes nothing to a task answered at another spelling`, async () => {
      const event = stored(encoded.href, ical('e@fm'));
      for (const answered of [[plain, event], [event, plain]]) {
        const { client, server } = answeringUrlWith(answered);
        const { message } = await outcomeOf(write(client, encoded.href));
        assert.deepEqual(sent(server.requests), []);
        assert.match(`${message}`, /^InvalidInputError: Task not found/);
      }
    });

    it(`${what} by a url inside nested lists reaches the task at the url as passed, whichever list answers with it`, async () => {
      const [asked, other] = [stored(`${SUB}t%40fm`), stored(`${SUB}t@fm`)];
      for (const listed of NESTED_ORDERS) {
        const { client, server } = nestedSetup(listed, [asked, other], { [listed[0]]: answerOf(other), [listed[1]]: answerOf(asked) });
        const { message } = await outcomeOf(write(client, asked.href));
        assert.deepEqual([message, sent(server.requests)], [undefined, [`${verb} ${asked.href}`]]);
      }
    });

    it(`${what} by the url of an event inside nested lists writes nothing to a task the other list answers with`, async () => {
      const [event, other] = [stored(`${SUB}t%40fm`, ical('e@fm')), stored(`${SUB}t@fm`)];
      for (const listed of NESTED_ORDERS) {
        const { client, server } = nestedSetup(listed, [event, other], { [REMINDERS]: answerOf(event), [SUB]: answerOf(other) });
        const { message } = await outcomeOf(write(client, event.href));
        assert.deepEqual(sent(server.requests), []);
        assert.match(`${message}`, /^InvalidInputError: Task not found/);
      }
    });

    it(`${what} is refused where the task at the url as passed came without its version, though one at another spelling is whole`, async () => {
      const { client, server } = answeringUrlWith([plain, { ...encoded, etag: undefined }]);
      const { message } = await outcomeOf(write(client, encoded.href));
      assert.deepEqual(sent(server.requests), []);
      assert.ok(message?.startsWith(`Error: The task at "${encoded.href}" was read without the version`), message);
    });
  }

  it('a url inside nested lists fails where the read of either does, though the other has the task', async () => {
    const asked = stored(`${SUB}t@fm`);
    for (const [first, second] of NESTED_ORDERS) {
      const { client, server } = nestedSetup([first, second], [asked], { [first]: answerOf(asked), [second]: { status: 503, body: 'down' } });
      await assert.rejects(deleteTaskTool({ taskId: asked.href }, client), /503/);
      assert.deepEqual(sent(server.requests), []);
    }
  });

  it('a url passed with a fragment is the address without it', async () => {
    const { client, server } = answeringUrlWith([plain, encoded]);
    const { message } = await outcomeOf(deleteTaskTool({ taskId: `${encoded.href}#x` }, client));
    assert.deepEqual([message, sent(server.requests)], [undefined, [`delete ${encoded.href}`]]);
  });

  it('an event the server names in answer to a query for tasks is not listed', async () => {
    const named = ['t.ics', 'e.ics'].map(name => resp(new URL(`${REMINDERS}${name}`).pathname, etagProp('"1"'))).join('');
    const { client } = taskSetup(r => (r.kind === 'query' ? { body: multistatus(named) } : undefined));
    assert.deepEqual((await client.readTasks()).tasks.map(({ url }) => url), [`${REMINDERS}t.ics`]);
  });

  it('a task is found at an address the server answers for twice, with an event first', async () => {
    const { client } = answeringUrlWith([stored(plain.href, ical('e@fm')), plain]);
    const { value, message } = await outcomeOf(client.findTask(plain.href));
    assert.deepEqual([message, value?.task.data], [undefined, plain.data]);
  });

  for (const [what, , write] of taskWrites) {
    it(`a task read by id and answered at another spelling of the address its query named fails the read, and ${what} writes nothing`, async () => {
      const [own, victim] = [['t@fm', 'a1'], ['t%40fm', 'v1']].map(([name, uid]) =>
        ({ href: `${REMINDERS}${name}`, data: editableTask(uid), etag: '"t1"' }));
      const { client, server, store } = taskSetup(r => (r.kind === 'multiget'
        ? { body: multistatus(resp(new URL(victim.href).pathname, etagProp('"t1"') + dataProp(own.data))) } : undefined));
      store[REMINDERS] = [own, victim];
      const { message } = await outcomeOf(write(client, 'a1'));
      assert.deepEqual(sent(server.requests), [], `${message}`);
      assert.match(`${message}`, /with an address it was not asked for, so nothing was changed/);
      assert.deepEqual(store[REMINDERS], [own, victim]);
    });
  }

  it('an encoded slash, a last slash, an added query or an escape that does not decode makes another address, and nothing is written', async () => {
    for (const [asked, answered] of [
      ['a%2Fb', 'a/b'], ['a/b', 'a%2Fb'], ['t.ics', 't.ics/'], ['t.ics', ''], ['t%FF.ics', 't%25FF.ics'], ['t%25FF.ics', 't%FF.ics'], ['t.ics', 't.ics?x=1'], ['t.ics?x=1', 't.ics?x=2'],
    ]) {
      const { pathname, search } = new URL(`${REMINDERS}${answered}`);
      const { client, server } = taskSetup(r => (r.kind === 'multiget'
        ? { body: multistatus(resp(pathname + search, etagProp('"t1"') + dataProp(task('t1')))) } : undefined));
      await assert.rejects(deleteTaskTool({ taskId: `${REMINDERS}${asked}` }, client), /with an address it was not asked for, so nothing was changed/, `${asked} answered as ${answered}`);
      assert.deepEqual(sent(server.requests), []);
    }
  });

  it('a write answered with a list of results may have been done, whatever the list says', async () => {
    const weekly = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VTODO', 'UID:w1', 'DTSTART;VALUE=DATE:20360102', 'DUE;VALUE=DATE:20360102',
      'RRULE:FREQ=WEEKLY', 'STATUS:NEEDS-ACTION', 'END:VTODO', 'END:VCALENDAR'].join('\r\n');
    const clock = { now: Date.UTC(2036, 0, 1), configuredZone: 'UTC' };
    for (const status of ['200 OK', '403 Forbidden']) {
      const body = multistatus(`<d:response><d:href>/dav/calendars/user/probe/reminders/w.ics</d:href><d:status>HTTP/1.1 ${status}</d:status></d:response>`);
      const { client, store } = taskSetup(r => (r.kind === 'put' || r.kind === 'delete' ? { status: 207, body } : undefined));
      store[REMINDERS] = [{ href: `${REMINDERS}w.ics`, data: weekly, etag: '"w1"' }];

      await assert.rejects(completeTaskTool({ taskId: 'w1' }, client, clock),
        /change the task: the server answered with a list of results \(207\).* The task may have been changed all the same\. Look at it with list_tasks before trying again\.$/);
      assert.match(store[REMINDERS][0].data, /DUE;VALUE=DATE:20360109/, 'the server did move it on');

      await assert.rejects(createTaskTool({ listId: 'Reminders', title: 'New' }, client, clock), (error: Error) => {
        const id = /^UID:(.*)$/m.exec(store[REMINDERS][1].data)![1].trim();
        assert.match(error.message, /store the task: .*\(207\).* The task may be stored all the same: look for the id /);
        assert.ok(error.message.includes(`"${id}" with list_tasks before trying again`), error.message);
        return true;
      });

      const held = store[REMINDERS][0].data;
      await assert.rejects(deleteTaskTool({ taskId: 'w1' }, client), (error: unknown) => {
        assert.ok(error instanceof SeriesWriteError);
        assert.match(error.message, /delete the task: .*\(207\).* The task may have been deleted all the same\. Look at it with list_tasks/);
        assert.equal(error.previousICalendar.trimEnd(), held.trimEnd());
        return true;
      });
    }
  });

  it('a list name that would read back as another is refused, and one that would not can be used once', async () => {
    const { client, server } = taskSetup();
    for (const [name, shown] of [['1.0', '1'], ['1e3', '1000'], ['TRUE', 'true'], ['a &amp; b', 'a & b']]) {
      await assert.rejects(client.createTaskList(name), (error: Error) => {
        assert.equal(error.name, 'InvalidInputError');
        assert.ok(error.message.startsWith(`A task list named "${name}" would be shown as "${shown}"`), error.message);
        return true;
      });
    }
    assert.deepEqual(server.requests, []);
    for (const name of ['2036', 'a & b', '1.5', '007']) {
      assert.equal((await client.createTaskList(name)).list.name, name);
      await assert.rejects(client.createTaskList(name), /is already there/);
    }
    assert.equal(sent(server.requests).length, 4);
  });

  it('a task is found by the id its row shows, not by that of a changed occurrence before it', async () => {
    const { client, store } = taskSetup();
    const decoy = task('decoy').replace('END:VTODO', 'RECURRENCE-ID:20360101T000000Z\r\nEND:VTODO');
    store[REMINDERS] = [{ href: `${REMINDERS}d.ics`, data: together(decoy, task('real')), etag: '"d1"' }];
    const [row] = (await client.readTasks()).tasks.map(({ data }) => readTask(data));
    assert.equal(row.kind === 'task' && row.row.id, 'real');
    assert.equal(await foundAt(client, 'real'), `${REMINDERS}d.ics`);
    await assert.rejects(client.findTask('decoy'), /^InvalidInputError: Task not found/);
    store[REMINDERS][0].data = together(decoy, task('real').replace('UID:real\r\n', ''));
    await assert.rejects(client.findTask('decoy'), /^InvalidInputError: Task not found/, 'a row that shows no id');
  });

  it('a new task goes inside a list whose address has no last slash', async () => {
    const { client, server, home } = taskSetup();
    const url = `${HOME}noslash`;
    home.collections.push({ href: url, displayName: 'No slash', components: ['VTODO'] });
    const { list } = await client.resolveTaskList('No slash');
    assert.deepEqual([list.url, await client.createTask(list, 'new-task', task('new-task'))], [url, { url: `${url}/new-task.ics` }]);
    assert.deepEqual(sent(server.requests), [`put ${url}/new-task.ics`]);
  });
});
