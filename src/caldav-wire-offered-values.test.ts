// The CalDAV client against tsdav's real request and parse code, behind a fake server answering
// raw multistatus XML (src/testing/caldav-fake-server.ts). The caldav-client-*.test.ts files stub what
// tsdav returns; these tests cover what tsdav makes of the bytes a server sends.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { toolJson } from './coerce.js';
import { buildAmbiguousEventNote, calendarEventBody } from './response-formatters.js';
import { deleteTaskTool, listTaskListsTool, listTasksTool } from './task-tools.js';
import {
  makeFakeCalDAVServer, makeFakeServerDAVClient, type FakeResource,
} from './testing/caldav-fake-server.js';
import { HOME, ical, outcomeOf, PERSONAL, sentBy, WORK } from './testing/caldav-wire-helpers.js';

describe('a refusal offers a value to pass back only where it shows it whole (#357)', () => {
  const [REMINDERS, ERRANDS] = [`${HOME}reminders/`, `${HOME}errands/`];
  const collection = (href: string, displayName: string, component = 'VEVENT') => ({ href, displayName, components: [component] });
  const LISTED = [collection(PERSONAL, 'Personal'), collection(WORK, 'Work'), collection(REMINDERS, 'Reminders', 'VTODO'), collection(ERRANDS, 'Errands', 'VTODO')];

  function accountWith(store: Record<string, FakeResource[]>, collections = LISTED) {
    const server = makeFakeCalDAVServer(structuredClone(store), undefined, { href: HOME, collections });
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    (client as any).client = makeFakeServerDAVClient([], server, {});
    return { client, server };
  }
  type Client = CalDAVCalendarClient;
  const event = (href: string, uid: string): FakeResource => ({ href, data: ical(uid), etag: '"e1"' });
  const jsonOf = ([{ text }]: Array<{ text: string }>) => JSON.parse(text.slice(text.search(/^\[/m)).split('\n\nNote:')[0]);
  const refusalOf = async (call: Promise<unknown>) => (await outcomeOf(call)).message ?? assert.fail('not refused');

  /** What the read a refusal says to call gives, called as it says. */
  async function readNamedIn(message: string, client: Client, eventId?: string): Promise<any> {
    const [, tool, status] = /\bcall (\w+)(?: with status "(\w+)")?/.exec(message) ?? [];
    if (tool === 'get_calendar_event') {
      assert.ok(message.includes('call get_calendar_event with this same eventId'), message);
      const { event: found, otherCopies } = await client.getCalendarEventById(eventId!);
      return JSON.parse(toolJson(calendarEventBody(found, otherCopies)));
    }
    if (tool === 'list_tasks') return jsonOf(await listTasksTool({ status }, 50, client));
    if (tool === 'list_task_lists') return jsonOf(await listTaskListsTool(client));
    if (tool === 'list_calendars') return JSON.parse(toolJson((await client.getCalendars()).calendars));
    return assert.fail(`names no read: ${message}`);
  }
  const NOT_AS_SHOWN = /cut or altered, so do not pass it as shown/;
  const noneShown = () => assert.fail('the read gives nothing that the refusal shows');

  const ASKED = `${PERSONAL}asked.ics`;
  const LONG = 'is longer than an error message shows';
  const ALTERED = 'holds a character an error message does not show';
  /** Each refusal that offers an event's own id: `other` is what else the url matches. */
  const idSites: Array<[what: string, other: FakeResource, offered: (id: string) => string, unshown: (why: string) => string, none: string]> = [
    ['a url that is another record\'s id', event(`${WORK}decoy.ics`, ASKED),
      id => `; pass its own id "${id}" as eventId to act on it. Other records`,
      why => `; its own id reaches it alone but ${why}, so to act on it call get_calendar_event with this same eventId and pass the \`id\` it returns as eventId. Other records`,
      '; no event id reaches that record alone through this server.'],
    ['a url that is the id of a record that is not whole', { ...event(`${WORK}partial.ics`, ASKED), query: 'noetag' },
      id => `, pass its own id "${id}" as eventId; it reaches that record alone.`,
      why => `, call get_calendar_event with this same eventId and pass the \`id\` it returns as eventId; that id reaches that record alone but ${why}.`,
      ' Retry the call: this refusal lifts if'],
  ];
  for (const [site, other, offered, unshown, none] of idSites) {
    const make = (uid: string) => accountWith({ [PERSONAL]: [event(ASKED, uid)], [WORK]: [other] });

    for (const [what, uid, why] of [
      ['of 321 characters', `${'x'.repeat(318)}@fm`, LONG],
      ['with a double quote', 'a"b@fm', ALTERED],
      ['with a tab', 'a\tb@fm', ALTERED],
      ['with a next-line character', 'a\u0085b@fm', ALTERED],
      ['with a bidi override', 'a\u202Eb@fm', ALTERED],
    ]) {
      it(`${site}: an own id ${what} is not offered as shown, and the read named gives one that reaches the record`, async () => {
        const { client, server } = make(uid);
        const message = await refusalOf(client.deleteCalendarEvent(ASKED));
        assert.ok(!message.includes('pass its own id'), message);
        const { id } = await readNamedIn(message, client, ASKED);
        await outcomeOf(client.deleteCalendarEvent(id));
        assert.deepEqual(sentBy(server.requests), [`delete ${ASKED}`]);
        assert.ok(message.includes(unshown(why)), message);
      });
    }

    it(`${site}: an own id of 320 characters is offered, and reaches the record`, async () => {
      const uid = `${'x'.repeat(317)}@fm`;
      const { client, server } = make(uid);
      const message = await refusalOf(client.deleteCalendarEvent(ASKED));
      assert.ok(message.includes(offered(uid)), message);
      assert.ok(!message.includes('call get_calendar_event'), message);
      await client.deleteCalendarEvent(uid);
      assert.deepEqual(sentBy(server.requests), [`delete ${ASKED}`]);
    });

    it(`${site}: an own id no request can carry is not offered, nor the read that would give it`, async () => {
      const { client } = make('a\u0001b@fm');
      const message = await refusalOf(client.deleteCalendarEvent(ASKED));
      assert.ok(message.includes(none), message);
      assert.doesNotMatch(message, /pass its own id|call get_calendar_event/);
      const { event: found } = await client.getCalendarEventById(ASKED);
      assert.match(await refusalOf(client.deleteCalendarEvent(found.id)), /a character that no XML request can carry\. Pass an event id or url from list_calendar_events\.$/);
    });
  }

  const cut = (what: string, read: string) => ` At least one ${what} listed here is cut or altered, so do not pass it as shown: ${read}.`;
  const COPY_READ = cut('url', 'call get_calendar_event with this same eventId and pass the whole url from the event\'s `url` or from `otherCopies` as eventId');
  const OTHER_COPY_READ = cut('url', 'call get_calendar_event with this same eventId and pass the whole url from `otherCopies` as eventId');
  const longIn = (list: string) => `${list}${'n'.repeat(400)}.ics`;
  const urlsOf = (read: any): string[] => [read.url, ...(read.otherCopies ?? []).map((c: any) => c.url)];

  const copySites: Array<[what: string, id: string, long: string, store: (long: string) => Record<string, FakeResource[]>]> = [
    ['the first copy of an id two records share', 'plan@fm', longIn(PERSONAL),
      long => ({ [PERSONAL]: [event(long, 'plan@fm')], [WORK]: [event(`${WORK}b.ics`, 'plan@fm')] })],
    ['a later copy of an id two records share', 'plan@fm', longIn(WORK),
      long => ({ [PERSONAL]: [event(`${PERSONAL}a.ics`, 'plan@fm')], [WORK]: [event(long, 'plan@fm')] })],
    ['the whole copy of an id also matched to a record that is not whole', 'plan@fm', longIn(PERSONAL),
      long => ({ [PERSONAL]: [event(long, 'plan@fm')], [WORK]: [{ ...event(`${WORK}b.ics`, 'plan@fm'), query: 'noetag' }] })],
    ['the record whose id is the url passed', ASKED, longIn(WORK),
      long => ({ [PERSONAL]: [event(ASKED, 'asked@fm')], [WORK]: [event(long, ASKED)] })],
  ];
  for (const [what, id, long, store] of copySites) {
    it(`${what}, at a url past the limit, is not offered as shown, and the read named gives the whole url`, async () => {
      const { client, server } = accountWith(store(long));
      const message = await refusalOf(client.deleteCalendarEvent(id));
      assert.match(message, NOT_AS_SHOWN);
      const url = urlsOf(await readNamedIn(message, client, id)).find(u => message.includes(`${u.slice(0, 320)}…`)) ?? noneShown();
      await client.deleteCalendarEvent(url);
      assert.deepEqual(sentBy(server.requests), [`delete ${long}`]);
      assert.ok(message.endsWith(id === ASKED ? OTHER_COPY_READ : COPY_READ), message);
    });

    it(`${what}, at a url of 320 characters, is offered with nothing added`, async () => {
      const list = long.slice(0, long.lastIndexOf('/') + 1);
      const url = `${list}${'n'.repeat(316 - list.length)}.ics`;
      const message = await refusalOf(accountWith(store(url)).client.deleteCalendarEvent(id));
      assert.ok(message.includes(`("${url}")`), message);
      assert.doesNotMatch(message, /cut or altered/);
    });
  }

  it('every url the refusal of a url that is another record\'s id says to pass instead reaches a record', async () => {
    const stored = { [PERSONAL]: [event(ASKED, 'asked@fm')], [WORK]: [event(longIn(WORK), ASKED)] };
    const { client } = accountWith(stored);
    const message = await refusalOf(client.deleteCalendarEvent(ASKED));
    const { url, otherCopies } = await readNamedIn(message, client, ASKED);
    const named = [...(message.includes('the event\'s `url`') ? [url] : []), ...otherCopies.map((c: any) => c.url)];
    const sent = await Promise.all(named.map(async (passed) => {
      const fresh = accountWith(stored);
      await outcomeOf(fresh.client.deleteCalendarEvent(passed));
      return sentBy(fresh.server.requests);
    }));
    assert.deepEqual(sent, [[`delete ${longIn(WORK)}`]]);
  });

  const thirteen = Array.from({ length: 13 }, (_, i) => event(i === 12 ? longIn(PERSONAL) : `${PERSONAL}c${i}.ics`, 'plan@fm'));
  const beside: Array<[what: string, id: string, store: Record<string, FakeResource[]>, holds: string]> = [
    ['the record at the url passed', longIn(PERSONAL), { [PERSONAL]: [event(longIn(PERSONAL), 'asked@fm')], [WORK]: [event(`${WORK}b.ics`, longIn(PERSONAL))] }, 'n…"); pass its own id "asked@fm"'],
    ['a record that is not whole', 'plan@fm', { [PERSONAL]: [event(`${PERSONAL}a.ics`, 'plan@fm')], [WORK]: [{ ...event(longIn(WORK), 'plan@fm'), query: 'noetag' }] }, 'n…"). To act on a copy'],
    ['a copy past the ones listed', 'plan@fm', { [PERSONAL]: thirteen }, '…and 1 more'],
  ];
  for (const [what, id, store, holds] of beside) {
    it(`a refusal adds nothing for the long url of ${what}, which it does not offer`, async () => {
      const message = await refusalOf(accountWith(store).client.deleteCalendarEvent(id));
      assert.ok(message.includes(holds), message);
      assert.doesNotMatch(message, /cut or altered/);
    });
  }

  it('the note on an id two records share points at the whole url in `otherCopies`, which reaches the copy', async () => {
    const { client, server } = accountWith({ [PERSONAL]: [event(`${PERSONAL}a.ics`, 'plan@fm')], [WORK]: [event(longIn(WORK), 'plan@fm')] });
    const { otherCopies, addressedByUrl, addressCollision } = await client.getCalendarEventById('plan@fm');
    const note = buildAmbiguousEventNote(otherCopies, addressedByUrl, addressCollision);
    assert.ok(note.endsWith(cut('url', 'the whole url is in `otherCopies`')), note);
    await client.deleteCalendarEvent(otherCopies![0].url);
    assert.deepEqual(sentBy(server.requests), [`delete ${longIn(WORK)}`]);
  });

  const task = (href: string, status = 'NEEDS-ACTION'): FakeResource =>
    ({ href, data: ical('t@fm', 'Water the plants', [`STATUS:${status}`]).replaceAll('VEVENT', 'VTODO').replace(/^DTEND.*\r\n/m, ''), etag: '"t1"' });

  it('a completed task at a url past the limit is not offered as shown, and the read named gives the whole url', async () => {
    const long = longIn(ERRANDS);
    const { client, server } = accountWith({ [REMINDERS]: [task(`${REMINDERS}t.ics`)], [ERRANDS]: [task(long, 'COMPLETED')] });
    const message = await refusalOf(client.findTask('t@fm'));
    assert.match(message, NOT_AS_SHOWN);
    const { url } = (await readNamedIn(message, client)).find((row: any) => message.includes(`${row.url.slice(0, 320)}…`)) ?? noneShown();
    await deleteTaskTool({ taskId: url }, client);
    assert.deepEqual(sentBy(server.requests), [`delete ${long}`]);
    assert.ok(message.endsWith(cut('url', 'call list_tasks with status "all" and pass the `url` of that task\'s row as taskId')), message);
  });

  it('tasks at whole urls are offered with nothing added, whatever is past the ones listed', async () => {
    const tasks = thirteen.map(({ href }) => task(href.replace(PERSONAL, REMINDERS)));
    const message = await refusalOf(accountWith({ [REMINDERS]: tasks }).client.findTask('t@fm'));
    assert.ok(message.endsWith(', …and 1 more. Pass the url of the one you mean as taskId.'), message);
  });

  const FAR = `${HOME}${'c'.repeat(200)}/`;
  const kinds = [
    { kind: 'calendar', component: 'VEVENT', read: 'call list_calendars and pass that calendar\'s `id` as calendarId', key: 'id',
      open: async (client: Client, id: string) => { await client.getCalendarEvents(id, 50, '2026-03-01', '2026-05-30'); } },
    { kind: 'task list', component: 'VTODO', read: 'call list_task_lists and pass that list\'s `url` as listId', key: 'url',
      open: async (client: Client, id: string) => { await listTasksTool({ listId: id }, 50, client); } },
  ];
  for (const { kind, component, read, key, open } of kinds) {
    const over = (...named: Array<[href: string, name: string]>) => accountWith({}, named.map(([href, name]) => collection(href, name, component)));
    const near = `${HOME}near/`;

    const cases: Array<[what: string, name: string, asked: string, listed: string, noun: string]> = [
      ['sharing a name, at a url past the limit', 'Near', 'Near', `"Near" ("${FAR.slice(0, 200)}…")`, 'url'],
      ['with a name of 61 characters', 'k'.repeat(61), 'nope', `"${'k'.repeat(60)}…"`, 'name or url'],
      ['with a double quote in its name', 'The "old" one', 'nope', '"The \'old\' one"', 'name or url'],
      ['with no name, at a url past the limit', '', 'nope', `"${FAR.slice(0, 200)}…"`, 'name or url'],
    ];
    for (const [what, name, asked, listed, noun] of cases) {
      it(`a ${kind} ${what} is not offered as shown, and the read named gives what reaches it`, async () => {
        const { client, server } = over([near, 'Near'], [FAR, name]);
        const message = await refusalOf(open(client, asked));
        assert.ok(message.includes(listed), message);
        assert.match(message, NOT_AS_SHOWN);
        const found = (await readNamedIn(message, client)).find((entry: any) => entry.url !== near) ?? noneShown();
        await open(client, found[key]);
        assert.deepEqual(server.requests.filter(r => r.kind === 'query').map(r => r.url), [FAR]);
        assert.ok(message.endsWith(cut(noun, read)), message);
      });
    }

    it(`a ${kind} shown whole is offered with nothing added, whatever is past the ones listed`, async () => {
      const at200 = `${HOME}${'c'.repeat(199 - HOME.length)}/`;
      const first = Array.from({ length: 18 }, (_, i): [string, string] => [`${HOME}l${i}/`, `L${i}`]);
      const missing = await refusalOf(open(over(...first, [near, 'k'.repeat(60)], [at200, ''], [FAR, '']).client, 'nope'));
      assert.ok(missing.endsWith(`"${'k'.repeat(60)}", "${at200}", …and 1 more.`), missing);
      const shared = await refusalOf(open(over(...first.map(([href]): [string, string] => [href, 'Same']), [near, 'Same'], [at200, 'Same'], [FAR, 'Same']).client, 'Same'));
      assert.ok(shared.includes(`"Same" ("${at200}"), …and 1 more. `), shared);
      assert.doesNotMatch(shared, /cut or altered/);
    });
  }
});
