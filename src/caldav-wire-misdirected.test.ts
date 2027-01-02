// The CalDAV client against tsdav's real request and parse code, behind a fake server answering
// raw multistatus XML (src/testing/caldav-fake-server.ts). The caldav-client-*.test.ts files stub what
// tsdav returns; these tests cover what tsdav makes of the bytes a server sends.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { buildAmbiguousEventNote, buildUnusableCopiesNote } from './response-formatters.js';
import {
  dataProp, etagProp, multistatus, resp, type FakeRequest, type FakeResource,
} from './testing/caldav-fake-server.js';
import { HOME, homeSetup, ORIGIN, outcomeOf, PERSONAL, sentBy, WORK } from './testing/caldav-wire-helpers.js';

describe('the event tools use only a record that was asked for and is inside its calendar (#347)', () => {
  const ASKED = `${PERSONAL}asked.ics`;
  const ELSEWHERE = 'https://elsewhere.example.invalid/dav/calendars/user/probe/personal/';
  const NAMED = [[PERSONAL, 'Personal'], [WORK, 'Work']] as Array<[string, string]>;
  const MISDIRECTED = 'at an address that was not asked for or is not inside';
  const NO_ID = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', 'DTSTART:20360401T100000Z', 'SUMMARY:No id', 'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
  const OWN_ADDRESS_SET = '<c:calendar-user-address-set><d:href>mailto:me@example.com</d:href></c:calendar-user-address-set>';

  /** An invitation this account can delete, change the free/busy of, and answer. */
  const invitation = (uid: string, summary: string) => ['BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', `UID:${uid}`, 'DTSTART:20360401T100000Z',
    'DTEND:20360401T110000Z', `SUMMARY:${summary}`, 'ORGANIZER:mailto:olive@example.com', 'ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:me@example.com',
    'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
  const record = (href: string, uid: string, summary: string): FakeResource => ({ href, data: invitation(uid, summary), etag: '"e1"' });
  const answering = (...records: FakeResource[]) => multistatus(records.map(({ href, data, etag }) =>
    resp(href.startsWith(ORIGIN) ? new URL(href).pathname + new URL(href).search : href, (etag === undefined ? '' : etagProp(etag)) + dataProp(data))).join(''));

  /** What replaces the answer to a read: `read` is the way in, by the event's id or by its url. */
  type Answer = (request: FakeRequest, read: 'id' | 'url') => string | undefined;

  function eventSetup(records: Record<string, FakeResource[]>, answer: Answer, calendars = NAMED) {
    const queried = new Set<string>();
    return homeSetup(structuredClone(records), calendars, (request) => {
      if (request.kind === 'propfind' && request.url !== HOME) {
        // Discovery and the address lookup both ask the calendar itself; both get its address set.
        return { body: multistatus(resp(new URL(request.url).pathname, OWN_ADDRESS_SET)) };
      }
      if (request.kind !== 'query' && request.kind !== 'multiget') return undefined;
      const read = request.kind === 'query' || queried.delete(request.url) ? 'id' : 'url';
      const body = answer(request, read);
      // A query that names nothing is not followed by a read of what it named.
      if (request.kind === 'query' && (body || records[request.url]?.some(({ data }) => data.includes(`UID:${request.uid}\r\n`)))) queried.add(request.url);
      return body === undefined ? undefined : { body };
    });
  }

  async function eachTool(id: string, make: () => ReturnType<typeof eventSetup>) {
    const run = async <T>(call: (client: CalDAVCalendarClient) => Promise<T>) => {
      const { client, server, store } = make();
      const { value, message } = await outcomeOf(call(client));
      return { value, message, sent: sentBy(server.requests), store };
    };
    const writes = {
      delete: await run(client => client.deleteCalendarEvent(id)),
      update: await run(client => client.updateCalendarEvent(id, { transparency: 'free' })),
      respond: await run(client => client.respondToCalendarEvent(id, 'accepted')),
    };
    const sent = Object.fromEntries(Object.entries(writes).map(([tool, result]) => [tool, result.sent]));
    return { writes, sent, get: await run(client => client.getCalendarEventById(id)) };
  }
  const NOTHING = { delete: [], update: [], respond: [] };

  function assertRefused({ writes, sent }: Awaited<ReturnType<typeof eachTool>>, listed: string) {
    assert.deepEqual(sent, NOTHING);
    for (const [tool, { message }] of Object.entries(writes)) {
      assert.ok(message?.includes(`The server answered the read of a calendar with a record ${MISDIRECTED} that calendar: ${listed}.`), `${tool}: ${message}`);
      assert.ok(message!.includes('Nothing was changed.'), `${tool}: ${message}`);
    }
  }
  const NOT_NAMED = '(at an address not inside that calendar)';

  const byUrl: Array<[what: string, href: string, listed: string]> = [
    ['another record in the same calendar', `${PERSONAL}other.ics`, `"Personal" ("${PERSONAL}other.ics")`],
    ['a record in another calendar', `${WORK}victim.ics`, `"Personal" ${NOT_NAMED}`],
    ['a record on another origin', `${ELSEWHERE}asked.ics`, `"Personal" ${NOT_NAMED}`],
    ['the calendar\'s own address', PERSONAL, `"Personal" ${NOT_NAMED}`],
  ];
  for (const [what, href, listed] of byUrl) {
    it(`a read by url answered with ${what} is refused by every write, and is not the event`, async () => {
      const other = record(href, 'other@fm', 'Other');
      const stored = { [PERSONAL]: [record(ASKED, 'asked@fm', 'Asked')], [WORK]: [], [ELSEWHERE]: [] } as Record<string, FakeResource[]>;
      if (href !== PERSONAL) stored[new URL('.', href).href].push(other);
      const result = await eachTool(ASKED, () => eventSetup(stored, (_r, read) => (read === 'url' ? answering(other) : undefined)));
      assertRefused(result, listed);
      for (const { store } of Object.values(result.writes)) assert.deepEqual(store, stored);
      assert.equal(result.get.value, undefined);
      assert.ok(result.get.message?.includes(`this server could use as this event: the server answered the read of a calendar with a record ${MISDIRECTED} that calendar: ${listed}.`), result.get.message);
    });
  }

  it('a read by url answered with an event that has no id, at another address, is not the event', async () => {
    const { client } = eventSetup({ [PERSONAL]: [record(ASKED, 'asked@fm', 'Asked')] },
      (_r, read) => (read === 'url' ? answering({ href: `${PERSONAL}noid.ics`, data: NO_ID, etag: '"e1"' }) : undefined));
    const { value, message } = await outcomeOf(client.getCalendarEventById(ASKED));
    assert.equal(value?.event.title, undefined);
    assert.ok(message?.includes(MISDIRECTED), message);
  });

  const OTHER = `${PERSONAL}other.ics`;
  const OTHER_LISTED = `"Personal" ("${OTHER}")`;
  const AT_THAT_URL = 'The record at that url came back missing';
  const TASK = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VTODO', 'UID:task@fm', 'SUMMARY:Task', 'END:VTODO', 'END:VCALENDAR'].join('\r\n');
  const withoutTag = (held: FakeResource): FakeResource => ({ ...held, etag: undefined });
  const notWhole: Array<[what: string, body: string]> = [
    ['an event without its entity tag', answering(withoutTag(record(OTHER, 'other@fm', 'Other')))],
    ['a record without its event data', multistatus(resp(new URL(OTHER).pathname, etagProp('"e1"')))],
    ['a task', answering({ href: OTHER, data: TASK, etag: '"e1"' })],
  ];
  for (const [what, body] of notWhole) {
    const make = () => eventSetup({ [PERSONAL]: [], [WORK]: [] }, (_r, read) => (read === 'url' ? body : undefined));

    it(`a read by url answered with ${what}, at another address, is refused by every write as misdirected`, async () => {
      const result = await eachTool(ASKED, make);
      assertRefused(result, OTHER_LISTED);
      for (const { message } of Object.values(result.writes)) assert.ok(!message!.includes(AT_THAT_URL), message);
    });

    it(`get_calendar_event names ${what}, at another address, as misdirected`, async () => {
      const { value, message } = await outcomeOf(make().client.getCalendarEventById(ASKED));
      assert.equal(value, undefined);
      assert.ok(message?.includes(`found no record this server could use as this event: the server answered the read of a calendar with a record ${MISDIRECTED} that calendar: ${OTHER_LISTED}.`), message);
    });
  }

  for (const [what, etag] of [['without', undefined], ['with', '"e1"']] as const) {
    const held = record(OTHER, ASKED, 'Other');
    const make = () => eventSetup({ [PERSONAL]: [held] }, (_r, read) => (read === 'url' ? answering({ ...held, etag }) : undefined));

    it(`where a url is another record's id and the read by url is answered with that record ${what} its entity tag, nothing is sent`, async () => {
      assertRefused(await eachTool(ASKED, make), OTHER_LISTED);
    });

    it(`where a url is another record's id and the read by url is answered with that record ${what} its entity tag, get_calendar_event lists it as misdirected`, async () => {
      const { event, unreadableCopies } = await make().client.getCalendarEventById(ASKED);
      assert.deepEqual([event.title, unreadableCopies], ['Other', [{ calendar: 'Personal', url: OTHER, misdirected: true }]]);
    });
  }

  it('a record without its entity tag that both reads answer with, at an address the url does not name, is described once for each', async () => {
    const held = withoutTag(record(OTHER, ASKED, 'Other'));
    const result = await eachTool(ASKED, () => eventSetup({ [PERSONAL]: [held] }, (_r, read) => (read === 'url' ? answering(held) : undefined)));
    assertRefused(result, OTHER_LISTED);
    for (const { message } of Object.values(result.writes)) {
      assert.ok(message!.includes(`It matched a record that came back missing its url, its event data, an event with an id, or its entity tag: ${OTHER_LISTED}.`), message);
    }
    assert.ok(result.get.message?.includes(`could not use as this event: ${OTHER_LISTED}.`), result.get.message);
    assert.ok(result.get.message!.includes(`${MISDIRECTED} that calendar: ${OTHER_LISTED}.`), result.get.message);
  });

  for (const [what, asked, href, expected] of [
    ['at the calendar\'s own address is an answer that could not be read', ASKED, PERSONAL, 'The answer from the calendar "Personal" for that url could not be read.'],
    ['at another spelling of the url is the record at that url', `${PERSONAL}t@fm`, `${PERSONAL}t%40fm`,
      `${AT_THAT_URL} its event data, an event with an id, or its entity tag: "Personal" ("${PERSONAL}t%40fm").`],
  ]) {
    it(`a read by url answered with an event without its entity tag ${what}`, async () => {
      const { writes, sent } = await eachTool(asked, () => eventSetup({ [PERSONAL]: [] },
        (_r, read) => (read === 'url' ? answering(withoutTag(record(href, 'other@fm', 'Other'))) : undefined)));
      assert.deepEqual(sent, NOTHING);
      for (const { message } of Object.values(writes)) {
        assert.ok(message?.includes(expected), message);
        assert.ok(!message!.includes(MISDIRECTED), message);
      }
    });
  }

  // The id is offered only where a lookup by it would not be refused in its turn.
  for (const [what, etag, reads, offered] of [
    ['another', '"e1"', 'url', true], ['another', '"e1"', 'id and url', false], ['another without its entity tag', undefined, 'url', true],
  ] as const) {
    it(`a read by url answered with the asked record and ${what} refuses the writes, ${offered ? 'offering' : 'not offering'} the asked record's own id where reads by ${reads} answer so`, async () => {
      const [asked, other] = [record(ASKED, 'asked@fm', 'Asked'), { ...record(`${PERSONAL}other.ics`, 'asked@fm', 'Other'), etag }];
      const result = await eachTool(ASKED, () => eventSetup({ [PERSONAL]: [asked] },
        ({ kind }, read) => (kind === 'multiget' && reads.includes(read) ? answering(asked, other) : undefined)));
      assertRefused(result, `"Personal" ("${PERSONAL}other.ics")`);
      for (const { message } of Object.values(result.writes)) {
        assert.equal(message!.includes('pass its own id "asked@fm" as eventId; it reaches that record alone.'), offered, message);
      }
      assert.equal(result.get.value?.event.title, 'Asked');
      assert.equal(result.get.value.otherCopies, undefined);
      assert.deepEqual(result.get.value.unreadableCopies, [{ calendar: 'Personal', url: `${PERSONAL}other.ics`, misdirected: true }]);
      assert.ok(buildUnusableCopiesNote(result.get.value.unreadableCopies).includes(`${MISDIRECTED} that calendar: "Personal" ("${PERSONAL}other.ics").`));
    });
  }

  it('where the read by url met a misdirected record, no other record\'s url is offered', async () => {
    const decoy = record(`${WORK}decoy.ics`, ASKED, 'Decoy');
    const result = await eachTool(ASKED, () => eventSetup({ [PERSONAL]: [record(ASKED, 'asked@fm', 'Asked')], [WORK]: [decoy] },
      ({ url }, read) => (read === 'url' && url === PERSONAL ? answering(record(`${PERSONAL}other.ics`, 'other@fm', 'Other')) : undefined)));
    assertRefused(result, `"Personal" ("${PERSONAL}other.ics")`);
    for (const { message } of Object.values(result.writes)) {
      assert.ok(!message!.includes(decoy.href), message);
      assert.match(message!, /^Error: .*Retry the call: this refusal lifts if the server answers with no record at such an address\.$/);
    }
  });

  it('where the read by url gave records at two other spellings, no record matched by its id alone is offered', async () => {
    const url = `${PERSONAL}t@fm`;
    const spelled = ['t%40fm', '%74@fm'].map(name => record(`${PERSONAL}${name}`, `${name}-id`, 'Spelled'));
    const work = [{ ...record(`${WORK}partial.ics`, url, 'Partial'), query: 'noetag' as const }, record(`${WORK}decoy.ics`, url, 'Decoy')];
    const result = await eachTool(url, () => eventSetup({ [PERSONAL]: [], [WORK]: work }, (_r, read) => (read === 'url' ? answering(...spelled) : undefined)));
    assert.deepEqual(result.sent, NOTHING);
    for (const { message } of Object.values(result.writes)) {
      assert.ok(message?.includes(`or its entity tag: "Work" ("${WORK}partial.ics").`), message);
      assert.doesNotMatch(message!, /pass its url as eventId|decoy/);
    }
  });

  it('where the read by url gave no record at all, the record matched by its id alone is offered', async () => {
    const work = [{ ...record(`${WORK}partial.ics`, ASKED, 'Partial'), query: 'noetag' as const }, record(`${WORK}copy.ics`, ASKED, 'Copy')];
    const result = await eachTool(ASKED, () => eventSetup({ [PERSONAL]: [], [WORK]: work }, (_r, read) => (read === 'url' ? answering() : undefined)));
    assert.deepEqual(result.sent, NOTHING);
    for (const { message } of Object.values(result.writes)) assert.ok(message?.endsWith(`pass its url as eventId, unless another record's id is that same url: "Work" ("${WORK}copy.ics").`), message);
  });

  for (const [what, etag] of [['another', '"e1"'], ['another without its entity tag', undefined]] as const) {
    it(`a record whose own id is its url is not offered that id, which would read the url again and meet ${what}`, async () => {
      const asked = record(ASKED, ASKED, 'Asked');
      const other = { ...record(`${PERSONAL}other.ics`, 'other@fm', 'Other'), etag };
      const result = await eachTool(ASKED, () => eventSetup({ [PERSONAL]: [asked] },
        ({ kind }, read) => (kind === 'multiget' && read === 'url' ? answering(asked, other) : undefined)));
      assertRefused(result, `"Personal" ("${PERSONAL}other.ics")`);
      for (const { message } of Object.values(result.writes)) assert.doesNotMatch(message!, /pass its own id/);
    });
  }

  it('where a url is also another record\'s id, the addressed record\'s own id is not reported if a lookup by it meets a misdirected record', async () => {
    const asked = record(ASKED, 'asked@fm', 'Asked');
    const collision = async (isMisdirected: boolean) => {
      const { client } = eventSetup({ [PERSONAL]: [asked], [WORK]: [record(`${WORK}decoy.ics`, ASKED, 'Decoy')] }, ({ kind, url, uid, hrefs }) => {
        if (!isMisdirected || url !== WORK) return undefined;
        const named = `${WORK}named.ics`;
        if (kind === 'query') return uid === 'asked@fm' ? multistatus(resp(new URL(named).pathname, etagProp('"e1"'))) : undefined;
        return hrefs[0] === new URL(named).pathname ? answering(asked) : undefined;
      });
      return (await client.getCalendarEventById(ASKED)).addressCollision;
    };
    assert.deepEqual([await collision(false), await collision(true)], [{ addressedUid: 'asked@fm' }, { addressedUid: undefined }]);
  });

  const byId: Array<[what: string, href: string, isNamed: boolean, listed: string]> = [
    ['at an address in another calendar that the query did not name', `${WORK}victim.ics`, false, `"Personal" ${NOT_NAMED}`],
    ['at an address in the same calendar that the query did not name', `${PERSONAL}other.ics`, false, `"Personal" ("${PERSONAL}other.ics")`],
    ['at an address outside the calendar that the query named', `${WORK}victim.ics`, true, `"Personal" ${NOT_NAMED}`],
  ];
  for (const [what, href, isNamed, listed] of byId) {
    it(`a read by id answered ${what} is refused by every write, and is not the event`, async () => {
      const answered = record(href, 'asked@fm', 'Elsewhere');
      const result = await eachTool('asked@fm', () => eventSetup({ [PERSONAL]: [record(ASKED, 'asked@fm', 'Asked')] },
        ({ kind, url }) => (url !== PERSONAL ? undefined : kind === 'multiget' ? answering(answered)
          : isNamed ? multistatus(resp(new URL(href).pathname, etagProp('"e1"'))) : undefined)));
      assertRefused(result, listed);
      assert.equal(result.get.value, undefined);
      assert.ok(result.get.message?.includes(`${MISDIRECTED} that calendar: ${listed}.`), result.get.message);
    });
  }

  it('a read by id answered at another spelling of the address its query named is refused by every write, and is not the event', async () => {
    const [own, victim] = [record(`${PERSONAL}t@fm`, 'a@fm', 'Own'), record(`${PERSONAL}t%40fm`, 'v@fm', 'Victim')];
    const stored = { [PERSONAL]: [own, victim] };
    const result = await eachTool('a@fm', () => eventSetup(stored, ({ kind }) => (kind === 'multiget' ? answering({ ...own, href: victim.href }) : undefined)));
    const listed = `"Personal" ("${victim.href}")`;
    assertRefused(result, listed);
    for (const { store } of Object.values(result.writes)) assert.deepEqual(store, stored);
    assert.equal(result.get.value, undefined);
    assert.ok(result.get.message?.includes(`${MISDIRECTED} that calendar: ${listed}.`), result.get.message);
  });

  for (const [order, calendars] of [['before', NAMED], ['after', [...NAMED].reverse()]] as const) {
    it(`a misdirected record refuses the writes and is disclosed though its own calendar, read ${order === 'before' ? 'after' : 'before'} it, returned that address whole`, async () => {
      const shared = record(`${WORK}shared.ics`, 'asked@fm', 'Work copy');
      const result = await eachTool('asked@fm', () => eventSetup({ [PERSONAL]: [record(ASKED, 'asked@fm', 'Asked')], [WORK]: [shared] },
        ({ kind, url }) => (kind === 'multiget' && url === PERSONAL ? answering(shared) : undefined), calendars));
      assertRefused(result, `"Personal" ${NOT_NAMED}`);
      for (const { message } of Object.values(result.writes)) assert.ok(message!.includes(`pass its url as eventId, unless another record's id is that same url: "Work" ("${WORK}shared.ics").`), message);
      assert.equal(result.get.value?.event.url, `${WORK}shared.ics`);
      assert.deepEqual(result.get.value.unreadableCopies, [{ calendar: 'Personal', misdirected: true }]);
    });
  }

  it('one address answered by two calendars is two misdirected records, and by one calendar twice is one', async () => {
    const other = record(`${WORK}other.ics`, ASKED, 'Other');
    const { client, server } = eventSetup({ [PERSONAL]: [record(ASKED, ASKED, 'Asked')], [WORK]: [record(`${WORK}w.ics`, ASKED, 'Work')] },
      ({ kind }) => (kind === 'multiget' ? answering(other) : undefined));
    const { message } = await outcomeOf(client.deleteCalendarEvent(ASKED));
    assert.deepEqual(sentBy(server.requests), []);
    assert.ok(message?.includes(`The server answered the reads of its calendars with 2 records, each ${MISDIRECTED} the calendar read: "Personal" ${NOT_NAMED}, "Work" ("${WORK}other.ics").`), message);
    const { message: read } = await outcomeOf(client.getCalendarEventById(ASKED));
    assert.ok(read?.includes('2 records'), read);
  });

  it('of one address answered twice under two fragments, the first is the one named', async () => {
    const at = (fragment: string) => record(`${new URL(PERSONAL).pathname}other.ics#${fragment}`, 'other@fm', 'Other');
    const result = await eachTool(ASKED, () => eventSetup({ [PERSONAL]: [] }, (_r, read) => (read === 'url' ? answering(at('a'), at('b')) : undefined)));
    assertRefused(result, `"Personal" ("${PERSONAL}other.ics#a")`);
  });

  it('a record that lacks its entity tag is listed apart from a misdirected one at the same address', async () => {
    const shared = record(`${WORK}shared.ics`, 'asked@fm', 'Shared');
    const make = () => eventSetup({ [PERSONAL]: [record(ASKED, 'asked@fm', 'Asked')], [WORK]: [{ ...shared, query: 'noetag' }] },
      ({ kind, url }) => (kind === 'multiget' && url === PERSONAL ? answering(shared) : undefined));
    const { writes, sent, get } = await eachTool('asked@fm', make);
    assert.deepEqual(sent, NOTHING);
    const misdirected = `he server answered the read of a calendar with a record ${MISDIRECTED} that calendar: "Personal" ${NOT_NAMED}.`;
    for (const { message } of Object.values(writes)) {
      assert.ok(message?.includes(`or its entity tag: "Work" ("${WORK}shared.ics").`), message);
      assert.ok(message!.includes(misdirected), message);
      assert.ok(message!.includes('this refusal lifts only if what was missing comes back and the server answers with no record at such an address.'), message);
    }
    assert.ok(get.message?.includes(`could not use as this event: "Work" ("${WORK}shared.ics"). A retry helps only if the server failed to send the record whole.`), get.message);
    assert.ok(get.message!.includes(misdirected), get.message);
  });

  for (const [asked, answered] of [['t@fm', 't%40fm'], ['t%40fm', 't@fm']]) {
    it(`an event asked for as ${asked} and answered as ${answered} is the one addressed, and is written where it was answered`, async () => {
      const held = record(`${PERSONAL}${answered}`, 't@fm', 'Spelled');
      const result = await eachTool(`${PERSONAL}${asked}`, () => eventSetup({ [PERSONAL]: [held] }, (_r, read) => (read === 'url' ? answering(held) : undefined)));
      assert.deepEqual([result.get.value?.event.title, result.get.value?.addressedByUrl], ['Spelled', true], `${result.get.message}`);
      assert.deepEqual(result.sent, { delete: [`delete ${held.href}`], update: [`put ${held.href}`], respond: [`put ${held.href}`] });
    });
  }

  // A server that holds both records, and one that answers its two reads with two spellings.
  for (const [what, records, byItsUrl] of [
    ['a calendar that holds a record at each', [record(`${PERSONAL}t@fm`, 'passed@fm', 'Passed'), record(`${PERSONAL}t%40fm`, `${PERSONAL}t@fm`, 'Other')], undefined],
    ['two reads that answer with one each', [record(`${PERSONAL}t%40fm`, `${PERSONAL}t@fm`, 'Other')], record(`${PERSONAL}t@fm`, `${PERSONAL}t@fm`, 'Passed')],
  ] as Array<[string, FakeResource[], FakeResource | undefined]>) {
    it(`two spellings of an address are two records, and the writes refuse: ${what}`, async () => {
      const result = await eachTool(`${PERSONAL}t@fm`, () => eventSetup({ [PERSONAL]: records }, (_r, read) => (read === 'url' && byItsUrl ? answering(byItsUrl) : undefined)));
      assert.deepEqual(result.sent, NOTHING);
      for (const { message } of Object.values(result.writes)) assert.match(message!, /is the url of one record and the id of another/);
      assert.deepEqual([result.get.value?.event.title, result.get.value?.otherCopies], ['Passed', [{ calendar: 'Personal', url: `${PERSONAL}t%40fm` }]]);
    });
  }

  it('where two records share an id and a third\'s id is the url of the first, the refusal and the note say which url would be refused, and it is', async () => {
    const [first, second] = [record(`${PERSONAL}first.ics`, 'plan@fm', 'First'), record(`${WORK}second.ics`, 'plan@fm', 'Second')];
    const stored = { [PERSONAL]: [first], [WORK]: [second, record(`${WORK}third.ics`, first.href, 'Third')] };
    const lookup = (id: string) => eachTool(id, () => eventSetup(stored, () => undefined));
    const exception = 'unless another record\'s id is that same url.';

    const shared = await lookup('plan@fm');
    assert.deepEqual(shared.sent, NOTHING);
    for (const { message } of Object.values(shared.writes)) {
      assert.ok(message?.includes(`The copies are: "Personal" ("${first.href}"), "Work" ("${second.href}").`), message);
      assert.ok(message!.includes(`this tool accepts it wherever it accepts an id, ${exception}`), message);
    }
    const { otherCopies, addressedByUrl, addressCollision } = shared.get.value!;
    const note = buildAmbiguousEventNote(otherCopies, addressedByUrl, addressCollision);
    assert.ok(note.endsWith(`which they accept wherever they accept an id, ${exception}`), note);

    const byFirst = await lookup(first.href);
    assert.deepEqual(byFirst.sent, NOTHING);
    for (const { message } of Object.values(byFirst.writes)) assert.match(message!, /no event id reaches that record alone through this server/);
    assert.deepEqual((await lookup(second.href)).sent, { delete: [`delete ${second.href}`], update: [`put ${second.href}`], respond: [`put ${second.href}`] });
  });

  it('where a url is another record\'s id, and that record\'s own url is a third\'s id, the refusal says which url would be refused, and it is', async () => {
    const [first, second] = [record(`${PERSONAL}first.ics`, 'first@fm', 'First'), record(`${WORK}second.ics`, `${PERSONAL}first.ics`, 'Second')];
    const stored = { [PERSONAL]: [first], [WORK]: [second, record(`${WORK}third.ics`, second.href, 'Third')] };
    const lookup = (id: string) => eachTool(id, () => eventSetup(stored, () => undefined));

    const bySecond = await lookup(second.href);
    assert.deepEqual(bySecond.sent, NOTHING);
    for (const { message } of Object.values(bySecond.writes)) assert.match(message!, /is the url of one record and the id of another/);

    const byFirst = await lookup(first.href);
    assert.deepEqual(byFirst.sent, NOTHING);
    for (const { message } of Object.values(byFirst.writes)) {
      assert.ok(message?.endsWith(`Other records it names: "Work" ("${second.href}"); pass the url of the one you mean as eventId, unless another record's id is that same url.`), message);
    }
    const { otherCopies, addressedByUrl, addressCollision } = byFirst.get.value!;
    const note = buildAmbiguousEventNote(otherCopies, addressedByUrl, addressCollision);
    assert.ok(note.endsWith('or pass the `url` of one of the others to act on that one, unless another record\'s id is that same url.'), note);
  });

  it('where an id matches a record that is not whole and a whole copy whose url is a third\'s id, the refusal says that url would be refused, and it is', async () => {
    const copy = record(`${PERSONAL}copy.ics`, 'plan@fm', 'Copy');
    const work = [{ ...record(`${WORK}partial.ics`, 'plan@fm', 'Partial'), query: 'noetag' as const }, record(`${WORK}third.ics`, copy.href, 'Third')];
    const lookup = (id: string) => eachTool(id, () => eventSetup({ [PERSONAL]: [copy], [WORK]: work }, () => undefined));

    const byCopy = await lookup(copy.href);
    assert.deepEqual(byCopy.sent, NOTHING);
    for (const { message } of Object.values(byCopy.writes)) assert.match(message!, /is the url of one record and the id of another/);

    const byId = await lookup('plan@fm');
    assert.deepEqual(byId.sent, NOTHING);
    for (const { message } of Object.values(byId.writes)) {
      assert.ok(message?.endsWith(`To act on a copy this server could read, pass its url as eventId, unless another record's id is that same url: "Personal" ("${copy.href}").`), message);
    }
  });
});
