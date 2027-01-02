// The CalDAV client against tsdav's real request and parse code, behind a fake server answering
// raw multistatus XML (src/testing/caldav-fake-server.ts). The caldav-client-*.test.ts files stub what
// tsdav returns; these tests cover what tsdav makes of the bytes a server sends.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { approvalPreview } from './approval-preview.js';
import type { PreviewSources } from './approval-preview.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { buildAmbiguousEventNote } from './response-formatters.js';
import {
  dataProp, etagProp, multistatus, resp, type FakeOverride, type FakeRequest, type FakeResource,
} from './testing/caldav-fake-server.js';
import {
  daily, expandedAs, expandedDaily, HOME, homeSetup, ORIGIN, outcomeOf, PERSONAL, sentBy, WORK,
} from './testing/caldav-wire-helpers.js';

describe('the event tools use only a record that was asked for and is inside its calendar (#347)', () => {
  const ASKED = `${PERSONAL}asked.ics`;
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

  it('a record met by its id and by its url at one address, though not as the url passed spells it, is one record', async () => {
    const id = `${PERSONAL}t@fm`;
    const held = record(`${PERSONAL}t%40fm`, id, 'Spelled');
    const result = await eachTool(id, () => eventSetup({ [PERSONAL]: [held] }, (_r, read) => (read === 'url' ? answering(held) : undefined)));
    assert.deepEqual([result.get.value?.otherCopies, result.get.value?.addressedByUrl], [undefined, true]);
    assert.deepEqual(result.sent, { delete: [`delete ${held.href}`], update: [`put ${held.href}`], respond: [`put ${held.href}`] });
  });

  it('where a url is answered with a record at another spelling too, and that url is a third\'s id, the note says that url would be refused, and it is', async () => {
    const [passed, spelled] = [record(`${PERSONAL}t@fm`, 'passed@fm', 'Passed'), record(`${PERSONAL}t%40fm`, 'spelled@fm', 'Spelled')];
    const lookup = (id: string) => eachTool(id, () => eventSetup({ [PERSONAL]: [passed, spelled], [WORK]: [record(`${WORK}third.ics`, spelled.href, 'Third')] },
      ({ url }, read) => (read === 'url' && url === PERSONAL ? answering(passed, spelled) : undefined)));

    const bySpelled = await lookup(spelled.href);
    assert.deepEqual(bySpelled.sent, NOTHING);
    for (const { message } of Object.values(bySpelled.writes)) assert.match(message!, /is the url of one record and the id of another/);

    const { otherCopies, addressedByUrl, addressCollision } = (await lookup(passed.href)).get.value!;
    assert.deepEqual([otherCopies, addressedByUrl, addressCollision], [[{ calendar: 'Personal', url: spelled.href }], true, undefined]);
    const note = buildAmbiguousEventNote(otherCopies, addressedByUrl, addressCollision);
    assert.ok(note.endsWith('To reach one of the others, pass its own `url`, unless another record\'s id is that same url.'), note);
  });

  const ACTS_IF_WHOLE = 'respond_to_calendar_event act on that same record when given this id, provided every record the server answered with came back whole, '
    + 'its own id included, and at an address that was asked for, inside the calendar read; otherwise they refuse. To reach one of the others, pass its own `url`, unless another record\'s id is that same url.';

  it('where a url is answered with its own record and one at another spelling, neither holding the url as its id, the writes act on its own and the read says so', async () => {
    const [passed, other] = [record(`${PERSONAL}t@fm`, 'passed@fm', 'Passed'), record(`${PERSONAL}t%40fm`, 'other@fm', 'Other')];
    const result = await eachTool(passed.href, () => eventSetup({ [PERSONAL]: [passed, other] }, (_r, read) => (read === 'url' ? answering(other, passed) : undefined)));
    const { event, otherCopies, addressedByUrl, addressCollision } = result.get.value!;
    assert.deepEqual([event.title, otherCopies, addressedByUrl, addressCollision], ['Passed', [{ calendar: 'Personal', url: other.href }], true, undefined]);
    const note = buildAmbiguousEventNote(otherCopies, addressedByUrl, addressCollision);
    assert.ok(note.startsWith('\n\nNote: this event id is a resource url, and the server answered it with one other record too, at another form of that url '
      + `— 2 records in all: "Personal" ("${other.href}"). The event above is the record at that url, not one picked from the set, and `), note);
    assert.ok(note.endsWith(ACTS_IF_WHOLE), note);
    assert.deepEqual(result.sent, { delete: [`delete ${passed.href}`], update: [`put ${passed.href}`], respond: [`put ${passed.href}`] });
  });

  it('where a url is answered with its own record and one at another spelling, and a third holds the url as its id, the note does not say both others hold it', async () => {
    const [passed, spelled] = [record(`${PERSONAL}t@fm`, 'passed@fm', 'Passed'), record(`${PERSONAL}t%40fm`, 'spelled@fm', 'Spelled')];
    const third = record(`${WORK}third.ics`, passed.href, 'Third');
    const result = await eachTool(passed.href, () => eventSetup({ [PERSONAL]: [passed, spelled], [WORK]: [third] },
      ({ url }, read) => (read === 'url' && url === PERSONAL ? answering(passed, spelled) : undefined)));
    assert.deepEqual(result.sent, NOTHING);
    const { event, otherCopies, addressedByUrl, addressCollision } = result.get.value!;
    assert.deepEqual([event.title, addressedByUrl, addressCollision], ['Passed', true, { addressedUid: 'passed@fm' }]);
    assert.deepEqual(otherCopies, [{ calendar: 'Work', url: third.href }, { calendar: 'Personal', url: spelled.href }]);
    const note = buildAmbiguousEventNote(otherCopies, addressedByUrl, addressCollision);
    assert.ok(note.startsWith('\n\nNote: this event id is a resource url, and 2 other records in this account each carry that same text as an id '
      + 'or sit at another form of that url — 3 records answer to it in all: '), note);
  });

  it('where a url is answered with its own record and one at another spelling that has no id, the writes refuse and the note says they do', async () => {
    const [passed, other] = [record(`${PERSONAL}t@fm`, 'passed@fm', 'Passed'), { href: `${PERSONAL}t%40fm`, data: NO_ID, etag: '"e1"' }];
    const result = await eachTool(passed.href, () => eventSetup({ [PERSONAL]: [passed, other] }, (_r, read) => (read === 'url' ? answering(passed, other) : undefined)));
    const { event, otherCopies, addressedByUrl, addressCollision, unreadableCopies } = result.get.value!;
    // Nothing else in the read tells of the record that is not whole, so the note's condition has to.
    assert.deepEqual([event.title, otherCopies, unreadableCopies], ['Passed', [{ calendar: 'Personal', url: other.href }], undefined]);
    const note = buildAmbiguousEventNote(otherCopies, addressedByUrl, addressCollision);
    assert.ok(note.endsWith(ACTS_IF_WHOLE), note);
    assert.deepEqual(result.sent, NOTHING);
    for (const { message } of Object.values(result.writes)) assert.ok(message?.includes(`an event with an id, or its entity tag: "Personal" ("${other.href}").`), message);
  });

  it('where a url is answered with records at two other spellings of it, neither is the one addressed and the writes refuse', async () => {
    const [first, second] = [record(`${PERSONAL}t@fm`, 'first@fm', 'First'), record(`${PERSONAL}t%40fm`, 'second@fm', 'Second')];
    const result = await eachTool(`${PERSONAL}%74@fm`, () => eventSetup({ [PERSONAL]: [] }, (_r, read) => (read === 'url' ? answering(first, second) : undefined)));
    assert.deepEqual(result.sent, NOTHING);
    for (const { message } of Object.values(result.writes)) assert.match(message!, /names 2 records/);
    assert.deepEqual([result.get.value?.addressedByUrl, result.get.value?.otherCopies], [false, [{ calendar: 'Personal', url: second.href }]]);
  });

  for (const [asked, answered] of [['a%2Fb.ics', 'a/b.ics'], ['a/b.ics', 'a%2Fb.ics'], ['t.ics', 't.ics/']]) {
    it(`an event asked for as ${asked} and answered as ${answered} is at another address, and nothing is written`, async () => {
      const held = record(`${PERSONAL}${answered}`, 't@fm', 'Spelled');
      const result = await eachTool(`${PERSONAL}${asked}`, () => eventSetup({ [PERSONAL]: [] }, (_r, read) => (read === 'url' ? answering(held) : undefined)));
      assertRefused(result, `"Personal" ("${held.href}")`);
    });
  }

  it('a series is not given the occurrences of a record at another spelling of its address, the only one its expansion lists', async () => {
    const own: FakeResource = { href: `${PERSONAL}t@fm`, data: daily('a@fm', '03'), etag: '"e1"' };
    const other: FakeResource = { href: `${PERSONAL}t%40fm`, data: daily('v@fm'), etag: '"e1"' };
    const make = () => {
      const made = homeSetup({ [PERSONAL]: [own, other] }, [[PERSONAL, 'Personal']], ({ range }) => {
        if (!range) return undefined;
        const listed = made.store[PERSONAL].map(held => ({ ...held, data: expandedDaily(held.data, range) }));
        return { body: answering(...listed.filter(({ data }) => data.includes('BEGIN:VEVENT'))) };
      });
      return made;
    };
    const occurrence = '2036-04-02T10:00:00Z';
    const { client, server } = make();
    const { message } = await outcomeOf(client.updateCalendarEvent('a@fm', { occurrence, title: 'N' }));
    assert.deepEqual(sentBy(server.requests), [], message);
    assert.match(message!, /is not a current occurrence/);
    const read = await outcomeOf(make().client.getCalendarEventById('a@fm', occurrence));
    assert.equal(read.value, undefined);
    assert.match(read.message!, /is not a current occurrence/);
  });

  it('one occurrence is not written where the expansion spells the record\'s address another way', async () => {
    const series: FakeResource = { href: `${PERSONAL}s@fm`, data: daily('s@fm'), etag: '"e1"' };
    const { client, server, store } = homeSetup({ [PERSONAL]: [series] }, [[PERSONAL, 'Personal']],
      request => (request.range ? expandedAs(`${PERSONAL}s%40fm`, store[PERSONAL][0], request) : undefined));
    const { message } = await outcomeOf(client.deleteCalendarEvent('s@fm', '2036-04-02T10:00:00Z'));
    assert.deepEqual(sentBy(server.requests), [], `${message}`);
    assert.match(message!, /is not a current occurrence/);
  });

  it('a write read back under another spelling of the record\'s address is not confirmed', async () => {
    const { client, store } = homeSetup({ [PERSONAL]: [{ href: `${PERSONAL}s@fm`, data: daily('s@fm'), etag: '"e1"' }] }, [[PERSONAL, 'Personal']],
      ({ kind }) => (kind === 'multiget' && /RENAMED/.test(store[PERSONAL][0].data) ? { body: answering({ ...store[PERSONAL][0], href: `${PERSONAL}s%40fm` }) } : undefined));
    const { value, message } = await outcomeOf(client.updateCalendarEvent('s@fm', { series: true, title: 'RENAMED' }));
    assert.match(store[PERSONAL][0].data, /SUMMARY:RENAMED/);
    assert.match(`${message ?? value?.unconfirmed?.failure}`, /^Not confirmed: .* did not return the event, so whether it was done is unknown/);
  });

  it('a record without its entity tag is listed, and the writes refuse, though another spelling of its address was read whole', async () => {
    const whole = record(`${PERSONAL}t@fm`, 't@fm', 'Whole');
    const result = await eachTool('t@fm', () => eventSetup({ [PERSONAL]: [whole] },
      ({ kind }) => (kind === 'multiget' ? answering(whole, { ...whole, href: `${PERSONAL}t%40fm`, etag: undefined }) : undefined)));
    assert.deepEqual(result.sent, NOTHING);
    for (const { message } of Object.values(result.writes)) assert.ok(message?.includes(`or its entity tag: "Personal" ("${PERSONAL}t%40fm").`), message);
    assert.deepEqual([result.get.value?.event.title, result.get.value?.unreadableCopies], ['Whole', [{ calendar: 'Personal', url: `${PERSONAL}t%40fm` }]]);
  });

  it('where the record at the url passed lacks its entity tag, one at another spelling is not the one addressed, and the writes refuse', async () => {
    const [passed, other] = [record(`${PERSONAL}t@fm`, 'passed@fm', 'Passed'), record(`${PERSONAL}t%40fm`, 'other@fm', 'Other')];
    const result = await eachTool(passed.href, () => eventSetup({ [PERSONAL]: [] }, (_r, read) => (read === 'url' ? answering({ ...passed, etag: undefined }, other) : undefined)));
    assert.deepEqual([result.get.value?.event.title, result.get.value?.addressedByUrl], ['Other', false]);
    assert.deepEqual(result.get.value?.unreadableCopies, [{ calendar: 'Personal', url: passed.href }]);
    assert.deepEqual(result.sent, NOTHING);
  });

  it('two misdirected records at two spellings of an address are two', async () => {
    const answers = [`${PERSONAL}o@fm`, `${PERSONAL}o%40fm`].map(href => record(href, 'other@fm', 'Other'));
    const result = await eachTool(ASKED, () => eventSetup({ [PERSONAL]: [] }, (_r, read) => (read === 'url' ? answering(...answers) : undefined)));
    assert.deepEqual(result.sent, NOTHING);
    for (const { message } of Object.values(result.writes)) assert.ok(message?.includes(`2 records, each ${MISDIRECTED} the calendar read: "Personal" ("${answers[0].href}"), "Personal" ("${answers[1].href}").`), message);
  });

  // The first name does not decode, and the second decodes to the text of the first.
  for (const [name, twin] of [['x%FF.ics', 'x%25FF.ics'], ['x%zz.ics', 'x%25zz.ics']]) {
    const [url, twinUrl] = [`${PERSONAL}${name}`, `${PERSONAL}${twin}`];

    it(`where the url of ${name} is also the id of ${twin}, they are two records and the writes refuse`, async () => {
      const result = await eachTool(url, () => eventSetup({ [PERSONAL]: [record(url, 'asked@fm', 'Asked'), record(twinUrl, url, 'Twin')] }, () => undefined));
      assert.deepEqual(result.sent, NOTHING);
      for (const { message } of Object.values(result.writes)) assert.match(message!, /is the url of one record and the id of another/);
      assert.equal(result.get.value?.event.title, 'Asked');
    });

    it(`one id at ${name} and ${twin} names two records`, async () => {
      const result = await eachTool('asked@fm', () => eventSetup({ [PERSONAL]: [record(url, 'asked@fm', 'Asked'), record(twinUrl, 'asked@fm', 'Twin')] }, () => undefined));
      assert.deepEqual(result.sent, NOTHING);
      for (const { message } of Object.values(result.writes)) assert.match(message!, /names 2 records/);
      assert.deepEqual(result.get.value?.otherCopies, [{ calendar: 'Personal', url: twinUrl }]);
    });

    it(`an event asked for as ${name} and answered as ${twin} is at another address, and nothing is written`, async () => {
      const result = await eachTool(url, () => eventSetup({ [PERSONAL]: [] }, (_r, read) => (read === 'url' ? answering(record(twinUrl, 'asked@fm', 'Twin')) : undefined)));
      assertRefused(result, `"Personal" ("${twinUrl}")`);
    });
  }

  // What a write would carry to an address that was never asked for.
  const withUser = ASKED.replace('https://', 'https://someone:else@');
  for (const [what, href] of [['a query', `${ASKED}?target=victim.ics`], ['a user name', withUser]]) {
    it(`a read by url answered at the same address with ${what} added is refused by every write, and is not the event`, async () => {
      const result = await eachTool(ASKED, () => eventSetup({ [PERSONAL]: [] }, (_r, read) => (read === 'url' ? answering(record(href, 'asked@fm', 'Asked')) : undefined)));
      assertRefused(result, `"Personal" ("${href}")`);
      assert.equal(result.get.value, undefined);
    });

    it(`a read by id answered at the address the query named with ${what} added is refused by every write, and is not the event`, async () => {
      const result = await eachTool('asked@fm', () => eventSetup({ [PERSONAL]: [record(ASKED, 'asked@fm', 'Asked')] },
        ({ kind }) => (kind === 'multiget' ? answering(record(href, 'asked@fm', 'Asked')) : undefined)));
      assertRefused(result, `"Personal" ("${href}")`);
      assert.equal(result.get.value, undefined);
    });
  }

  it('an expansion that lists two other spellings of the series\' address and not its own is neither, and nothing is written', async () => {
    const series: FakeResource = { href: `${PERSONAL}s@fm`, data: daily('s@fm'), etag: '"e1"' };
    const { client, server } = homeSetup({ [PERSONAL]: [series] }, [[PERSONAL, 'Personal']], ({ range }) => (range
      ? { body: answering(...['s%40fm', '%73@fm'].map(name => ({ ...series, href: `${PERSONAL}${name}`, data: expandedDaily(series.data, range) }))) } : undefined));
    const { message } = await outcomeOf(client.deleteCalendarEvent('s@fm', '2036-04-02T10:00:00Z'));
    assert.deepEqual(sentBy(server.requests), [], message);
    assert.ok(message);
  });

  it('an expansion answered with a query added is not this record\'s, and nothing is written', async () => {
    const series: FakeResource = { href: `${PERSONAL}a.ics`, data: daily('s@fm'), etag: '"e1"' };
    const occurrence = '2036-04-02T10:00:00Z';
    const calls: Array<[string, (client: CalDAVCalendarClient) => Promise<unknown>]> = [
      ['delete one', client => client.deleteCalendarEvent('s@fm', occurrence)],
      ['delete from', client => client.deleteCalendarEvent('s@fm', undefined, undefined, { fromOccurrence: occurrence })],
      ['update one', client => client.updateCalendarEvent('s@fm', { occurrence, title: 'New' })],
      ['update from', client => client.updateCalendarEvent('s@fm', { fromOccurrence: occurrence, title: 'New' })],
    ];
    for (const [what, call] of calls) {
      const { client, server } = homeSetup({ [PERSONAL]: [series] }, [[PERSONAL, 'Personal']], ({ range }) => (range
        ? { body: answering({ ...series, href: `${series.href}?other`, data: expandedDaily(daily('other@fm'), range) }) } : undefined));
      const { message } = await outcomeOf(call(client));
      assert.deepEqual(sentBy(server.requests), [], `${what}: ${message}`);
      assert.ok(message, what);
    }
  });

  it('a write read back at the same address with a query added is not confirmed', async () => {
    const { client, store } = homeSetup({ [PERSONAL]: [{ href: `${PERSONAL}s.ics`, data: daily('s@fm'), etag: '"e1"' }] }, [[PERSONAL, 'Personal']],
      ({ kind }) => (kind === 'multiget' && /RENAMED/.test(store[PERSONAL][0].data) ? { body: answering({ ...store[PERSONAL][0], href: `${PERSONAL}s.ics?other` }) } : undefined));
    const { value, message } = await outcomeOf(client.updateCalendarEvent('s@fm', { series: true, title: 'RENAMED' }));
    assert.ok(message ?? value?.unconfirmed, JSON.stringify(value));
  });

  it('a read back that names no address does not show a record named "undefined" gone', async () => {
    const unaddressed = multistatus('<d:response><d:status>HTTP/1.1 404 Not Found</d:status></d:response>');
    const { client, server } = homeSetup({ [PERSONAL]: [{ href: `${PERSONAL}undefined`, data: daily('s@fm'), etag: '"e1"' }] }, [[PERSONAL, 'Personal']],
      ({ kind }): FakeOverride | undefined => (kind === 'multiget' && sentBy(server.requests).length > 0 ? { body: unaddressed } : undefined));
    const { value, message } = await outcomeOf(client.deleteCalendarEvent('s@fm', undefined, undefined, { series: true }));
    assert.deepEqual(sentBy(server.requests), [`delete ${PERSONAL}undefined`]);
    assert.match(`${message ?? value?.series?.failure}`, /the read that would show it failed, so whether it was done is unknown/);
  });

  it('a record in a calendar named c%25FF is not inside one named c%FF', async () => {
    const [read, other] = [`${HOME}c%FF/`, `${HOME}c%25FF/a.ics`];
    const result = await eachTool('asked@fm', () => eventSetup({ [read]: [record(other, 'asked@fm', 'Other')] }, () => undefined, [[read, 'Read']]));
    assertRefused(result, `"Read" ${NOT_NAMED}`);
  });

  for (const [first, second] of [['t@fm', 't%40fm'], ['x.ics?id=1', 'x.ics?id=2']]) {
    const [a, b] = [record(`${WORK}${first}`, 'asked@fm', 'First'), record(`${WORK}${second}`, 'asked@fm', 'Second')];

    it(`${first} and ${second} in the answer to one read are two records`, async () => {
      const result = await eachTool('asked@fm', () => eventSetup({ [WORK]: [a, b] }, () => undefined));
      assert.deepEqual(result.sent, NOTHING);
      for (const { message } of Object.values(result.writes)) assert.match(message!, /names 2 records/);
      assert.equal(result.get.value?.event.title, 'First');
      assert.deepEqual(result.get.value.otherCopies, [{ calendar: 'Work', url: b.href }]);
    });

    it(`an id that both ${first} and ${second} hold is not reported as reaching the first alone`, async () => {
      const { client } = eventSetup({ [WORK]: [a, b], [PERSONAL]: [record(`${PERSONAL}decoy.ics`, a.href, 'Decoy')] }, () => undefined);
      const { event, addressCollision } = await client.getCalendarEventById(a.href);
      assert.deepEqual([event.title, addressCollision], ['First', { addressedUid: undefined }]);
    });
  }

  it('of two spellings of the url passed, the record at the one passed is the one addressed', async () => {
    const [url, respelled] = [`${PERSONAL}t@fm`, `${PERSONAL}t%40fm`];
    const { client } = eventSetup({ [PERSONAL]: [record(respelled, url, 'Respelled'), record(url, url, 'Passed')] }, () => undefined);
    const { event, otherCopies } = await client.getCalendarEventById(url);
    assert.deepEqual([event.title, otherCopies], ['Passed', [{ calendar: 'Personal', url: respelled }]]);
  });

  it('a record met by its id is not merged with another spelling that the read by url lists beside it', async () => {
    const [url, respelled] = [`${PERSONAL}t@fm`, `${PERSONAL}t%40fm`];
    const [passed, met] = [record(url, 'passed@fm', 'Passed'), record(respelled, url, 'Met')];
    const result = await eachTool(url, () => eventSetup({ [PERSONAL]: [met] }, (_r, read) => (read === 'url' ? answering(passed, met) : undefined)));
    assert.deepEqual(result.sent, NOTHING);
    assert.deepEqual([result.get.value?.event.title, result.get.value?.otherCopies], ['Passed', [{ calendar: 'Personal', url: respelled }]]);
  });

  describe('an approval preview', () => {
    let zoneBefore: string | undefined;
    before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone('Australia/Sydney'); });
    after(() => setDefaultTimezone(zoneBefore));

    const elsewhere = (href: string): FakeResource => {
      const answered = record(href, 'asked@fm', 'Elsewhere');
      return { ...answered, data: answered.data.replaceAll('20360401', '20360507') };
    };
    const misdirected = elsewhere(`${PERSONAL}elsewhere.ics`);
    const previewOf = async (tool: string, input: Record<string, unknown>, { client }: ReturnType<typeof eventSetup>) => {
      const [item] = await approvalPreview({ tool, input: JSON.stringify(input) }, { calendar: () => client } as unknown as PreviewSources);
      return JSON.parse(item.text).hookSpecificOutput.updatedInput as Record<string, unknown>;
    };
    const ofMisdirected = (fields: Record<string, unknown>) => ['Elsewhere', '2036-05-07', 'elsewhere.ics'].filter(value => JSON.stringify(fields).includes(value));

    for (const [tool, args, titleField] of [
      ['update_calendar_event', { transparency: 'free' }, '1_change'],
      ['delete_calendar_event', {}, '1_delete'],
      ['respond_to_calendar_event', { response: 'accepted' }, '1_answer'],
    ] as const) {
      for (const [by, eventId] of [['id', 'asked@fm'], ['url', ASKED]] as const) {
        const input = { eventId, ...args };
        const stored = { [PERSONAL]: [record(ASKED, 'asked@fm', 'Asked')] };

        it(`of ${tool} says the lookup failed where the read by ${by} gave a misdirected record alone`, async () => {
          const fields = await previewOf(tool, input, eventSetup(stored,
            ({ kind }, read) => (kind === 'multiget' && read === by ? answering(misdirected) : undefined)));
          assert.deepEqual(ofMisdirected(fields), []);
          assert.deepEqual(fields, { '1_lookup_failed': 'Could not look this up, so nothing here says what it affects.', ...input });
        });

        it(`of ${tool} shows the usable event where the read by ${by} gave a misdirected record before it`, async () => {
          const fields = await previewOf(tool, input, eventSetup(stored,
            ({ kind }, read) => (kind === 'multiget' && read === by ? answering(misdirected, stored[PERSONAL][0]) : undefined)));
          assert.deepEqual(ofMisdirected(fields), []);
          assert.equal(fields[titleField], 'Asked');
          assert.match(String(fields['2_when']), /^2036-04-01T/);
        });
      }
    }
  });

  for (const [name, twin] of [['x%FF.ics', 'x%25FF.ics'], ['s@fm', 's%40fm']]) {
    it(`one occurrence of the series at ${name} is deleted by its own expansion where ${twin} is listed first`, async () => {
      const series: FakeResource = { href: `${PERSONAL}${name}`, data: daily('s@fm'), etag: '"e1"' };
      const other: FakeResource = { href: `${PERSONAL}${twin}`, data: daily('twin@fm'), etag: '"e1"' };
      const { client, server, store } = homeSetup({ [PERSONAL]: [other, series] }, [[PERSONAL, 'Personal']], ({ range }) => (range
        ? { body: answering(...store[PERSONAL].map(held => ({ ...held, data: expandedDaily(held.data, range) }))) } : undefined));
      const { value, message } = await outcomeOf(client.deleteCalendarEvent('s@fm', '2036-04-02T10:00:00Z'));
      assert.deepEqual(sentBy(server.requests), [`put ${series.href}`], message);
      assert.equal((value as any)?.occurrence?.failure, undefined);
    });
  }
});
