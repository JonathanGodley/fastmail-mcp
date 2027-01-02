// The CalDAV client against tsdav's real request and parse code, behind a fake server answering
// raw multistatus XML (src/testing/caldav-fake-server.ts). The caldav-client-*.test.ts files stub what
// tsdav returns; these tests cover what tsdav makes of the bytes a server sends.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  dataProp, etagProp, multistatus, resp, type FakeOverride, type FakeRequest, type FakeResource,
} from './testing/caldav-fake-server.js';
import { ical, listWindow, ORIGIN, PERSONAL, setup, WORK, XML } from './testing/caldav-wire-helpers.js';

describe('CalDAV reads through tsdav\'s own parse (#239)', () => {
  it('lists a well-formed answer through tsdav\'s own parse', async () => {
    const { client, server } = setup({
      [PERSONAL]: [{ href: `${PERSONAL}a.ics`, data: ical('a@fm', 'Alpha'), etag: '"ea"' }],
      [WORK]: [{ href: `${WORK}b.ics`, data: ical('b@fm', 'Beta'), etag: '"eb"' }],
    });
    const result = await listWindow(client);
    assert.deepEqual(result.events.map(e => [e.title, e.url]).sort(), [
      ['Alpha', `${PERSONAL}a.ics`],
      ['Beta', `${WORK}b.ics`],
    ]);
    assert.ok(server.requests.some(r => r.kind === 'query' && r.expand), 'the listing reached the fake server');
  });

  it('reads an empty multistatus, self-closed or not, as an empty window', async () => {
    for (const body of [
      '<?xml version="1.0" encoding="utf-8"?><d:multistatus xmlns:d="DAV:"/>',
      '<?xml version="1.0" encoding="utf-8"?><d:multistatus xmlns:d="DAV:"></d:multistatus>',
    ]) {
      const { client, server } = setup({}, () => ({ body }));
      const result = await listWindow(client);
      assert.deepEqual(result.events, [], body);
      assert.equal(result.total, 0, body);
      assert.equal(server.requests.length, 2, body);
    }
  });

  it('routes both legs of a UID read through the client\'s fetch', async () => {
    const { client, server } = setup({
      [PERSONAL]: [{ href: `${PERSONAL}solo.ics`, data: ical('solo@fm', 'Solo'), etag: '"e1"' }],
    });
    const result = await client.getCalendarEventById('solo@fm');
    assert.equal(result.event.title, 'Solo');
    assert.deepEqual(server.requests.map(r => [r.kind, r.url]), [
      ['query', PERSONAL],
      ['query', WORK],
      ['multiget', PERSONAL],
    ]);
  });
});

const UNREADABLE_ANSWER = { name: 'UnreadableDavAnswerError', message: /^Calendar "Personal": the calendar server answered a read with a success status but a body that is not a complete WebDAV multistatus, or was not sent as XML, so what this calendar holds is unknown\. This call fails rather than read that answer as an empty calendar\. Nothing was changed\./ };
const NOT_XML: FakeOverride = { body: 'this is not xml', contentType: XML };
const GARBLED = (request: FakeRequest) => (request.url === PERSONAL ? NOT_XML : undefined);

// One complete answer for two listed events, cut at chosen points below.
const TWO_EVENTS = multistatus(
  resp('/dav/calendars/user/probe/personal/a.ics', etagProp('"ea"') + dataProp(ical('a@fm', 'Alpha')))
  + resp('/dav/calendars/user/probe/personal/b.ics', etagProp('"eb"') + dataProp(ical('b@fm', 'Beta', ['DESCRIPTION:see </d:multistatus> here']))),
);
const cutAfter = (marker: string, nth = 1) => {
  let at = -1;
  for (let i = 0; i < nth; i++) at = TWO_EVENTS.indexOf(marker, at + 1);
  return TWO_EVENTS.slice(0, at + marker.length);
};

describe('a success answer that is not a complete multistatus is an error (#239)', () => {
  const rows: Array<[string, FakeOverride]> = [
    ['not XML', NOT_XML],
    ['a mismatched end tag', { body: '<?xml version="1.0"?><d:multistatus xmlns:d="DAV:"><d:response></d:propstat></d:multistatus>', contentType: XML }],
    ['an undefined entity', { body: '<?xml version="1.0"?><d:multistatus xmlns:d="DAV:"><d:response><d:href>/a&b.ics</d:href></d:response></d:multistatus>', contentType: XML }],
    ['an empty body', { body: '', contentType: XML }],
    ['a 204 with no body', { status: 204 }],
    ['a complete multistatus sent as text/plain', { body: TWO_EVENTS, contentType: 'text/plain' }],
    ['a complete multistatus with no content type', { body: TWO_EVENTS, contentType: null }],
    ['a well-formed root that is not a multistatus', { body: '<?xml version="1.0"?><d:error xmlns:d="DAV:"/>', contentType: XML }],
    ['a body cut after a complete response', { body: cutAfter('</d:response>'), contentType: XML }],
    ['a body cut inside calendar-data', { body: cutAfter('SUMMARY:Be'), contentType: XML }],
    ['a body cut right after a nested element named like the root', {
      body: `${cutAfter('</d:response>')}<d:response><d:href>/dav/calendars/user/probe/personal/b.ics</d:href><d:error><d:multistatus></d:multistatus>`,
      contentType: XML,
    }],
    ['a body cut inside a CDATA right after the text of the root\'s end tag', { body: cutAfter('see </d:multistatus>'), contentType: XML }],
  ];
  for (const [label, answer] of rows) {
    it(`fails a listing whose answer is ${label}`, async () => {
      const { client } = setup(
        { [PERSONAL]: [{ href: `${PERSONAL}a.ics`, data: ical('a@fm', 'Alpha'), etag: '"ea"' }] },
        (request) => (request.url === PERSONAL && request.kind === 'query' ? answer : undefined),
      );
      await assert.rejects(listWindow(client), UNREADABLE_ANSWER);
    });
  }

  it('refuses a delete when another calendar\'s UID-query leg does not parse', async () => {
    const { client, dav } = setup(
      {
        [PERSONAL]: [],
        [WORK]: [{ href: `${WORK}solo.ics`, data: ical('solo@fm'), etag: '"e2"' }],
      },
      (request) => (request.url === PERSONAL && request.kind === 'query' ? NOT_XML : undefined),
    );
    await assert.rejects(client.deleteCalendarEvent('solo@fm'), UNREADABLE_ANSWER);
    assert.equal(dav.deleteCalendarObject.mock.callCount(), 0);
  });

  it('get and delete by url fail on an unparseable multiget', async () => {
    const url = `${PERSONAL}real.ics`;
    const store = { [PERSONAL]: [{ href: url, data: ical('real@fm'), etag: '"ex"' }] };
    const garbledFetch = (request: FakeRequest) => (request.url === PERSONAL && request.kind === 'multiget' ? NOT_XML : undefined);
    const forGet = setup(store, garbledFetch);
    await assert.rejects(forGet.client.getCalendarEventById(url), UNREADABLE_ANSWER);
    const forDelete = setup(store, garbledFetch);
    await assert.rejects(forDelete.client.deleteCalendarEvent(url), UNREADABLE_ANSWER);
    assert.equal(forDelete.dav.deleteCalendarObject.mock.callCount(), 0);
  });

  it('settle fails with the unparseable-answer error', async () => {
    const { client, server } = setup(
      { [PERSONAL]: [{ href: `${PERSONAL}a.ics`, data: ical('a@fm', 'Alpha'), etag: '"ea"' }] },
      (request) => (request.url === PERSONAL && request.kind === 'multiget' ? NOT_XML : undefined),
    );
    await assert.rejects(listWindow(client), UNREADABLE_ANSWER);
    assert.ok(server.requests.some(r => r.url === PERSONAL && r.kind === 'multiget'), 'the settle read was sent');
  });

  // A daily series that lists 1 April and 3 April, the second until a write deletes it.
  const SERIES_URL = `${PERSONAL}series.ics`;
  const [FIRST_AT, TARGET_AT] = [Date.UTC(2026, 3, 1, 10), Date.UTC(2026, 3, 3, 10)];
  const HOUR = 3_600_000;
  const instance = (date: string, overridden: boolean) => ['BEGIN:VEVENT', 'UID:series@fm',
    ...(overridden ? [`RECURRENCE-ID:${date}T100000Z`] : []), `DTSTART:${date}T100000Z`, `DTEND:${date}T110000Z`,
    'SUMMARY:Series', 'END:VEVENT'];
  const SERIES: FakeResource = { href: SERIES_URL, data: ical('series@fm', 'Series', ['RRULE:FREQ=DAILY;COUNT=10']), etag: '"es"' };
  interface Reading { written: boolean; holdsTarget: boolean; holdsFirst: boolean }

  /** `answer` replaces the answer to an expansion; without one it holds what is listed in its range. */
  const setupSeries = (answer: (reading: Reading) => FakeOverride | undefined = () => undefined) => {
    const made: ReturnType<typeof setup> = setup({ [PERSONAL]: [SERIES] }, (request) => {
      if (request.kind !== 'query' || !request.expand) return undefined;
      const holds = (at: number) => at < request.range![1] && at + HOUR > request.range![0];
      const written = made.dav.updateCalendarObject.mock.callCount() > 0;
      const [holdsTarget, holdsFirst] = [holds(TARGET_AT), holds(FIRST_AT)];
      return answer({ written, holdsTarget, holdsFirst }) ?? seriesAnswer(dataProp(['BEGIN:VCALENDAR', 'VERSION:2.0',
        ...(holdsFirst ? instance('20260401', false) : []), ...(holdsTarget && !written ? instance('20260403', true) : []), 'END:VCALENDAR'].join('\r\n')));
    });
    return made;
  };
  const seriesAnswer = (props: string, extraPropstat = '') =>
    ({ body: multistatus(resp('/dav/calendars/user/probe/personal/series.ics', etagProp('"es"') + props, '200 OK', extraPropstat)) });

  it('occurrence delete refuses before writing on an unparseable expansion', async () => {
    const { client, dav } = setupSeries(() => NOT_XML);
    await assert.rejects(client.deleteCalendarEvent('series@fm', '2026-04-03T10:00:00Z'), UNREADABLE_ANSWER);
    assert.equal(dav.updateCalendarObject.mock.callCount(), 0);
  });

  it('reports Not confirmed when the read after the write does not parse', async () => {
    const { client, dav } = setupSeries(({ written }) => (written ? NOT_XML : undefined));
    const result = await client.deleteCalendarEvent('series@fm', '2026-04-03T10:00:00Z');
    assert.equal(dav.updateCalendarObject.mock.callCount(), 1);
    assert.match(result.occurrence?.failure ?? '', /^Not confirmed: .* but the read that would confirm it failed, /);
  });

  // Calendar data holding no event, as Fastmail answers a window the series has no instance in.
  const NO_EVENT: Array<[string, string]> = [
    ['as text', '<c:calendar-data>BEGIN:VCALENDAR\r\nVERSION:2.0\r\nEND:VCALENDAR</c:calendar-data>'],
    ['as CDATA', dataProp('BEGIN:VCALENDAR\r\nVERSION:2.0\r\nEND:VCALENDAR')],
  ];
  // Calendar data that did not arrive, or holds an event this server cannot read whole. tsdav
  // gives the same object for every empty element, CDATA or not.
  const NO_DATA: Array<[string, string, string?]> = [
    ['self-closed', '<c:calendar-data/>'],
    ['an empty element', '<c:calendar-data></c:calendar-data>'],
    ['an empty CDATA', '<c:calendar-data><![CDATA[]]></c:calendar-data>'],
    ['in a 403 propstat', '', '<d:propstat><d:prop><c:calendar-data/></d:prop><d:status>HTTP/1.1 403 Forbidden</d:status></d:propstat>'],
    ['not in the answer', ''],
    ['an event left open', '<c:calendar-data>BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nUID:series@fm\r\nEND:VCALENDAR</c:calendar-data>'],
  ];

  for (const [label, props] of NO_EVENT) {
    it(`confirms the delete when the range left empty answers calendar data holding no event ${label}`, async () => {
      const { client, dav } = setupSeries(({ written, holdsFirst }) => (written && !holdsFirst ? seriesAnswer(props) : undefined));
      const result = await client.deleteCalendarEvent('series@fm', '2026-04-03T10:00:00Z');
      assert.equal(dav.updateCalendarObject.mock.callCount(), 1);
      assert.equal(result.occurrence?.failure, undefined);
    });

    it(`undoes the delete and fails when every range answers calendar data holding no event ${label}`, async () => {
      const { client } = setupSeries(({ written }) => (written ? seriesAnswer(props) : undefined));
      await assert.rejects(client.deleteCalendarEvent('series@fm', '2026-04-03T10:00:00Z'),
        { message: /^Nothing was deleted: .* shows another occurrence of the series changed too\./ });
    });

    it(`refuses as no current occurrence when the target's read answers calendar data holding no event ${label}`, async () => {
      const { client, dav } = setupSeries(() => seriesAnswer(props));
      await assert.rejects(client.deleteCalendarEvent('series@fm', '2026-04-03T10:00:00Z'), { message: /is not a current occurrence of "Series"/ });
      assert.equal(dav.updateCalendarObject.mock.callCount(), 0);
    });
  }

  for (const [label, props, extra] of NO_DATA) {
    // The read of the occurrence itself, then the one that looks for another.
    for (const [which, isWhich] of [['occurrence', () => true], ['other occurrence', ({ holdsFirst }: Reading) => holdsFirst]] as const) {
      it(`refuses before the write when calendar data for the ${which} is ${label}`, async () => {
        const { client, dav } = setupSeries(reading => (isWhich(reading) ? seriesAnswer(props, extra) : undefined));
        await assert.rejects(
          client.deleteCalendarEvent('series@fm', '2026-04-03T10:00:00Z'),
          { message: /cannot be used: the answer holds the series without any event data\. Nothing was deleted\./ },
        );
        assert.equal(dav.updateCalendarObject.mock.callCount(), 0);
      });
    }

    it(`reports Not confirmed when calendar data after the write is ${label}`, async () => {
      const { client } = setupSeries(({ written }) => (written ? seriesAnswer(props, extra) : undefined));
      const result = await client.deleteCalendarEvent('series@fm', '2026-04-03T10:00:00Z');
      assert.match(result.occurrence?.failure ?? '', /^Not confirmed: .* but the answer holds the series without any event data, /);
    });
  }

  it('still classifies a deleted url as not found', async () => {
    for (const status of [404, 410]) {
      const { client } = setup(
        { [PERSONAL]: [] },
        (request) => (request.kind === 'multiget' ? { status, body: 'Gone', contentType: 'text/plain' } : undefined),
      );
      await assert.rejects(client.getCalendarEventById(`${PERSONAL}deleted.ics`), { message: /^Calendar event not found: / }, String(status));
    }
  });

  // A nameless calendar is labelled by its url, and these two differ only past 60 characters.
  it('names a nameless calendar by its whole url', async () => {
    const base = `${ORIGIN}/dav/calendars/user/probe/a-long-collection-name-shared-by-both-calendars-`;
    const first = `${base}first/`;
    const second = `${base}second/`;
    const { client } = setup(
      {},
      (request) => (request.url === second ? NOT_XML : undefined),
      [{ url: first }, { url: second }],
    );
    await assert.rejects(listWindow(client), { message: new RegExp(`^Calendar "${second.replace(/[.]/g, '\\.')}": the calendar server`) });
  });

  it('accepts trailing whitespace, comments and processing instructions after the root', async () => {
    for (const body of [
      `${TWO_EVENTS}\r\n  \n`,
      `${TWO_EVENTS}<!-- trailing --> <?trailing pi?>\n`,
      TWO_EVENTS.replace(/<\/d:multistatus>$/, '</d:multistatus  >'),
    ]) {
      const { client } = setup(
        { [PERSONAL]: [{ href: `${PERSONAL}a.ics`, data: ical('a@fm', 'Alpha'), etag: '"ea"' }, { href: `${PERSONAL}b.ics`, data: ical('b@fm', 'Beta'), etag: '"eb"' }] },
        (request) => (request.url === PERSONAL && request.kind === 'query' ? { body, contentType: XML } : undefined),
      );
      const result = await listWindow(client);
      assert.deepEqual(result.events.map(e => e.title).sort(), ['Alpha', 'Beta'], JSON.stringify(body.slice(-30)));
    }
  });
});

describe('the end of a success answer is read whole before it is trusted (#239)', () => {
  const STORE = {
    [PERSONAL]: [
      { href: `${PERSONAL}a.ics`, data: ical('a@fm', 'Alpha'), etag: '"ea"' },
      { href: `${PERSONAL}b.ics`, data: ical('b@fm', 'Beta'), etag: '"eb"' },
    ],
  };
  const answering = (answer: FakeOverride) => setup(STORE,
    (request) => (request.url === PERSONAL && request.kind === 'query' ? answer : undefined)).client;
  const rootWith = (before: string, attrs = '') => TWO_EVENTS.replace('<d:multistatus ', `${before}<d:multistatus ${attrs}`);
  const ROOT_END = /<\/d:multistatus>$/;

  // Every body below except the first parses in tsdav, so only the end-of-body scan decides it.
  const rows: Array<[string, string, 'accepted' | 'rejected']> = [
    ['non-whitespace text after the root', `${TWO_EVENTS} trailing`, 'rejected'],
    ['a CDATA section after the root', `${TWO_EVENTS}<![CDATA[x]]>`, 'rejected'],
    ['a second element after the root', `${TWO_EVENTS}<d:other/>`, 'rejected'],
    ['an unterminated comment after the root', `${TWO_EVENTS}<!-- cut`, 'rejected'],
    ['a comment cut to <!--> after the root', `${TWO_EVENTS}<!-->`, 'rejected'],
    ['an unterminated processing instruction after the root', `${TWO_EVENTS}<?pi cut`, 'rejected'],
    ['a processing instruction cut to <?> after the root', `${TWO_EVENTS}<?>`, 'rejected'],
    ['a body cut inside a tag name', cutAfter('<d:resp', 2), 'rejected'],
    ['a body cut before the root end tag\'s >', TWO_EVENTS.slice(0, -1), 'rejected'],
    ['a root end tag with a space after </', TWO_EVENTS.replace(ROOT_END, '</ d:multistatus>'), 'rejected'],
    // tsdav strips the trailing underscore and reads it as a multistatus.
    ['a root named multistatus_', TWO_EVENTS.replace('<d:multistatus ', '<d:multistatus_ ').replace(ROOT_END, '</d:multistatus_>'), 'rejected'],
    ['a markup declaration inside the root', TWO_EVENTS.replace('<d:response>', '<!foo><d:response>'), 'rejected'],
    ['a root attribute holding /> in double quotes', rootWith('', 'x="/>" '), 'accepted'],
    ['a root attribute holding /> in single quotes', rootWith('', 'x=\'/>\' '), 'accepted'],
    ['a root attribute holding a double quote and /> in single quotes', rootWith('', 'x=\'"/>\' '), 'accepted'],
    ['a root attribute holding a single quote and /> in double quotes', rootWith('', 'x="\'/>" '), 'accepted'],
    ['a DOCTYPE before the root', rootWith('<!DOCTYPE d:multistatus>'), 'accepted'],
    ['a DOCTYPE with an internal subset before the root', rootWith('<!DOCTYPE d:multistatus [<!ENTITY x "y">]>'), 'accepted'],
  ];
  for (const [label, body, outcome] of rows) {
    it(`${outcome === 'accepted' ? 'lists' : 'fails'} a listing whose answer has ${label}`, async () => {
      const client = answering({ body, contentType: XML });
      if (outcome === 'rejected') {
        await assert.rejects(listWindow(client), UNREADABLE_ANSWER);
      } else {
        assert.deepEqual((await listWindow(client)).events.map(e => e.title).sort(), ['Alpha', 'Beta']);
      }
    });
  }

  // davRequest throws, rather than returning its stand-in, when a status line is an element
  // whose own toString is not a function.
  it('fails a listing whose answer makes tsdav\'s own parse throw', async () => {
    const body = multistatus('<d:response><d:href>/dav/calendars/user/probe/personal/a.ics</d:href>'
      + '<d:status><d:toString/></d:status></d:response>');
    await assert.rejects(listWindow(answering({ body, contentType: XML })), UNREADABLE_ANSWER);
  });

  it('checks every 2xx status and leaves the rest to tsdav', async () => {
    assert.deepEqual((await listWindow(answering({ body: TWO_EVENTS, status: 200, contentType: XML }))).events.map(e => e.title).sort(), ['Alpha', 'Beta']);
    for (const status of [200, 299]) {
      await assert.rejects(listWindow(answering({ ...NOT_XML, status })), UNREADABLE_ANSWER, String(status));
    }
    for (const status of [404, 500]) {
      await assert.rejects(listWindow(answering({ ...NOT_XML, status })), {
        name: 'Error',
        message: `CalDAV request failed: "Collection query failed: ${status} . Raw response: this is not xml"`,
      }, String(status));
    }
  });
});

describe('every calendar-object read passes the checked fetch (#239)', () => {
  const dir = dirname(fileURLToPath(import.meta.url));
  const source = readdirSync(dir).filter(file => /^(caldav|ical)-.*\.ts$/.test(file) && !file.endsWith('.test.ts'))
    .map(file => readFileSync(join(dir, file), 'utf8')
      .replace(/\/\*[\s\S]*?\*\//g, block => block.replace(/[^\n]/g, ' '))
      .split('\n').map(line => line.replace(/(^|[^:])\/\/.*$/, '$1')).join('\n')).join('\n');

  /** Each call's argument list, from its open parenthesis to the one that closes it. */
  const calls = [...source.matchAll(/\b(fetchCalendarObjects|calendarMultiGet)\s*\(/g)].map((match) => {
    let depth = 0;
    let end = match.index + match[0].length - 1;
    for (; end < source.length; end++) {
      if (source[end] === '(') depth++;
      else if (source[end] === ')' && --depth === 0) break;
    }
    return source.slice(match.index, end + 1);
  });

  it('finds the reads it guards', () => {
    assert.ok(calls.length > 0, 'the scan found no fetchCalendarObjects or calendarMultiGet call');
  });

  // `readCalendarObjects`, which every object read goes through, and `readStoredRecords`.
  it('finds exactly the two read sites', () => {
    assert.equal(calls.length, 2, calls.join('\n\n'));
  });

  it('passes the checked fetch at every one', () => {
    assert.deepEqual(calls.filter(call => !/\bfetch: checkedReadFetch\(/.test(call)), []);
  });
});
