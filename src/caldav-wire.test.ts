// The CalDAV client against tsdav's real request and parse code, behind a fake server answering
// raw multistatus XML (src/testing/caldav-fake-server.ts). caldav-client.test.ts stubs what tsdav
// returns; these tests cover what tsdav makes of the bytes a server sends.
import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { CalDAVCalendarClient } from './caldav-client.js';
import { readCalendarObjects } from './caldav-dav-answers.js';
import { SeriesWriteError } from './caldav-record-write.js';
import { approvalPreview } from './approval-preview.js';
import { toolJson } from './coerce.js';
import type { PreviewSources } from './approval-preview.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { buildAmbiguousEventNote, buildUnusableCopiesNote, calendarEventBody, formatCalendarEventList } from './response-formatters.js';
import { readTask } from './task-record.js';
import { completeTaskTool, createTaskTool, deleteTaskTool, listTaskListsTool, listTasksTool, updateTaskTool } from './task-tools.js';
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

const ORIGIN = 'https://caldav.example.invalid';
const PERSONAL = `${ORIGIN}/dav/calendars/user/probe/personal/`;
const WORK = `${ORIGIN}/dav/calendars/user/probe/work/`;
const CALENDARS = [{ displayName: 'Personal', url: PERSONAL }, { displayName: 'Work', url: WORK }];

function ical(uid: string, summary = 'Meeting', extra: string[] = []): string {
  return ['BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', `UID:${uid}`, 'DTSTART:20260401T100000Z',
    'DTEND:20260401T110000Z', `SUMMARY:${summary}`, ...extra, 'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
}

function setup(
  store: Record<string, FakeResource[]>,
  override?: (request: FakeRequest, n: number) => FakeOverride | undefined,
  calendars: Array<{ displayName?: string; url: string }> = CALENDARS,
) {
  const server = makeFakeCalDAVServer(store, override);
  const dav = makeFakeServerDAVClient(calendars, server, {
    updateCalendarObject: mock.fn(async (_p: unknown) => ({ ok: true, status: 204, headers: new Headers() })),
    deleteCalendarObject: mock.fn(async (_p: unknown) => ({ ok: true, status: 204, headers: new Headers() })),
  });
  const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
  (client as any).client = dav;
  return { client, dav, server };
}

const listWindow = (client: CalDAVCalendarClient) => client.getCalendarEvents(undefined, 50, '2026-03-01', '2026-05-30');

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

const XML = 'application/xml; charset=utf-8';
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

const UNREADABLE_NOTE = '\n\nNote: an event marked `unreadable` is a record the calendar server reported in or near '
  + 'this window whose event data this server could not read, so only its `url` is known; its title, times, '
  + 'free/busy and whether it repeats are not. A retry helps only if the server failed to send the data.';

describe('a listed record that came back unreadable is listed with a warning (#239)', () => {
  const failedData = '<d:propstat><d:prop><c:calendar-data/></d:prop><d:status>HTTP/1.1 500 Internal Server Error</d:status></d:propstat>';
  const rows: Array<[string, string, string]> = [
    ['a calendar-data propstat that failed', etagProp('"e"'), failedData],
    ['an empty calendar-data element', etagProp('"e"') + '<c:calendar-data/>', ''],
    ['calendar-data that tsdav reads as a number', etagProp('"e"') + '<c:calendar-data>12345</c:calendar-data>', ''],
    // Three layouts that read the same on every retry (docs/reference/calendar.md).
    ['calendar-data split across two CDATA sections', etagProp('"e"')
      + `<c:calendar-data><![CDATA[${ical('split@fm').slice(0, 40)}]]><![CDATA[${ical('split@fm').slice(40)}]]></c:calendar-data>`, ''],
    ['calendar-data mixing text with a CDATA section', etagProp('"e"')
      + `<c:calendar-data>BEGIN:VCALENDAR<![CDATA[${ical('mixed@fm').slice('BEGIN:VCALENDAR'.length)}]]></c:calendar-data>`, ''],
    ['its only BEGIN:VEVENT line legally folded', etagProp('"e"') + dataProp(ical('folded@fm').replace('BEGIN:VEVENT', 'BEGIN:VEV\r\n ENT')), ''],
  ];
  for (const [label, props, extraPropstat] of rows) {
    it(`marks a listed record with ${label} unreadable, with one note`, async () => {
      const path = '/dav/calendars/user/probe/personal/';
      const body = multistatus(
        resp(`${path}broken-1.ics`, props, '200 OK', extraPropstat)
        + resp(`${path}fine.ics`, etagProp('"ef"') + dataProp(ical('fine@fm', 'Fine')))
        + resp(`${path}broken-2.ics`, props, '200 OK', extraPropstat),
      );
      const { client } = setup(
        { [PERSONAL]: [{ href: `${PERSONAL}fine.ics`, data: ical('fine@fm', 'Fine'), etag: '"ef"' }] },
        (request) => (request.url === PERSONAL && request.kind === 'query' ? { body, contentType: XML } : undefined),
      );
      const result = await listWindow(client);
      for (const name of ['broken-1.ics', 'broken-2.ics']) {
        const url = `${PERSONAL}${name}`;
        assert.deepEqual(result.events.find(e => e.url === url), { id: url, url, title: 'Untitled', unreadable: true });
      }
      const text = formatCalendarEventList(result);
      assert.equal(text.split(UNREADABLE_NOTE).length - 1, 1, text);
    });
  }

  it('a readable row carries no unreadable key and no note', async () => {
    const { client } = setup({ [PERSONAL]: [{ href: `${PERSONAL}fine.ics`, data: ical('fine@fm', 'Fine'), etag: '"ef"' }] });
    const result = await listWindow(client);
    assert.equal(result.events.length, 1);
    assert.equal('unreadable' in result.events[0], false);
    assert.equal(formatCalendarEventList(result).includes('unreadable'), false);
  });
});

describe('get_calendar_event names a record it matched and could not use (#239)', () => {
  const unusable = (id: string, copies: string) =>
    `The event id "${id}" matched a record this server could not use as this event: ${copies}. `
    + 'A retry helps only if the server failed to send the record whole.';

  it('get names the record it could not read instead of answering not found', async () => {
    const byUid = setup({ [WORK]: [{ href: `${WORK}solo.ics`, data: ical('solo@fm'), etag: '"e2"', query: 'nodata' }] });
    await assert.rejects(byUid.client.getCalendarEventById('solo@fm'), {
      name: 'Error',
      message: unusable('solo@fm', `"Work" ("${WORK}solo.ics")`),
    });
    const url = `${PERSONAL}real.ics`;
    const byUrl = setup({ [PERSONAL]: [{ href: url, data: ical('real@fm'), etag: '"ex"', fetch: 'nodata' }] });
    await assert.rejects(byUrl.client.getCalendarEventById(url), {
      name: 'Error',
      message: unusable(url, `"Personal" ("${url}")`),
    });
  });

  it('answers with the copy it could use and discloses the one it could not', async () => {
    const { client } = setup({
      [PERSONAL]: [{ href: `${PERSONAL}solo.ics`, data: ical('solo@fm', 'Personal copy'), etag: '"e1"' }],
      [WORK]: [{ href: `${WORK}solo.ics`, data: ical('solo@fm', 'Work copy'), etag: '"e2"', query: 'nodata' }],
    });
    const result = await client.getCalendarEventById('solo@fm');
    assert.equal(result.event.title, 'Personal copy');
    assert.equal(result.otherCopies, undefined);
    assert.deepEqual(result.unreadableCopies, [{ calendar: 'Work', url: `${WORK}solo.ics` }]);
    assert.deepEqual(calendarEventBody(result.event, result.otherCopies, result.unreadableCopies), {
      ...result.event,
      unreadableCopies: [{ calendar: 'Work', url: `${WORK}solo.ics` }],
    });
    assert.equal(
      buildUnusableCopiesNote(result.unreadableCopies),
      `\n\nNote: this event id also matched a record this server could not use as this event: "Work" ("${WORK}solo.ics"). `
      + 'The event above is a record it could use. update_calendar_event, delete_calendar_event and respond_to_calendar_event refuse this id while '
      + 'that record cannot be used.',
    );
  });

  // Matched by its url and answered, but with no UID it fails the writes' rule as well.
  it('does not disclose the answered record as an unusable copy of itself', async () => {
    const url = `${PERSONAL}nouid.ics`;
    const noUid = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', 'DTSTART:20260401T100000Z', 'SUMMARY:No UID',
      'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
    const { client } = setup({ [PERSONAL]: [{ href: url, data: noUid, etag: '"en"' }] });
    const result = await client.getCalendarEventById(url);
    assert.equal(result.event.title, 'No UID');
    assert.equal(result.unreadableCopies, undefined);
  });

  // A response whose href is the calendar's own names the collection, not a record.
  it('still answers not found when the only hit is the calendar itself', async () => {
    const url = `${PERSONAL}real.ics`;
    const { client } = setup({}, (request) => (request.url === PERSONAL && request.kind === 'multiget'
      ? { body: multistatus(resp('/dav/calendars/user/probe/personal/', etagProp('"ec"'))), contentType: XML }
      : undefined));
    await assert.rejects(client.getCalendarEventById(url), { message: /^Calendar event not found: / });
  });

  // The server matches UIDs case-insensitively; a record read whole under another UID is not a copy.
  it('does not name a record whose own UID differs from the id', async () => {
    const otherCase: FakeResource = { href: `${PERSONAL}upper.ics`, data: ical('SOLO@fm'), etag: '"eu"', query: 'noetag' };
    const alone = setup({ [PERSONAL]: [otherCase] });
    await assert.rejects(alone.client.getCalendarEventById('solo@fm'), { message: /^Calendar event not found: "solo@fm"/ });
    const beside = setup({
      [PERSONAL]: [otherCase],
      [WORK]: [{ href: `${WORK}solo.ics`, data: ical('solo@fm', 'Work copy'), etag: '"e2"' }],
    });
    const result = await beside.client.getCalendarEventById('solo@fm');
    assert.equal(result.event.title, 'Work copy');
    assert.equal(result.unreadableCopies, undefined);
    // The writes keep refusing on it: they cannot rule out a copy they could not write safely.
    await assert.rejects(beside.client.deleteCalendarEvent('solo@fm'));
    assert.equal(beside.dav.deleteCalendarObject.mock.callCount(), 0);
  });

  // A record the caller's url addresses is named whatever UID it holds.
  it('names the addressed record that came back without its entity tag', async () => {
    const url = `${PERSONAL}real.ics`;
    const { client } = setup({ [PERSONAL]: [{ href: url, data: ical('real@fm'), etag: '"ex"', fetch: 'noetag' }] });
    await assert.rejects(client.getCalendarEventById(url), { message: unusable(url, `"Personal" ("${url}")`) });
  });

  // A url the server put in its answer that lies outside the calendar asked is not named.
  it('names no url outside the calendar the record was read from', async () => {
    for (const stray of ['/dav/calendars/user/probe/personal/stray.ics', 'https://elsewhere.invalid/dav/calendars/user/probe/work/x.ics']) {
      const strayAnswer = (request: FakeRequest) => (request.url === WORK && request.kind === 'multiget'
        ? { body: multistatus(resp(stray, etagProp('"es"'))), contentType: XML }
        : undefined);
      const workCopy = { href: `${WORK}solo.ics`, data: ical('solo@fm', 'Work copy'), etag: '"e2"' };
      const alone = setup({ [WORK]: [workCopy] }, strayAnswer);
      await assert.rejects(alone.client.getCalendarEventById('solo@fm'), {
        message: unusable('solo@fm', '"Work" (at an address outside that calendar)'),
      }, stray);
      const beside = setup({
        [PERSONAL]: [{ href: `${PERSONAL}solo.ics`, data: ical('solo@fm', 'Personal copy'), etag: '"e1"' }],
        [WORK]: [workCopy],
      }, strayAnswer);
      const result = await beside.client.getCalendarEventById('solo@fm');
      assert.deepEqual(result.unreadableCopies, [{ calendar: 'Work' }], stray);
      assert.equal(
        buildUnusableCopiesNote(result.unreadableCopies).includes('"Work" (at an address outside that calendar)'),
        true,
        stray,
      );
    }
  });

  it('has no note when every match could be used', () => {
    assert.equal(buildUnusableCopiesNote(undefined), '');
    assert.equal(buildUnusableCopiesNote([]), '');
    const event = { id: 'solo@fm', title: 'Solo' } as Parameters<typeof calendarEventBody>[0];
    assert.deepEqual(calendarEventBody(event, undefined, []), event);
  });

  it('writes two copies as records in the note', () => {
    assert.equal(
      buildUnusableCopiesNote([{ calendar: 'Personal', url: `${PERSONAL}solo.ics` }, { calendar: 'Work' }]),
      `\n\nNote: this event id also matched 2 records this server could not use as this event: "Personal" ("${PERSONAL}solo.ics"), `
      + '"Work" (at an address outside that calendar). The event above is a record it could use. update_calendar_event, '
      + 'delete_calendar_event and respond_to_calendar_event refuse this id while those records cannot be used.',
    );
  });

  it('writes a record it could not use and a misdirected one in a note each', () => {
    const refuse = 'The event above is a record it could use. update_calendar_event, delete_calendar_event and respond_to_calendar_event refuse this id while';
    const misdirectedNote = '\n\nNote: asked about this event id, the server answered the read of a calendar with a record at an address that was not asked for or is not inside that calendar: '
      + `"Work" (at an address not inside that calendar). ${refuse} the server answers like that.`;
    assert.equal(
      buildUnusableCopiesNote([{ calendar: 'Work', misdirected: true }, { calendar: 'Personal', url: `${PERSONAL}solo.ics` }]),
      `\n\nNote: this event id also matched a record this server could not use as this event: "Personal" ("${PERSONAL}solo.ics"). ${refuse} that record cannot be used.${misdirectedNote}`,
    );
    assert.equal(buildUnusableCopiesNote([{ calendar: 'Work', misdirected: true }]), misdirectedNote);
  });

  it('names a copy matched by an id that came with surrounding whitespace', async () => {
    const { client } = setup({ [WORK]: [{ href: `${WORK}solo.ics`, data: ical('solo@fm'), etag: '"e2"', query: 'noetag' }] });
    await assert.rejects(client.getCalendarEventById('  solo@fm  '), { message: unusable('solo@fm', `"Work" ("${WORK}solo.ics")`) });
  });
});

describe('an empty getetag is a missing entity tag (#274)', () => {
  const url = `${PERSONAL}solo.ics`;
  const path = new URL(url).pathname;
  const deletedWith = (dav: any) => dav.deleteCalendarObject.mock.calls.map((c: any) => c.arguments[0].calendarObject.etag);
  /** One record, each `[href, getetag element]` an entry for it in the answer that carries its data. */
  const serving = (...entries: Array<[href: string, getetag: string]>) => setup(
    { [PERSONAL]: [{ href: url, data: ical('solo@fm') }] },
    request => (request.kind === 'multiget'
      ? { body: multistatus(entries.map(([href, getetag]) => resp(href, getetag + dataProp(ical('solo@fm')))).join('')) }
      : undefined),
  );
  const PATHS = [['its UID', 'solo@fm'], ['its url', url]];

  for (const [by, id] of PATHS) {
    it(`refuses to delete a record found by ${by} and sends nothing`, async () => {
      const { client, dav } = setup({ [PERSONAL]: [{ href: url, data: ical('solo@fm'), etag: '' }] });
      const outcome = await client.deleteCalendarEvent(id).then(() => undefined, (err: Error) => err);
      assert.deepEqual(deletedWith(dav), []);
      assert.ok(outcome?.message.includes(url), `the refusal names the record: ${outcome?.message}`);
    });

    for (const getetag of ['<d:getetag/>', '<d:getetag> </d:getetag>', '<d:getetag xml:lang="en"/>', '<d:getetag><![CDATA[ ]]></d:getetag>',
      '<d:getetag><d:x>"e"</d:x></d:getetag>', '<d:getetag/><d:getetag/>', '<d:getetag>"e"</d:getetag><d:getetag/>']) {
      it(`refuses ${getetag} on a record found by ${by}`, async () => {
        const { client, dav } = serving([path, getetag]);
        await assert.rejects(client.deleteCalendarEvent(id), (err: Error) => err.message.includes(url));
        assert.deepEqual(deletedWith(dav), []);
      });
    }

    for (const [getetag, sent] of [
      [etagProp('"e1"'), '"e1"'],
      [etagProp('W/"x"'), 'W/"x"'],
      [etagProp('"123"'), '"123"'],
      [etagProp('123'), '123'],
      [etagProp('true'), 'true'],
      ['<d:getetag><![CDATA["c"]]></d:getetag>', '"c"'],
    ]) {
      it(`sends the etag of ${getetag} on a record found by ${by}`, async () => {
        const { client, dav } = serving([path, getetag]);
        await assert.doesNotReject(client.deleteCalendarEvent(id));
        assert.deepEqual(deletedWith(dav), [sent]);
      });
    }

    it(`pairs each entry with its own etag where an answer gives a record found by ${by} twice`, async () => {
      const [empty, real]: Array<[string, string]> = [[url, '<d:getetag/>'], [path, etagProp('"e1"')]];
      for (const entries of [[empty, real], [real, empty]]) {
        const { client, dav } = serving(...entries);
        await assert.doesNotReject(client.deleteCalendarEvent(id));
        assert.deepEqual(deletedWith(dav), ['"e1"']);
      }
    });
  }

  for (const [by, id] of PATHS) {
    it(`does not answer get_calendar_event with a record found by ${by}, and names it`, async () => {
      const { client } = setup({ [PERSONAL]: [{ href: url, data: ical('solo@fm'), etag: '' }] });
      await assert.rejects(client.getCalendarEventById(id), {
        message: `The event id "${id}" matched a record this server could not use as this event: "Personal" ("${url}"). `
          + 'A retry helps only if the server failed to send the record whole.',
      });
    });
  }

  it('still lists the event', async () => {
    const { client } = setup({ [PERSONAL]: [{ href: url, data: ical('solo@fm', 'Solo'), etag: '' }] });
    assert.deepEqual((await listWindow(client)).events.map(e => [e.title, e.url]), [['Solo', url]]);
  });

  // tsdav keeps the second spelling of the collection because it filters an absolute href as sent.
  const COLLECTION = [new URL(PERSONAL).pathname, PERSONAL.replace('caldav.', 'CALDAV.')];
  const etagsRead = async (hrefs: string[], getetags: string[], options: Parameters<typeof readCalendarObjects>[2]) => {
    const { dav } = setup({}, () => ({ body: multistatus(hrefs.map((href, i) => resp(href, getetags[i] + dataProp(ical('solo@fm')))).join('')) }));
    return (await readCalendarObjects(dav as any, CALENDARS[0], options)).map(o => [o.url, o.etag]);
  };

  const expanded = { expand: true, timeRange: { start: '2026-03-01T00:00:00Z', end: '2026-05-30T00:00:00Z' } };

  it('gives no object of an expanded read the etag of an entry tsdav dropped', async () => {
    assert.deepEqual(await etagsRead(COLLECTION, ['<d:getetag/>', etagProp('"e1"')], expanded), [[PERSONAL, '"e1"']]);
    assert.deepEqual(await etagsRead(COLLECTION, [etagProp('"e1"'), '<d:getetag/>'], expanded), [[PERSONAL, undefined]]);
  });

  it('counts the collection\'s own entry in a read by url, where tsdav drops none', async () => {
    assert.deepEqual(await etagsRead([COLLECTION[0], path], ['<d:getetag/>', etagProp('"e1"')], { objectUrls: [url] }), [[PERSONAL, undefined], [url, '"e1"']]);
  });

  it('keeps every real etag however its href is spelled', async () => {
    const hrefs = [path, url, 'solo.ics', './x/../solo.ics', `${path}/`, path.replace('solo', 's%6flo'), path.replace('solo', 's%6Flo'), path.replace('solo', 'SOLO'),
      path.replace('solo', 'sö lo'), `${path}?a=1&amp;b=%20`, url.replace('https://caldav.', 'HTTPS://CALDAV.'), url.replace('.invalid/', '.invalid:443/'),
      url.replace('.invalid/', '.invalid:8443/'), url.replace('caldav.', 'other.'), `//other.example.invalid${path}`, path];
    const etags = hrefs.map((_, i) => `"e${i}"`);
    for (const options of [expanded, { objectUrls: [url] }]) {
      assert.deepEqual((await etagsRead(hrefs, etags.map(etagProp), options)).map(([, etag]) => etag), etags);
    }
  });

  it('gives no etag from a getetag whose text is split across CDATA sections', async () => {
    assert.deepEqual(await etagsRead([path], ['<d:getetag><![CDATA["e]]><![CDATA[1"]]></d:getetag>'], { objectUrls: [url] }), [[url, undefined]]);
  });

  it('pairs the entries of an answer in which one has no href, which tsdav reads as the calendar\'s own', async () => {
    const answer = [resp('', etagProp('"e1"')).replace('<d:href></d:href>', ''), resp(path, etagProp('"e2"'))].join('');
    const read = async (options: Parameters<typeof readCalendarObjects>[2]) =>
      (await readCalendarObjects(setup({}, () => ({ body: multistatus(answer) })).dav as any, CALENDARS[0], options)).map(o => [o.url, o.etag]);
    assert.deepEqual(await read(expanded), [[url, '"e2"']]);
    assert.deepEqual(await read({ objectUrls: [url] }), [[PERSONAL, '"e1"'], [url, '"e2"']]);
  });

  // What another version of tsdav could return for an answer holding a.ics, then b.ics.
  const cdata = (etag: string) => `<d:getetag><![CDATA[${etag}]]></d:getetag>`;
  type Objects = Array<{ url: string; etag?: string }>;
  const mismatched = async (getetags: string[], change: (objects: Objects) => Objects) => {
    const { dav } = setup({}, () => ({ body: multistatus(['a', 'b'].map((name, i) => resp(`${name}.ics`, getetags[i] + dataProp(ical(name)))).join('')) }));
    const read = dav.fetchCalendarObjects;
    (dav as any).fetchCalendarObjects = async (p: any) => change(await read(p) as Objects);
    return (await readCalendarObjects(dav as any, CALENDARS[0], { objectUrls: [url] })).map(o => [o.url, o.etag]);
  };

  for (const [name, getetags] of [
    ['two CDATA etags', [cdata('"A"'), cdata('"B"')]],
    ['a CDATA etag, then a text one', [cdata('"A"'), etagProp('"B"')]],
    ['an empty etag, then a text one', ['<d:getetag/>', etagProp('"B"')]],
    ['a text etag, then an empty one', [etagProp('"A"'), '<d:getetag/>']],
  ] as Array<[string, string[]]>) {
    it(`gives no etag where an entry has no object: ${name}`, async () => {
      assert.deepEqual(await mismatched(getetags, objects => objects.slice(1)), [[`${PERSONAL}b.ics`, undefined]]);
    });
  }

  it('gives no etag where the counts differ, even to an object at its own entry\'s index', async () => {
    assert.deepEqual(await mismatched([etagProp('"A"'), etagProp('"B"')], objects => objects.slice(0, 1)), [[`${PERSONAL}a.ics`, undefined]]);
  });

  it('gives no etag to an object whose url is not its entry\'s', async () => {
    assert.deepEqual(await mismatched([cdata('"A"'), cdata('"B"')], objects => [...objects].reverse()), [[`${PERSONAL}b.ics`, undefined], [`${PERSONAL}a.ics`, undefined]]);
  });

  // The original's cut is refused, so the new series is to be removed again on the etag its read gave.
  const splitRefused = async (etag: string) => {
    const block = (...lines: string[]) => ['BEGIN:VEVENT', 'UID:s@fm', ...lines, 'SUMMARY:Daily', 'END:VEVENT'];
    const day = (n: number) => `2026040${n}T1`;
    const vcal = (...blocks: string[][]) => ['BEGIN:VCALENDAR', 'VERSION:2.0', ...blocks.flat(), 'END:VCALENDAR'].join('\r\n');
    const store: Record<string, FakeResource[]> = { [PERSONAL]: [{
      href: `${PERSONAL}s.ics`,
      data: vcal(block(`DTSTART:${day(1)}00000Z`, `DTEND:${day(1)}10000Z`, 'RRULE:FREQ=DAILY;COUNT=5')),
      expandedData: vcal(...[1, 2, 3, 4, 5].map(n => block(`RECURRENCE-ID:${day(n)}00000Z`, `DTSTART:${day(n)}00000Z`, `DTEND:${day(n)}10000Z`))),
      etag: '"e1"',
    }] };
    const { client, dav } = setup(store);
    (dav as any).createCalendarObject = async (p: any) => {
      store[PERSONAL].push({ href: `${PERSONAL}${p.filename}`, data: p.iCalString, etag });
      return { ok: true, status: 201, headers: new Headers() };
    };
    (dav as any).updateCalendarObject = async () => ({ ok: false, status: 412, statusText: 'Precondition Failed', headers: new Headers() });
    (dav as any).deleteCalendarObject = mock.fn(async (p: any) => {
      store[PERSONAL] = store[PERSONAL].filter(o => o.href !== p.calendarObject.url);
      return { ok: true, status: 204, headers: new Headers() };
    });
    const outcome = await client.updateCalendarEvent('s@fm', { fromOccurrence: '2026-04-03T10:00:00Z', title: 'Longer' })
      .then(result => result.unconfirmed?.failure, (err: Error) => err.message);
    return { outcome, sent: deletedWith(dav) };
  };

  it('does not remove a new series whose read gave an empty getetag', async () => {
    const { outcome, sent } = await splitRefused('');
    assert.deepEqual(sent, []);
    assert.match(outcome!, /was to be removed again, and whether it is still there is unknown/);
  });

  it('removes a new series on the etag its read gave', async () => {
    for (const etag of ['"e2"', 'W/"x"', '"123"', '123']) {
      const { outcome, sent } = await splitRefused(etag);
      assert.deepEqual(sent, [etag]);
      assert.match(outcome!, /^Nothing was changed: .* was removed again\./);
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

describe('a listed row learns its zone from the stored record, through tsdav (#257)', () => {
  // `expandedData` is what Cyrus's expansion sends: every value a `Z` instant, no TZID, and a
  // floating clock relabelled as UTC without being shifted (calendar-window-frames.probe.mjs).
  before(() => setDefaultTimezone('Australia/Sydney'));
  after(() => setDefaultTimezone(undefined));

  const vevent = (...lines: string[]) => ['BEGIN:VEVENT', ...lines, 'SUMMARY:Planning', 'END:VEVENT'];
  const vcal = (...blocks: string[][]) => ['BEGIN:VCALENDAR', 'VERSION:2.0', ...blocks.flat(), 'END:VCALENDAR'].join('\r\n');

  it('shows a floating series at its own clock and an event in another zone with its own clock beside', async () => {
    const { client } = setup({
      [PERSONAL]: [
        {
          href: `${PERSONAL}float.ics`,
          data: vcal(vevent('UID:float@fm', 'DTSTART:20260401T090000', 'DTEND:20260401T100000', 'RRULE:FREQ=DAILY;COUNT=2')),
          expandedData: vcal(
            vevent('UID:float@fm', 'DTSTART:20260401T090000Z', 'DTEND:20260401T100000Z'),
            vevent('UID:float@fm', 'RECURRENCE-ID:20260402T090000Z', 'DTSTART:20260402T090000Z', 'DTEND:20260402T100000Z'),
          ),
          etag: '"ef"',
        },
        {
          href: `${PERSONAL}akl.ics`,
          data: vcal(vevent('UID:akl@fm', 'DTSTART;TZID=Pacific/Auckland:20260401T090000', 'DTEND;TZID=Pacific/Auckland:20260401T100000')),
          expandedData: vcal(vevent('UID:akl@fm', 'DTSTART:20260331T200000Z', 'DTEND:20260331T210000Z')),
          etag: '"ea"',
        },
      ],
    });
    const { events } = await listWindow(client);
    const float = events.filter(e => e.id === 'float@fm');
    assert.deepEqual(float.map(e => [e.start, e.floating]), [['2026-04-01T09:00:00', true], ['2026-04-02T09:00:00', true]]);
    const akl = events.find(e => e.id === 'akl@fm')!;
    assert.equal(akl.start, '2026-04-01T07:00:00');
    assert.deepEqual(akl.native, { timeZone: 'Pacific/Auckland', start: '2026-04-01T09:00:00', end: '2026-04-01T10:00:00' });
  });

  it('shows an occurrence on floating time in a zoned series once, at its own clock (#337)', async () => {
    const stored = (clock: string) => vcal(
      vevent('UID:dose@fm', 'DTSTART;TZID=Australia/Sydney:20121003T130000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=3'),
      vevent('UID:dose@fm', 'RECURRENCE-ID;TZID=Australia/Sydney:20121010T130000', `DTSTART:20121010T${clock}`, 'DURATION:PT1H'),
    );
    const shown = (...times: string[]) => vcal(...times.map(time =>
      vevent('UID:dose@fm', 'RECURRENCE-ID:20121010T020000Z', `DTSTART:20121010T${time}0000Z`, `DTEND:20121010T${String(+time + 1).padStart(2, '0')}0000Z`)));
    // The same clock as the series' comes back beside the series' own, which another clock takes the place of.
    for (const [clock, expandedData, start] of [['130000', shown('02', '13'), '2012-10-10T13:00:00'], ['150000', shown('15'), '2012-10-10T15:00:00']]) {
      const { client } = setup({ [PERSONAL]: [{ href: `${PERSONAL}dose.ics`, data: stored(clock), expandedData, etag: '"e1"' }] });
      const { events } = await client.getCalendarEvents(undefined, 50, '2012-10-10', '2012-10-10');
      assert.deepEqual(events.map(e => [e.recurrenceId, e.start, e.floating]), [['2012-10-10T13:00:00', start, true]]);
    }
  });

  describe('an occurrence in a time zone, at the clock of a series on floating time (#343)', () => {
    // As Fastmail was measured to store and expand one: 9:00 there on 10 June 2027, listed where the range asked for holds it.
    const answer = (zone: string, start: string) => {
      const blocks = [start, '20270610T09'].sort().map(hour =>
        ({ hour, lines: vevent('UID:round@fm', 'RECURRENCE-ID:20270610T090000Z', `DTSTART:${hour}0000Z`, 'DURATION:PT1H') }));
      const digits = (ms: number) => new Date(ms).toISOString().replace(/[-:]/g, '').slice(0, 11);
      const round = {
        href: `${PERSONAL}round.ics`,
        etag: '"e1"',
        data: vcal(
          vevent('UID:round@fm', 'DTSTART:20270607T090000', 'DURATION:PT1H', 'RRULE:FREQ=DAILY'),
          vevent('UID:round@fm', 'RECURRENCE-ID:20270610T090000', `DTSTART;TZID=${zone}:20270610T090000`, 'DURATION:PT1H'),
        ),
      };
      return setup({ [PERSONAL]: [round] }, ({ expand, range }) => {
        if (!expand) return undefined;
        const held = blocks.filter(({ hour }) => hour >= digits(range![0]) && hour < digits(range![1])).map(({ lines }) => lines);
        return { body: multistatus(held.length === 0 ? '' : resp(new URL(round.href).pathname, etagProp(round.etag) + dataProp(vcal(...held)))) };
      }, CALENDARS.slice(0, 1)).client;
    };

    for (const [side, zone, start, shown] of [
      ['east', 'Australia/Sydney', '20270609T23', '2027-06-10T09:00:00'],
      ['west', 'America/New_York', '20270610T13', '2027-06-10T23:00:00'],
    ]) {
      it(`is listed once, at its real moment, ${side} of UTC`, async () => {
        const { events } = await answer(zone, start).getCalendarEvents(undefined, 50, '2027-06-10', '2027-06-10');
        assert.deepEqual(events.map(e => [e.recurrenceId, e.start, e.floating]), [['2027-06-10T09:00:00', shown, undefined]]);
      });

      it(`is read there by its recurrenceId, ${side} of UTC`, async () => {
        const { event } = await answer(zone, start).getCalendarEventById('round@fm', '2027-06-10T09:00:00')
          .catch((err: Error) => assert.fail(`refused: ${err.message}`));
        assert.deepEqual([event.start, event.floating], [shown, undefined]);
      });
    }

    for (const [side, zone, start, configured, from, to] of [
      ['before', 'Australia/Sydney', '20270609T23', 'America/Los_Angeles', '2027-06-10T07:00:00', '2027-06-10T10:00:00'],
      ['after', 'America/New_York', '20270610T13', 'Pacific/Auckland', '2027-06-10T08:30:00', '2027-06-10T10:00:00'],
    ]) {
      it(`has no row at the series' clock where the edited one is ${side} the range the server is asked for`, async () => {
        setDefaultTimezone(configured);
        try {
          const { events } = await answer(zone, start).getCalendarEvents(undefined, 50, from, to);
          assert.deepEqual(events.map(e => e.start), []);
        } finally { setDefaultTimezone('Australia/Sydney'); }
      });
    }
  });
});

describe('the calendar home as the library lists it (#197)', () => {
  it('gives list_calendars the event calendar and not the collection that declares tasks only', async () => {
    const TASKS = `${ORIGIN}/dav/calendars/user/probe/reminders/`;
    const server = makeFakeCalDAVServer({}, undefined, {
      href: `${ORIGIN}/dav/calendars/user/probe/`,
      collections: [
        { href: PERSONAL, displayName: 'Personal', components: ['VEVENT'] },
        { href: TASKS, displayName: 'Reminders', components: ['VTODO'] },
      ],
    });
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    (client as any).client = makeFakeServerDAVClient([], server, {});
    const { calendars } = await client.getCalendars();
    // The library asks each collection it keeps for its reports, so it kept the task list.
    assert.ok(server.requests.some(r => r.url === TASKS), 'the library kept the task list');
    assert.deepEqual(calendars.map(c => [c.displayName, c.url]), [['Personal', PERSONAL]]);
  });
});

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

describe('the record a write hands back (#146)', () => {
  it('is the stored bytes, its final line ending included, which the library\'s read trims', async () => {
    const master = ['DTSTART:20260401T100000Z', 'DTEND:20260401T110000Z', 'RRULE:FREQ=DAILY'];
    const stored = `${['BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', 'UID:s@fm', ...master, 'SUMMARY:Daily', 'END:VEVENT', 'END:VCALENDAR'].join('\r\n')}\r\n`;
    const resource: FakeResource = { href: `${PERSONAL}s.ics`, data: stored, etag: '"e1"' };
    const store = { [PERSONAL]: [resource] };
    const { client, dav } = setup(store);
    (dav as any).updateCalendarObject = async (p: any) => { resource.data = p.calendarObject.data; return { ok: true, status: 204, headers: new Headers() }; };
    (dav as any).deleteCalendarObject = async () => { store[PERSONAL] = []; return { ok: true, status: 204, headers: new Headers() }; };
    const collapsed = await client.updateCalendarEvent('s@fm', { series: true, clearFields: ['recurrenceRule'] });
    assert.equal(collapsed.stoppedRepeating?.previousICalendar, stored);
    resource.data = stored;
    const deleted = await client.deleteCalendarEvent('s@fm', undefined, undefined, { series: true });
    assert.equal(deleted.series?.previousICalendar, stored);
    assert.equal(deleted.series?.failure, undefined, 'the library\'s own not-found shows the record gone');
  });
});

const HOME = `${ORIGIN}/dav/calendars/user/probe/`;
const sentBy = (requests: FakeRequest[]) => requests.filter(r => r.kind === 'put' || r.kind === 'delete').map(r => `${r.kind} ${r.url}`);
const outcomeOf = <T>(call: Promise<T>) => call.then(value => ({ value, message: undefined }), (error: Error) => ({ value: undefined, message: `${error.name}: ${error.message}` }));

/** A server with a calendar home, which does the writes it is sent. */
function homeSetup(store: Record<string, FakeResource[]>, collections: Array<[url: string, displayName: string]>, override?: (request: FakeRequest, n: number) => FakeOverride | undefined) {
  const home = { href: HOME, collections: collections.map(([href, displayName]) => ({ href, displayName, components: ['VEVENT'] })) };
  const server = makeFakeCalDAVServer(store, override, home);
  const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
  (client as any).client = makeFakeServerDAVClient([], server, {});
  return { client, server, store };
}

/** Three daily occurrences, from the 1st of `month` 2036 (April) at 10:00 UTC. */
const daily = (uid: string, month = '04') => ['BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', `UID:${uid}`, `DTSTART:2036${month}01T100000Z`, `DTEND:2036${month}01T110000Z`,
  'RRULE:FREQ=DAILY;COUNT=3', 'SUMMARY:Daily', 'END:VEVENT', 'END:VCALENDAR'].join('\r\n');

/** A `daily` record expanded over `range`: the occurrences its exception dates leave. */
function expandedDaily(data: string, [from, to]: [number, number]): string {
  const uid = /^UID:(.*)$/m.exec(data)![1].trim();
  const month = /^DTSTART:2036(\d\d)/m.exec(data)![1];
  const blocks = [1, 2, 3].flatMap((day) => {
    const start = Date.UTC(2036, Number(month) - 1, day, 10);
    const [at, end] = [`2036${month}0${day}T100000Z`, `2036${month}0${day}T110000Z`];
    if (start >= to || start + 3_600_000 <= from || new RegExp(`^EXDATE.*${at}`, 'm').test(data)) return [];
    return ['BEGIN:VEVENT', `UID:${uid}`, `RECURRENCE-ID:${at}`, `DTSTART:${at}`, `DTEND:${end}`, 'SUMMARY:Daily', 'END:VEVENT'];
  });
  return ['BEGIN:VCALENDAR', 'VERSION:2.0', ...blocks, 'END:VCALENDAR'].join('\r\n');
}

/** The expansion of the one stored record, answered as `href`. */
const expandedAs = (href: string, record: FakeResource, { range }: FakeRequest): FakeOverride =>
  ({ body: multistatus(resp(new URL(href).pathname, etagProp(record.etag!) + dataProp(expandedDaily(record.data, range!)))) });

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

  it('a record met by its id and by its url at one address, though not as the url passed spells it, is one record', async () => {
    const id = `${PERSONAL}t@fm`;
    const held = record(`${PERSONAL}t%40fm`, id, 'Spelled');
    const result = await eachTool(id, () => eventSetup({ [PERSONAL]: [held] }, (_r, read) => (read === 'url' ? answering(held) : undefined)));
    assert.deepEqual([result.get.value?.otherCopies, result.get.value?.addressedByUrl], [undefined, true]);
    assert.deepEqual(result.sent, { delete: [`delete ${held.href}`], update: [`put ${held.href}`], respond: [`put ${held.href}`] });
  });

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

describe('a new event goes inside its calendar (#347)', () => {
  const NOSLASH = `${HOME}noslash`;
  const noSlashSetup = (resources: FakeResource[], override?: (request: FakeRequest) => FakeOverride | undefined, query = '') =>
    homeSetup({ [NOSLASH]: resources }, [[`${NOSLASH}${query}`, 'No slash']], override);
  const create = (client: CalDAVCalendarClient) =>
    client.createCalendarEvent({ calendarId: 'No slash', title: 'New', start: '2036-01-01T10:00:00', end: '2036-01-01T11:00:00' });

  for (const query of ['', '?x=1']) {
    it(`a new event is stored inside a calendar whose address has no last slash${query && ', and a query'}`, async () => {
      const { client, server, store } = noSlashSetup([], undefined, query);
      const { eventId } = await create(client);
      assert.deepEqual(sentBy(server.requests), [`put ${NOSLASH}/${eventId}.ics`]);
      assert.deepEqual(store[NOSLASH].map(r => r.href), [`${NOSLASH}/${eventId}.ics`]);
    });
  }

  it('a new event whose write gave an error is read back at the address it was sent to', async () => {
    const { client, server } = noSlashSetup([], ({ kind }) => (kind === 'put' ? { status: 500 } : undefined));
    const { value, message } = await outcomeOf(create(client));
    const made = server.requests.find(r => r.kind === 'put')!.url;
    assert.equal(new URL('.', made).href, `${NOSLASH}/`);
    assert.deepEqual(server.requests.filter(r => r.kind === 'multiget').map(r => r.hrefs), [[new URL(made).pathname]]);
    assert.equal(made, `${NOSLASH}/${value?.eventId}.ics`, `${message}`);
  });

  const series = (): FakeResource => ({ href: `${NOSLASH}/s.ics`, data: daily('s@fm'), etag: '"e1"' });
  const split = (client: CalDAVCalendarClient) => client.updateCalendarEvent('s@fm', { fromOccurrence: '2036-04-02T10:00:00Z', title: 'Later' });

  for (const query of ['', '?x=1']) {
    it(`a series split in a calendar whose address has no last slash${query && ', and a query,'} puts the new series inside it, and reads it there`, async () => {
      const { client, server, store } = noSlashSetup([series()], r => (r.range ? expandedAs(`${NOSLASH}/s.ics`, store[NOSLASH][0], r) : undefined), query);
      const { value, message } = await outcomeOf(split(client));
      const made = server.requests.find(r => r.kind === 'put')?.url;
      assert.equal(made && new URL('.', made).href, `${NOSLASH}/`, `${message}`);
      assert.equal(made, `${NOSLASH}/${value?.split?.newEventId}.ics`, `${message}`);
      assert.deepEqual(sentBy(server.requests), [`put ${made}`, `put ${NOSLASH}/s.ics`]);
      assert.ok(server.requests.some(r => r.kind === 'multiget' && r.hrefs[0] === new URL(made!).pathname));
    });
  }

  it('a split that cannot end the original removes the new series from where it was stored', async () => {
    const { client, server, store } = noSlashSetup([series()], (r) => {
      if (r.range) return expandedAs(`${NOSLASH}/s.ics`, store[NOSLASH][0], r);
      if (r.kind !== 'put' || !r.ifMatch) return undefined;
      store[NOSLASH][0] = series();
      return { status: 412 };
    });
    const { message } = await outcomeOf(split(client));
    const made = server.requests.find(r => r.kind === 'put')?.url;
    assert.equal(made && new URL('.', made).href, `${NOSLASH}/`, `${message}`);
    assert.deepEqual(sentBy(server.requests), [`put ${made}`, `put ${NOSLASH}/s.ics`, `delete ${made}`]);
    assert.deepEqual(store[NOSLASH], [series()]);
  });
});

describe('a calendar\'s own address set is read from the answer at its own address (#359)', () => {
  const addressSetAt = (path: string, address: string) =>
    resp(`${new URL(HOME).pathname}${path}`, `<c:calendar-user-address-set><d:href>mailto:${address}</d:href></c:calendar-user-address-set>`);
  /** The one calendar, at `path`; every read of its properties, discovery's included, is answered with `answers`. */
  const calendarAt = (path: string, answers: string[], records: FakeResource[] = []) =>
    homeSetup({ [`${HOME}${path}`]: records }, [[`${HOME}${path}`, 'Own']], ({ kind, url }) =>
      (kind === 'propfind' && url !== HOME ? { body: multistatus(answers.join('')) } : undefined));

  it('an event with a guest is deleted from a calendar at c%FF/me%40x/ answered as c%FF/me@x/', async () => {
    const event: FakeResource = { href: `${HOME}c%FF/me%40x/e.ics`, etag: '"e1"', data: ical('e@fm', 'Lunch',
      ['ORGANIZER:mailto:me@example.com', 'ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:guest@example.com']) };
    const { client, server } = calendarAt('c%FF/me%40x/', [addressSetAt('c%FF/me@x/', 'me@example.com')], [event]);
    const { message } = await outcomeOf(client.deleteCalendarEvent('e@fm'));
    assert.deepEqual({ message, sent: sentBy(server.requests) }, { message: undefined, sent: [`delete ${event.href}`] });
  });

  const [me, other, guest] = ['me@example.com', 'other@example.com', 'guest@example.com'].map(email => ({ email }));
  const lookAlikes = [['c%FF/', 'c%25FF/'], ['c%2Fd/', 'c/d/'], ['c%2F/', 'c/'], ['c//d/', 'c/d/']];
  for (const [own, lookAlike] of lookAlikes.flatMap(([a, b]) => [[a, b], [b, a]])) {
    // The guests a create would write leave out the addresses it reads as this account's.
    const guestsOf = (answers: string[]) => outcomeOf(calendarAt(own, answers).client.planCalendarCreate('Own', [me, other, guest]));

    it(`a set answered only at ${lookAlike} is not that of the calendar at ${own}`, async () => {
      assert.deepEqual(await guestsOf([addressSetAt(lookAlike, other.email)]), {
        value: undefined,
        message: 'Error: Cannot create: this server could not read this account\'s calendar addresses, '
          + 'so it cannot tell whether the CalDAV login is one of them. Nothing was changed. Retry the call.',
      });
    });

    it(`the calendar at ${own} keeps its own set beside one answered at ${lookAlike}`, async () => {
      assert.deepEqual(await guestsOf([addressSetAt(lookAlike, other.email), addressSetAt(own, me.email)]), { value: [other, guest], message: undefined });
    });
  }
});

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
