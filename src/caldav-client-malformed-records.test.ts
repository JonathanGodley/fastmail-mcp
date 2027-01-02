import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { presentCalendarEvent, buildMalformedStructureNote } from './caldav-event-display.js';
import { parseCalendarObject } from './caldav-event-parse.js';
import { callArguments } from './testing/mock-calls.js';
import { FIXTURE_OWNER_ADDRESS, makeMockDAVClient } from './testing/caldav-mock.js';
import { formatCalendarEventList } from './response-formatters.js';
import {
  FIXTURE_ETAG, inConfiguredZone, withEtags, type DeleteObjectParams, type FetchObjectsParams,
  type UpdateObjectParams,
} from './testing/caldav-client-helpers.js';

describe('update and whole-event delete refuse a VEVENT nested inside the stored event (#237)', () => {
  const CAL_URL = 'https://caldav.example.invalid/dav/calendars/user/probe/personal/';
  const UID = 'nested-237@example.com';
  // The block scan closes the master at the nested END:VEVENT, so `hidden` is read as outside it.
  const stored = (wrapper: string[], hidden: string[]) => [
    'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20260822T000000Z',
    'DTSTART:20260822T090000Z', 'DTEND:20260822T100000Z', 'SUMMARY:Hidden "x\\nSeparately',
    ...wrapper, ...hidden, 'END:VEVENT', 'END:VCALENDAR',
  ].join('\r\n');
  const NESTED = ['BEGIN:X-WRAP', 'BEGIN:VEVENT', 'END:VEVENT', 'END:X-WRAP'];
  const STRAY = ['BEGIN:X-WRAP', 'END:VEVENT', 'END:X-WRAP'];
  const SERIES = stored(NESTED, ['RRULE:FREQ=WEEKLY']);
  const MEETING = stored(NESTED, ['ORGANIZER:mailto:host@example.com', 'ATTENDEE:mailto:guest@example.com']);

  function client(data: string) {
    const c = new CalDAVCalendarClient({ username: 'test@example.com', password: 'test' });
    const m = makeMockDAVClient([{ displayName: 'Personal', url: CAL_URL }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => [{ data, url: CAL_URL + 'x.ics', etag: '"e"' }]),
      updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 204 })),
      deleteCalendarObject: mock.fn(async (_params: DeleteObjectParams) => ({ status: 204 })),
    });
    (c as any).client = m;
    return { c, m };
  }
  const refusal = (action: string) => (err: unknown) => {
    assert.ok(err instanceof Error && err.name === 'InvalidInputError', `expected InvalidInputError, got ${err}`);
    assert.equal(
      (err as Error).message,
      `"Hidden 'x Separately" is stored in a malformed form, so this server will not ${action} it.`,
    );
    assert.doesNotMatch((err as Error).message, /web interface|Fastmail client/i);
    return true;
  };
  const nothingWritten = (m: ReturnType<typeof client>['m']) => {
    assert.equal(m.deleteCalendarObject.mock.calls.length, 0, 'DELETE sent');
    assert.equal(m.updateCalendarObject.mock.calls.length, 0, 'PUT sent');
  };

  it('a whole-event delete of a series whose RRULE follows a nested VEVENT is refused', async () => {
    const { c, m } = client(SERIES);
    await assert.rejects(() => c.deleteCalendarEvent(UID), refusal('delete'));
    nothingWritten(m);
  });

  it('a whole-event delete of an event with a stray END:VEVENT is refused', async () => {
    const { c, m } = client(stored(STRAY, ['RRULE:FREQ=WEEKLY']));
    await assert.rejects(() => c.deleteCalendarEvent(UID), refusal('delete'));
    nothingWritten(m);
  });

  it('an update of a meeting whose ATTENDEE follows a nested VEVENT is refused', async () => {
    const { c, m } = client(MEETING);
    await assert.rejects(() => c.updateCalendarEvent(UID, { start: '2026-08-22T11:00:00Z', end: '2026-08-22T12:00:00Z' }), refusal('change'));
    nothingWritten(m);
  });

  it('a BEGIN or END marker carrying parameters is refused by delete and update', async () => {
    // This server reads such a line as a property; a parser that honours it as a marker would see
    // a different structure, so neither reading can be trusted to have seen every line.
    const del = client(stored(['BEGIN;X-P=1:X-WRAP', 'END;X-P=1:X-WRAP'], []));
    await assert.rejects(() => del.c.deleteCalendarEvent(UID), refusal('delete'));
    nothingWritten(del.m);
    const upd = client(stored(['BEGIN;X-P=1:VEVENT', 'END;X-P=1:VEVENT'], ['ATTENDEE:mailto:guest@example.com']));
    await assert.rejects(() => upd.c.updateCalendarEvent(UID, { title: 'New' }), refusal('change'));
    nothingWritten(upd.m);
  });

  it('an update of a series whose RRULE follows a nested VEVENT is refused', async () => {
    const { c, m } = client(SERIES);
    await assert.rejects(() => c.updateCalendarEvent(UID, { title: 'New' }), refusal('change'));
    nothingWritten(m);
  });
});

describe('the read tools flag an event whose data is not well formed (#237)', () => {
  const CAL_URL = 'https://caldav.example.invalid/dav/calendars/user/probe/personal/';
  const NOTE = '\n\nNote: an event marked `malformedStructure` has data that is not well formed, so the details '
    + 'shown for it may be incomplete.';
  const event = (uid: string, inside: string[] = []) => [
    'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', `UID:${uid}`, 'DTSTAMP:20270101T000000Z',
    'DTSTART:20270104T090000Z', 'DTEND:20270104T100000Z', `SUMMARY:${uid}`, ...inside, 'END:VEVENT', 'END:VCALENDAR',
  ].join('\r\n');
  // The layouts the writes refuse, from the #237 block above, with the series rule the nesting hides.
  const NESTED = ['BEGIN:X-WRAP', 'BEGIN:VEVENT', 'END:VEVENT', 'END:X-WRAP', 'RRULE:FREQ=WEEKLY'];
  const STRAY = ['BEGIN:X-WRAP', 'END:VEVENT', 'END:X-WRAP'];
  const PARAMETERISED = ['BEGIN;X-P=1:X-WRAP', 'END;X-P=1:X-WRAP'];

  /** A listing server: `expanded` answers the window query, `stored` the follow-up multiget. */
  function listingClient(expanded: Array<{ url: string; data: string }>, stored: Record<string, string> = {}) {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: CAL_URL }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => withEtags(expanded)),
      calendarMultiGet: mock.fn(async (params: { objectUrls?: string[] }) => (params.objectUrls ?? []).map(href => ({
        href,
        props: { getetag: '"e"', calendarData: { _cdata: stored[new URL(href, CAL_URL).href] ?? event('stored@fm') } },
      }))),
    });
    return client;
  }
  const list = (client: CalDAVCalendarClient) =>
    client.getCalendarEvents(undefined, 50, '2027-01-04T00:00:00Z', '2027-01-05T00:00:00Z');

  // The stored answer is well formed, so only the check on the listing's own payload can flag it.
  it('flags a listed row whose payload is not well formed, and states the note once', async () => {
    const result = await list(listingClient([
      { url: CAL_URL + 'nested.ics', data: event('nested@fm', NESTED) },
      { url: CAL_URL + 'stray.ics', data: event('stray@fm', STRAY) },
      { url: CAL_URL + 'fine.ics', data: event('fine@fm') },
    ]));
    const byId = Object.fromEntries(result.events.map(e => [e.id, e]));
    assert.equal(byId['nested@fm'].malformedStructure, true);
    assert.equal(byId['stray@fm'].malformedStructure, true);
    assert.equal('malformedStructure' in byId['fine@fm'], false);
    const text = formatCalendarEventList(result);
    assert.equal(text.split('Note: an event marked `malformedStructure`').length - 1, 1, text);
    assert.ok(text.endsWith(NOTE), text);
  });

  it('flags the event get_calendar_event returns when its stored data is not well formed', async () => {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: CAL_URL }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => [{ data: event('nested@fm', NESTED), url: CAL_URL + 'nested.ics', etag: '"e"' }]),
    });
    const { event: read } = await client.getCalendarEventById('nested@fm');
    assert.equal(read.malformedStructure, true);
    assert.equal(buildMalformedStructureNote([read]), NOTE);
  });

  it('flags each layout the writes refuse, and not an ordinary event with sub-components', () => {
    const flagged = (data: string) => parseCalendarObject({ data, url: CAL_URL + 'x.ics' }).malformedStructure;
    for (const [label, data] of [
      ['an event nested inside a component', event('a@fm', NESTED)],
      ['a component closed out of order', event('b@fm', STRAY)],
      ['a BEGIN or END line carrying parameters', event('c@fm', PARAMETERISED)],
      ['no VCALENDAR wrapper', event('d@fm').replace('BEGIN:VCALENDAR\r\n', '').replace('\r\nEND:VCALENDAR', '')],
      ['an unclosed component', event('e@fm', ['BEGIN:X-OPEN'])],
      // Every marker nests; only the end of the data shows the VCALENDAR still open.
      ['no END:VCALENDAR', event('f@fm').replace('\r\nEND:VCALENDAR', '')],
    ]) assert.equal(flagged(data), true, label);
    const ordinary = [
      'BEGIN:VCALENDAR', 'VERSION:2.0',
      'BEGIN:VTIMEZONE', 'TZID:Australia/Sydney', 'BEGIN:STANDARD', 'DTSTART:19700405T030000',
      'TZOFFSETFROM:+1100', 'TZOFFSETTO:+1000', 'END:STANDARD', 'END:VTIMEZONE',
      'BEGIN:VEVENT', 'UID:ok@fm', 'DTSTART;TZID=Australia/Sydney:20270104T090000', 'SUMMARY:Ok',
      'BEGIN:VALARM', 'ACTION:DISPLAY', 'TRIGGER:-PT15M', 'END:VALARM',
      'BEGIN:X-EXTRA', 'X-NOTE:kept', 'END:X-EXTRA',
      'END:VEVENT', 'END:VCALENDAR',
    ].join('\r\n');
    assert.equal(flagged(ordinary), undefined);
  });

  // A lone unmarked block is settled from the stored record, which is what carries the nesting
  // when the server's expansion comes back clean.
  it('flags a row whose stored record is not well formed when the expansion is', async () => {
    const result = await list(listingClient(
      [{ url: CAL_URL + 'nested.ics', data: event('nested@fm') }],
      { [CAL_URL + 'nested.ics']: event('nested@fm', NESTED) },
    ));
    assert.equal(result.events[0].malformedStructure, true);
  });

  // tsdav makes an empty `<c:calendar-data/>` into `{}`, which is no payload to read.
  it('gives a resource whose payload is not a string the placeholder row', async () => {
    const placeholder = { id: CAL_URL + 'empty.ics', url: CAL_URL + 'empty.ics', title: 'Untitled', unreadable: true };
    const result = await list(listingClient([
      { url: CAL_URL + 'empty.ics', data: {} as unknown as string },
      { url: CAL_URL + 'fine.ics', data: event('fine@fm') },
    ])).catch((err: unknown) => assert.fail(`the listing threw: ${err}`));
    assert.deepEqual(result.events.find(e => e.url === CAL_URL + 'empty.ics'), placeholder);
    let row: unknown;
    try {
      row = parseCalendarObject({ data: {} as unknown as string, url: CAL_URL + 'empty.ics' });
    } catch (err) {
      assert.fail(`the parse threw: ${err}`);
    }
    assert.deepEqual(row, placeholder);
  });

  it('flags the placeholder row for a record with no readable event unreadable, not malformedStructure', () => {
    const row = parseCalendarObject({ data: 'BEGIN:VCALENDAR\r\nBEGIN:X-OPEN\r\nEND:VCALENDAR', url: CAL_URL + 'x.ics' });
    assert.equal(row.title, 'Untitled');
    assert.equal(row.unreadable, true);
    assert.equal('malformedStructure' in row, false);
    assert.equal(buildMalformedStructureNote([presentCalendarEvent(row, 'UTC')]), '');
  });
});

describe('updateCalendarEvent — a hostile recurrence rule is never expanded', () => {
  function mockClient(icalData: string) {
    const client = new CalDAVCalendarClient({ username: 'test@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => [{ data: icalData, url: '/cal/personal/dos.ics', etag: FIXTURE_ETAG }]),
      updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 207 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  it('refuses a sub-daily RRULE with a distant exception instead of expanding it', async () => {
    // FREQ=SECONDLY plus an exception decades out is the shape that forced billions of
    // occurrence iterations when this path expanded the rule to find orphaned exceptions.
    // Calendar events can be authored by third parties (an invitation), so the input is
    // hostile-capable. Refusing every repeating event retires the whole class: the rule is
    // never expanded on the write path at all, and the refusal is raised from a line-model
    // read that does no arithmetic.
    const ical = [
      'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//t//t//EN',
      'BEGIN:VEVENT', 'UID:dos@fm', 'DTSTAMP:20260101T000000Z',
      'DTSTART:20260101T090000Z', 'DTEND:20260101T093000Z',
      'RRULE:FREQ=SECONDLY;INTERVAL=1', 'SUMMARY:Rapid',
      'END:VEVENT',
      'BEGIN:VEVENT', 'UID:dos@fm', 'RECURRENCE-ID:20990101T090000Z',
      'DTSTART:20990101T090000Z', 'DTEND:20990101T093000Z', 'SUMMARY:Far exception',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const { client, mockDAVClient } = mockClient(ical);
    const started = Date.now();
    await assert.rejects(
      () => client.updateCalendarEvent('dos@fm', { start: '2026-01-01T09:10:00Z' }),
      (err: unknown) => {
        assert.ok(err instanceof Error && err.name === 'InvalidInputError', `got ${err}`);
        assert.match(err.message, /repeating event/);
        return true;
      },
    );
    assert.ok(Date.now() - started < 3000, 'the rule must not be expanded at all');
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
  });
});

// RFC 5545 §3.1: property names are case-insensitive, so a lower-cased payload is edited, not
// duplicated beside.
describe('a wholly lower-cased stored event is updated in place', () => {
  const url = '/cal/personal/lower.ics';
  const lower = [
    'begin:vcalendar', 'begin:vevent', 'uid:x1', 'dtstart:20260410T090000Z', 'dtend:20260410T100000Z',
    'summary:Meet', `organizer:mailto:${FIXTURE_OWNER_ADDRESS}`, 'attendee:mailto:a@example.com',
    'end:vevent', 'end:vcalendar',
  ].join('\r\n');

  function lowerClient() {
    const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => [{ data: lower, url, etag: FIXTURE_ETAG }]),
      updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  it('replaces the start and end and removes every attendee', async () => {
    const { client, mockDAVClient } = lowerClient();
    await inConfiguredZone('UTC', () => client.updateCalendarEvent(url, {
      start: '2026-04-11T09:00:00Z', end: '2026-04-11T10:00:00Z', participants: [],
    }));
    const written: string = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    // Counted inside the event: the VTIMEZONE written for its zone has a DTSTART of its own.
    const vevent = written.slice(written.search(/^begin:vevent/im));
    assert.equal(vevent.match(/^dtstart[;:]/gim)?.length, 1, written);
    assert.equal(vevent.match(/^dtend[;:]/gim)?.length, 1, written);
    assert.match(written, /^DTSTART;TZID=UTC:20260411T090000/m);
    assert.equal(/^attendee[;:]/im.test(written), false, written);
  });

  it('reads the stored UID and start', () => {
    const event = parseCalendarObject({ data: lower, url }, { configuredZone: 'UTC' });
    assert.equal(event.id, 'x1');
    assert.equal(event.start, '2026-04-10T09:00:00Z');
  });
});
