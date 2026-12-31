// The event tools and a collection in the calendar home that holds tasks and no events (#197).

import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import type { DAVClient } from 'tsdav';
import { CalDAVCalendarClient } from './caldav-client.js';
import { makeFakeCalDAVServer, makeFakeServerDAVClient } from './testing/caldav-fake-server.js';
import type { FakeCollection } from './testing/caldav-fake-server.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';

type FetchObjectsParams = Parameters<DAVClient['fetchCalendarObjects']>[0];
type Collection = { displayName: string; url: string; components?: string[] };

const PERSONAL: Collection = { displayName: 'Personal', url: '/cal/personal/', components: ['VEVENT'] };
const REMINDERS: Collection = { displayName: 'Reminders', url: '/cal/reminders/', components: ['VTODO'] };
const NOT_FOUND = /^Calendar not found: "Reminders"/;

const STORED = [
  'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//test//EN', 'BEGIN:VEVENT', 'UID:e1',
  'DTSTAMP:20261201T000000Z', 'SUMMARY:Planning', 'DTSTART:20270110T090000Z', 'DTEND:20270110T100000Z',
  'END:VEVENT', 'END:VCALENDAR',
].join('\r\n');

/** A client over `collections`, with one event stored in Personal. */
function clientOver(...collections: Collection[]) {
  const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'x' });
  const dav = makeMockDAVClient(collections, {
    fetchCalendarObjects: mock.fn(async (p: FetchObjectsParams) =>
      (p.calendar.url === PERSONAL.url ? [{ data: STORED, url: `${PERSONAL.url}e1.ics`, etag: '"e"' }] : [])),
    createCalendarObject: mock.fn(async (_p: Parameters<DAVClient['createCalendarObject']>[0]) => ({ status: 201 })),
  });
  (client as any).client = dav;
  const searched = () => [...new Set(dav.fetchCalendarObjects.mock.calls.map(call => call.arguments[0].calendar.url))];
  return { client, dav, searched };
}

const refusal = (call: Promise<unknown>) => call.then(() => 'not refused', (err: Error) => err.message);
const names = async (client: CalDAVCalendarClient) => (await client.getCalendars()).calendars.map(c => c.displayName);

describe('the event tools beside a tasks-only collection (#197)', () => {
  it('list_calendars omits it', async () => {
    const { client } = clientOver(PERSONAL, REMINDERS);
    assert.deepEqual(await names(client), ['Personal']);
  });

  it('list_calendar_events does not read it, and refuses its name as not found', async () => {
    const { client, searched } = clientOver(PERSONAL, REMINDERS);
    await client.getCalendarEvents(undefined, 50, '2027-01-01', '2027-01-31');
    const read = searched();
    const named = await refusal(client.getCalendarEvents('Reminders', 50, '2027-01-01', '2027-01-31'));
    assert.deepEqual({ read, refused: NOT_FOUND.test(named) }, { read: [PERSONAL.url], refused: true });
  });

  it('create_calendar_event refuses its name as not found, and writes nothing', async () => {
    const { client, dav } = clientOver(PERSONAL, REMINDERS);
    const said = await refusal(client.createCalendarEvent({
      calendarId: 'Reminders', title: 'T', start: '2027-01-10T09:00:00Z', end: '2027-01-10T10:00:00Z',
    }));
    assert.deepEqual({ refused: NOT_FOUND.test(said), writes: dav.createCalendarObject.mock.callCount() }, { refused: true, writes: 0 });
  });

  it('the plan behind the create preview refuses its name as not found', async () => {
    const { client } = clientOver(PERSONAL, REMINDERS);
    assert.match(await refusal(client.planCalendarCreate('Reminders', [{ email: 'guest@example.com' }])), NOT_FOUND);
  });

  it('an event id lookup does not search it', async () => {
    const { client, searched } = clientOver(PERSONAL, REMINDERS);
    const { event } = await client.getCalendarEventById('e1');
    assert.equal(event.title, 'Planning');
    assert.deepEqual(searched(), [PERSONAL.url]);
  });

  it('the not-found message does not offer it', async () => {
    const { client } = clientOver(PERSONAL, REMINDERS);
    const said = await refusal(client.getCalendarEvents('Nowhere'));
    assert.match(said, /^Calendar not found: "Nowhere".* Available calendars: "Personal"\.$/);
  });

  it('the not-found message lists nothing where no calendar has a name or a url', async () => {
    const { client } = clientOver({ displayName: '', url: ' ', components: ['VEVENT'] });
    assert.match(await refusal(client.getCalendarEvents('Nowhere')), /^Calendar not found: "Nowhere".* list_calendars reports the trimmed name\.$/);
  });
});

describe('a calendar home with nothing the event tools offer (#197)', () => {
  const HOME = 'https://caldav.example.invalid/dav/calendars/user/probe/';
  const TASK_LIST: FakeCollection = { href: `${HOME}reminders/`, displayName: 'Reminders', components: ['VTODO'] };
  const HIDDEN: FakeCollection = { href: `${HOME}tasks/`, displayName: 'DEFAULT_TASK_CALENDAR_NAME', components: ['VEVENT'] };
  const NO_CALENDARS = /^Calendar discovery returned no calendars\./;

  const clientAt = (collections: FakeCollection[]) => {
    const server = makeFakeCalDAVServer({}, undefined, { href: HOME, collections });
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    (client as any).client = makeFakeServerDAVClient([], server, {});
    return client;
  };

  for (const [what, collection] of [['a task list', TASK_LIST], ['the collection hidden by name', HIDDEN]] as const) {
    it(`list_calendars fails when it holds only ${what}`, async () => {
      assert.match(await refusal(clientAt([collection]).getCalendars()), NO_CALENDARS);
    });

    it(`list_calendar_events fails when it holds only ${what}`, async () => {
      assert.match(await refusal(clientAt([collection]).getCalendarEvents(undefined, 50, '2027-01-01', '2027-01-31')), NO_CALENDARS);
    });
  }
});

describe('the collections the event tools still offer or hide (#197)', () => {
  for (const [what, components] of [
    ['declares events and tasks', ['VEVENT', 'VTODO']],
    ['declares nothing', []],
    ['has no component set at all', undefined],
  ] as const) {
    it(`offers a collection that ${what}`, async () => {
      const { client } = clientOver(PERSONAL, { displayName: 'Other', url: '/cal/other/', components: components && [...components] });
      assert.deepEqual(await names(client), ['Personal', 'Other']);
    });
  }

  it('hides DEFAULT_TASK_CALENDAR_NAME by its name, though it declares events', async () => {
    const { client } = clientOver(PERSONAL, { displayName: 'DEFAULT_TASK_CALENDAR_NAME', url: '/cal/tasks/', components: ['VEVENT'] });
    assert.deepEqual(await names(client), ['Personal']);
  });
});
