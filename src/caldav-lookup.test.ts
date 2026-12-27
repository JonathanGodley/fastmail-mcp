// How an event is looked up across an account's calendars, and how many times a preview does it.

import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import type { DAVClient } from 'tsdav';
import { CalDAVCalendarClient } from './caldav-client.js';
import { approvalPreview } from './approval-preview.js';
import type { PreviewSources } from './approval-preview.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { EVENT_URL, LOGIN, SYDNEY, UID, inserted, makeSeriesServer, record } from './testing/caldav-series-server.js';
import { FOURTH, OWN, SERIES, SIXTH, THURSDAYS } from './testing/series-calls.js';
import { callArguments } from './testing/mock-calls.js';

type FetchObjectsParams = Parameters<DAVClient['fetchCalendarObjects']>[0];

const CALENDARS = ['a', 'b', 'c'].map(name => ({ displayName: name.toUpperCase(), url: `/cal/${name}/` }));
const STORED = [
  'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//test//EN', 'BEGIN:VEVENT', 'UID:e1',
  'DTSTAMP:20261201T000000Z', 'SUMMARY:Planning', 'DTSTART:20270110T090000Z', 'DTEND:20270110T100000Z',
  'END:VEVENT', 'END:VCALENDAR',
].join('\r\n');

function clientOver(search: (p: FetchObjectsParams) => Promise<Array<{ data: string; url: string; etag: string }>>) {
  const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'x' });
  const dav = makeMockDAVClient(CALENDARS, {
    fetchCalendarObjects: mock.fn(search),
    updateCalendarObject: mock.fn(async (_p: Parameters<DAVClient['updateCalendarObject']>[0]) => ({ status: 204 })),
    deleteCalendarObject: mock.fn(async (_p: Parameters<DAVClient['deleteCalendarObject']>[0]) => ({ status: 204 })),
  });
  (client as any).client = dav;
  return { client, dav };
}
const copyIn = (p: FetchObjectsParams) => ({ data: STORED, url: `${p.calendar.url}e.ics`, etag: '"e"' });

describe('looking an event up across calendars (#316)', () => {
  it('asks every calendar at once, and keeps the copies in calendar order', async () => {
    let asked = 0;
    // How many calendars had been asked when each answer came. The answers come in reverse order.
    const askedByAnswer: number[] = [];
    const { client } = clientOver(async p => {
      const position = ++asked;
      await new Promise(resolve => setTimeout(resolve, (CALENDARS.length - position) * 10));
      askedByAnswer.push(asked);
      return [copyIn(p)];
    });
    const { event, otherCopies } = await client.getCalendarEventById('e1');
    assert.deepEqual(askedByAnswer, [3, 3, 3]);
    assert.deepEqual([event.url, ...otherCopies!.map(c => c.url)], ['/cal/a/e.ics', '/cal/b/e.ics', '/cal/c/e.ics']);
  });

  for (const [tool, input, titleField] of [
    ['update_calendar_event', { title: 'New' }, '1_change'],
    ['delete_calendar_event', {}, '1_delete'],
  ] as const) {
    it(`is done once by the preview of ${tool}`, async () => {
      const { client, dav } = clientOver(async p => (p.calendar.url === '/cal/b/' ? [copyIn(p)] : []));
      const sources = { calendar: () => client } as unknown as PreviewSources;
      const [item] = await approvalPreview({ tool, input: JSON.stringify({ eventId: 'e1', ...input }) }, sources);
      const fields = JSON.parse(item.text).hookSpecificOutput.updatedInput;
      assert.equal(fields[titleField], 'Planning');
      // This event has no guests, so the field appears only when the plan could not be made.
      assert.equal('3_email' in fields, false);
      assert.equal(dav.fetchCalendarObjects.mock.callCount(), CALENDARS.length);
    });
  }

  for (const [tool, input] of [['update_calendar_event', { title: 'New' }], ['delete_calendar_event', {}]] as const) {
    it(`is done again by ${tool} itself, which sends the etag stored now and not the preview's`, async () => {
      let etag = '"at the preview"';
      const { client, dav } = clientOver(async p => (p.calendar.url === '/cal/b/' ? [{ ...copyIn(p), etag }] : []));
      const sources = { calendar: () => client } as unknown as PreviewSources;
      await approvalPreview({ tool, input: JSON.stringify({ eventId: 'e1', ...input }) }, sources);
      etag = '"at the write"';
      const [sent] = tool === 'update_calendar_event'
        ? (await client.updateCalendarEvent('e1', input), callArguments(dav.updateCalendarObject))
        : (await client.deleteCalendarEvent('e1'), callArguments(dav.deleteCalendarObject));
      assert.equal(sent.calendarObject.etag, '"at the write"');
    });
  }
});

describe('looking a repeating event up (#146)', () => {
  let zoneBefore: string | undefined;
  before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
  after(() => setDefaultTimezone(zoneBefore));

  const stored = [SERIES, OWN];
  const invitation = stored.map(block => inserted(block, 'ORGANIZER:mailto:boss@example.invalid', `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${LOGIN}`));
  type Scope = { occurrence?: string; series?: boolean; fromOccurrence?: string };
  type Client = CalDAVCalendarClient;
  const update = { tool: 'update_calendar_event', blocks: stored, input: { title: 'New' }, write: (client: Client, scope: Scope) => client.updateCalendarEvent(UID, { title: 'New', ...scope }) };
  const remove = {
    tool: 'delete_calendar_event', blocks: stored, input: {},
    write: (client: Client, { occurrence, ...rest }: Scope) => client.deleteCalendarEvent(UID, occurrence, undefined, rest),
  };
  const answer = {
    tool: 'respond_to_calendar_event', blocks: invitation, input: { response: 'accepted' },
    write: (client: Client, scope: Scope) => client.respondToCalendarEvent(UID, 'accepted', scope),
  };
  const [one, later, all] = [{ occurrence: SIXTH }, { fromOccurrence: FOURTH }, { series: true }];
  // Said only where the plan was made: the edited occurrence's own title, how the series is cut, and a start with no end.
  const renamed = /"1_[a-z]+":"(?:one occurrence of )?Offsite"/;
  const cut = /"3_original":"keeps the earlier occurrences/;
  const whole = /"2_when":"every occurrence, the first on 2027-01-07T09:00:00"/;
  const paths: Array<[string, typeof update | typeof remove | typeof answer, Scope, RegExp]> = [
    ['a change to one occurrence', update, one, renamed],
    ['a change to an occurrence and every later one', update, later, cut],
    ['a change to a whole series', update, all, whole],
    ['a delete of one occurrence', remove, one, renamed],
    ['a delete of an occurrence and every later one', remove, later, cut],
    ['a delete of a whole series', remove, all, whole],
    ['an answer to one occurrence', answer, one, renamed],
    ['an answer to a whole series', answer, all, whole],
  ];
  for (const [name, { tool, blocks, input, write }, scope, planned] of paths) {
    it(`is done once by the preview of ${name}, and again by the write`, async () => {
      const { client, held, writes, requests } = makeSeriesServer(record(blocks), { starts: THURSDAYS });
      const [item] = await approvalPreview({ tool, input: JSON.stringify({ eventId: UID, ...input, ...scope }) }, { calendar: () => client } as unknown as PreviewSources);
      assert.match(JSON.stringify(JSON.parse(item.text).hookSpecificOutput.updatedInput), planned);
      assert.equal(requests.filter(request => request === 'find the event').length, 1);

      held.set(EVENT_URL, { ...held.get(EVENT_URL)!, etag: '"at the write"' });
      await write(client, scope);
      assert.equal(writes.find(sent => sent.url === EVENT_URL)!.etag, '"at the write"');
    });
  }
});
