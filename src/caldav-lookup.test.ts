// How an event is looked up across an account's calendars, and how many times a preview does it.

import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import type { DAVClient } from 'tsdav';
import { CalDAVCalendarClient } from './caldav-client.js';
import { approvalPreview } from './approval-preview.js';
import type { PreviewSources } from './approval-preview.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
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
