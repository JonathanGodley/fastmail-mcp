import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { replaceICalProperty } from './ical-properties.js';
import { escapeICalText } from './ical-text.js';
import { callArguments } from './testing/mock-calls.js';
import { FIXTURE_OWNER_ADDRESS, makeMockDAVClient, scheduleAddressStubs } from './testing/caldav-mock.js';
import { foldICalLine } from './ical-fold.js';
import {
  inConfiguredZone, withEtags, type DeleteObjectParams, type FetchObjectsParams, type UpdateObjectParams,
} from './testing/caldav-client-helpers.js';

describe('CalDAVCalendarClient.updateCalendarEvent', () => {
  function makeFullIcal(uid: string, summary: string, dtstart: string, dtend: string, description?: string, location?: string): string {
    const lines = [
      'BEGIN:VCALENDAR',
      'VERSION:2.0',
      'PRODID:-//fastmail-mcp//CalDAV//EN',
      'BEGIN:VEVENT',
      `UID:${uid}`,
      `DTSTAMP:20260401T000000Z`,
      `DTSTART:${dtstart}`,
      `DTEND:${dtend}`,
      `SUMMARY:${escapeICalText(summary)}`,
    ];
    if (description) lines.push(`DESCRIPTION:${escapeICalText(description)}`);
    if (location) lines.push(`LOCATION:${escapeICalText(location)}`);
    lines.push('END:VEVENT', 'END:VCALENDAR');
    return lines.join('\r\n');
  }

  function createMockedClientWithUpdateDelete(calendarObjects: Array<{ data: string; url: string; etag?: string }>) {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => withEtags(calendarObjects)),
      updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 200 })),
      deleteCalendarObject: mock.fn(async (_params: DeleteObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  it('updates only the title, preserving other fields', async () => {
    const ical = makeFullIcal('evt1@fm', 'Original Title', '20260401T100000Z', '20260401T110000Z', 'My description', 'Room A');
    const objects = [{ data: ical, url: '/cal/personal/evt1.ics', etag: '"etag1"' }];
    const { client, mockDAVClient } = createMockedClientWithUpdateDelete(objects);

    const result = await client.updateCalendarEvent('evt1@fm', { title: 'New Title' });

    assert.equal(result.eventId, 'evt1@fm');
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 1);
    const updatedObj = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject;
    assert.ok(updatedObj.data.includes('SUMMARY:New Title'));
    assert.ok(updatedObj.data.includes('DESCRIPTION:My description'));
    assert.ok(updatedObj.data.includes('LOCATION:Room A'));
    assert.ok(updatedObj.data.includes('DTSTART:20260401T100000Z'));
    assert.ok(updatedObj.data.includes('UID:evt1@fm'));
  });

  it('updates start and end times', async () => {
    const ical = makeFullIcal('evt2@fm', 'Meeting', '20260401T100000Z', '20260401T110000Z');
    const objects = [{ data: ical, url: '/cal/personal/evt2.ics' }];
    const { client, mockDAVClient } = createMockedClientWithUpdateDelete(objects);

    await inConfiguredZone('UTC', () => client.updateCalendarEvent('evt2@fm', {
      start: '2026-04-02T14:00:00Z',
      end: '2026-04-02T15:00:00Z',
    }));

    const updatedObj = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject;
    assert.ok(updatedObj.data.includes('DTSTART;TZID=UTC:20260402T140000'));
    assert.ok(updatedObj.data.includes('DTEND;TZID=UTC:20260402T150000'));
    assert.ok(updatedObj.data.includes('SUMMARY:Meeting'));
  });

  it('throws when event not found', async () => {
    const { client } = createMockedClientWithUpdateDelete([]);
    await assert.rejects(
      () => client.updateCalendarEvent('nonexistent@fm', { title: 'X' }),
      /Calendar event not found: "nonexistent@fm"/
    );
  });

  it('classes a not-found id as caller-fixable input, not a server fault', async () => {
    // Pins the class, which the message assertion above cannot: a wrong event id is
    // caller-fixable (InvalidInputError maps to InvalidParams, a plain Error to InternalError).
    const { client } = createMockedClientWithUpdateDelete([]);
    await assert.rejects(
      () => client.updateCalendarEvent('nonexistent@fm', { title: 'X' }),
      (err: Error) => {
        assert.equal(err.name, 'InvalidInputError');
        assert.match(err.message, /Calendar event not found: "nonexistent@fm"/);
        return true;
      },
    );
  });

  it('classes a malformed start value as caller-fixable input', async () => {
    const ical = makeFullIcal('evt9@fm', 'Meeting', '20260401T100000Z', '20260401T110000Z');
    const { client } = createMockedClientWithUpdateDelete([{ data: ical, url: '/cal/personal/evt9.ics' }]);
    await assert.rejects(
      () => client.updateCalendarEvent('evt9@fm', { start: 'tomorrow-ish' }),
      (err: Error) => {
        assert.equal(err.name, 'InvalidInputError');
        assert.match(err.message, /Invalid start date format/);
        return true;
      },
    );
  });
});

describe('CalDAVCalendarClient.deleteCalendarEvent', () => {
  function createMockedClientWithDelete(calendarObjects: Array<{ data: string; url: string; etag?: string }>) {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => withEtags(calendarObjects)),
      deleteCalendarObject: mock.fn(async (_params: DeleteObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  it('deletes an event by UID', async () => {
    const ical = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:del1@fm',
      'DTSTART:20260401T100000Z',
      'SUMMARY:To Delete',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const objects = [{ data: ical, url: '/cal/personal/del1.ics', etag: '"etag1"' }];
    const { client, mockDAVClient } = createMockedClientWithDelete(objects);

    await client.deleteCalendarEvent('del1@fm');

    assert.equal(mockDAVClient.deleteCalendarObject.mock.calls.length, 1);
    const deletedObj = callArguments(mockDAVClient.deleteCalendarObject)[0].calendarObject;
    assert.equal(deletedObj.url, '/cal/personal/del1.ics');
  });

  it('throws when event not found', async () => {
    const { client } = createMockedClientWithDelete([]);
    await assert.rejects(
      () => client.deleteCalendarEvent('nonexistent@fm'),
      /Calendar event not found: "nonexistent@fm"/
    );
  });

  it('classes a not-found id as caller-fixable input, not a server fault', async () => {
    // Pins the class, which the message assertion above cannot: InvalidInputError maps
    // to InvalidParams ("fix the id and re-send"), a plain Error to InternalError.
    const { client } = createMockedClientWithDelete([]);
    await assert.rejects(
      () => client.deleteCalendarEvent('nonexistent@fm'),
      (err: Error) => {
        assert.equal(err.name, 'InvalidInputError');
        assert.match(err.message, /Calendar event not found: "nonexistent@fm"/);
        return true;
      },
    );
  });
});

describe('CRLF vs LF line ending preservation', () => {
  it('replaceICalProperty preserves LF-only endings', () => {
    const event = 'BEGIN:VCALENDAR\nBEGIN:VEVENT\nSUMMARY:Old\nEND:VEVENT\nEND:VCALENDAR';
    const result = replaceICalProperty(event, 'SUMMARY', 'SUMMARY:New');
    assert.ok(!result.includes('\r\n'));
    assert.ok(result.includes('SUMMARY:New'));
  });

  it('replaceICalProperty preserves CRLF endings', () => {
    const event = 'BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nSUMMARY:Old\r\nEND:VEVENT\r\nEND:VCALENDAR';
    const result = replaceICalProperty(event, 'SUMMARY', 'SUMMARY:New');
    assert.ok(result.includes('\r\n'));
    assert.ok(result.includes('SUMMARY:New'));
  });

  it('no mixed line endings when patching LF-only input', () => {
    const event = 'BEGIN:VCALENDAR\nBEGIN:VEVENT\nSUMMARY:Old\nEND:VEVENT\nEND:VCALENDAR';
    const result = replaceICalProperty(event, 'SUMMARY', 'SUMMARY:New');
    assert.ok(!result.includes('\r\n'), 'Should not contain CRLF in LF-only input');
  });

  it('foldICalLine with wrong lineEnding produces consistent output', () => {
    // Simulate a caller using CRLF fold on what will be inserted into LF document
    const folded = foldICalLine('DESCRIPTION:' + 'x'.repeat(80), '\r\n');
    assert.ok(folded.includes('\r\n'));
    // When replaceICalProperty re-splits and re-joins with LF, CRLF folds are preserved
    // inside the replacement line — this is the caller's responsibility to match
    const lfEvent = 'BEGIN:VCALENDAR\nBEGIN:VEVENT\nSUMMARY:Old\nEND:VEVENT\nEND:VCALENDAR';
    const result = replaceICalProperty(lfEvent, 'SUMMARY', foldICalLine('SUMMARY:Short', '\n'));
    assert.ok(!result.includes('\r\n'), 'Caller using correct lineEnding prevents mixing');
  });
});

describe('Additional plan-required updateCalendarEvent tests', () => {
  function makeRichIcal(uid: string, extra: string[] = []): string {
    return [
      'BEGIN:VCALENDAR',
      'VERSION:2.0',
      'PRODID:-//Google Inc//Google Calendar//EN',
      'BEGIN:VEVENT',
      `UID:${uid}`,
      'DTSTAMP:20260401T000000Z',
      'DTSTART;TZID=Europe/Rome:20260401T100000',
      'DTEND;TZID=Europe/Rome:20260401T110000',
      'SUMMARY:Original Title',
      'DESCRIPTION:Original description',
      'LOCATION:Room A',
      'ATTENDEE;CN=Alice;PARTSTAT=ACCEPTED:mailto:alice@example.com',
      `ORGANIZER;CN=Boss:mailto:${FIXTURE_OWNER_ADDRESS}`,
      'BEGIN:VALARM',
      'TRIGGER:-PT15M',
      'ACTION:DISPLAY',
      'DESCRIPTION:Reminder',
      'END:VALARM',
      'SEQUENCE:2',
      ...extra,
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
  }

  function createMockedClient(calendarObjects: Array<{ data: string; url: string }>) {
    const client = new CalDAVCalendarClient({ username: 'test@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      ...scheduleAddressStubs([`mailto:${FIXTURE_OWNER_ADDRESS}`, 'mailto:test@example.com']),
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => withEtags(calendarObjects)),
      updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  it('increments SEQUENCE for start change when ATTENDEEs exist', async () => {
    const ical = makeRichIcal('seqstart@fm');
    const { client, mockDAVClient } = createMockedClient([{ data: ical, url: '/cal/personal/seqstart.ics' }]);

    // Same day as the untouched DTEND (Europe/Rome 11:00) and before it.
    await inConfiguredZone('Europe/Rome', () => client.updateCalendarEvent('seqstart@fm', { start: '2026-04-01T10:30:00' }));

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('SEQUENCE:3'));
  });

  it('increments SEQUENCE for end change when ATTENDEEs exist', async () => {
    const ical = makeRichIcal('seqend@fm');
    const { client, mockDAVClient } = createMockedClient([{ data: ical, url: '/cal/personal/seqend.ics' }]);

    await inConfiguredZone('Europe/Rome', () => client.updateCalendarEvent('seqend@fm', { end: '2026-04-01T12:00:00' }));

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('SEQUENCE:3'));
  });

  it('increments SEQUENCE for participants change when ATTENDEEs exist', async () => {
    const ical = makeRichIcal('seqpart@fm');
    const { client, mockDAVClient } = createMockedClient([{ data: ical, url: '/cal/personal/seqpart.ics' }]);

    await client.updateCalendarEvent('seqpart@fm', {
      participants: [{ email: 'new@example.com', name: 'New' }],
    });

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('SEQUENCE:3'));
  });

  it('floating end time falls back to DTSTART TZID when DTEND was DURATION-computed', async () => {
    const durationIcal = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:durtz@fm',
      'DTSTART;TZID=Europe/Rome:20260401T100000',
      'DURATION:PT2H',
      'SUMMARY:Duration Event',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const { client, mockDAVClient } = createMockedClient([{ data: durationIcal, url: '/cal/personal/durtz.ics' }]);

    await inConfiguredZone('Europe/Rome', () => client.updateCalendarEvent('durtz@fm', { end: '2026-04-01T13:00:00' }));

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    // Should fall back to DTSTART's TZID since there was no DTEND
    assert.ok(updatedData.includes('DTEND;TZID=Europe/Rome:20260401T130000'));

    // With a configured zone other than DTSTART's, the end is still written in DTSTART's zone:
    // 09:30 in Sydney is 11:30 in Auckland.
    const aucklandIcal = durationIcal.replace('DTSTART;TZID=Europe/Rome:20260401T100000', 'DTSTART;TZID=Pacific/Auckland:20270310T090000');
    const other = createMockedClient([{ data: aucklandIcal, url: '/cal/personal/durtz.ics' }]);
    await inConfiguredZone('Australia/Sydney', () => other.client.updateCalendarEvent('durtz@fm', { end: '2027-03-10T09:30:00' }));
    const aucklandData = callArguments(other.mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(aucklandData.includes('DTEND;TZID=Pacific/Auckland:20270310T113000'), aucklandData);
  });

  it('rejects date-only start and end with same value on update', async () => {
    const allDayIcal = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:allday2@fm',
      'DTSTART;VALUE=DATE:20260401',
      'DTEND;VALUE=DATE:20260402',
      'SUMMARY:All Day',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const { client } = createMockedClient([{ data: allDayIcal, url: '/cal/personal/allday2.ics' }]);

    await assert.rejects(
      () => client.updateCalendarEvent('allday2@fm', { start: '2026-04-05', end: '2026-04-05' }),
      /end is the day after the last day/
    );
  });
});
