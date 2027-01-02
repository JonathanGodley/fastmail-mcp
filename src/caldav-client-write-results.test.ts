import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { describeCreateCalendarEventResult, describeUpdateCalendarEventResult } from './caldav-write-text.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { setDefaultTimezone } from './email-formatter.js';
import {
  FIXTURE_ETAG, type CreateObjectParams, type FetchObjectsParams, type UpdateObjectParams,
} from './testing/caldav-client-helpers.js';

// classifyWrittenLine — the function describeCreateCalendarEventResult/describeUpdateCalendarEventResult
// build their sentences from — is exercised elsewhere only via hand-built CalendarZoneWriteInfo
// literals passed straight to those two describe functions. That proves the sentence wording is
// right given a classification, but never proves createCalendarEvent/updateCalendarEvent
// actually PRODUCE that classification from a real call: a regression in classifyWrittenLine's
// own line-reading, or in what formatDateTimeProperty hands it, could pass every one of those tests
// while still misreporting what got written. These drive the real methods end to end.
describe('calendar write result classification, driven from real create/update calls (#157)', () => {
  function createClient() {
    const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      createCalendarObject: mock.fn(async (_params: CreateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  function updateClient(icalData: string) {
    const client = new CalDAVCalendarClient({ username: 'test@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => [{ data: icalData, url: '/cal/personal/e.ics', etag: FIXTURE_ETAG }]),
      updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  describe('create_calendar_event', () => {
    // A zone other than this host's own: a regression
    // to reading the host zone instead of the configured one must not leave this green.
    before(() => setDefaultTimezone('America/New_York'));
    after(() => setDefaultTimezone(undefined));

    it('classifies a designator-less pair as zoned, in the configured zone', async () => {
      const { client } = createClient();
      const result = await client.createCalendarEvent({
        calendarId: 'Personal', title: 'T',
        start: '2026-03-20T08:30:00', end: '2026-03-20T09:30:00',
      });
      assert.deepEqual(result.start, { kind: 'zoned', zone: 'America/New_York', time: '2026-03-20T08:30:00' });
      assert.deepEqual(result.end, { kind: 'zoned', zone: 'America/New_York', time: '2026-03-20T09:30:00' });
    });

    it('classifies a Z-designated pair as zoned, on the configured clock (#257)', async () => {
      const { client } = createClient();
      const result = await client.createCalendarEvent({
        calendarId: 'Personal', title: 'T',
        start: '2026-03-20T08:30:00Z', end: '2026-03-20T09:30:00Z',
      });
      assert.deepEqual(result.start, { kind: 'zoned', zone: 'America/New_York', time: '2026-03-20T04:30:00' });
      assert.deepEqual(result.end, { kind: 'zoned', zone: 'America/New_York', time: '2026-03-20T05:30:00' });
    });

    it('classifies a Z pair with no clock in the configured zone as utc (#257)', async () => {
      // New York's second pass through 01:00-02:00 on 2026-11-01.
      const { client } = createClient();
      const result = await client.createCalendarEvent({
        calendarId: 'Personal', title: 'T',
        start: '2026-11-01T06:30:00Z', end: '2026-11-01T06:45:00Z',
      });
      assert.deepEqual(result.start, { kind: 'utc', time: '2026-11-01T01:30:00-05:00' });
      assert.deepEqual(result.end, { kind: 'utc', time: '2026-11-01T01:45:00-05:00' });
    });

    it('classifies a date-only pair as allday', async () => {
      const { client } = createClient();
      const result = await client.createCalendarEvent({
        calendarId: 'Personal', title: 'T',
        start: '2026-03-20', end: '2026-03-21',
      });
      assert.deepEqual(result.start, { kind: 'allday', time: '2026-03-20' });
      assert.deepEqual(result.end, { kind: 'allday', time: '2026-03-21' });
    });

    // create always defaults a designator-less value to the configured zone (#157), so
    // 'floating' is not reachable from createCalendarEvent — only from updateCalendarEvent,
    // which never defaults an omitted timeZone. See that case below.
  });

  describe('update_calendar_event', () => {
    before(() => setDefaultTimezone('America/New_York'));
    after(() => setDefaultTimezone(undefined));

    function stored(uid: string, dtstart: string, dtend: string): string {
      return [
        'BEGIN:VCALENDAR', 'BEGIN:VEVENT',
        `UID:${uid}`, 'DTSTAMP:20260301T000000Z',
        dtstart, dtend, 'SUMMARY:Stored',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
    }

    it('classifies a re-zoned pair as zoned, in the caller-named zone', async () => {
      const icalData = stored(
        'u1@fm',
        'DTSTART;TZID=Australia/Sydney:20260320T190000',
        'DTEND;TZID=Australia/Sydney:20260321T200000',
      );
      const { client } = updateClient(icalData);
      const result = await client.updateCalendarEvent('u1@fm', {
        start: '2026-03-21T09:00:00', end: '2026-03-21T10:00:00', timeZone: 'America/New_York',
      });
      assert.deepEqual(result.start, { kind: 'zoned', zone: 'America/New_York', time: '2026-03-21T09:00:00' });
      assert.deepEqual(result.end, { kind: 'zoned', zone: 'America/New_York', time: '2026-03-21T10:00:00' });
    });

    it('classifies a Z-designated pair on a UTC event as zoned, on the configured clock (#257)', async () => {
      const icalData = stored('u2@fm', 'DTSTART:20260320T083000Z', 'DTEND:20260320T093000Z');
      const { client } = updateClient(icalData);
      const result = await client.updateCalendarEvent('u2@fm', {
        start: '2026-03-25T08:30:00Z', end: '2026-03-25T09:30:00Z',
      });
      assert.deepEqual(result.start, { kind: 'zoned', zone: 'America/New_York', time: '2026-03-25T04:30:00' });
      assert.deepEqual(result.end, { kind: 'zoned', zone: 'America/New_York', time: '2026-03-25T05:30:00' });
    });

    it('classifies a date-only pair as allday', async () => {
      const icalData = stored('u3@fm', 'DTSTART;VALUE=DATE:20260320', 'DTEND;VALUE=DATE:20260321');
      const { client } = updateClient(icalData);
      const result = await client.updateCalendarEvent('u3@fm', { start: '2026-03-25', end: '2026-03-26' });
      assert.deepEqual(result.start, { kind: 'allday', time: '2026-03-25' });
      assert.deepEqual(result.end, { kind: 'allday', time: '2026-03-26' });
    });

    it('classifies a floating pair as floating — the one kind create can never write', async () => {
      const icalData = stored('u4@fm', 'DTSTART:20260320T083000', 'DTEND:20260320T093000');
      const { client } = updateClient(icalData);
      const result = await client.updateCalendarEvent('u4@fm', {
        start: '2026-03-25T08:30:00', end: '2026-03-25T09:30:00',
      });
      assert.deepEqual(result.start, { kind: 'floating', time: '2026-03-25T08:30:00' });
      assert.deepEqual(result.end, { kind: 'floating', time: '2026-03-25T09:30:00' });
    });

    it('reports neither side when a non-time edit touches neither start nor end', async () => {
      const icalData = stored('u5@fm', 'DTSTART:20260320T083000Z', 'DTEND:20260320T093000Z');
      const { client } = updateClient(icalData);
      const result = await client.updateCalendarEvent('u5@fm', { title: 'Renamed' });
      assert.equal(result.start, undefined);
      assert.equal(result.end, undefined);
    });
  });
});

describe('calendar write result sentences (#157)', () => {
  it('create: gives each side as a read shows it, then where it was written', () => {
    const msg = describeCreateCalendarEventResult({
      eventId: 'e1',
      start: { kind: 'zoned', zone: 'Australia/Sydney', time: '2027-03-17T09:00:00' },
      end: { kind: 'zoned', zone: 'America/New_York', time: '2027-03-17T10:00:00', native: '2027-03-16T19:00:00' },
    });
    assert.equal(
      msg,
      ' Start 2027-03-17T09:00:00 (written in zone "Australia/Sydney"); '
        + 'end 2027-03-17T10:00:00 (written in zone "America/New_York" as 2027-03-16T19:00:00).',
    );
  });

  it('create: reports UTC and all-day', () => {
    assert.equal(
      describeCreateCalendarEventResult({ eventId: 'e1', start: { kind: 'utc', time: 'S' }, end: { kind: 'utc', time: 'E' } }),
      ' Start S (written in UTC); end E (written in UTC).',
    );
    assert.equal(
      describeCreateCalendarEventResult({ eventId: 'e1', start: { kind: 'allday', time: '2027-03-17' }, end: { kind: 'allday', time: '2027-03-18' } }),
      ' Start 2027-03-17 (all-day, no time component); end 2027-03-18 (all-day, no time component).',
    );
  });

  it('update: reports only the sides actually written', () => {
    assert.equal(
      describeUpdateCalendarEventResult({ eventId: 'e1', end: { kind: 'utc', time: 'E' } }),
      '. End E (written in UTC).'
    );
    assert.equal(
      describeUpdateCalendarEventResult({
        eventId: 'e1',
        start: { kind: 'floating', time: 'S' },
        end: { kind: 'zoned', zone: 'Australia/Sydney', time: 'E' },
      }),
      '. Start S (written floating, with no zone); end E (written in zone "Australia/Sydney").'
    );
  });

  it('update: reports nothing extra when neither side was touched', () => {
    assert.equal(describeUpdateCalendarEventResult({ eventId: 'e1' }), '');
  });
});
