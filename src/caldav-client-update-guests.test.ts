import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { callArguments } from './testing/mock-calls.js';
import { FIXTURE_OWNER_ADDRESS, makeMockDAVClient, scheduleAddressStubs } from './testing/caldav-mock.js';
import {
  FOLD_GUARD_MESSAGE, withEtags, type FetchObjectsParams, type UpdateObjectParams,
} from './testing/caldav-client-helpers.js';

describe('CalDAVCalendarClient.updateCalendarEvent (patch-based)', () => {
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
      'ATTENDEE;CN=Bob;PARTSTAT=TENTATIVE:mailto:bob@example.com',
      `ORGANIZER;CN=Boss:mailto:${FIXTURE_OWNER_ADDRESS}`,
      'BEGIN:VALARM',
      'TRIGGER:-PT15M',
      'ACTION:DISPLAY',
      'DESCRIPTION:Reminder',
      'END:VALARM',
      'X-GOOGLE-CONFERENCE:https://meet.google.com/abc-def-ghi',
      'SEQUENCE:2',
      ...extra,
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
  }

  function createMockedPatchClient(calendarObjects: Array<{ data: string; url: string; etag?: string }>) {
    const client = new CalDAVCalendarClient({ username: 'test@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      ...scheduleAddressStubs([`mailto:${FIXTURE_OWNER_ADDRESS}`, 'mailto:test@example.com']),
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => withEtags(calendarObjects)),
      updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  it('increments SEQUENCE for location change when ATTENDEEs exist', async () => {
    const ical = makeRichIcal('evt3@fm');
    const objects = [{ data: ical, url: '/cal/personal/evt3.ics' }];
    const { client, mockDAVClient } = createMockedPatchClient(objects);

    await client.updateCalendarEvent('evt3@fm', { location: 'New Room' });

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('SEQUENCE:3')); // Was 2, now 3
  });

  it('does NOT increment SEQUENCE for title-only changes', async () => {
    const ical = makeRichIcal('evt4@fm');
    const objects = [{ data: ical, url: '/cal/personal/evt4.ics' }];
    const { client, mockDAVClient } = createMockedPatchClient(objects);

    await client.updateCalendarEvent('evt4@fm', { title: 'New Title' });

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('SEQUENCE:2')); // Unchanged
  });

  it('does NOT increment SEQUENCE when no ATTENDEEs exist', async () => {
    const noAttendeeIcal = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:solo@fm',
      'DTSTART:20260401T100000Z',
      'DTEND:20260401T110000Z',
      'SUMMARY:Solo Event',
      'SEQUENCE:0',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const objects = [{ data: noAttendeeIcal, url: '/cal/personal/solo.ics' }];
    const { client, mockDAVClient } = createMockedPatchClient(objects);

    // Stays before the untouched DTEND (20260401T110000Z) — a start change that
    // would jump past it is rejected on its own merits, which is not what this
    // test is about.
    await client.updateCalendarEvent('solo@fm', { start: '2026-04-01T10:30:00Z' });

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('SEQUENCE:0'));
  });

  it('does NOT increment SEQUENCE when the only ATTENDEE is an email reminder\'s recipient', async () => {
    const emailReminderIcal = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:solo-reminder@fm',
      'DTSTART:20260401T100000Z',
      'DTEND:20260401T110000Z',
      'SUMMARY:Solo Event',
      'SEQUENCE:0',
      'BEGIN:VALARM',
      'TRIGGER:-PT30M',
      'ACTION:EMAIL',
      'ATTENDEE:mailto:owner@example.com',
      'SUMMARY:Reminder',
      'DESCRIPTION:Reminder',
      'END:VALARM',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const { client, mockDAVClient } = createMockedPatchClient([{ data: emailReminderIcal, url: '/cal/personal/solo-reminder.ics' }]);

    await client.updateCalendarEvent('solo-reminder@fm', { start: '2026-04-01T10:30:00Z' });

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('SEQUENCE:0'));
    assert.ok(!updatedData.includes('SEQUENCE:1'));
  });

  it('participants: [] removes every guest and keeps the ORGANIZER (#283)', async () => {
    const ical = makeRichIcal('evt5@fm');
    const objects = [{ data: ical, url: '/cal/personal/evt5.ics' }];
    const { client, mockDAVClient } = createMockedPatchClient(objects);

    await client.updateCalendarEvent('evt5@fm', { participants: [] });

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(!updatedData.includes('ATTENDEE'));
    assert.ok(updatedData.includes(`\r\nORGANIZER;CN=Boss:mailto:${FIXTURE_OWNER_ADDRESS}\r\n`));
  });

  it('updating only participants preserves SUMMARY/DESCRIPTION/LOCATION', async () => {
    const ical = makeRichIcal('evtB@fm');
    const objects = [{ data: ical, url: '/cal/personal/evtB.ics' }];
    const { client, mockDAVClient } = createMockedPatchClient(objects);

    await client.updateCalendarEvent('evtB@fm', { participants: [{ email: 'carol@example.com' }] });

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('SUMMARY:Original Title'));
    assert.ok(updatedData.includes('DESCRIPTION:Original description'));
    assert.ok(updatedData.includes('LOCATION:Room A'));
  });

  // Pins the end-to-end refusal only: the series guard and every write helper on this path refuse
  // this payload, so each helper's own call is proved by its direct test.
  it('end to end: a participants-only update of an event whose VALARM marker is split across a fold is refused and writes nothing', async () => {
    const ical = makeRichIcal('evtFold@fm').replace(/BEGIN:VALARM(\r?\n)/, 'BEGI$1 N:VALARM$1');
    assert.ok(ical.includes(' N:VALARM'), 'fixture carries the split fold');
    const { client, mockDAVClient } = createMockedPatchClient([{ data: ical, url: '/cal/personal/evtFold.ics' }]);

    await assert.rejects(
      () => client.updateCalendarEvent('evtFold@fm', { participants: [{ email: 'carol@example.com' }] }),
      FOLD_GUARD_MESSAGE,
    );
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
  });

  it('throws when adding participants with non-email CalDAV username', async () => {
    const noOrganizerIcal = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:noorg2@fm',
      'DTSTART:20260401T100000Z',
      'DTEND:20260401T110000Z',
      'SUMMARY:Simple Event',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const objects = [{ data: noOrganizerIcal, url: '/cal/personal/noorg2.ics' }];
    const client = new CalDAVCalendarClient({ username: 'not-an-email', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => withEtags(objects)),
      updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;

    await assert.rejects(
      () => client.updateCalendarEvent('noorg2@fm', {
        participants: [{ email: 'alice@example.com' }],
      }),
      /Invalid participant email: "not-an-email"/
    );
  });

  it('rejects a CalDAV username that would inject into the ORGANIZER line', async () => {
    // The update path validates the username with the same strict addr-spec check
    // as the create path. A bare .includes('@') test would accept this value and
    // emit the injected CRLF straight into the ORGANIZER line.
    const noOrganizerIcal = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:noorg3@fm',
      'DTSTART:20260401T100000Z',
      'DTEND:20260401T110000Z',
      'SUMMARY:Simple Event',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const objects = [{ data: noOrganizerIcal, url: '/cal/personal/noorg3.ics' }];
    const client = new CalDAVCalendarClient({
      username: 'me@example.com\r\nX-EVIL:1',
      password: 'test',
    });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => withEtags(objects)),
      updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;

    await assert.rejects(
      () => client.updateCalendarEvent('noorg3@fm', {
        participants: [{ email: 'alice@example.com' }],
      }),
      /Invalid participant email/
    );
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
  });

  it('adds ORGANIZER when adding participants to event with no existing ORGANIZER', async () => {
    const noOrganizerIcal = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:noorg@fm',
      'DTSTART:20260401T100000Z',
      'DTEND:20260401T110000Z',
      'SUMMARY:Simple Event',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const objects = [{ data: noOrganizerIcal, url: '/cal/personal/noorg.ics' }];
    const { client, mockDAVClient } = createMockedPatchClient(objects);

    await client.updateCalendarEvent('noorg@fm', {
      participants: [{ email: 'alice@example.com', name: 'Alice' }],
    });

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('ORGANIZER'));
    assert.ok(updatedData.includes('mailto:test@example.com'));
    assert.ok(updatedData.includes('ATTENDEE'));
  });

  // The ORGANIZER-insertion gate is a PRESENCE test over the STORED payload, and a stored
  // payload can be authored by whoever sent the invitation. A `/m`-anchored test read the text
  // after a U+2028 inside a SUMMARY as a line of its own, so a forged ORGANIZER satisfied the
  // gate and the event was written with ATTENDEEs and no real ORGANIZER — a malformed
  // scheduling VEVENT (RFC 5545 §3.8.4.1) that no attendee's client can reply to.
  it('inserts a real ORGANIZER when the only ORGANIZER text is forged inside a SUMMARY', async () => {
    const ical = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:forgedorg@fm',
      'DTSTART:20260401T100000Z',
      'DTEND:20260401T110000Z',
      'SUMMARY:Standup\u2028ORGANIZER;CN=Nobody:mailto:nobody@example.invalid',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const { client, mockDAVClient } = createMockedPatchClient([{ data: ical, url: '/cal/personal/forgedorg.ics' }]);

    await client.updateCalendarEvent('forgedorg@fm', { participants: [{ email: 'carol@example.com' }] });

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.match(updatedData, /(^|\r\n)ORGANIZER;CN=[^\r\n]*:mailto:test@example\.com(\r\n|$)/);
    assert.match(updatedData, /(^|\r\n)ATTENDEE[^\r\n]*:mailto:carol@example\.com(\r\n|$)/);
  });

  // The SEQUENCE-increment gate is the same shape of presence test, read the other way round:
  // a forged ATTENDEE made a solo event look like a scheduled one, so an ordinary location
  // edit bumped SEQUENCE and told every (non-existent) attendee's client the invitation had
  // been revised.
  it('does not increment SEQUENCE when the only ATTENDEE text is forged inside a DESCRIPTION', async () => {
    const ical = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:forgedatt@fm',
      'DTSTART:20260401T100000Z',
      'DTEND:20260401T110000Z',
      'SUMMARY:Solo Event',
      'DESCRIPTION:notes\u2028ATTENDEE;CN=Nobody:mailto:nobody@example.invalid',
      'SEQUENCE:0',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const { client, mockDAVClient } = createMockedPatchClient([{ data: ical, url: '/cal/personal/forgedatt.ics' }]);

    await client.updateCalendarEvent('forgedatt@fm', { location: 'New Room' });

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('SEQUENCE:0'), updatedData);
    assert.ok(!updatedData.includes('SEQUENCE:1'), updatedData);
  });
});
