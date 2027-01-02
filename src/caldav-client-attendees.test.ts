import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { parseAttendee, validateAttendeeEmail } from './ical-attendees.js';
import { callArguments } from './testing/mock-calls.js';
import { makeMockDAVClient, scheduleAddressStubs } from './testing/caldav-mock.js';
import {
  FIXTURE_ETAG, type CreateObjectParams, type FetchObjectsParams, type UpdateObjectParams,
} from './testing/caldav-client-helpers.js';

describe('parseAttendee', () => {
  it('parses simple ATTENDEE with CN', () => {
    const result = parseAttendee('ATTENDEE;CN=Alice:mailto:alice@example.com');
    assert.equal(result.email, 'alice@example.com');
    assert.equal(result.name, 'Alice');
  });

  it('parses quoted CN with comma', () => {
    const result = parseAttendee('ATTENDEE;CN="Doe, John":mailto:john@example.com');
    assert.equal(result.name, 'Doe, John');
    assert.equal(result.email, 'john@example.com');
  });

  it('parses PARTSTAT, ROLE, CUTYPE, RSVP', () => {
    const result = parseAttendee('ATTENDEE;CN=Alice;PARTSTAT=ACCEPTED;ROLE=REQ-PARTICIPANT;CUTYPE=INDIVIDUAL;RSVP=TRUE:mailto:alice@example.com');
    assert.equal(result.status, 'ACCEPTED');
    assert.equal(result.role, 'REQ-PARTICIPANT');
    assert.equal(result.cutype, 'INDIVIDUAL');
    assert.equal(result.rsvp, true);
  });

  it('converts RSVP=FALSE to boolean false', () => {
    const result = parseAttendee('ATTENDEE;RSVP=FALSE:mailto:alice@example.com');
    assert.equal(result.rsvp, false);
  });

  it('parses ORGANIZER lines', () => {
    const result = parseAttendee('ORGANIZER;CN=Boss:mailto:boss@example.com');
    assert.equal(result.email, 'boss@example.com');
    assert.equal(result.name, 'Boss');
  });

  it('handles missing CN', () => {
    const result = parseAttendee('ATTENDEE:mailto:anon@example.com');
    assert.equal(result.email, 'anon@example.com');
    assert.equal(result.name, undefined);
  });

  it('handles non-mailto URI', () => {
    const result = parseAttendee('ATTENDEE:urn:uuid:550e8400-e29b-41d4-a716-446655440000');
    assert.equal(result.email, 'urn:uuid:550e8400-e29b-41d4-a716-446655440000');
  });

  it('handles bare email without mailto', () => {
    const result = parseAttendee('ATTENDEE:alice@example.com');
    assert.equal(result.email, 'alice@example.com');
  });

  it('handles DELEGATED-FROM with quoted mailto (colon inside quotes)', () => {
    const result = parseAttendee('ATTENDEE;DELEGATED-FROM="mailto:boss@example.com";CN=Alice:mailto:alice@example.com');
    assert.equal(result.email, 'alice@example.com');
    assert.equal(result.name, 'Alice');
  });

  it('omits empty CN', () => {
    const result = parseAttendee('ATTENDEE;CN=:mailto:alice@example.com');
    assert.equal(result.name, undefined);
  });

  it('handles CN with literal DQUOTE character', () => {
    // CN value with embedded quote — parseAttendee should store the raw value
    const result = parseAttendee('ATTENDEE;CN="John \'Doc\' Smith":mailto:john@example.com');
    assert.equal(result.name, "John 'Doc' Smith");
    assert.equal(result.email, 'john@example.com');
  });
});

describe('validateAttendeeEmail', () => {
  it('accepts valid email', () => {
    assert.doesNotThrow(() => validateAttendeeEmail('alice@example.com'));
  });

  it('rejects empty email', () => {
    assert.throws(() => validateAttendeeEmail(''), /required/);
  });

  it('rejects email without @', () => {
    assert.throws(() => validateAttendeeEmail('notanemail'), /Invalid/);
  });

  it('rejects email with newline', () => {
    assert.throws(() => validateAttendeeEmail('a@b.example\r\nX-INJECT:true'), /illegal/i);
  });

  it('rejects email with colon', () => {
    assert.throws(() => validateAttendeeEmail('a:b@example.com'), /illegal/i);
  });

  it('rejects email with semicolon', () => {
    assert.throws(() => validateAttendeeEmail('a;b@example.com'), /illegal/i);
  });

  it('rejects email with double quote', () => {
    assert.throws(() => validateAttendeeEmail('a"b@example.com'), /illegal/i);
  });

  it('rejects email with backslash', () => {
    assert.throws(() => validateAttendeeEmail('a\\b@example.com'), /illegal/i);
  });

  it('rejects email with whitespace', () => {
    assert.throws(() => validateAttendeeEmail('a b@example.com'), /illegal/i);
    assert.throws(() => validateAttendeeEmail('a\tb@example.com'), /illegal/i);
  });

  // #102: the single-`@` shape plus the old reject list let a bare address carry angle
  // brackets, a second address after a comma, or an invisible Unicode format character —
  // none of those is a single bare addr-spec.
  it('rejects an address wrapped in angle brackets', () => {
    assert.throws(() => validateAttendeeEmail('<a@b>'), /illegal/i);
  });

  it('rejects a second address appended after a comma', () => {
    assert.throws(() => validateAttendeeEmail('a@b,c'), /illegal/i);
  });

  it('rejects an address with a trailing bracketed fragment', () => {
    assert.throws(() => validateAttendeeEmail('a@b<c>'), /illegal/i);
  });

  it('rejects an address carrying a trailing U+200E left-to-right mark', () => {
    assert.throws(() => validateAttendeeEmail('a@b.example\u200E'), /illegal/i);
  });

  it('still accepts a plain dotted address', () => {
    assert.doesNotThrow(() => validateAttendeeEmail('alice.smith@example.com'));
  });

  it('still accepts a plus-tagged local part', () => {
    assert.doesNotThrow(() => validateAttendeeEmail('alice+tag@example.com'));
  });

  it('still accepts a hyphenated domain', () => {
    assert.doesNotThrow(() => validateAttendeeEmail('alice@my-domain.example.com')); // allowlist-secret: synthetic fixture on example.com, not a real address
  });
});

describe('CalDAVCalendarClient.createCalendarEvent with participants', () => {
  function createMockedCreateClient() {
    const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      ...scheduleAddressStubs(['mailto:me@example.com']),
      createCalendarObject: mock.fn(async (_params: CreateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  it('includes ATTENDEE and ORGANIZER lines with mailto URI', async () => {
    const { client, mockDAVClient } = createMockedCreateClient();
    await client.createCalendarEvent({
      calendarId: 'Personal',
      title: 'Meeting',
      start: '2026-04-07T14:00:00Z',
      end: '2026-04-07T15:00:00Z',
      participants: [
        { email: 'alice@example.com', name: 'Alice' },
        { email: 'bob@example.com', name: 'Bob' },
      ],
      notify: true,
    });

    const ical = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
    assert.ok(ical.includes(':mailto:me@example.com'), 'ORGANIZER should have mailto URI');
    assert.ok(/ORGANIZER;CN=.+:mailto:me@example.com/.test(ical), 'ORGANIZER should have CN parameter');
    assert.ok(ical.includes('ATTENDEE;CN=Alice;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:alice@example.com'));
    assert.ok(ical.includes('ATTENDEE;CN=Bob;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:bob@example.com'));
  });

  it('classes an unknown calendarId as caller-fixable input', async () => {
    // The caller fixes this by re-sending with an id or name from list_calendars, so it
    // must arrive as InvalidParams rather than the InternalError a plain Error maps to.
    const { client, mockDAVClient } = createMockedCreateClient();
    await assert.rejects(
      () => client.createCalendarEvent({
        calendarId: 'No Such Calendar',
        title: 'Meeting',
        start: '2026-04-07T14:00:00Z',
        end: '2026-04-07T15:00:00Z',
      }),
      (err: Error) => {
        assert.equal(err.name, 'InvalidInputError');
        assert.match(err.message, /Calendar not found: "No Such Calendar"/);
        assert.match(err.message, /\(its .id. from list_calendars\) or its display name, and the name is matched case-sensitively; surrounding/);
        return true;
      },
    );
    assert.equal(mockDAVClient.createCalendarObject.mock.calls.length, 0);
  });

  it('classes a participant email the caller supplied as caller-fixable input', async () => {
    const { client } = createMockedCreateClient();
    await assert.rejects(
      () => client.createCalendarEvent({
        calendarId: 'Personal',
        title: 'Meeting',
        start: '2026-04-07T14:00:00Z',
        end: '2026-04-07T15:00:00Z',
        participants: [{ email: 'not-an-email' }],
      }),
      (err: Error) => {
        assert.equal(err.name, 'InvalidInputError');
        assert.match(err.message, /Invalid participant email/);
        return true;
      },
    );
  });

  it('keeps an unusable configured CalDAV username a server-side failure', async () => {
    // The ORGANIZER address is server configuration, not part of the tool call, so it
    // reuses the participant address rules but NOT the caller-fixable class: telling the
    // caller to re-form their arguments would send them after something they cannot change.
    const client = new CalDAVCalendarClient({ username: 'not-an-email', password: 'test' });
    (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      createCalendarObject: mock.fn(async (_params: CreateObjectParams) => ({ status: 200 })),
    });
    await assert.rejects(
      () => client.createCalendarEvent({
        calendarId: 'Personal',
        title: 'Meeting',
        start: '2026-04-07T14:00:00Z',
        end: '2026-04-07T15:00:00Z',
        participants: [{ email: 'alice@example.com' }],
      }),
      (err: Error) => {
        assert.notEqual(err.name, 'InvalidInputError');
        assert.match(err.message, /Invalid participant email: "not-an-email"/);
        return true;
      },
    );
  });

  it('does not include ATTENDEE/ORGANIZER when no participants', async () => {
    const { client, mockDAVClient } = createMockedCreateClient();
    await client.createCalendarEvent({
      calendarId: 'Personal',
      title: 'Solo Event',
      start: '2026-04-07T14:00:00Z',
      end: '2026-04-07T15:00:00Z',
    });

    const ical = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
    assert.ok(!ical.includes('ATTENDEE'));
    assert.ok(!ical.includes('ORGANIZER'));
  });

  it('rejects email with injection attempt', async () => {
    const { client } = createMockedCreateClient();
    await assert.rejects(
      () => client.createCalendarEvent({
        calendarId: 'Personal',
        title: 'Meeting',
        start: '2026-04-07T14:00:00Z',
        end: '2026-04-07T15:00:00Z',
        participants: [{ email: 'a@b.example\r\nX-INJECT:true' }],
      }),
      /illegal/i
    );
  });

  it('uses DQUOTE quoting for CN, not backslash escaping', async () => {
    const { client, mockDAVClient } = createMockedCreateClient();
    await client.createCalendarEvent({
      calendarId: 'Personal',
      title: 'Meeting',
      start: '2026-04-07T14:00:00Z',
      end: '2026-04-07T15:00:00Z',
      participants: [{ email: 'alice@example.com', name: 'Doe, Alice' }],
    });

    const ical = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
    assert.ok(ical.includes('CN="Doe, Alice"'));
    assert.ok(!ical.includes('CN=Doe\\, Alice'));
  });

  it('handles date-only start/end (all-day event)', async () => {
    const { client, mockDAVClient } = createMockedCreateClient();
    await client.createCalendarEvent({
      calendarId: 'Personal',
      title: 'All Day',
      start: '2026-04-07',
      end: '2026-04-08',
    });

    const ical = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
    assert.ok(ical.includes('DTSTART;VALUE=DATE:20260407'));
    assert.ok(ical.includes('DTEND;VALUE=DATE:20260408'));
  });

  it('rejects date-only start and end with same value', async () => {
    const { client } = createMockedCreateClient();
    await assert.rejects(
      () => client.createCalendarEvent({
        calendarId: 'Personal',
        title: 'Bad',
        start: '2026-04-07',
        end: '2026-04-07',
      }),
      /end is the day after the last day/
    );
  });

  it('ends with trailing CRLF', async () => {
    const { client, mockDAVClient } = createMockedCreateClient();
    await client.createCalendarEvent({
      calendarId: 'Personal',
      title: 'Test',
      start: '2026-04-07T14:00:00Z',
      end: '2026-04-07T15:00:00Z',
    });

    const ical = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
    assert.ok(ical.endsWith('\r\n'));
  });
});

// The display name is supplied through the constructor config, not read from the
// environment inside the client, so it travels the same path as every other setting
// the server resolves for its clients. These cover both places an ORGANIZER line is
// emitted: building a new event, and adding participants to an event that has none.
describe('ORGANIZER display name comes from the client config', () => {
  function mockedCreateClient(displayName?: string) {
    const client = new CalDAVCalendarClient({
      username: 'me@example.com',
      password: 'test',
      displayName,
    });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      ...scheduleAddressStubs(['mailto:me@example.com']),
      createCalendarObject: mock.fn(async (_params: CreateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  function createWithParticipant(client: CalDAVCalendarClient) {
    return client.createCalendarEvent({
      calendarId: 'Personal',
      title: 'Meeting',
      start: '2026-04-07T14:00:00Z',
      end: '2026-04-07T15:00:00Z',
      participants: [{ email: 'alice@example.com' }],
    });
  }

  const NO_ORGANIZER_ICAL = [
    'BEGIN:VCALENDAR',
    'BEGIN:VEVENT',
    'UID:noorg-cn@fm',
    'DTSTART:20260401T100000Z',
    'DTEND:20260401T110000Z',
    'SUMMARY:Simple Event',
    'END:VEVENT',
    'END:VCALENDAR',
  ].join('\r\n');

  function mockedPatchClient(displayName?: string) {
    const client = new CalDAVCalendarClient({
      username: 'me@example.com',
      password: 'test',
      displayName,
    });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      ...scheduleAddressStubs(['mailto:me@example.com']),
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => [{ data: NO_ORGANIZER_ICAL, url: '/cal/personal/noorg-cn.ics', etag: FIXTURE_ETAG }]),
      updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  function addParticipant(client: CalDAVCalendarClient) {
    return client.updateCalendarEvent('noorg-cn@fm', {
      participants: [{ email: 'alice@example.com' }],
    });
  }

  it('uses the configured display name as the ORGANIZER CN on a created event', async () => {
    const { client, mockDAVClient } = mockedCreateClient('Sam Organiser');
    await createWithParticipant(client);

    const ical = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
    assert.ok(ical.includes('ORGANIZER;CN=Sam Organiser:mailto:me@example.com'), ical);
  });

  it('falls back to the CalDAV username when no display name is configured', async () => {
    const { client, mockDAVClient } = mockedCreateClient();
    await createWithParticipant(client);

    const ical = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
    assert.ok(ical.includes('ORGANIZER;CN=me@example.com:mailto:me@example.com'), ical);
  });

  it('falls back when the configured display name is blank or an unresolved placeholder', async () => {
    for (const configured of ['   ', '${user_config.fastmail_caldav_display_name}']) {
      const { client, mockDAVClient } = mockedCreateClient(configured);
      await createWithParticipant(client);

      const ical = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
      assert.ok(ical.includes('ORGANIZER;CN=me@example.com:mailto:me@example.com'), ical);
    }
  });

  it('uses the configured display name when adding an ORGANIZER on update', async () => {
    const { client, mockDAVClient } = mockedPatchClient('Sam Organiser');
    await addParticipant(client);

    const data = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(data.includes('ORGANIZER;CN=Sam Organiser:mailto:me@example.com'), data);
  });

  it('falls back to the username when adding an ORGANIZER on update with none configured', async () => {
    const { client, mockDAVClient } = mockedPatchClient();
    await addParticipant(client);

    const data = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(data.includes('ORGANIZER;CN=me@example.com:mailto:me@example.com'), data);
  });
});
