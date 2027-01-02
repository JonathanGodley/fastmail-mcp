import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { callArguments } from './testing/mock-calls.js';
import { makeMockDAVClient, scheduleAddressStubs } from './testing/caldav-mock.js';
import { setDefaultTimezone } from './email-formatter.js';
import { type CreateObjectParams } from './testing/caldav-client-helpers.js';

// ---------- DTSTART/DTEND time-frame and ordering agreement ----------

describe('createCalendarEvent start/end frame and ordering agreement', () => {
  // create defaults a designator-less value to the configured zone (#157), so the zone is
  // pinned for a deterministic name on any machine. America/New_York, not Australia/Sydney: the
  // dev host's own zone is Sydney, where a regression to the host-zone fallback would leave
  // these assertions green.
  before(() => setDefaultTimezone('America/New_York'));
  after(() => setDefaultTimezone(undefined));

  function createMockedCreateClient() {
    const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      ...scheduleAddressStubs(['mailto:me@example.com']),
      createCalendarObject: mock.fn(async (_params: CreateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  function create(client: CalDAVCalendarClient, start: string, end: string) {
    return client.createCalendarEvent({ calendarId: 'Personal', title: 'T', start, end });
  }

  it('rejects a datetime end that is before the start, without writing', async () => {
    const { client, mockDAVClient } = createMockedCreateClient();
    await assert.rejects(
      () => create(client, '2026-03-20T10:00:00Z', '2026-03-20T09:00:00Z'),
      /end must be later than start/
    );
    assert.equal(mockDAVClient.createCalendarObject.mock.calls.length, 0);
  });

  it('rejects a datetime end equal to the start (zero-length event)', async () => {
    const { client } = createMockedCreateClient();
    await assert.rejects(
      () => create(client, '2026-03-20T10:00:00Z', '2026-03-20T10:00:00Z'),
      /end must be later than start/
    );
  });

  it('rejects a backwards end expressed with a UTC offset', async () => {
    const { client } = createMockedCreateClient();
    await assert.rejects(
      () => create(client, '2026-03-20T20:00:00+10:00', '2026-03-20T09:00:00Z'),
      /end must be later than start/
    );
  });

  // A plain time and a Z time both land on the configured zone's clock (#257), so the pair is one form.
  it('takes a plain start beside a Z end, and a Z start beside a plain end', async () => {
    for (const [start, end] of [['2026-03-20T09:30:00', '2026-03-20T14:30:00Z'], ['2026-03-20T13:30:00Z', '2026-03-20T10:30:00']]) {
      const { client, mockDAVClient } = createMockedCreateClient();
      await create(client, start, end);
      const ical = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
      assert.ok(ical.includes('DTSTART;TZID=America/New_York:20260320T093000'), ical);
      assert.ok(ical.includes('DTEND;TZID=America/New_York:20260320T103000'), ical);
    }
  });

  it('rejects a date-only start against a datetime end', async () => {
    const { client } = createMockedCreateClient();
    await assert.rejects(
      () => create(client, '2026-03-20', '2026-03-20T10:30:00Z'),
      /same date\/time form/
    );
  });

  it('rejects a datetime start against a date-only end', async () => {
    const { client } = createMockedCreateClient();
    await assert.rejects(
      () => create(client, '2026-03-20T09:30:00Z', '2026-03-21'),
      /same date\/time form/
    );
  });

  it('names both values and both forms so the caller can fix the call', async () => {
    const { client } = createMockedCreateClient();
    await assert.rejects(
      () => create(client, '2026-03-20', '2026-03-20T10:30:00Z'),
      (err: Error) => {
        assert.ok(err.message.includes('start "2026-03-20" is written as a date-only (all-day) value'), err.message);
        // What was passed and how it was read, never the caller's text beside the written zone alone (#257).
        assert.ok(err.message.includes('end "2026-03-20T10:30:00Z" (read as 2026-03-20T06:30:00 in time zone "America/New_York") is written as'), err.message);
        // The end was written in the configured zone (#157) though the caller named none, so the
        // error must say THAT, not name it as the caller's zone.
        assert.ok(
          err.message.includes("the account's configured time zone (America/New_York), applied because you named none"),
          'names the end form as the defaulted zone'
        );
        return true;
      }
    );
  });

  it('throws InvalidInputError so the index maps it to InvalidParams', async () => {
    const { client } = createMockedCreateClient();
    for (const [start, end] of [
      ['2026-03-20T10:00:00Z', '2026-03-20T09:00:00Z'],
      ['2026-03-20', '2026-03-20T10:30:00Z'],
    ]) {
      await assert.rejects(
        () => create(client, start, end),
        (err: Error) => {
          assert.equal(err.name, 'InvalidInputError');
          return true;
        }
      );
    }
  });

  it('accepts an all-day event (both date-only, exclusive end)', async () => {
    const { client, mockDAVClient } = createMockedCreateClient();
    await create(client, '2026-03-20', '2026-03-21');
    const ical = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
    assert.ok(ical.includes('DTSTART;VALUE=DATE:20260320'));
    assert.ok(ical.includes('DTEND;VALUE=DATE:20260321'));
  });

  it('writes a both-UTC event as the configured zone\'s clock (#257)', async () => {
    const { client, mockDAVClient } = createMockedCreateClient();
    await create(client, '2026-03-20T08:30:00Z', '2026-03-20T09:30:00Z');
    const ical = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
    assert.ok(ical.includes('DTSTART;TZID=America/New_York:20260320T043000'), ical);
    assert.ok(ical.includes('DTEND;TZID=America/New_York:20260320T053000'), ical);
  });

  it('writes a designator-less pair in the configured zone, not floating (#157 create default)', async () => {
    const { client, mockDAVClient } = createMockedCreateClient();
    await create(client, '2026-03-20T08:30:00', '2026-03-20T09:30:00');
    const ical = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
    assert.ok(ical.includes('DTSTART;TZID=America/New_York:20260320T083000'));
    assert.ok(ical.includes('DTEND;TZID=America/New_York:20260320T093000'));
    // Never the old bare-floating write — that behaviour change is the point of #157.
    assert.ok(!ical.includes('DTSTART:20260320T083000'));
    assert.ok(!ical.includes('DTEND:20260320T093000'));
  });
});

// Handed to `new Date()`, whose legacy fallback parser accepts a great deal and resolves it
// against the SERVER's time zone, each of these would produce a different day depending on
// where the server ran, and an impossible day would roll quietly into the next month. Every
// case below reaches the write path — none of them is stopped by the shape guard the update
// path applies before it — so they are the evidence for validating the value in one place.
describe('createCalendarEvent rejects date spellings that would be resolved by guesswork', () => {
  function createMockedCreateClient() {
    const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      ...scheduleAddressStubs(['mailto:me@example.com']),
      createCalendarObject: mock.fn(async (_params: CreateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  function create(client: CalDAVCalendarClient, start: string, end: string) {
    return client.createCalendarEvent({ calendarId: 'Personal', title: 'T', start, end });
  }

  it('rejects a non-ISO date spelling instead of resolving it in the server time zone', async () => {
    for (const [start, end] of [
      ['2026/04/07', '2026/04/08'],
      ['April 7 2026', 'April 8 2026'],
      ['7 Apr 2026 14:00', '7 Apr 2026 15:00'],
    ]) {
      const { client, mockDAVClient } = createMockedCreateClient();
      await assert.rejects(
        () => create(client, start, end),
        (err: Error) => {
          assert.equal(err.name, 'InvalidInputError');
          assert.match(err.message, /must be ISO-8601/);
          return true;
        },
      );
      assert.equal(mockDAVClient.createCalendarObject.mock.calls.length, 0, `wrote for ${start}`);
    }
  });

  it('refuses a non-string or blank title, and a non-string description or location, before any network call', async () => {
    const base = { calendarId: 'Personal', title: 'T', start: '2026-04-07T10:00:00Z', end: '2026-04-07T11:00:00Z' };
    for (const [label, patch, message] of [
      ['numeric title', { title: 5 }, /title must be a string; received number/],
      ['whitespace-only title', { title: '   ' }, /title cannot be empty; pass the event title/],
      ['title of only stripped characters', { title: '\u0085 \u2067' }, /title cannot be empty; pass the event title/],
      ['title of only lone surrogates', { title: '\uDE00 \uD83D' }, /title cannot be empty; pass the event title/],
      ['array description', { description: ['x'] }, /description must be a string; received array/],
      ['numeric description', { description: 5 }, /description must be a string; received number/],
      ['object location', { location: {} }, /location must be a string; received object/],
    ] as Array<[string, Record<string, unknown>, RegExp]>) {
      const { client, mockDAVClient } = createMockedCreateClient();
      await assert.rejects(
        () => client.createCalendarEvent({ ...base, ...patch } as Parameters<CalDAVCalendarClient['createCalendarEvent']>[0]),
        (err: Error) => {
          assert.equal(err.name, 'InvalidInputError', label);
          assert.match(err.message, message, label);
          return true;
        },
      );
      assert.equal(mockDAVClient.fetchCalendars.mock.callCount(), 0, label);
      assert.equal(mockDAVClient.createCalendarObject.mock.calls.length, 0, label);
    }
  });

  it('refuses an empty, blank or strip-only description or location, as update does, before any network call', async () => {
    const base = { calendarId: 'Personal', title: 'T', start: '2026-04-07T10:00:00Z', end: '2026-04-07T11:00:00Z' };
    for (const field of ['description', 'location']) {
      for (const value of ['', '   ', '\u202E\u0085']) {
        const label = `${field} ${JSON.stringify(value)}`;
        const { client, mockDAVClient } = createMockedCreateClient();
        await assert.rejects(
          () => client.createCalendarEvent({ ...base, [field]: value }),
          (err: Error) => {
            assert.equal(err.name, 'InvalidInputError', label);
            assert.match(err.message, new RegExp(`^${field} cannot be empty; omit the field for no ${field}$`), label);
            return true;
          },
        );
        assert.equal(mockDAVClient.fetchCalendars.mock.callCount(), 0, label);
        assert.equal(mockDAVClient.createCalendarObject.mock.calls.length, 0, label);
      }
    }
  });

  it('writes no DESCRIPTION or LOCATION when either is omitted or null, and writes a given one trimmed', async () => {
    const base = { calendarId: 'Personal', title: 'T', start: '2026-04-07T10:00:00Z', end: '2026-04-07T11:00:00Z' };
    for (const patch of [{}, { description: null, location: null }]) {
      const { client, mockDAVClient } = createMockedCreateClient();
      await client.createCalendarEvent({ ...base, ...patch } as Parameters<CalDAVCalendarClient['createCalendarEvent']>[0]);
      const written = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
      assert.doesNotMatch(written, /\r\n(DESCRIPTION|LOCATION)[:;]/, JSON.stringify(patch));
    }
    const { client, mockDAVClient } = createMockedCreateClient();
    await client.createCalendarEvent({ ...base, description: ' Agenda ', location: ' Room 1 ' });
    const written = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
    assert.ok(written.includes('\r\nDESCRIPTION:Agenda\r\n'), written);
    assert.ok(written.includes('\r\nLOCATION:Room 1\r\n'), written);
  });

  it('writes the title trimmed, as update does', async () => {
    const { client, mockDAVClient } = createMockedCreateClient();
    await client.createCalendarEvent({ calendarId: 'Personal', title: '  Standup  ', start: '2026-04-07T10:00:00Z', end: '2026-04-07T11:00:00Z' });
    const written = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
    assert.ok(written.includes('\r\nSUMMARY:Standup\r\n'), written);
  });

  it('rejects a day its month does not have instead of rolling it into the next one', async () => {
    const { client, mockDAVClient } = createMockedCreateClient();
    await assert.rejects(
      () => create(client, '2026-02-31T10:00:00Z', '2026-02-31T11:00:00Z'),
      /not a real calendar date/,
    );
    assert.equal(mockDAVClient.createCalendarObject.mock.calls.length, 0);
  });

  it('rejects an out-of-range wall-clock time instead of emitting it verbatim', async () => {
    // A floating value was previously copied straight into the property line without ever
    // being parsed, so DTSTART:20260320T253000 could be written to the server.
    const { client, mockDAVClient } = createMockedCreateClient();
    await assert.rejects(
      () => create(client, '2026-03-20T25:30:00', '2026-03-20T26:30:00'),
      (err: Error) => {
        assert.equal(err.name, 'InvalidInputError');
        return true;
      },
    );
    assert.equal(mockDAVClient.createCalendarObject.mock.calls.length, 0);
  });

  it('keeps a padded date-only value an all-day event rather than an instant', async () => {
    const { client, mockDAVClient } = createMockedCreateClient();
    await create(client, ' 2026-03-20 ', ' 2026-03-21 ');
    const ical = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
    assert.ok(ical.includes('DTSTART;VALUE=DATE:20260320'), ical);
    assert.ok(ical.includes('DTEND;VALUE=DATE:20260321'), ical);
  });
});
