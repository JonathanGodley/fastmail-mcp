import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { callArguments } from './testing/mock-calls.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { setDefaultTimezone } from './email-formatter.js';
import { InvalidInputError } from './coerce.js';
import {
  FIXTURE_ETAG, type CreateObjectParams, type FetchObjectsParams, type UpdateObjectParams,
} from './testing/caldav-client-helpers.js';

// TRANSP ON THE WRITE PATHS: create picks a default, update never does (#195). The rule and the
// measured Fastmail client behaviour behind it are in docs/conventions.md ("Free/busy crosses
// four tools") and docs/fastmail-action-availability.md.
//
// The update tests reach it from every direction: timed to all-day, an all-day event with no
// TRANSP, one with TRANSP:OPAQUE, and all-day back to timed all leave the property as stored.
// Absent and OPAQUE are two spellings of ONE state (RFC 5545 §3.8.2.7), so an event with no
// TRANSP already says busy and there is no gap for an update to fill.
describe('TRANSP: create writes an all-day event free, update leaves it alone (#195)', () => {
  // A Z time is stored on the configured clock (#257).
  before(() => setDefaultTimezone('UTC'));
  after(() => setDefaultTimezone(undefined));

  function createClient() {
    const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      createCalendarObject: mock.fn(async (_params: CreateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  function updateClient(icalData: string) {
    const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => [{ data: icalData, url: '/cal/personal/e.ics', etag: FIXTURE_ETAG }]),
      updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  function storedEvent(uid: string, lines: string[]): string {
    return [
      'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
      `UID:${uid}`, 'DTSTAMP:20260301T000000Z',
      ...lines, 'SUMMARY:Stored',
      'END:VEVENT', 'END:VCALENDAR',
    ].join('\r\n');
  }

  function writtenBy(mockDAVClient: ReturnType<typeof updateClient>['mockDAVClient']): string {
    return callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
  }

  it('create writes TRANSP:TRANSPARENT on an all-day event', async () => {
    const { client, mockDAVClient } = createClient();
    await client.createCalendarEvent({
      calendarId: 'Personal', title: 'Leave', start: '2026-10-03', end: '2026-10-06',
    });
    const ical = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
    assert.ok(ical.includes('DTSTART;VALUE=DATE:20261003'), ical);
    assert.ok(ical.includes('\r\nTRANSP:TRANSPARENT\r\n'), ical);
  });

  it('create writes no TRANSP at all on a timed event', async () => {
    const { client, mockDAVClient } = createClient();
    await client.createCalendarEvent({
      calendarId: 'Personal', title: 'Standup',
      start: '2026-10-03T09:00:00Z', end: '2026-10-03T09:30:00Z',
    });
    const ical = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
    assert.ok(ical.includes('DTSTART;TZID=UTC:20261003T090000'), ical);
    assert.ok(!ical.includes('TRANSP'), `a timed event must rely on the RFC default:\n${ical}`);
  });

  it('an update converting a timed event to all-day adds no TRANSP', async () => {
    // The frame flip, which is the case an update is most tempted to read as a request about
    // free/busy. It is not one: the caller asked for different dates and said nothing about
    // availability, and the event already says busy by carrying no TRANSP.
    const timed = storedEvent('flip@fm', ['DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z']);
    const { client, mockDAVClient } = updateClient(timed);
    await client.updateCalendarEvent('flip@fm', { start: '2026-10-03', end: '2026-10-06' });
    const written = writtenBy(mockDAVClient);
    assert.ok(written.includes('DTSTART;VALUE=DATE:20261003'), written);
    assert.ok(!written.includes('TRANSP'), `an update must not decide free/busy for the caller:\n${written}`);
  });

  it('an update leaves an all-day event that carries no TRANSP carrying none', async () => {
    // Same rule, no frame change involved: an all-day event with no TRANSP says busy, and
    // editing one of its dates is not an occasion to say something else about it.
    const allDay = storedEvent('bare@fm', ['DTSTART;VALUE=DATE:20261003', 'DTEND;VALUE=DATE:20261006']);
    const { client, mockDAVClient } = updateClient(allDay);
    await client.updateCalendarEvent('bare@fm', { start: '2026-10-04' });
    const written = writtenBy(mockDAVClient);
    assert.ok(written.includes('DTSTART;VALUE=DATE:20261004'), written);
    assert.ok(!written.includes('TRANSP'), written);
  });

  it('an update leaves a stored TRANSP:OPAQUE on an all-day event alone', async () => {
    // Someone marked this all-day event busy in a client that stores the property explicitly.
    // Writing TRANSPARENT over it would reverse their choice — and so would writing it over the
    // event in the test above, which says the same thing in the other legal spelling.
    const busyAllDay = storedEvent('busy@fm', [
      'DTSTART;VALUE=DATE:20261003', 'DTEND;VALUE=DATE:20261006', 'TRANSP:OPAQUE',
    ]);
    const { client, mockDAVClient } = updateClient(busyAllDay);
    await client.updateCalendarEvent('busy@fm', { start: '2026-10-04', end: '2026-10-07' });
    const written = writtenBy(mockDAVClient);
    assert.ok(written.includes('TRANSP:OPAQUE'), written);
    assert.ok(!written.includes('TRANSP:TRANSPARENT'), written);
  });

  it('an update that leaves a timed event timed adds nothing', async () => {
    const timed = storedEvent('timed@fm', ['DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z']);
    const { client, mockDAVClient } = updateClient(timed);
    await client.updateCalendarEvent('timed@fm', { start: '2026-10-03T11:00:00Z', end: '2026-10-03T12:00:00Z' });
    const written = writtenBy(mockDAVClient);
    assert.ok(written.includes('DTSTART;TZID=UTC:20261003T110000'), written);
    assert.ok(!written.includes('TRANSP'), `a timed event must rely on the RFC default:\n${written}`);
  });

  it('an update converting an all-day event to timed leaves its TRANSP:TRANSPARENT in place', async () => {
    // The reverse flip, under the same rule as the three tests above. The converted event is a
    // real meeting that still shows this account as free, and that is the caller's to change —
    // `transparency: 'busy'` in the same call as the new hours (#194) does it, and the
    // transparency suite below pins that. What an update must not do is decide it for them off
    // the back of a date edit.
    const allDay = storedEvent('back@fm', [
      'DTSTART;VALUE=DATE:20261003', 'DTEND;VALUE=DATE:20261006', 'TRANSP:TRANSPARENT',
    ]);
    const { client, mockDAVClient } = updateClient(allDay);
    await client.updateCalendarEvent('back@fm', { start: '2026-10-03T09:00:00Z', end: '2026-10-03T10:00:00Z' });
    const written = writtenBy(mockDAVClient);
    assert.ok(written.includes('DTSTART;TZID=UTC:20261003T090000'), written);
    assert.ok(written.includes('TRANSP:TRANSPARENT'), written);
  });
});

// The caller-facing side of the same property (#194): a `transparency` parameter on create and
// update, `'transparency'` in `clearFields`, and the value on the read side.
//
// TWO VOCABULARIES, ONE BOUNDARY. A caller says `busy`/`free`; the record stores
// `TRANSP:OPAQUE`/`TRANSP:TRANSPARENT`. So the write assertions below read the iCalendar
// spelling out of the payload and the parameter and response assertions read the caller
// spelling — a test asserting `'OPAQUE'` on a response field, or `transparency: 'opaque'` as an
// accepted argument, would be asserting the boundary had leaked.
//
// Precedence is the point of most of this: on create an explicit value overrides the frame's
// default on either frame, and on update `transparency` and `clearFields` are the ONLY things
// that write or remove the property — the suite above pins what an update does when neither is
// passed, which is nothing at all.
describe('transparency: busy and free as caller values (#194)', () => {
  // A Z time is stored on the configured clock (#257).
  before(() => setDefaultTimezone('UTC'));
  after(() => setDefaultTimezone(undefined));

  function createClient() {
    const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      createCalendarObject: mock.fn(async (_params: CreateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  function updateClient(icalData: string) {
    const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => [{ data: icalData, url: '/cal/personal/e.ics', etag: FIXTURE_ETAG }]),
      updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  function storedEvent(uid: string, lines: string[]): string {
    return [
      'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
      `UID:${uid}`, 'DTSTAMP:20260301T000000Z',
      ...lines, 'SUMMARY:Stored',
      'END:VEVENT', 'END:VCALENDAR',
    ].join('\r\n');
  }

  function createdBy(mockDAVClient: ReturnType<typeof createClient>['mockDAVClient']): string {
    return callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
  }

  function writtenBy(mockDAVClient: ReturnType<typeof updateClient>['mockDAVClient']): string {
    return callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
  }

  describe('create', () => {
    it('writes TRANSP:OPAQUE for transparency "busy" on an all-day event, overriding the default', async () => {
      // The whole reason this parameter exists: a day-long event that genuinely should block
      // the calendar. Without it, create's all-day default would write TRANSPARENT here.
      const { client, mockDAVClient } = createClient();
      await client.createCalendarEvent({
        calendarId: 'Personal', title: 'Offsite', start: '2026-10-03', end: '2026-10-04',
        transparency: 'busy',
      });
      const ical = createdBy(mockDAVClient);
      assert.ok(ical.includes('DTSTART;VALUE=DATE:20261003'), ical);
      assert.ok(ical.includes('\r\nTRANSP:OPAQUE\r\n'), ical);
      assert.ok(!ical.includes('TRANSPARENT'), `the default must not also be written:\n${ical}`);
    });

    it('writes TRANSP:TRANSPARENT for transparency "free" on a timed event', async () => {
      // The other direction, and the one that has no default to override: a timed event
      // normally carries no TRANSP at all, so this is the only way to make one transparent.
      const { client, mockDAVClient } = createClient();
      await client.createCalendarEvent({
        calendarId: 'Personal', title: 'Focus block',
        start: '2026-10-03T09:00:00Z', end: '2026-10-03T11:00:00Z',
        transparency: 'free',
      });
      const ical = createdBy(mockDAVClient);
      assert.ok(ical.includes('DTSTART;TZID=UTC:20261003T090000'), ical);
      assert.ok(ical.includes('\r\nTRANSP:TRANSPARENT\r\n'), ical);
    });

    it('accepts a value with different case and surrounding whitespace', async () => {
      const { client, mockDAVClient } = createClient();
      await client.createCalendarEvent({
        calendarId: 'Personal', title: 'Standup',
        start: '2026-10-03T09:00:00Z', end: '2026-10-03T09:30:00Z',
        transparency: '  FREE ',
      });
      assert.ok(createdBy(mockDAVClient).includes('\r\nTRANSP:TRANSPARENT\r\n'), createdBy(mockDAVClient));
    });

    it('leaves create\'s frame defaults exactly as they were when transparency is omitted', async () => {
      // The no-regression half: adding a parameter must not change what a call that does not
      // use it writes. All-day still free, timed still nothing at all.
      const { client: c1, mockDAVClient: m1 } = createClient();
      await c1.createCalendarEvent({ calendarId: 'Personal', title: 'Leave', start: '2026-10-03', end: '2026-10-06' });
      assert.ok(createdBy(m1).includes('\r\nTRANSP:TRANSPARENT\r\n'), createdBy(m1));

      const { client: c2, mockDAVClient: m2 } = createClient();
      await c2.createCalendarEvent({
        calendarId: 'Personal', title: 'Standup',
        start: '2026-10-03T09:00:00Z', end: '2026-10-03T09:30:00Z',
      });
      assert.ok(!createdBy(m2).includes('TRANSP'), createdBy(m2));
    });

    it('refuses the iCalendar spellings, naming the two values it does accept', async () => {
      // `opaque`/`transparent` are deliberately NOT aliases — see normalizeTransparency. This
      // asserts the refusal reads as a vocabulary error rather than a typo, because the value
      // is a real iCalendar token and a caller who reached for it will otherwise retry it.
      const { client, mockDAVClient } = createClient();
      await assert.rejects(
        () => client.createCalendarEvent({
          calendarId: 'Personal', title: 'Leave', start: '2026-10-03', end: '2026-10-06',
          transparency: 'TRANSPARENT',
        }),
        (err: unknown) => {
          assert.ok(err instanceof InvalidInputError, String(err));
          assert.match(err.message, /transparency must be "busy" or "free"/);
          assert.match(err.message, /\(got: "TRANSPARENT"\)/);
          // And it says what the two values MEAN. A caller that reached for the iCalendar
          // spelling is guessing at this property; naming the accepted values without saying
          // which one it wanted would send it round again.
          assert.match(err.message, /busy blocks .* free leaves you showing as available/);
          return true;
        },
      );
      // And nothing was written: the refusal happens before the payload is assembled.
      assert.equal(mockDAVClient.createCalendarObject.mock.callCount(), 0);
    });

    it('refuses a non-string value by name rather than throwing on it', async () => {
      // The inputSchema declares this a string, but a lenient client can send anything and
      // nothing between the socket and here narrows the type. Without the typeof guard the
      // `.trim()` would raise a TypeError, which reaches the caller as an internal error
      // naming no parameter instead of the refusal that tells it what to send.
      const { client } = createClient();
      await assert.rejects(
        () => client.createCalendarEvent({
          calendarId: 'Personal', title: 'Leave', start: '2026-10-03', end: '2026-10-06',
          transparency: 42 as unknown as string,
        }),
        (err: unknown) => {
          assert.ok(err instanceof InvalidInputError, String(err));
          assert.match(err.message, /transparency must be "busy" or "free"/);
          return true;
        },
      );
    });

    it('bounds and neutralises the refused value rather than interpolating it raw', async () => {
      // #190's rule, applied to this untrusted value. A paragraph separator
      // would otherwise split the refusal into what reads as a second sentence from the server,
      // and an unbounded value would let the caller choose the length of the error.
      const hostile = `x\u2029y${'z'.repeat(400)}`;
      const { client } = createClient();
      await assert.rejects(
        () => client.createCalendarEvent({
          calendarId: 'Personal', title: 'Leave', start: '2026-10-03', end: '2026-10-06',
          transparency: hostile,
        }),
        (err: unknown) => {
          assert.ok(err instanceof InvalidInputError, String(err));
          assert.ok(!err.message.includes('\u2029'), err.message);
          assert.ok(err.message.includes('…'), `the echo must be bounded:\n${err.message}`);
          assert.ok(err.message.length < hostile.length, err.message);
          return true;
        },
      );
    });
  });

  describe('update', () => {
    it('replaces a stored TRANSP with the caller\'s value', async () => {
      const busy = storedEvent('set@fm', ['DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z', 'TRANSP:OPAQUE']);
      const { client, mockDAVClient } = updateClient(busy);
      await client.updateCalendarEvent('set@fm', { transparency: 'free' });
      const written = writtenBy(mockDAVClient);
      assert.ok(written.includes('TRANSP:TRANSPARENT'), written);
      assert.ok(!written.includes('TRANSP:OPAQUE'), `the old value must be replaced, not appended:\n${written}`);
    });

    it('adds TRANSP to an event that had none', async () => {
      const bare = storedEvent('bare@fm', ['DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z']);
      const { client, mockDAVClient } = updateClient(bare);
      await client.updateCalendarEvent('bare@fm', { transparency: 'free' });
      assert.ok(writtenBy(mockDAVClient).includes('TRANSP:TRANSPARENT'), writtenBy(mockDAVClient));
    });

    it('lets transparency "busy" fix an all-day event being converted to timed hours', async () => {
      // The caller-facing remedy for the case the suite above pins: an update leaves TRANSPARENT
      // alone when a day becomes a meeting, and this is how a caller says otherwise — in the
      // same call as the new hours, so the converted event is never briefly wrong.
      const allDay = storedEvent('flip@fm', [
        'DTSTART;VALUE=DATE:20261003', 'DTEND;VALUE=DATE:20261004', 'TRANSP:TRANSPARENT',
      ]);
      const { client, mockDAVClient } = updateClient(allDay);
      await client.updateCalendarEvent('flip@fm', {
        start: '2026-10-03T09:00:00Z', end: '2026-10-03T10:00:00Z', transparency: 'busy',
      });
      const written = writtenBy(mockDAVClient);
      assert.ok(written.includes('DTSTART;TZID=UTC:20261003T090000'), written);
      assert.ok(written.includes('TRANSP:OPAQUE'), written);
      assert.ok(!written.includes('TRANSP:TRANSPARENT'), written);
    });

    it('writes the caller\'s value on a call that also converts the event to all-day', async () => {
      // The two halves of this call are independent: the dates make the event all-day, and the
      // transparency is written because it was asked for. Neither the frame nor create's
      // all-day default has any say here — the suite above pins that an update on its own would
      // have left the property absent.
      const timed = storedEvent('both@fm', ['DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z']);
      const { client, mockDAVClient } = updateClient(timed);
      await client.updateCalendarEvent('both@fm', {
        start: '2026-10-03', end: '2026-10-04', transparency: 'busy',
      });
      const written = writtenBy(mockDAVClient);
      assert.ok(written.includes('DTSTART;VALUE=DATE:20261003'), written);
      assert.ok(written.includes('TRANSP:OPAQUE'), written);
      assert.ok(!written.includes('TRANSPARENT'), written);
    });

    it('removes TRANSP for clearFields ["transparency"]', async () => {
      const free = storedEvent('clr@fm', ['DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z', 'TRANSP:TRANSPARENT']);
      const { client, mockDAVClient } = updateClient(free);
      await client.updateCalendarEvent('clr@fm', { clearFields: ['transparency'] });
      assert.ok(!writtenBy(mockDAVClient).includes('TRANSP'), writtenBy(mockDAVClient));
    });

    it('keeps a cleared TRANSP cleared when the same call also writes date-only dates', async () => {
      // A clear and a frame change in one call. The frame change contributes nothing to the
      // property either way, so the cleared event comes back saying nothing about free/busy —
      // which reads as busy, and is the state the caller asked for.
      const free = storedEvent('trap@fm', [
        'DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z', 'TRANSP:TRANSPARENT',
      ]);
      const { client, mockDAVClient } = updateClient(free);
      await client.updateCalendarEvent('trap@fm', {
        start: '2026-10-03', end: '2026-10-04', clearFields: ['transparency'],
      });
      const written = writtenBy(mockDAVClient);
      assert.ok(written.includes('DTSTART;VALUE=DATE:20261003'), written);
      assert.ok(!written.includes('TRANSP'), `a cleared property must stay cleared:\n${written}`);
    });

    it('clears description without touching transparency', async () => {
      // The clear loop is shared across fields, so clearing one must leave its neighbour alone.
      const full = storedEvent('desc@fm', [
        'DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z', 'DESCRIPTION:Notes', 'TRANSP:TRANSPARENT',
      ]);
      const { client, mockDAVClient } = updateClient(full);
      await client.updateCalendarEvent('desc@fm', { clearFields: ['description'] });
      const written = writtenBy(mockDAVClient);
      assert.ok(!written.includes('DESCRIPTION'), written);
      assert.ok(written.includes('TRANSP:TRANSPARENT'), written);
    });

    it('rejects setting and clearing transparency in one call', async () => {
      const free = storedEvent('conf@fm', ['DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z', 'TRANSP:TRANSPARENT']);
      const { client, mockDAVClient } = updateClient(free);
      await assert.rejects(
        () => client.updateCalendarEvent('conf@fm', { transparency: 'busy', clearFields: ['transparency'] }),
        /cannot both set and clear transparency/,
      );
      assert.equal(mockDAVClient.updateCalendarObject.mock.callCount(), 0);
    });

    it('names transparency among the clearable fields when an unclearable one is asked for', async () => {
      // Pins the CLEARABLE_FIELDS set itself: the message enumerates it, so a field dropped
      // from the set turns this red rather than only showing up as a missing capability.
      const free = storedEvent('bad@fm', ['DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z']);
      const { client } = updateClient(free);
      await assert.rejects(
        () => client.updateCalendarEvent('bad@fm', { clearFields: ['title'] }),
        /clearable fields are: description, location, transparency/,
      );
    });

    it('refuses an unrecognised value before writing anything', async () => {
      const free = storedEvent('badval@fm', ['DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z']);
      const { client, mockDAVClient } = updateClient(free);
      await assert.rejects(
        () => client.updateCalendarEvent('badval@fm', { transparency: 'maybe' }),
        /transparency must be "busy" or "free" \(got: "maybe"\)/,
      );
      assert.equal(mockDAVClient.updateCalendarObject.mock.callCount(), 0);
    });
  });
});
