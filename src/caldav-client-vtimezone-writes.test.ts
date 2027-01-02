import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { removeOrphanedVTimezones, regenerateVTimezones } from './ical-vtimezone.js';
import { callArguments } from './testing/mock-calls.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { setDefaultTimezone } from './email-formatter.js';
import { InvalidInputError } from './coerce.js';
import {
  FIXTURE_ETAG, FOLD_GUARD_MESSAGE, type CreateObjectParams, type FetchObjectsParams,
  type UpdateObjectParams,
} from './testing/caldav-client-helpers.js';

// RFC 5545 §3.6.5 requires a VTIMEZONE for every TZID used.
describe('VTIMEZONE embedding (#166)', () => {
  describe('create_calendar_event', () => {
    before(() => setDefaultTimezone('America/New_York'));
    after(() => setDefaultTimezone(undefined));

    function createMockedClient() {
      const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'test' });
      const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
        createCalendarObject: mock.fn(async (_params: CreateObjectParams) => ({ status: 200 })),
      });
      (client as any).client = mockDAVClient;
      return { client, mockDAVClient };
    }

    it('embeds a VTIMEZONE block, between PRODID and BEGIN:VEVENT, for a zoned pair', async () => {
      const { client, mockDAVClient } = createMockedClient();
      await client.createCalendarEvent({
        calendarId: 'Personal', title: 'T',
        start: '2026-09-20T08:00:00', end: '2026-09-20T09:00:00',
        timeZone: 'Australia/Sydney',
      });
      const ical = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
      assert.ok(ical.includes('BEGIN:VTIMEZONE'), ical);
      assert.ok(ical.includes('TZID:Australia/Sydney'), ical);
      const prodidIdx = ical.indexOf('PRODID:');
      const vtzIdx = ical.indexOf('BEGIN:VTIMEZONE');
      const veventIdx = ical.indexOf('BEGIN:VEVENT');
      assert.ok(prodidIdx !== -1 && prodidIdx < vtzIdx && vtzIdx < veventIdx, ical);
    });

    it('embeds a VTIMEZONE in the account-configured zone for a designator-less pair (#157 default)', async () => {
      const { client, mockDAVClient } = createMockedClient();
      await client.createCalendarEvent({
        calendarId: 'Personal', title: 'T',
        start: '2026-09-20T08:00:00', end: '2026-09-20T09:00:00',
      });
      const ical = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
      assert.ok(ical.includes('BEGIN:VTIMEZONE'), ical);
      assert.ok(ical.includes('TZID:America/New_York'), ical);
    });

    it('writes no VTIMEZONE for an all-day event', async () => {
      const { client, mockDAVClient } = createMockedClient();
      await client.createCalendarEvent({
        calendarId: 'Personal', title: 'T', start: '2026-09-20', end: '2026-09-21',
      });
      const ical = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
      assert.ok(!ical.includes('BEGIN:VTIMEZONE'), ical);
    });

    it('writes no VTIMEZONE for a pair written in UTC', async () => {
      // A Z pair is written in UTC only where it has no clock in the configured zone (#257):
      // 06:30Z and 06:45Z are New York's second pass through 01:00-02:00 on 2026-11-01.
      const { client, mockDAVClient } = createMockedClient();
      await client.createCalendarEvent({
        calendarId: 'Personal', title: 'T',
        start: '2026-11-01T06:30:00Z', end: '2026-11-01T06:45:00Z',
      });
      const ical = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
      assert.ok(!ical.includes('BEGIN:VTIMEZONE'), ical);
      const lines = ical.split('\r\n');
      const prodidLine = lines.findIndex(l => l.startsWith('PRODID:'));
      assert.ok(prodidLine !== -1 && lines[prodidLine + 1] === 'BEGIN:VEVENT', ical);
    });

    it('joins the embedded block with real CRLF line endings, not a flattened run-on', async () => {
      const { client, mockDAVClient } = createMockedClient();
      await client.createCalendarEvent({
        calendarId: 'Personal', title: 'T',
        start: '2026-09-20T08:00:00', end: '2026-09-20T09:00:00',
        timeZone: 'Australia/Sydney',
      });
      const ical = callArguments(mockDAVClient.createCalendarObject)[0].iCalString;
      // Substring checks alone pass even on a run-on joined with '' (BEGIN:VTIMEZONE and
      // TZID:... are still adjacent substrings); split on the real separator and check the
      // exact line array instead.
      const lines = ical.split('\r\n');
      assert.ok(lines.includes('BEGIN:VTIMEZONE'), ical);
      assert.ok(lines.includes('TZID:Australia/Sydney'), ical);
    });
  });

  describe('update_calendar_event', () => {
    before(() => setDefaultTimezone('America/New_York'));
    after(() => setDefaultTimezone(undefined));

    function storedEvent(uid: string, dtstart: string, dtend: string): string {
      return [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
        `UID:${uid}`, 'DTSTAMP:20260301T000000Z',
        dtstart, dtend, 'SUMMARY:Stored',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
    }

    function updateMockedClient(icalData: string) {
      const client = new CalDAVCalendarClient({ username: 'test@example.com', password: 'test' });
      const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
        fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => [{ data: icalData, url: '/cal/personal/e.ics', etag: FIXTURE_ETAG }]),
        updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 200 })),
      });
      (client as any).client = mockDAVClient;
      return { client, mockDAVClient };
    }

    it('adds a VTIMEZONE block when re-zoning start/end into a new zone', async () => {
      const stored = storedEvent('vtz@fm', 'DTSTART;TZID=Europe/London:20260320T090000', 'DTEND;TZID=Europe/London:20260320T100000');
      const { client, mockDAVClient } = updateMockedClient(stored);
      await client.updateCalendarEvent('vtz@fm', {
        start: '2026-09-20T08:00:00', end: '2026-09-20T09:00:00', timeZone: 'Australia/Sydney',
      });
      const written = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
      assert.ok(written.includes('BEGIN:VTIMEZONE'), written);
      assert.ok(written.includes('TZID:Australia/Sydney'), written);
    });

    it('refreshes an existing block\'s TZUNTIL (and does not duplicate it) when start/end move within the same zone', async () => {
      const stale = [
        'BEGIN:VTIMEZONE', 'TZID:Australia/Sydney', 'TZUNTIL:20260101T000000Z',
        'BEGIN:STANDARD', 'DTSTART:20250101T000000', 'TZOFFSETFROM:+1000', 'TZOFFSETTO:+1000', 'TZNAME:AEST', 'END:STANDARD',
        'END:VTIMEZONE',
      ].join('\r\n');
      const stored = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', stale, 'BEGIN:VEVENT',
        'UID:refresh@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Australia/Sydney:20260320T090000', 'DTEND;TZID=Australia/Sydney:20260320T100000',
        'SUMMARY:Stored', 'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const { client, mockDAVClient } = updateMockedClient(stored);
      await client.updateCalendarEvent('refresh@fm', { start: '2026-11-20T09:00:00', end: '2026-11-20T10:00:00' });
      const written = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
      assert.equal((written.match(/TZID:Australia\/Sydney/g) || []).length, 1, written);
      assert.ok(!written.includes('TZUNTIL:20260101T000000Z'), written);
    });

    it('leaves an unresolvable stored TZID\'s VTIMEZONE block untouched, verbatim', async () => {
      const vendorBlock = [
        'BEGIN:VTIMEZONE', 'TZID:AUS Eastern Standard Time',
        'BEGIN:STANDARD', 'DTSTART:20250101T000000', 'TZOFFSETFROM:+1000', 'TZOFFSETTO:+1000', 'TZNAME:AEST', 'END:STANDARD',
        'END:VTIMEZONE',
      ].join('\r\n');
      const stored = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', vendorBlock, 'BEGIN:VEVENT',
        'UID:vendor@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=America/New_York:20260320T090000', 'DTEND;TZID=AUS Eastern Standard Time:20260320T100000',
        'SUMMARY:Stored', 'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      // Only the start moves: a value cannot be written into the vendor zone (#257), so the
      // block stays because the untouched end still references it.
      const { client, mockDAVClient } = updateMockedClient(stored);
      await client.updateCalendarEvent('vendor@fm', { start: '2026-03-20T08:00:00' });
      const written = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
      assert.ok(written.includes(vendorBlock), written);
    });
  });

  // generateVTimezone's own two refusals (span, year-1 lookback floor) are pinned at the unit
  // level in vtimezone-generate.test.ts. Nothing there proves either one actually reaches a caller: both
  // create_calendar_event and update_calendar_event call generateVTimezone through their own
  // separate code paths, and a refactor could silently swallow or bypass the throw on either one
  // without any unit test noticing. These pin the refusal at the CLIENT call, and that nothing
  // was written before it fired.
  describe('create/update_calendar_event surface generateVTimezone\'s own refusals (#166)', () => {
    describe('create_calendar_event', () => {
      before(() => setDefaultTimezone('America/New_York'));
      after(() => setDefaultTimezone(undefined));

      function createMockedClient() {
        const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'test' });
        const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
          createCalendarObject: mock.fn(async (_params: CreateObjectParams) => ({ status: 200 })),
        });
        (client as any).client = mockDAVClient;
        return { client, mockDAVClient };
      }

      it('refuses a create whose span exceeds MAX_VTIMEZONE_SPAN_DAYS, writing nothing', async () => {
        const { client, mockDAVClient } = createMockedClient();
        await assert.rejects(
          () => client.createCalendarEvent({
            calendarId: 'Personal', title: 'T',
            start: '2000-01-01T00:00:00', end: '2101-01-02T00:00:00',
            timeZone: 'Europe/London',
          }),
          InvalidInputError,
        );
        assert.equal(mockDAVClient.createCalendarObject.mock.calls.length, 0);
      });

      it('refuses a create starting in year 1, writing nothing', async () => {
        const { client, mockDAVClient } = createMockedClient();
        await assert.rejects(
          () => client.createCalendarEvent({
            calendarId: 'Personal', title: 'T',
            start: '0001-06-01T09:00:00', end: '0001-06-01T10:00:00',
            timeZone: 'Europe/London',
          }),
          InvalidInputError,
        );
        assert.equal(mockDAVClient.createCalendarObject.mock.calls.length, 0);
      });
    });

    describe('update_calendar_event', () => {
      before(() => setDefaultTimezone('America/New_York'));
      after(() => setDefaultTimezone(undefined));

      function storedEvent(uid: string, dtstart: string, dtend: string): string {
        return [
          'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
          `UID:${uid}`, 'DTSTAMP:20260301T000000Z',
          dtstart, dtend, 'SUMMARY:Stored',
          'END:VEVENT', 'END:VCALENDAR',
        ].join('\r\n');
      }

      function updateMockedClient(icalData: string) {
        const client = new CalDAVCalendarClient({ username: 'test@example.com', password: 'test' });
        const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
          fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => [{ data: icalData, url: '/cal/personal/e.ics', etag: FIXTURE_ETAG }]),
          updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 200 })),
        });
        (client as any).client = mockDAVClient;
        return { client, mockDAVClient };
      }

      it('refuses an update whose new span exceeds MAX_VTIMEZONE_SPAN_DAYS, writing nothing', async () => {
        const stored = storedEvent('span@fm', 'DTSTART;TZID=Europe/London:20260320T090000', 'DTEND;TZID=Europe/London:20260320T100000');
        const { client, mockDAVClient } = updateMockedClient(stored);
        await assert.rejects(
          () => client.updateCalendarEvent('span@fm', { start: '2000-01-01T00:00:00', end: '2101-01-02T00:00:00' }),
          InvalidInputError,
        );
        assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
      });

      it('refuses an update whose new start is in year 1, writing nothing', async () => {
        const stored = storedEvent('floor@fm', 'DTSTART;TZID=Europe/London:20260320T090000', 'DTEND;TZID=Europe/London:20260320T100000');
        const { client, mockDAVClient } = updateMockedClient(stored);
        await assert.rejects(
          () => client.updateCalendarEvent('floor@fm', { start: '0001-06-01T09:00:00', end: '0001-06-01T10:00:00' }),
          InvalidInputError,
        );
        assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
      });
    });
  });

  describe('extractVTimezoneBlocks — a folded BEGIN:/END: marker hides a component boundary (#166)', () => {
    // RFC 5545 §3.1: unfolding is the FIRST step of parsing, before any component is recognised.
    // A logical line that unfolds to BEGIN:/END: but arrived as more than one physical line hides
    // that boundary from every reader here that scans physical lines directly, extractVTimezoneBlocks
    // included. `BEG` plus a folded continuation ` IN:VEVENT` never matches
    // /^(BEGIN|END):(.+)$/i on either physical line, so no VEVENT frame is ever pushed onto the
    // depth-tracking stack: the whole event is left sitting, unrecognised, inside the VTIMEZONE
    // block's own start..end range, and the orphan sweep deletes it along with the block once
    // Orphan/Zone is judged unreferenced elsewhere.
    const foldedPayload = [
      'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//x//EN',
      'BEGIN:VTIMEZONE', 'TZID:Orphan/Zone',
      'BEGIN:STANDARD', 'DTSTART:19701101T020000', 'TZOFFSETFROM:-0400', 'TZOFFSETTO:-0500', 'END:STANDARD',
      'BEG',
      ' IN:VEVENT',
      'UID:victim@example.com', 'SUMMARY:the only event',
      'DTSTART;TZID=Europe/London:20260601T090000', 'DTEND;TZID=Europe/London:20260601T100000',
      'END:VEVENT', 'END:VTIMEZONE', 'END:VCALENDAR',
    ].join('\r\n');

    // The depth-tracked "malformed" path's own message — what the control below asserts, so the
    // fold is the only difference between it and its folded twin above.
    const MALFORMED_VTIMEZONE_MESSAGE = /The stored record has a malformed time zone definition\./;

    it('refuses a folded BEGIN:VEVENT inside a VTIMEZONE, rather than deleting the whole event with an "orphaned" block', () => {
      assert.throws(() => removeOrphanedVTimezones(foldedPayload), FOLD_GUARD_MESSAGE);
    });

    it('refuses a BEGIN:VEVENT folded across THREE physical lines, not just two', () => {
      const threePieceFold = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//x//EN',
        'BEGIN:VTIMEZONE', 'TZID:Orphan3/Zone',
        'BEGIN:STANDARD', 'DTSTART:19701101T020000', 'TZOFFSETFROM:-0400', 'TZOFFSETTO:-0500', 'END:STANDARD',
        'BE',
        ' G',
        ' IN:VEVENT',
        'UID:victim3@example.com', 'SUMMARY:the only event',
        'DTSTART;TZID=Europe/London:20260601T090000', 'DTEND;TZID=Europe/London:20260601T100000',
        'END:VEVENT', 'END:VTIMEZONE', 'END:VCALENDAR',
      ].join('\r\n');
      assert.throws(() => removeOrphanedVTimezones(threePieceFold), FOLD_GUARD_MESSAGE);
    });

    it('refuses the same folded payload through the production regenerateVTimezones -> removeOrphanedVTimezones order', () => {
      assert.throws(() => removeOrphanedVTimezones(regenerateVTimezones(foldedPayload, '\r\n')), FOLD_GUARD_MESSAGE);
    });

    it('control: the same shape with BEGIN:VEVENT not folded still refuses, isolating the fold as what defeated detection', () => {
      const unfolded = foldedPayload.replace('BEG\r\n IN:VEVENT', 'BEGIN:VEVENT');
      assert.throws(() => removeOrphanedVTimezones(unfolded), MALFORMED_VTIMEZONE_MESSAGE);
    });

    it('refuses a fold-hidden BEGIN:VALARM inside a VEVENT with no VTIMEZONE anywhere in the resource, naming no component the resource lacks', () => {
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//x//EN',
        'BEGIN:VEVENT', 'UID:no-vtimezone@example.com', 'SUMMARY:no VTIMEZONE in this resource at all',
        'DTSTART:20260601T090000Z', 'DTEND:20260601T100000Z',
        'BEG',
        ' IN:VALARM',
        'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'TRIGGER:-PT15M',
        'END:VALARM', 'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      assert.throws(() => removeOrphanedVTimezones(data), FOLD_GUARD_MESSAGE);
    });

    it('does not refuse a folded DESCRIPTION whose continuation text merely contains BEGIN:VEVENT, since the concatenated logical line does not itself start with a marker', () => {
      const data = [
        'BEGIN:VCALENDAR',
        'BEGIN:VTIMEZONE', 'TZID:Desc/Zone', 'END:VTIMEZONE',
        'BEGIN:VEVENT', 'UID:u1',
        'DESCRIPTION:Sample payload text mentioning ',
        ' BEGIN:VEVENT as an example, not a real marker',
        'DTSTART;TZID=Desc/Zone:20260320T093000',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\n');
      const out = removeOrphanedVTimezones(data);
      assert.ok(out.includes('BEGIN:VTIMEZONE'), 'referenced VTIMEZONE must survive a folded DESCRIPTION containing BEGIN:VEVENT as text');
    });

    it('does not refuse an unfolded property line that merely mentions BEGIN:VTIMEZONE as text, since the marker regex anchors to the start of the line', () => {
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0',
        'BEGIN:VTIMEZONE', 'TZID:Note/Zone',
        'BEGIN:STANDARD', 'DTSTART:19700101T000000', 'TZOFFSETFROM:+0000', 'TZOFFSETTO:+0000', 'END:STANDARD',
        'END:VTIMEZONE',
        'BEGIN:VEVENT', 'UID:note@fm', 'X-NOTE:see BEGIN:VTIMEZONE', 'DTSTART;TZID=Note/Zone:20260101T000000',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      const out = removeOrphanedVTimezones(data);
      assert.ok(out.includes('BEGIN:VTIMEZONE'), 'a property value mentioning the marker as text must not be read as a structural line');
    });

    it('leaves a resource unchanged when a would-be BEGIN:VTIMEZONE line carries a lone CR before trailing content', () => {
      // 'BEGIN:VTIMEZONE\rX' never matches the structural marker on either an LF or a CRLF split
      // of this resource, so no VTIMEZONE is recognised here at all — there is nothing to sweep.
      const data = [
        'BEGIN:VCALENDAR', 'VERSION:2.0',
        'BEGIN:VTIMEZONE\rX', 'TZID:CR/Zone',
        'BEGIN:STANDARD', 'DTSTART:19700101T000000', 'TZOFFSETFROM:+0000', 'TZOFFSETTO:+0000', 'END:STANDARD',
        'END:VTIMEZONE',
        'BEGIN:VEVENT', 'UID:cr@fm', 'DTSTART;TZID=CR/Zone:20260101T000000',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      assert.equal(removeOrphanedVTimezones(data), data);
    });

    it('does not refuse a legitimately folded ordinary property inside a VTIMEZONE, such as a folded TZNAME', () => {
      const data = [
        'BEGIN:VCALENDAR',
        'BEGIN:VTIMEZONE', 'TZID:Folded/Zone',
        'BEGIN:STANDARD', 'DTSTART:19700101T000000', 'TZOFFSETFROM:+0000', 'TZOFFSETTO:+0000',
        'TZNAME:A Very Long Standard Time Name That Needed ',
        ' Folding Across Two Physical Lines',
        'END:STANDARD', 'END:VTIMEZONE',
        'BEGIN:VEVENT', 'UID:u1', 'DTSTART;TZID=Folded/Zone:20260320T093000',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\n');
      const out = removeOrphanedVTimezones(data);
      assert.ok(out.includes('BEGIN:VTIMEZONE'), 'a legitimately folded ordinary property must not trip the marker guard');
    });
  });

  describe('regenerateVTimezones — a series that lists its dates (#166)', () => {
    it('refuses a VEVENT carrying RDATE, whose dates it does not cover', () => {
      // A plain Error, not InvalidInputError: isRecurringSeriesResource refuses every such
      // update before this point is ever reached through the public API, so firing here would
      // mean that upstream guard itself failed — a server bug, not a caller-fixable argument.
      const withRdate = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
        'UID:rdate@fm', 'DTSTAMP:20260301T000000Z',
        'DTSTART;TZID=Australia/Sydney:20260320T090000', 'DTEND;TZID=Australia/Sydney:20260320T100000',
        'RDATE;TZID=Australia/Sydney:20260327T090000', 'SUMMARY:Series',
        'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      assert.throws(() => regenerateVTimezones(withRdate, '\r\n'), (err: Error) => {
        assert.notEqual(err.name, 'InvalidInputError');
        assert.match(err.message, /span of a repeating event/);
        return true;
      });
    });
  });
});
