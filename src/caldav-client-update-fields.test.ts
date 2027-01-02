import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { CALENDAR_UID_ECHO_LIMIT, unshownReason } from './caldav-limits.js';
import { extractVEvent } from './ical-components.js';
import { parseICalValue } from './ical-properties.js';
import { describeUntrustedAt } from './coerce.js';
import { callArguments } from './testing/mock-calls.js';
import { FIXTURE_OWNER_ADDRESS, makeMockDAVClient, scheduleAddressStubs } from './testing/caldav-mock.js';
import { foldICalLine } from './ical-fold.js';
import {
  inConfiguredZone, withEtags, type FetchObjectsParams, type UpdateObjectParams,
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

  it('returns the unpadded id when the stored UID line carries padding (#102)', async () => {
    // The lookup that finds this object already trims when matching `eventId`
    // against the stored UID (see the getCalendarEventById test of the same
    // name in caldav-client-lookup-duplicates.test.ts), so the padded UID
    // line here still resolves. This test is about a
    // second, independent trim: the value echoed back in the result's own
    // `eventId` field.
    const ical = makeRichIcal('padded-uid ');
    const objects = [{ data: ical, url: '/cal/personal/padded.ics' }];
    const { client } = createMockedPatchClient(objects);

    const result = await client.updateCalendarEvent('padded-uid', { title: 'New Title' });

    assert.equal(result.eventId, 'padded-uid');
  });

  it('gives why an echoed value is not the value: too long first, then altered', () => {
    const [long, altered] = ['is longer than an error message shows', 'holds a character an error message does not show'];
    const reasons = ['a@fm', '\u{1F600}'.repeat(10), 'x'.repeat(11), 'a"b', ' a', `a"${'x'.repeat(9)}`].map(value => unshownReason(value, 10));
    assert.deepEqual(reasons, [undefined, undefined, long, altered, altered, long]);
    assert.deepEqual([unshownReason('x'.repeat(60)), unshownReason('x'.repeat(61))], [undefined, long]);
  });

  it('echoes a UID longer than 64 code points whole at CALENDAR_UID_ECHO_LIMIT', () => {
    const uid = '040000008200E00074C5B7101A82E008' + 'A'.repeat(150);
    assert.equal(describeUntrustedAt(uid, CALENDAR_UID_ECHO_LIMIT), uid);
  });

  it('returns the stored UID when the event was addressed by its url', async () => {
    const objects = [{ data: makeRichIcal('by-url@fm'), url: '/cal/personal/by-url.ics' }];
    const { client } = createMockedPatchClient(objects);

    const result = await client.updateCalendarEvent('/cal/personal/by-url.ics', { title: 'New Title' });

    assert.equal(result.eventId, 'by-url@fm');
  });

  it('treats a stored Z value that also carries a TZID as UTC when checking a new start', async () => {
    const ical = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:z-tzid@fm',
      'DTSTART;TZID=Pacific/Auckland:20260320T083000Z',
      'DTEND;TZID=Asia/Tokyo:20260320T093000Z',
      'SUMMARY:Malformed',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const { client, mockDAVClient } = createMockedPatchClient([{ data: ical, url: '/cal/personal/z-tzid.ics' }]);

    await client.updateCalendarEvent('z-tzid@fm', { start: '2026-03-20T07:00:00Z' });

    assert.equal(mockDAVClient.updateCalendarObject.mock.callCount(), 1);
  });

  it('preserves unknown properties when updating title only', async () => {
    const ical = makeRichIcal('evt1@fm');
    const objects = [{ data: ical, url: '/cal/personal/evt1.ics' }];
    const { client, mockDAVClient } = createMockedPatchClient(objects);

    await client.updateCalendarEvent('evt1@fm', { title: 'New Title' });

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('SUMMARY:New Title'));
    assert.ok(updatedData.includes('ATTENDEE;CN=Alice'));
    assert.ok(updatedData.includes('ATTENDEE;CN=Bob'));
    assert.ok(updatedData.includes('ORGANIZER;CN=Boss'));
    assert.ok(updatedData.includes('VALARM'));
    assert.ok(updatedData.includes('X-GOOGLE-CONFERENCE'));
    assert.ok(updatedData.includes('DESCRIPTION:Original description'));
    assert.ok(updatedData.includes('LOCATION:Room A'));
  });

  it('does NOT re-emit DTSTART when only title changes (timezone preservation)', async () => {
    const ical = makeRichIcal('evt2@fm');
    const objects = [{ data: ical, url: '/cal/personal/evt2.ics' }];
    const { client, mockDAVClient } = createMockedPatchClient(objects);

    await client.updateCalendarEvent('evt2@fm', { title: 'New Title' });

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('DTSTART;TZID=Europe/Rome:20260401T100000'));
  });

  it('a stored location passed back as a read gives it stays as stored and does NOT increment SEQUENCE', async () => {
    for (const text of ['Room A', 'Room A ', 'Room A\\n']) {
      const ical = makeRichIcal('kept@fm').replace('LOCATION:Room A', `LOCATION:${text}`);
      const { client, mockDAVClient } = createMockedPatchClient([{ data: ical, url: '/cal/personal/kept.ics' }]);
      const { location } = (await client.getCalendarEventById('kept@fm')).event;

      await client.updateCalendarEvent('kept@fm', { location });

      const lines = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data.split('\r\n');
      assert.deepEqual(lines.filter((l: string) => /^(LOCATION|SEQUENCE)/.test(l)), [`LOCATION:${text}`, 'SEQUENCE:2']);
    }
  });

  it('a stored title and description passed back as a read gives them stay as stored', async () => {
    for (const end of [' ', '\\n']) {
      const ical = makeRichIcal('kept@fm').replace('Original Title', `Original Title${end}`).replace('Original description', `Original description${end}`);
      const { client, mockDAVClient } = createMockedPatchClient([{ data: ical, url: '/cal/personal/kept.ics' }]);
      const { title, description } = (await client.getCalendarEventById('kept@fm')).event;

      await client.updateCalendarEvent('kept@fm', { title, description });

      const lines = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data.split('\r\n');
      assert.deepEqual(lines.filter((l: string) => /^(SUMMARY|DESCRIPTION):Orig/.test(l)), [`SUMMARY:Original Title${end}`, `DESCRIPTION:Original description${end}`]);
    }
  });

  it('removes DURATION when setting end', async () => {
    const durationIcal = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:dur@fm',
      'DTSTART:20260401T100000Z',
      'DURATION:PT2H',
      'SUMMARY:Duration Event',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const objects = [{ data: durationIcal, url: '/cal/personal/dur.ics' }];
    const { client, mockDAVClient } = createMockedPatchClient(objects);

    await inConfiguredZone('UTC', () => client.updateCalendarEvent('dur@fm', { end: '2026-04-01T13:00:00Z' }));

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('DTEND;TZID=UTC:20260401T130000'));
    assert.ok(!updatedData.includes('DURATION'));
  });

  it('does NOT remove DURATION when only setting start', async () => {
    const durationIcal = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:dur2@fm',
      'DTSTART:20260401T100000Z',
      'DURATION:PT2H',
      'SUMMARY:Duration Event',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const objects = [{ data: durationIcal, url: '/cal/personal/dur2.ics' }];
    const { client, mockDAVClient } = createMockedPatchClient(objects);

    await client.updateCalendarEvent('dur2@fm', { start: '2026-04-02T10:00:00Z' });

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('DURATION:PT2H'));
  });

  it('rejects empty/whitespace/null title, description, location without writing', async () => {
    for (const fields of [
      { title: '' },
      { title: '   ' },
      { title: null as any },
      { description: '' },
      { description: '  ' },
      { location: '' },
    ]) {
      const ical = makeRichIcal('evtA@fm');
      const objects = [{ data: ical, url: '/cal/personal/evtA.ics' }];
      const { client, mockDAVClient } = createMockedPatchClient(objects);
      await assert.rejects(() => client.updateCalendarEvent('evtA@fm', fields), /cannot be empty/);
      assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
    }
  });

  it('rejects a title, description or location made only of characters the writer strips, without writing', async () => {
    for (const [field, value] of [
      ['title', '\u202E'],
      ['description', '\u0085 \u2067'],
      ['location', '\u202E'],
    ] as const) {
      const { client, mockDAVClient } = createMockedPatchClient([{ data: makeRichIcal('evtA@fm'), url: '/cal/personal/evtA.ics' }]);
      await assert.rejects(
        () => client.updateCalendarEvent('evtA@fm', { [field]: value }),
        new RegExp(`${field} cannot be empty`),
      );
      assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0, `wrote for ${field}`);
    }
  });

  it('empty title throws InvalidInputError so the index maps calendar input to InvalidParams (#41 collateral)', async () => {
    // Pins the class, which the message assertion above cannot: it holds the calendar tools to
    // coerce.ts's requireNonEmpty (#41) rather than a local plain-Error copy.
    const ical = makeRichIcal('evtA@fm');
    const { client, mockDAVClient } = createMockedPatchClient([{ data: ical, url: '/cal/personal/evtA.ics' }]);
    await assert.rejects(
      () => client.updateCalendarEvent('evtA@fm', { title: '' }),
      (err: Error) => {
        assert.equal(err.name, 'InvalidInputError');
        return true;
      },
    );
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
  });

  it('clearFields: ["location"] removes the LOCATION line', async () => {
    const ical = makeRichIcal('evtC@fm');
    const objects = [{ data: ical, url: '/cal/personal/evtC.ics' }];
    const { client, mockDAVClient } = createMockedPatchClient(objects);

    await client.updateCalendarEvent('evtC@fm', { clearFields: ['location'] });

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(!updatedData.includes('LOCATION:'));
    assert.ok(updatedData.includes('SUMMARY:Original Title'));
    assert.ok(updatedData.includes('DESCRIPTION:Original description'));
  });

  it('clearFields rejects a non-clearable field (title) without writing', async () => {
    const ical = makeRichIcal('evtD@fm');
    const objects = [{ data: ical, url: '/cal/personal/evtD.ics' }];
    const { client, mockDAVClient } = createMockedPatchClient(objects);

    await assert.rejects(
      () => client.updateCalendarEvent('evtD@fm', { clearFields: ['title'] }),
      /Cannot clear "title"/
    );
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
  });

  it('rejects setting and clearing the same field', async () => {
    const ical = makeRichIcal('evtE@fm');
    const objects = [{ data: ical, url: '/cal/personal/evtE.ics' }];
    const { client, mockDAVClient } = createMockedPatchClient(objects);

    await assert.rejects(
      () => client.updateCalendarEvent('evtE@fm', { description: 'x', clearFields: ['description'] }),
      /cannot both set and clear description/
    );
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
  });

  it('floating end time preserves DTEND TZID', async () => {
    const ical = makeRichIcal('evt6@fm');
    const objects = [{ data: ical, url: '/cal/personal/evt6.ics' }];
    const { client, mockDAVClient } = createMockedPatchClient(objects);

    await inConfiguredZone('Europe/Rome', () => client.updateCalendarEvent('evt6@fm', { end: '2026-04-01T12:00:00' }));

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('DTEND;TZID=Europe/Rome:20260401T120000'));
  });

  // #102: the naive `;TZID=("[^"]*"|[^;:]+)` regex the TZID-inherit reads used to run had no
  // quote state and matched the FIRST literal `;TZID=` it saw, trap or real — including one
  // sitting inside another parameter's quoted value.
  it('inherits the real stored TZID past a fake ;TZID= trapped inside another parameter value', async () => {
    const trapIcal = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:trap@fm',
      'DTSTART;X-FOO=";TZID=trap";TZID=Europe/Paris:20260401T090000',
      'DTEND;TZID=Europe/Paris:20260401T100000',
      'SUMMARY:Trap',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const objects = [{ data: trapIcal, url: '/cal/personal/trap.ics' }];
    const { client, mockDAVClient } = createMockedPatchClient(objects);

    await inConfiguredZone('Europe/Paris', () => client.updateCalendarEvent('trap@fm', { start: '2026-04-01T09:30:00' }));

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('DTSTART;TZID=Europe/Paris:20260401T093000'), updatedData);
  });

  it('date-only start emits VALUE=DATE', async () => {
    const allDayIcal = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:allday@fm',
      'DTSTART;VALUE=DATE:20260401',
      // Runs to April 6 so the new April 5 start still precedes the untouched DTEND.
      'DTEND;VALUE=DATE:20260406',
      'SUMMARY:All Day',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const objects = [{ data: allDayIcal, url: '/cal/personal/allday.ics' }];
    const { client, mockDAVClient } = createMockedPatchClient(objects);

    await client.updateCalendarEvent('allday@fm', { start: '2026-04-05' });

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('DTSTART;VALUE=DATE:20260405'));
  });

  // A resource carrying no VEVENT is not a record this server can act on (#137), and one the
  // lookup was handed for the id refuses the write rather than reading as absent (#239).
  it('refuses to update an event whose payload holds no VEVENT', async () => {
    const noVeventIcal = 'BEGIN:VCALENDAR\r\nVERSION:2.0\r\nEND:VCALENDAR';
    const objects = [{ data: noVeventIcal, url: '/cal/bad.ics' }];
    const { client } = createMockedPatchClient(objects);

    await assert.rejects(
      () => client.updateCalendarEvent('bad@fm', { title: 'X' }),
      /^Error: This server will not update anything for the event id "bad@fm"\. Nothing was changed\. It matched a record that came back missing /
    );
  });

  it('refuses to update an event whose VEVENT block is malformed (BEGIN without END)', async () => {
    // Has BEGIN:VEVENT (passes a string check) but no END:VEVENT, so nothing parses out of it —
    // the same class as the no-VEVENT case above, and answered the same way.
    const brokenIcal = 'BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nUID:broken@fm\r\nEND:VCALENDAR';
    const objects = [{ data: brokenIcal, url: '/cal/broken.ics' }];
    const { client } = createMockedPatchClient(objects);

    await assert.rejects(
      () => client.updateCalendarEvent('broken@fm', { title: 'X' }),
      /^Error: This server will not update anything for the event id "broken@fm"\. Nothing was changed\. It matched a record that came back missing /
    );
  });

  it('throws on malformed start date format', async () => {
    const ical = makeRichIcal('evtbad@fm');
    const objects = [{ data: ical, url: '/cal/personal/evtbad.ics' }];
    const { client } = createMockedPatchClient(objects);

    await assert.rejects(
      () => client.updateCalendarEvent('evtbad@fm', { start: 'not-a-date' }),
      /Invalid start date format/
    );
  });

  it('throws on malformed end date format', async () => {
    const ical = makeRichIcal('evtbad2@fm');
    const objects = [{ data: ical, url: '/cal/personal/evtbad2.ics' }];
    const { client } = createMockedPatchClient(objects);

    await assert.rejects(
      () => client.updateCalendarEvent('evtbad2@fm', { end: 'garbage' }),
      /Invalid end date format/
    );
  });

  // RFC 5545 folding is deterministic at 75 octets, so an event's author can put a chosen fold
  // at a chosen point in a DESCRIPTION — including immediately before the text "BEGIN:". The
  // scan that picks where to INSERT a new property read that continuation head as a
  // sub-component and spliced LOCATION into the middle of the DESCRIPTION: the description
  // lost its tail and the inserted LOCATION swallowed it, two records damaged in one write
  // with nothing reported. Driven through the real write path, because the insert branch is
  // the ordinary case for adding a location to an event that has none.
  it('does not insert a property into the middle of a folded DESCRIPTION', async () => {
    const description = `${'A'.repeat(63)}BEGIN:phase two of the agenda`;
    const ical = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:folded@fm',
      'DTSTART:20260401T100000Z',
      'DTEND:20260401T110000Z',
      'SUMMARY:Planning',
      foldICalLine(`DESCRIPTION:${description}`),
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    // The fixture only bites if the fold really lands with BEGIN: at the head of the
    // continuation — that alignment is the whole test, so it is asserted rather than assumed.
    assert.ok(ical.includes('\r\n BEGIN:phase two of the agenda'), ical);

    const { client, mockDAVClient } = createMockedPatchClient([{ data: ical, url: '/cal/personal/folded.ics' }]);
    await client.updateCalendarEvent('folded@fm', { location: 'Room 4' });

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    const vevent = extractVEvent(updatedData)!;
    // BOTH records: the stored one survives whole, and the new one carries only what it was
    // given. The corruption swapped a tail from the first into the second.
    assert.equal(parseICalValue(vevent, 'DESCRIPTION'), description);
    assert.equal(parseICalValue(vevent, 'LOCATION'), 'Room 4');
  });

  it('updates description only', async () => {
    const ical = makeRichIcal('evtdesc@fm');
    const objects = [{ data: ical, url: '/cal/personal/evtdesc.ics' }];
    const { client, mockDAVClient } = createMockedPatchClient(objects);

    await client.updateCalendarEvent('evtdesc@fm', { description: 'New description' });

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('DESCRIPTION:New description'));
    assert.ok(updatedData.includes('SUMMARY:Original Title'));
  });

  it('updates DTSTAMP and LAST-MODIFIED', async () => {
    const ical = makeRichIcal('evt7@fm');
    const objects = [{ data: ical, url: '/cal/personal/evt7.ics' }];
    const { client, mockDAVClient } = createMockedPatchClient(objects);

    await client.updateCalendarEvent('evt7@fm', { title: 'X' });

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('LAST-MODIFIED:'));
    assert.ok(!updatedData.includes('DTSTAMP:20260401T000000Z'));
  });

  it('preserves Google PRODID (does not stamp ours)', async () => {
    const ical = makeRichIcal('evt8@fm');
    const objects = [{ data: ical, url: '/cal/personal/evt8.ics' }];
    const { client, mockDAVClient } = createMockedPatchClient(objects);

    await client.updateCalendarEvent('evt8@fm', { title: 'X' });

    const updatedData = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('PRODID:-//Google Inc//Google Calendar//EN'));
  });
});
