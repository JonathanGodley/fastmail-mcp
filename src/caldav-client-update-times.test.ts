import { after, beforeEach, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { callArguments } from './testing/mock-calls.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { setDefaultTimezone } from './email-formatter.js';
import {
  FIXTURE_ETAG, inConfiguredZone, type FetchObjectsParams, type UpdateObjectParams,
} from './testing/caldav-client-helpers.js';

describe('updateCalendarEvent start/end frame and ordering agreement', () => {
  // A plain or Z value is read and stored through the configured zone (#257); UTC unless a test names another.
  beforeEach(() => setDefaultTimezone('UTC'));
  after(() => setDefaultTimezone(undefined));

  function mockClient(icalData: string) {
    const client = new CalDAVCalendarClient({ username: 'test@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => [{ data: icalData, url: '/cal/personal/e.ics', etag: FIXTURE_ETAG }]),
      updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  function stored(uid: string, dtstart: string, dtend?: string): string {
    return [
      'BEGIN:VCALENDAR',
      'VERSION:2.0',
      'BEGIN:VEVENT',
      `UID:${uid}`,
      'DTSTAMP:20260301T000000Z',
      dtstart,
      ...(dtend ? [dtend] : []),
      'SUMMARY:Stored',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
  }

  const UTC_EVENT = stored('utc@fm', 'DTSTART:20260320T083000Z', 'DTEND:20260320T093000Z');
  const FLOATING_EVENT = stored('flt@fm', 'DTSTART:20260320T083000', 'DTEND:20260320T093000');
  const ZONED_EVENT = stored(
    'tz@fm',
    'DTSTART;TZID=Europe/Rome:20260320T083000',
    'DTEND;TZID=Europe/Rome:20260320T093000'
  );
  const ALLDAY_EVENT = stored('day@fm', 'DTSTART;VALUE=DATE:20260320', 'DTEND;VALUE=DATE:20260325');

  it('rejects a backwards datetime pair supplied together', async () => {
    const { client, mockDAVClient } = mockClient(UTC_EVENT);
    await assert.rejects(
      () => client.updateCalendarEvent('utc@fm', {
        start: '2026-03-20T10:00:00Z',
        end: '2026-03-20T09:00:00Z',
      }),
      /end must be later than start/
    );
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
  });

  it('rejects an equal datetime start and end', async () => {
    const { client } = mockClient(UTC_EVENT);
    await assert.rejects(
      () => client.updateCalendarEvent('utc@fm', {
        start: '2026-03-20T10:00:00Z',
        end: '2026-03-20T10:00:00Z',
      }),
      /end must be later than start/
    );
  });

  it('rejects a start alone that would land after the stored end', async () => {
    const { client, mockDAVClient } = mockClient(UTC_EVENT);
    await assert.rejects(
      () => client.updateCalendarEvent('utc@fm', { start: '2026-03-20T11:00:00Z' }),
      /end must be later than start/
    );
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
  });

  it('rejects an end alone that would land before the stored start', async () => {
    const { client } = mockClient(UTC_EVENT);
    await assert.rejects(
      () => client.updateCalendarEvent('utc@fm', { end: '2026-03-20T07:00:00Z' }),
      /end must be later than start/
    );
  });

  // The side left alone is rewritten as the same instant on the configured clock (#257), so the
  // pair stays one form.
  it('moves a UTC event to the configured zone when only its start is passed', async () => {
    const { client, mockDAVClient } = mockClient(UTC_EVENT);
    await client.updateCalendarEvent('utc@fm', { start: '2026-03-20T09:00:00' });
    const written = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(written.includes('DTSTART;TZID=UTC:20260320T090000'), written);
    assert.ok(written.includes('DTEND;TZID=UTC:20260320T093000'), written);
  });

  it('moves a UTC event to the configured zone when only its end is passed', async () => {
    const { client, mockDAVClient } = mockClient(UTC_EVENT);
    await client.updateCalendarEvent('utc@fm', { end: '2026-03-20T09:45:00' });
    const written = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(written.includes('DTSTART;TZID=UTC:20260320T083000'), written);
    assert.ok(written.includes('DTEND;TZID=UTC:20260320T094500'), written);
  });

  it('rejects a UTC start against a stored floating end, naming the pair that resolves it', async () => {
    const { client } = mockClient(FLOATING_EVENT);
    await assert.rejects(
      () => client.updateCalendarEvent('flt@fm', { start: '2026-03-20T08:00:00Z' }),
      /same date\/time form.*Pass start and end together, both date-only \(2026-03-20\) or both with no Z or offset \(2026-03-20T09:30:00\) and with timeZone, which writes the event in that zone\.$/s
    );
    // That advice taken: the event moves to the zone named.
    const { client: retry, mockDAVClient } = mockClient(FLOATING_EVENT);
    await retry.updateCalendarEvent('flt@fm', { start: '2026-03-20T09:00:00', end: '2026-03-20T10:00:00', timeZone: 'Europe/Rome' });
    const written = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(
      written.includes('DTSTART;TZID=Europe/Rome:20260320T090000') && written.includes('DTEND;TZID=Europe/Rome:20260320T100000'),
      written,
    );
  });

  it('rejects a UTC end against a stored floating start', async () => {
    const { client } = mockClient(FLOATING_EVENT);
    await assert.rejects(
      () => client.updateCalendarEvent('flt@fm', { end: '2026-03-20T10:00:00Z' }),
      /same date\/time form/
    );
  });

  it('stores a UTC start as the clock of the event\'s own zone (#257)', async () => {
    const { client, mockDAVClient } = mockClient(ZONED_EVENT);
    await client.updateCalendarEvent('tz@fm', { start: '2026-03-20T07:00:00Z' });
    const written = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(written.includes('DTSTART;TZID=Europe/Rome:20260320T080000'), written);
  });

  it('rejects a date-only start against a stored datetime end', async () => {
    const { client } = mockClient(UTC_EVENT);
    await assert.rejects(
      () => client.updateCalendarEvent('utc@fm', { start: '2026-03-19' }),
      /same date\/time form/
    );
  });

  it('rejects a datetime end against a stored date-only start', async () => {
    const { client } = mockClient(ALLDAY_EVENT);
    await assert.rejects(
      () => client.updateCalendarEvent('day@fm', { end: '2026-03-25T09:00:00Z' }),
      /same date\/time form/
    );
  });

  it('rejects a date-only start that would land on or after the stored date-only end', async () => {
    const { client } = mockClient(ALLDAY_EVENT);
    await assert.rejects(
      () => client.updateCalendarEvent('day@fm', { start: '2026-03-25' }),
      /end is the day after the last day/
    );
  });

  it('throws InvalidInputError so the index maps it to InvalidParams', async () => {
    for (const fields of [
      { start: '2026-03-19' },
      { start: '2026-03-20T11:00:00Z' },
    ]) {
      const { client } = mockClient(UTC_EVENT);
      await assert.rejects(
        () => client.updateCalendarEvent('utc@fm', fields),
        (err: Error) => {
          assert.equal(err.name, 'InvalidInputError');
          return true;
        }
      );
    }
  });

  it('accepts a start alone that stays before the stored end (same frame)', async () => {
    const { client, mockDAVClient } = mockClient(UTC_EVENT);
    await client.updateCalendarEvent('utc@fm', { start: '2026-03-20T09:00:00Z' });
    const written = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(written.includes('DTSTART;TZID=UTC:20260320T090000'), written);
    assert.ok(written.includes('DTEND;TZID=UTC:20260320T093000'), written);
  });

  it('accepts an end alone that stays after the stored start (same frame)', async () => {
    const { client, mockDAVClient } = mockClient(FLOATING_EVENT);
    await client.updateCalendarEvent('flt@fm', { end: '2026-03-20T10:30:00' });
    const written = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(written.includes('DTEND:20260320T103000'));
  });

  it('accepts a date-only start alone that stays before the stored date-only end', async () => {
    const { client, mockDAVClient } = mockClient(ALLDAY_EVENT);
    await client.updateCalendarEvent('day@fm', { start: '2026-03-22' });
    const written = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(written.includes('DTSTART;VALUE=DATE:20260322'));
    assert.ok(written.includes('DTEND;VALUE=DATE:20260325'));
  });

  it('accepts a floating start on a TZID-bearing event, keeping the stored timezone', async () => {
    const { client, mockDAVClient } = mockClient(ZONED_EVENT);
    await inConfiguredZone('Europe/Rome', () => client.updateCalendarEvent('tz@fm', { start: '2026-03-20T09:00:00' }));
    const written = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(written.includes('DTSTART;TZID=Europe/Rome:20260320T090000'));
    assert.ok(written.includes('DTEND;TZID=Europe/Rome:20260320T093000'));
  });

  it('accepts a floating end on a TZID-bearing event, keeping the stored timezone', async () => {
    const { client, mockDAVClient } = mockClient(ZONED_EVENT);
    await inConfiguredZone('Europe/Rome', () => client.updateCalendarEvent('tz@fm', { end: '2026-03-20T11:00:00' }));
    const written = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(written.includes('DTEND;TZID=Europe/Rome:20260320T110000'));
  });

  it('rejects a floating start that would land after the stored end in the same timezone', async () => {
    const { client } = mockClient(ZONED_EVENT);
    await assert.rejects(
      () => inConfiguredZone('Europe/Rome', () => client.updateCalendarEvent('tz@fm', { start: '2026-03-20T10:00:00' })),
      /end must be later than start/
    );
  });

  // ---- a cross-zone pair is ordered on INSTANTS, never on wall clocks (#140) ----
  //
  // Two TZID-bearing values in different zones are a legal RFC 5545 shape, and the ordering
  // check used to stand down on them entirely, so a pair that ends before it starts was
  // written. It is checked now, and the two tests below disagree with a wall-clock reading in
  // OPPOSITE directions: one passes though its wall clocks read backwards, the other is
  // refused though its wall clocks read forwards. Neither can be satisfied by comparing text.
  //
  // Reachable on update and not on create, because create takes one `timeZone` for both ends.
  // The route is a stored two-zone event - written by another client - whose start the caller
  // moves; the new value is stored in the stored start's own zone (#257). Each test reads its
  // input on that zone's clock, so the clock written is the clock passed.

  it('accepts a cross-timezone flight whose instants run forward though its wall clocks read backwards', async () => {
    // Departs Europe/Rome 11:00 (10:00 UTC in March), lands America/New_York 08:30
    // (12:30 UTC, EDT). A four-and-a-half hour flight: the text says 11:00 then 08:30, the
    // instants say otherwise, and the instants are what an event's length is made of.
    const flight = stored(
      'fly@fm',
      'DTSTART;TZID=Europe/Rome:20260320T100000',
      'DTEND;TZID=America/New_York:20260320T083000'
    );
    const { client, mockDAVClient } = mockClient(flight);
    await inConfiguredZone('Europe/Rome', () => client.updateCalendarEvent('fly@fm', { start: '2026-03-20T11:00:00' }));
    const written = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(written.includes('DTSTART;TZID=Europe/Rome:20260320T110000'));
  });

  it('rejects a cross-timezone pair whose instants run backwards though its wall clocks read forwards', async () => {
    // The same two zones, the other way round. New_York 07:00 is 11:00 UTC; the stored Rome
    // 08:00 end is 07:00 UTC, four hours EARLIER. The text reads 07:00 then 08:00, so a
    // string comparison calls this forward and writes an event that ends before it begins.
    const backwards = stored(
      'back@fm',
      'DTSTART;TZID=America/New_York:20260320T060000',
      'DTEND;TZID=Europe/Rome:20260320T080000'
    );
    const { client, mockDAVClient } = mockClient(backwards);
    await assert.rejects(
      () => inConfiguredZone('America/New_York', () => client.updateCalendarEvent('back@fm', { start: '2026-03-20T07:00:00' })),
      /end must be later than start — /
    );
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
  });

  it('refuses a cross-timezone pair that lands on the same instant, like any other zero-length event', async () => {
    // New_York 08:00 IS Rome 13:00 on this date. RFC 5545 §3.8.2.2 wants DTEND strictly
    // later, and the cross-zone path must not quietly relax that into "not earlier".
    const sameInstant = stored(
      'same@fm',
      'DTSTART;TZID=America/New_York:20260320T060000',
      'DTEND;TZID=Europe/Rome:20260320T130000'
    );
    const { client, mockDAVClient } = mockClient(sameInstant);
    await assert.rejects(
      () => inConfiguredZone('America/New_York', () => client.updateCalendarEvent('same@fm', { start: '2026-03-20T08:00:00' })),
      /end must be later than start/
    );
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
  });

  // THE ONE REMAINING STAND-DOWN, and it is an inability rather than a choice. A vendor TZID
  // names no zone ICU can resolve, so that side cannot be placed on a scale, and refusing
  // would reject a record this account already holds. Only a stored side can carry one: a value
  // written into such a zone cannot be converted at all, so it is refused (#257).
  it('stands down when the stored end names a zone this server cannot resolve', async () => {
    const { client, mockDAVClient } = mockClient(stored(
      'vendor@fm',
      'DTSTART;TZID=America/New_York:20260320T060000',
      'DTEND;TZID=AUS Eastern Standard Time:20260320T080000',
    ));
    await client.updateCalendarEvent('vendor@fm', { start: '2026-03-20T11:00:00' });
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 1);
  });

  it('does not widen the resolvable zone\'s own span to cover a vendor TZID standing down beside it (#166)', async () => {
    // Europe/Rome sits on the earlier endpoint (DTSTART) and the vendor TZID on the later one
    // (DTEND), five wall-clock days after it. Five days clears any real-world UTC offset (a
    // zone runs from -12:00 to +14:00): if collectZoneInstants ever stopped filtering on
    // isUsableTimezone, the vendor's wall clock would resolve through resolveCalendarInstantMs
    // anyway, landing within +-14 hours of its own reading, which is still comfortably later
    // than DTSTART's Rome instant. Either way, TZUNTIL would move off the pinned value below.
    const vendorBeside = stored(
      'vendor-span@fm',
      'DTSTART;TZID=Europe/Rome:20260320T060000',
      'DTEND;TZID=AUS Eastern Standard Time:20260325T080000',
    );
    const { client, mockDAVClient } = mockClient(vendorBeside);
    await inConfiguredZone('Europe/Rome', () => client.updateCalendarEvent('vendor-span@fm', { start: '2026-03-20T07:00:00' }));
    const written = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    const blocks = [...written.matchAll(/BEGIN:VTIMEZONE[\s\S]*?END:VTIMEZONE/g)].map(m => m[0]);
    assert.equal(blocks.length, 1, written);
    assert.ok(blocks[0].includes('TZID:Europe/Rome'), written);
    assert.ok(blocks[0].includes('TZUNTIL:20260320T060000Z'), written);
  });

  it('refuses a cross-zone update when the stored side of the pair holds a value naming no instant', async () => {
    // Both zones resolve; the stored END's value does not parse as a date at all, which a
    // third-party client is free to have written. validateDateConsistency still stands down on
    // ordering here (nothing to order on), but regenerateVTimezones computes ONE combined span
    // shared by every referenced zone (#166) — silently dropping this endpoint would corrupt the
    // shared span used for the OTHER, genuinely resolvable zone too, so this refuses instead.
    const garbageEnd = stored(
      'garbage@fm',
      'DTSTART;TZID=America/New_York:20260320T060000',
      'DTEND;TZID=Europe/Rome:whenever',
    );
    const { client, mockDAVClient } = mockClient(garbageEnd);
    await assert.rejects(
      () => client.updateCalendarEvent('garbage@fm', { start: '2026-03-20T07:00:00' }),
      /Cannot place end in time in its time zone\./,
    );
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
  });

  it('accepts a start change on a DURATION-based event with no stored DTEND', async () => {
    const durationEvent = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:dur3@fm',
      'DTSTART:20260320T083000Z',
      'DURATION:PT1H',
      'SUMMARY:Duration Event',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const { client, mockDAVClient } = mockClient(durationEvent);
    await client.updateCalendarEvent('dur3@fm', { start: '2026-03-25T08:30:00Z' });
    const written = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(written.includes('DTSTART;TZID=UTC:20260325T083000'), written);
    assert.ok(written.includes('DURATION:PT1H'));
  });

  // A zoneless value with no timeZone is read in the configured zone, except on an event whose
  // stored start is itself floating.
  describe('a zoneless start/end with no timeZone and no stored TZID', () => {
    beforeEach(() => setDefaultTimezone('America/New_York'));

    it('stays floating on an event whose stored start is floating', async () => {
      const { client, mockDAVClient } = mockClient(FLOATING_EVENT);
      await client.updateCalendarEvent('flt@fm', { start: '2026-03-21T08:30:00', end: '2026-03-21T09:30:00' });
      const data = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
      assert.ok(data.includes('\r\nDTSTART:20260321T083000\r\n'), data);
      assert.ok(data.includes('\r\nDTEND:20260321T093000\r\n'), data);
    });

    for (const [label, ical, uid] of [
      ['UTC', UTC_EVENT, 'utc@fm'],
      ['date-only', stored('day@fm', 'DTSTART;VALUE=DATE:20260320', 'DTEND;VALUE=DATE:20260321'), 'day@fm'],
    ] as const) {
      it(`is written in the configured zone, never floating, on a ${label} event`, async () => {
        const { client, mockDAVClient } = mockClient(ical);
        const result = await client.updateCalendarEvent(uid, { start: '2026-03-21T08:30:00', end: '2026-03-21T09:30:00' });
        const data = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
        assert.ok(data.includes('DTSTART;TZID=America/New_York:20260321T083000'), data);
        assert.ok(data.includes('DTEND;TZID=America/New_York:20260321T093000'), data);
        assert.deepEqual(result.start, { kind: 'zoned', zone: 'America/New_York', time: '2026-03-21T08:30:00' });
      });
    }
  });

  it('refuses a non-string title by its type, as create does', async () => {
    const { client, mockDAVClient } = mockClient(UTC_EVENT);
    await assert.rejects(
      () => client.updateCalendarEvent('utc@fm', { title: 5 as unknown as string }),
      /title must be a string; received number/,
    );
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
  });

  it('trims surrounding whitespace from a date-only or datetime start and end, as create does', async () => {
    const allDay = mockClient(stored('pad1@fm', 'DTSTART;VALUE=DATE:20260320', 'DTEND;VALUE=DATE:20260321'));
    await allDay.client.updateCalendarEvent('pad1@fm', { start: ' 2026-04-10 ', end: '  2026-04-11 ' });
    const allDayData = callArguments(allDay.mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(allDayData.includes('DTSTART;VALUE=DATE:20260410'), allDayData);
    assert.ok(allDayData.includes('DTEND;VALUE=DATE:20260411'), allDayData);

    const timed = mockClient(UTC_EVENT);
    await timed.client.updateCalendarEvent('utc@fm', { start: ' 2026-03-20T07:00:00Z ', end: ' 2026-03-20T08:00:00Z' });
    const timedData = callArguments(timed.mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(timedData.includes('DTSTART;TZID=UTC:20260320T070000'), timedData);
    assert.ok(timedData.includes('DTEND;TZID=UTC:20260320T080000'), timedData);
  });

  it('accepts a start change on an event with neither DTEND nor DURATION', async () => {
    const { client, mockDAVClient } = mockClient(stored('bare@fm', 'DTSTART:20260410T090000Z'));
    await client.updateCalendarEvent('bare@fm', { start: '2026-04-11T09:00:00Z' });
    assert.ok(callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data.includes('DTSTART;TZID=UTC:20260411T090000'));
  });

  it('refuses a date-only start beside a stored length that has a time part', async () => {
    const { client, mockDAVClient } = mockClient(stored('dur4@fm', 'DTSTART:20260410T090000Z', 'DURATION:PT1H'));
    await assert.rejects(
      () => client.updateCalendarEvent('dur4@fm', { start: '2026-04-10' }),
      (err: Error) => {
        assert.equal(err.name, 'InvalidInputError');
        assert.match(err.message, /start "2026-04-10" is a date-only \(all-day\) value but the stored length "PT1H" has a time part/);
        assert.match(err.message, /Pass start with a time, or pass end as well, which replaces the length\.$/);
        return true;
      },
    );
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
  });

  it('accepts a date-only start beside a day-only DURATION, and a date-only start with a new end', async () => {
    const days = mockClient(stored('dur5@fm', 'DTSTART;VALUE=DATE:20260410', 'DURATION:P1D'));
    await days.client.updateCalendarEvent('dur5@fm', { start: '2026-04-12' });
    assert.ok(callArguments(days.mockDAVClient.updateCalendarObject)[0].calendarObject.data.includes('DURATION:P1D'));

    const withEnd = mockClient(stored('dur6@fm', 'DTSTART:20260410T090000Z', 'DURATION:PT1H'));
    await withEnd.client.updateCalendarEvent('dur6@fm', { start: '2026-04-10', end: '2026-04-11' });
    assert.ok(!callArguments(withEnd.mockDAVClient.updateCalendarObject)[0].calendarObject.data.includes('DURATION'));
  });

  it('does not block a non-time edit on an event whose stored dates are already inconsistent', async () => {
    // The check exists to stop us WRITING a broken pair, not to hold a title
    // edit hostage to an inconsistency a third-party client left behind.
    const broken = stored('bad@fm', 'DTSTART:20260320T093000', 'DTEND:20260320T093000Z');
    const { client, mockDAVClient } = mockClient(broken);
    await client.updateCalendarEvent('bad@fm', { title: 'Renamed' });
    const written = callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(written.includes('SUMMARY:Renamed'));
  });
});
