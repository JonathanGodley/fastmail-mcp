import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { buildEtcGmtZoneNote, presentCalendarEvent } from './caldav-event-display.js';
import { parseCalendarObject } from './caldav-event-parse.js';
import { describeCreateCalendarEventResult, describeUpdateCalendarEventResult } from './caldav-write-text.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { toolJson, isUsableTimezone } from './coerce.js';
import { formatCalendarEventList } from './response-formatters.js';
import {
  FIXTURE_ETAG, type FetchObjectsParams, type UpdateObjectParams,
} from './testing/caldav-client-helpers.js';

// The emit matrix for `timeZone`/`endTimeZone` (#139) — see the field comments on
// `CalendarEvent` in src/caldav-types.ts and the "Calendar times: a name, never an offset"
// section of docs/conventions.md for the rule these tests hold to. `configuredZone` is passed
// directly rather than through `setDefaultTimezone`, so these are deterministic regardless of
// the test host's own zone.
describe('timeZone / endTimeZone (#139)', () => {
  // NOT this test host's own zone (Australia/Sydney) — every fixture below passes CONFIGURED
  // straight to parseCalendarObject as an explicit option, but a regression that silently
  // ignored that option and fell back to resolveUsableTimezone(undefined) (the host zone)
  // would still pass every omit-when-same assertion here if CONFIGURED happened to equal the
  // host zone, exactly the unfalsifiable-pin trap the end-to-end wiring test in
  // caldav-client-list-edges.test.ts documents.
  const CONFIGURED = 'Europe/London';

  it('emits timeZone with the name when the TZID differs from the configured zone', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:diff@fm',
      'DTSTART;TZID=Pacific/Auckland:20260320T083000',
      'DTEND;TZID=Pacific/Auckland:20260320T093000',
      'SUMMARY:NZ meeting',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const event = parseCalendarObject({ data, url: '' }, { configuredZone: CONFIGURED });
    assert.equal(event.timeZone, 'Pacific/Auckland');
  });

  it('omits timeZone when the TZID matches the configured zone, including a different case', () => {
    const exact = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:same@fm',
      'DTSTART;TZID=Europe/London:20260320T083000',
      'SUMMARY:Standup',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    assert.equal(parseCalendarObject({ data: exact, url: '' }, { configuredZone: CONFIGURED }).timeZone, undefined);

    const differentCase = exact.replace('TZID=Europe/London', 'TZID=europe/london');
    assert.equal(
      parseCalendarObject({ data: differentCase, url: '' }, { configuredZone: CONFIGURED }).timeZone,
      undefined,
    );
  });

  it('emits timeZone: null for a genuinely floating start (no TZID, no Z)', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:floating@fm',
      'DTSTART:20260320T083000',
      'SUMMARY:Floating',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const event = parseCalendarObject({ data, url: '' }, { configuredZone: CONFIGURED });
    assert.equal(event.timeZone, null);
  });

  it('omits timeZone for a Z-designated instant', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:utc@fm',
      'DTSTART:20260320T083000Z',
      'SUMMARY:UTC',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const event = parseCalendarObject({ data, url: '' }, { configuredZone: CONFIGURED });
    assert.equal(event.timeZone, undefined);
  });

  it('omits timeZone and endTimeZone for a Z-designated value that also carries a TZID', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:utc-tzid@fm',
      'DTSTART;TZID=Pacific/Auckland:20260320T083000Z',
      'DTEND;TZID=Asia/Tokyo:20260320T093000Z',
      'SUMMARY:Malformed',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const event = parseCalendarObject({ data, url: '' }, { configuredZone: CONFIGURED });
    assert.match(event.start ?? '', /Z$/, 'start keeps its Z');
    assert.equal(event.timeZone, undefined, 'a Z start never carries timeZone');
    assert.equal(event.endTimeZone, undefined, 'a Z end never carries endTimeZone');
  });

  it('treats only a TRAILING Z as the UTC designator on a TZID line', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:mid-z@fm',
      'DTSTART;TZID=Pacific/Auckland:20260320TZ083000',
      'SUMMARY:Malformed',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const event = parseCalendarObject({ data, url: '' }, { configuredZone: CONFIGURED });
    assert.equal(event.timeZone, 'Pacific/Auckland');
  });

  it('omits timeZone for a date-only (all-day) value', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:allday@fm',
      'DTSTART;VALUE=DATE:20260320',
      'SUMMARY:All day',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const event = parseCalendarObject({ data, url: '' }, { configuredZone: CONFIGURED });
    assert.equal(event.timeZone, undefined);
  });

  it('emits endTimeZone only when end is in a different TZID from start', () => {
    const flight = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:flight@fm',
      'DTSTART;TZID=Europe/London:20260320T083000',
      'DTEND;TZID=Pacific/Auckland:20260320T113000',
      'SUMMARY:Flight to Auckland',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const flightEvent = parseCalendarObject({ data: flight, url: '' }, { configuredZone: CONFIGURED });
    assert.equal(flightEvent.timeZone, undefined, 'start matches the configured zone');
    assert.equal(flightEvent.endTimeZone, 'Pacific/Auckland');

    const sameZonePair = flight.replace('DTEND;TZID=Pacific/Auckland', 'DTEND;TZID=Europe/London');
    const sameZoneEvent = parseCalendarObject({ data: sameZonePair, url: '' }, { configuredZone: CONFIGURED });
    assert.equal(sameZoneEvent.endTimeZone, undefined);
  });

  it('omits endTimeZone when end was computed from DURATION rather than a stored DTEND', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:dur@fm',
      'DTSTART;TZID=Pacific/Auckland:20260320T083000',
      'DURATION:PT1H',
      'SUMMARY:Duration event',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const event = parseCalendarObject({ data, url: '' }, { configuredZone: CONFIGURED });
    // start's own zone still comes through...
    assert.equal(event.timeZone, 'Pacific/Auckland');
    // ...and end was computed from start, so there is no independent end zone to report.
    assert.equal(event.endTimeZone, undefined);
  });

  it('omits endTimeZone on the DURATION path even when a malformed, empty-valued DTEND line is present', () => {
    // A VEVENT this malformed shouldn't exist, but `!rawEnd && rawStart` takes the DURATION
    // branch for it anyway (parseICalValue reads the empty value as falsy) — and
    // describeDateProperty classifies an empty value carrying a TZID parameter as `zoned`
    // regardless of the value being unused, so calling the shared end-classifier on this raw
    // line would report a zone (Europe/Paris) that never contributed to the computed `end`.
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:durMalformed@fm',
      'DTSTART;TZID=Pacific/Auckland:20260320T083000',
      'DURATION:PT1H',
      'DTEND;TZID=Europe/Paris:',
      'SUMMARY:Malformed duration + empty DTEND',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const event = parseCalendarObject({ data, url: '' }, { configuredZone: CONFIGURED });
    assert.equal(event.timeZone, 'Pacific/Auckland');
    assert.equal(event.endTimeZone, undefined, 'the unused DTEND TZID must not leak into endTimeZone');
  });

  it('unquotes a quoted TZID value', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:quoted@fm',
      'DTSTART;TZID="Pacific/Auckland":20260320T083000',
      'SUMMARY:Quoted TZID',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const event = parseCalendarObject({ data, url: '' }, { configuredZone: CONFIGURED });
    assert.equal(event.timeZone, 'Pacific/Auckland');
  });

  // #102: this is describeDateProperty's `storedTzid.replace(/^"|"$/g, '')` unquote path,
  // pinned a second way (a different zone name) so the property is not resting on one fixture.
  it('classifies a quoted TZID as zoned with the tzid unquoted', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:quoted2@fm',
      'DTSTART;TZID="Europe/Paris":20260401T090000',
      'SUMMARY:Quoted TZID 2',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const event = parseCalendarObject({ data, url: '' }, { configuredZone: CONFIGURED });
    assert.equal(event.timeZone, 'Europe/Paris');
  });

  it('treats a leading-slash TZID (RFC 5545 §3.2.19) as the same zone, but emits it unstripped when different', () => {
    // libical strips exactly one leading '/' before comparing, so this matches the platform.
    // The simple '/Zone/Name' form is a globally-registered alias for the plain IANA name.
    const matching = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:slashMatch@fm',
      'DTSTART;TZID=/Europe/London:20260320T083000',
      'SUMMARY:Slash-prefixed, same zone',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    assert.equal(parseCalendarObject({ data: matching, url: '' }, { configuredZone: CONFIGURED }).timeZone, undefined);

    const differing = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:slashDiff@fm',
      'DTSTART;TZID=/Pacific/Auckland:20260320T083000',
      'SUMMARY:Slash-prefixed, different zone',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const event = parseCalendarObject({ data: differing, url: '' }, { configuredZone: CONFIGURED });
    // Emitted with the stored spelling, slash and all — comparison is normalized, the value
    // reported to the caller is not.
    assert.equal(event.timeZone, '/Pacific/Auckland');

    // A vendor-registered form keeps comparing unequal even after stripping one slash, which
    // is the safe direction: an extra field, never a false "same zone" claim.
    const vendorPrefixed = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:vendor@fm',
      'DTSTART;TZID=/vendor.example/20050126_1/Australia/Sydney:20260320T083000',
      'SUMMARY:Vendor-prefixed',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const vendorEvent = parseCalendarObject({ data: vendorPrefixed, url: '' }, { configuredZone: CONFIGURED });
    assert.equal(vendorEvent.timeZone, '/vendor.example/20050126_1/Australia/Sydney');
  });

  it('compares trimmed but emits the trimmed form, so a padded differing TZID still names a resolvable zone', () => {
    // isUsableTimezone("Australia/Sydney ") is false — an untrimmed emit here would poison
    // both the field itself and anything downstream that resolves it (sortEventsByStart).
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:padded@fm',
      'DTSTART;TZID=Pacific/Auckland :20260320T083000',
      'SUMMARY:Padded TZID',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const event = parseCalendarObject({ data, url: '' }, { configuredZone: CONFIGURED });
    assert.equal(event.timeZone, 'Pacific/Auckland');
    assert.equal(isUsableTimezone(event.timeZone!), true);
  });

  it('passes a non-IANA (Windows) TZID through verbatim, neither rejecting nor resolving it', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:windows@fm',
      'DTSTART;TZID=AUS Eastern Standard Time:20260320T083000',
      'SUMMARY:Third-party invite',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const event = parseCalendarObject({ data, url: '' }, { configuredZone: CONFIGURED });
    assert.equal(event.timeZone, 'AUS Eastern Standard Time');
  });

  it('compares endTimeZone against the configured zone when start is absent entirely', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:noStart@fm',
      'DTEND;TZID=Pacific/Auckland:20260320T093000',
      'SUMMARY:No DTSTART',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const event = parseCalendarObject({ data, url: '' }, { configuredZone: CONFIGURED });
    assert.equal(event.timeZone, undefined);
    assert.equal(event.endTimeZone, 'Pacific/Auckland');
  });

  it('survives the toolJson (get_calendar_event) and formatCalendarEventList (list_calendar_events) serialisation seams', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:floating@fm',
      'DTSTART:20260320T083000',
      'SUMMARY:Floating',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const event = presentCalendarEvent(parseCalendarObject({ data, url: '' }, { configuredZone: CONFIGURED }), CONFIGURED);

    const single = JSON.parse(toolJson(event));
    assert.equal(single.floating, true);
    assert.equal('timeZone' in single, false);

    // formatCalendarEventList: summary line followed by a JSON array of items.
    const rendered = formatCalendarEventList({ events: [event], total: 1 });
    const jsonLine = rendered.split('\n')[1];
    const parsed = JSON.parse(jsonLine);
    assert.equal(parsed[0].floating, true);
    assert.equal('timeZone' in parsed[0], false);
  });
});

describe('an Etc/GMT zone is shown with its real UTC offset', () => {
  it('create and update confirmations append the offset', () => {
    assert.equal(
      describeCreateCalendarEventResult({
        eventId: 'e1',
        start: { kind: 'zoned', zone: 'Etc/GMT+10', time: 'S' },
        end: { kind: 'zoned', zone: 'Etc/GMT+10', time: 'E' },
      }),
      ' Start S (written in zone "Etc/GMT+10" (UTC-10:00; the Etc/GMT sign is inverted)); '
        + 'end E (written in zone "Etc/GMT+10" (UTC-10:00; the Etc/GMT sign is inverted)).',
    );
    assert.equal(
      describeUpdateCalendarEventResult({ eventId: 'e1', start: { kind: 'zoned', zone: 'Etc/GMT-5', time: 'S' } }),
      '. Start S (written in zone "Etc/GMT-5" (UTC+05:00; the Etc/GMT sign is inverted)).',
    );
  });

  it('a start/end refusal naming the zone appends the offset', async () => {
    const data = [
      'BEGIN:VCALENDAR', 'BEGIN:VEVENT', 'UID:etc@fm',
      'DTSTART;TZID=Etc/GMT+10:20260320T083000', 'DTEND;TZID=Etc/GMT+10:20260320T093000',
      'END:VEVENT', 'END:VCALENDAR',
    ].join('\r\n');
    const client = new CalDAVCalendarClient({ username: 'test@example.com', password: 'test' });
    (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => [{ data, url: '/cal/personal/e.ics', etag: FIXTURE_ETAG }]),
      updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 200 })),
    });
    await assert.rejects(
      () => client.updateCalendarEvent('etc@fm', { end: '2026-03-20' }),
      /is a date-time in time zone "Etc\/GMT\+10" \(UTC-10:00; the Etc\/GMT sign is inverted\)/,
    );
  });

  it('a read carries a trailing note for each Etc/GMT zone its events name, and none otherwise', () => {
    assert.equal(
      buildEtcGmtZoneNote([
        { id: 'a', url: '', title: 'A', native: { timeZone: 'Etc/GMT+10', start: '2026-04-01T09:00:00', end: '2026-04-01T20:00:00', endTimeZone: 'Etc/GMT-5' } },
        { id: 'b', url: '', title: 'B', native: { timeZone: 'Etc/GMT+10', end: '2026-04-01T09:00:00' } },
      ]),
      '\n\nNote: Etc/GMT+10 is UTC-10:00 and Etc/GMT-5 is UTC+05:00; an Etc/GMT name carries the POSIX sign, the inverse of the offset.',
    );
    assert.equal(buildEtcGmtZoneNote([{ id: 'c', url: '', title: 'C', native: { timeZone: 'Pacific/Auckland', start: '2026-04-01T09:00:00' } }]), '');
  });
});
