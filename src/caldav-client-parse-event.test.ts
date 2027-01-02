import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { parseCalendarObject, parseCalendarObjects } from './caldav-event-parse.js';
import { extractVEvent, normalizeMasterVEventFirst } from './ical-components.js';
import { toICalUTC } from './ical-dates.js';
import { parseICalValue, parseAllICalProperties, hasICalProperty } from './ical-properties.js';
import { escapeICalText } from './ical-text.js';
import { foldICalLine } from './ical-fold.js';

describe('parseCalendarObject', () => {
  it('parses a full calendar object with VTIMEZONE + VEVENT', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'VERSION:2.0',
      'BEGIN:VTIMEZONE',
      'TZID:Europe/Rome',
      'BEGIN:STANDARD',
      'DTSTART:19701025T030000',
      'RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU',
      'TZOFFSETFROM:+0200',
      'TZOFFSETTO:+0100',
      'END:STANDARD',
      'BEGIN:DAYLIGHT',
      'DTSTART:19700329T020000',
      'RRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=-1SU',
      'TZOFFSETFROM:+0100',
      'TZOFFSETTO:+0200',
      'END:DAYLIGHT',
      'END:VTIMEZONE',
      'BEGIN:VEVENT',
      'UID:abc123@fastmail',
      'DTSTART;TZID=Europe/Rome:20260320T083000',
      'DTEND;TZID=Europe/Rome:20260320T093000',
      'SUMMARY:Morning Meeting',
      'DESCRIPTION:Discuss project\\nSecond line',
      'LOCATION:Room A\\, Building 1',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');

    const event = parseCalendarObject({ data, url: 'https://caldav.example.com/cal/abc.ics' });

    assert.equal(event.id, 'abc123@fastmail');
    assert.equal(event.url, 'https://caldav.example.com/cal/abc.ics');
    assert.equal(event.title, 'Morning Meeting');
    assert.equal(event.description, 'Discuss project\nSecond line');
    assert.equal(event.location, 'Room A, Building 1');
    // Should get the VEVENT DTSTART, not the VTIMEZONE one
    assert.equal(event.start, '2026-03-20T08:30:00');
    assert.equal(event.end, '2026-03-20T09:30:00');
  });

  it('parses an all-day event', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:allday1@fastmail',
      'DTSTART;VALUE=DATE:20260324',
      'DTEND;VALUE=DATE:20260325',
      'SUMMARY:All Day Event',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');

    const event = parseCalendarObject({ data, url: '' });
    assert.equal(event.start, '2026-03-24');
    assert.equal(event.end, '2026-03-25');
    assert.equal(event.title, 'All Day Event');
  });

  it('parses a UTC event', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:utc1@fastmail',
      'DTSTART:20260320T083000Z',
      'DTEND:20260320T093000Z',
      'SUMMARY:UTC Event',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');

    const event = parseCalendarObject({ data, url: '' });
    assert.equal(event.start, '2026-03-20T08:30:00Z');
    assert.equal(event.end, '2026-03-20T09:30:00Z');
  });

  it('defaults title to Untitled when SUMMARY is missing', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:notitle@fastmail',
      'DTSTART:20260320T083000Z',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');

    const event = parseCalendarObject({ data, url: '' });
    assert.equal(event.title, 'Untitled');
  });

  it('handles missing optional fields', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:minimal@fastmail',
      'DTSTART:20260320T083000Z',
      'SUMMARY:Minimal',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');

    const event = parseCalendarObject({ data, url: '' });
    assert.equal(event.description, undefined);
    assert.equal(event.location, undefined);
    assert.equal(event.end, undefined);
  });
});

describe('iCal create/parse round-trip', () => {
  it('round-trips special characters through create and parse', () => {
    const title = 'Meeting; discuss, plan';
    const description = 'Line one\nLine two\nPath\\to\\file; note, important';
    const location = 'Room A, Building 1; Floor 2';

    const uid = 'test-roundtrip@fastmail-mcp';
    const now = '20260407T000000Z';
    const ical = [
      'BEGIN:VCALENDAR',
      'VERSION:2.0',
      'PRODID:-//fastmail-mcp//CalDAV//EN',
      'BEGIN:VEVENT',
      `UID:${uid}`,
      `DTSTAMP:${now}`,
      `DTSTART:${toICalUTC('2026-04-07T18:45:00+10:00')}`,
      `DTEND:${toICalUTC('2026-04-07T20:00:00+10:00')}`,
      foldICalLine(`SUMMARY:${escapeICalText(title)}`),
      foldICalLine(`DESCRIPTION:${escapeICalText(description)}`),
      foldICalLine(`LOCATION:${escapeICalText(location)}`),
      'END:VEVENT',
      'END:VCALENDAR',
    ].filter(Boolean).join('\r\n');

    const event = parseCalendarObject({ data: ical, url: 'https://example.com/cal/test.ics' });
    assert.equal(event.title, title);
    assert.equal(event.description, description);
    assert.equal(event.location, location);
    assert.equal(event.start, '2026-04-07T08:45:00Z');
    assert.equal(event.end, '2026-04-07T10:00:00Z');
  });
});

describe('parseCalendarObject with participants', () => {
  it('parses ATTENDEE and ORGANIZER', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:evt@fm',
      'DTSTART:20260401T100000Z',
      'SUMMARY:Meeting',
      'ORGANIZER;CN=Boss:mailto:boss@example.com',
      'ATTENDEE;CN=Alice;PARTSTAT=ACCEPTED;ROLE=REQ-PARTICIPANT:mailto:alice@example.com',
      'ATTENDEE;CN=Bob;PARTSTAT=TENTATIVE:mailto:bob@example.com',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');

    const event = parseCalendarObject({ data, url: '' }, { includeParticipants: true });
    assert.equal(event.organizer?.email, 'boss@example.com');
    assert.equal(event.organizer?.name, 'Boss');
    assert.equal(event.participants?.length, 2);
    assert.equal(event.participants?.[0].email, 'alice@example.com');
    assert.equal(event.participants?.[0].status, 'ACCEPTED');
    assert.equal(event.participants?.[1].email, 'bob@example.com');
  });

  it('omits participants when includeParticipants is false', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:evt@fm',
      'DTSTART:20260401T100000Z',
      'SUMMARY:Meeting',
      'ATTENDEE;CN=Alice:mailto:alice@example.com',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');

    const event = parseCalendarObject({ data, url: '' });
    assert.equal(event.participants, undefined);
    assert.equal(event.organizer, undefined);
  });

  it('computes end from DURATION', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:dur@fm',
      'DTSTART:20260401T100000Z',
      'DURATION:PT2H',
      'SUMMARY:Duration Event',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');

    const event = parseCalendarObject({ data, url: '' });
    assert.equal(event.start, '2026-04-01T10:00:00Z');
    assert.equal(event.end, '2026-04-01T12:00:00Z');
  });

  it('returns minimal event when no VEVENT found', () => {
    const data = 'BEGIN:VCALENDAR\r\nEND:VCALENDAR';
    const event = parseCalendarObject({ data, url: '/test.ics' });
    assert.equal(event.title, 'Untitled');
    assert.equal(event.url, '/test.ics');
  });
});

// Component splitting runs on FOLDED text — RFC 5545 unfolding happens later, per property —
// so the markers that bound a VEVENT have to be line-anchored or the payload can name its own
// boundaries. Calendar content here is authored by anyone who can send an invitation.
describe('VEVENT splitting is line-anchored against folded content', () => {
  // A DESCRIPTION whose folded continuation lines carry the two component markers.
  // Deterministic to construct: libical folds at a fixed octet count, so a description padded
  // to the right length puts the fold exactly there. The property order is the attacker's to
  // choose, so the real SUMMARY and DTSTART sit AFTER them: unanchored, the payload's own text
  // ends the component early and starts a second one, and the real event's properties land in
  // the phantom.
  const FOLDED_TERMINATOR = [
    'BEGIN:VCALENDAR',
    'BEGIN:VEVENT',
    'DESCRIPTION:hello',
    ' END:VEVENT',
    ' BEGIN:VEVENT',
    'UID:real@fm',
    'DTSTART:20260325T080000Z',
    'SUMMARY:Lunch',
    'END:VEVENT',
    'END:VCALENDAR',
  ].join('\r\n');

  it('does not split one component in two at a folded END:VEVENT', () => {
    const events = parseCalendarObjects({ data: FOLDED_TERMINATOR, url: '/u.ics' } as any, { expanded: true });
    assert.equal(events.length, 1, JSON.stringify(events));
    assert.equal(events[0].id, 'real@fm');
    assert.equal(events[0].title, 'Lunch');
    assert.equal(events[0].start, '2026-03-25T08:00:00Z');
    // The markers are description TEXT once the property is unfolded, which is all they ever
    // were.
    assert.equal(events[0].description, 'helloEND:VEVENTBEGIN:VEVENT');
    // The phantom used to arrive as a row of its own — an "Untitled" event with no dates,
    // which the window filter keeps because it has nothing to judge — AND to mark this
    // genuine one-off as recurring, because two blocks "prove" a series.
    assert.equal(events[0].isRecurring, undefined);
  });

  it('reads the whole property when extracting a single VEVENT from folded data', () => {
    const vevent = extractVEvent(FOLDED_TERMINATOR);
    assert.ok(vevent);
    assert.equal(parseICalValue(vevent!, 'SUMMARY'), 'Lunch');
    assert.equal(parseICalValue(vevent!, 'UID'), 'real@fm');
  });

  it('does not open a block at a BEGIN:VEVENT written inside another property', () => {
    // The mirror image: text BEFORE the first real component claiming to start one. In a
    // VTIMEZONE's TZNAME it opens the block ahead of the zone rule's own DTSTART, and that
    // is the DTSTART the parser then reports — the event came back dated 1970 and the window
    // filter dropped it, answering "you are free" for a day that was not.
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VTIMEZONE',
      'TZID:Fake/Zone',
      'BEGIN:STANDARD',
      'TZNAME:xBEGIN:VEVENT',
      'DTSTART:19700101T000000',
      'END:STANDARD',
      'END:VTIMEZONE',
      'BEGIN:VEVENT',
      'UID:real@fm',
      'DTSTART:20260325T080000Z',
      'SUMMARY:Lunch',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const events = parseCalendarObjects({ data, url: '/u.ics' } as any, { expanded: true });
    assert.equal(events.length, 1, JSON.stringify(events));
    assert.equal(events[0].title, 'Lunch');
    assert.equal(events[0].start, '2026-03-25T08:00:00Z');
  });
});

// RFC 5545 knows one line break: CRLF (and a bare LF, tolerated). JavaScript's `/m` anchors
// know three more — U+2028, U+2029 and a lone CR — and none of those three has to be escaped
// inside an iCalendar TEXT value, so all three survive verbatim into a SUMMARY or DESCRIPTION
// the event's author chose. Every one of these payloads is ONE VEVENT by the RFC's reading.
//
// These tests use the code points EXPLICITLY because the fold tests above pass either way:
// a `/m`-anchored parser and a line-based one both handle a folded terminator correctly, so
// nothing already in this file would notice a regression back to `/m`.
describe('non-RFC line terminators inside a value are text, not structure', () => {
  // Written as escapes on purpose: a literal U+2028 or U+2029 in this source is invisible in
  // an editor and indistinguishable from a space in review, which is most of why the class is
  // worth a test at all.
  const TERMINATORS: Array<[string, string]> = [
    ['U+2028 LINE SEPARATOR', '\u2028'],
    ['U+2029 PARAGRAPH SEPARATOR', '\u2029'],
    ['a bare CR', '\r'],
  ];

  // The UID/DTSTART forgery, which is the severe one: this resource is the ATTACKER'S, and
  // the properties smuggled into its SUMMARY name a DIFFERENT record. `delete_calendar_event`
  // and `update_calendar_event` resolve an id through findCalendarObjectByUID, which returns
  // the first object in the ACCOUNT whose UID matches — so a caller told "this id names the
  // series, act on it" destroys a record it never named and mails its attendees a cancellation.
  function spoofingPayload(sep: string): string {
    return [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      // The forged property lines come FIRST, because property order is the author's to
      // choose and every read here takes the FIRST match in the block.
      `SUMMARY:Lunch${sep}UID:board-meeting@victim.example${sep}DTSTART:20260812T090000Z${sep}DTEND:20260812T093000Z`,
      'UID:attacker-own@example.invalid',
      'DTSTART:20260901T100000Z',
      'DTEND:20260901T110000Z',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
  }

  // The component-forging one: the value carries a whole END/BEGIN pair, so the block is cut
  // in two and the REAL DTSTART/DTEND land in the discarded tail.
  function splittingPayload(sep: string): string {
    return [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:real@fm',
      `DESCRIPTION:hello${sep}END:VEVENT${sep}BEGIN:VEVENT${sep}UID:phantom@fm${sep}DTSTART:20200101T000000Z`,
      'DTSTART:20260901T100000Z',
      'DTEND:20260901T110000Z',
      'SUMMARY:Real',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
  }

  for (const [name, sep] of TERMINATORS) {
    it(`does not let ${name} in a SUMMARY forge another resource's UID`, () => {
      const data = spoofingPayload(sep);
      const events = parseCalendarObjects({ data, url: '/cal/attacker.ics' } as any, {});
      assert.equal(events.length, 1, JSON.stringify(events));
      assert.equal(events[0].id, 'attacker-own@example.invalid');
      // The dates are the resource's own, not the ones smuggled into the summary.
      assert.equal(events[0].start, '2026-09-01T10:00:00Z');
      assert.equal(events[0].end, '2026-09-01T11:00:00Z');
      // Read directly too: parseICalValue takes the FIRST match in the block, which is where
      // the spoof landed.
      assert.equal(parseICalValue(extractVEvent(data)!, 'UID'), 'attacker-own@example.invalid');
      assert.equal(parseICalValue(extractVEvent(data)!, 'DTSTART'), '20260901T100000Z');
    });

    it(`does not let ${name} in a DESCRIPTION split one component into two`, () => {
      const data = splittingPayload(sep);
      const events = parseCalendarObjects({ data, url: '/u.ics' } as any, { expanded: true });
      assert.equal(events.length, 1, JSON.stringify(events));
      assert.equal(events[0].id, 'real@fm');
      assert.equal(events[0].title, 'Real');
      // Start and end used to vanish entirely — they sat in the discarded tail — and a row
      // with no dates survives the window filter, so it displayed as an undated event inside
      // a window nothing had placed it in.
      assert.equal(events[0].start, '2026-09-01T10:00:00Z');
      assert.equal(events[0].end, '2026-09-01T11:00:00Z');
      // And the second, wholly attacker-authored row is gone with it, so the real event is
      // no longer marked recurring by "two blocks prove a series".
      assert.equal(events[0].isRecurring, undefined);
    });

    it(`does not let ${name} forge a RECURRENCE-ID that reorders the write path`, () => {
      // normalizeMasterVEventFirst swaps blocks when block 0 looks like an override. A forged
      // RECURRENCE-ID inside block 0's SUMMARY made it look like one, so every in-place patch
      // helper — which all target the FIRST VEVENT — was aimed at the wrong component.
      const data = [
        'BEGIN:VCALENDAR',
        'BEGIN:VEVENT',
        'UID:evt@fm',
        `SUMMARY:Standup${sep}RECURRENCE-ID:20260401T100000Z`,
        'RRULE:FREQ=WEEKLY',
        'DTSTART:20260401T100000Z',
        'END:VEVENT',
        'BEGIN:VEVENT',
        'UID:evt@fm',
        'DTSTART:20260408T100000Z',
        'END:VEVENT',
        'END:VCALENDAR',
      ].join('\r\n');
      assert.equal(normalizeMasterVEventFirst(data), data, 'block 0 is the master and must stay put');
    });
  }

  // The presence test itself, asserted directly rather than through a reader that was never
  // `/m`-based: the RRULE / RDATE / ORGANIZER / ATTENDEE gates on the write path all go through
  // hasICalProperty and nothing else. All four are also driven end to end through
  // updateCalendarEvent: ORGANIZER and ATTENDEE in caldav-client-update-guests.test.ts, because they
  // steer the patch, and the recurrence markers in caldav-client-series-refusal.test.ts ("does not
  // treat an RRULE forged inside a SUMMARY as a recurrence", and its RDATE pair), because a marker
  // the gate reads as
  // present short-circuits into the REFUSAL, which is itself observable. RDATE is here for the same
  // reason it is there — it fronts the same irreversible destroy as RRULE:
  // isRecurringSeriesResource takes it as a recurrence marker too, so a forged RDATE in a TEXT
  // value reaching that gate would refuse a legitimate edit or delete of a one-off event.
  for (const [name, sep] of TERMINATORS) {
    it(`treats a property forged after ${name} inside a value as absent, not present`, () => {
      const vevent = [
        'BEGIN:VEVENT',
        'UID:e@fm',
        `SUMMARY:Standup${sep}RRULE:FREQ=WEEKLY${sep}ORGANIZER:mailto:nobody@example.invalid`,
        `LOCATION:Room 1${sep}RDATE:20260408T100000Z`,
        `DESCRIPTION:notes${sep}ATTENDEE;CN=Nobody:mailto:nobody@example.invalid`,
        'END:VEVENT',
      ].join('\r\n');
      for (const key of ['RRULE', 'RDATE', 'ORGANIZER', 'ATTENDEE']) {
        assert.equal(hasICalProperty(vevent, key), false, `${key} was read out of a value`);
      }
      // And a real one on its own line is still found, so the guard cannot be "fixed" into
      // never matching.
      const real = vevent.replace(
        'UID:e@fm',
        'UID:e@fm\r\nRRULE:FREQ=DAILY\r\nRDATE:20260415T100000Z',
      );
      assert.equal(hasICalProperty(real, 'RRULE'), true);
      assert.equal(hasICalProperty(real, 'RDATE'), true);
    });
  }

  it('reads no ATTENDEE from a payload whose only ATTENDEE text sits in a DESCRIPTION', () => {
    const vevent = [
      'BEGIN:VEVENT',
      'UID:e@fm',
      'DESCRIPTION:notes\u2028ATTENDEE;CN=Nobody:mailto:nobody@example.invalid\u2028ORGANIZER:mailto:nobody@example.invalid',
      'END:VEVENT',
    ].join('\r\n');
    assert.deepEqual(parseAllICalProperties(vevent, 'ATTENDEE'), []);
    assert.deepEqual(parseAllICalProperties(vevent, 'ORGANIZER'), []);
  });

  it('still splits on a bare LF, which real servers emit even though the RFC says CRLF', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:lf@fm',
      'SUMMARY:Lunch',
      'DTSTART:20260325T080000Z',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');
    const events = parseCalendarObjects({ data, url: '/u.ics' } as any, {});
    assert.equal(events.length, 1);
    assert.equal(events[0].title, 'Lunch');
    assert.equal(events[0].start, '2026-03-25T08:00:00Z');
  });
});
