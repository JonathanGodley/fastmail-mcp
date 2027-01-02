import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { parseCalendarObject, parseCalendarObjects } from './caldav-event-parse.js';

describe('parseCalendarObjects', () => {
  it('returns one event per VEVENT when the server expanded the recurrence', () => {
    // The shape a time-range query with expand actually returns: several occurrences inside
    // ONE calendar-data blob, RRULE stripped, RECURRENCE-ID set to the real date. Reading
    // only the first block here would report one event where the window holds three.
    const occurrence = (date: string) => [
      'BEGIN:VEVENT',
      'UID:fortnightly@fm',
      `DTSTART;VALUE=DATE:${date}`,
      `RECURRENCE-ID;VALUE=DATE:${date}`,
      'SUMMARY:Fortnightly event',
      'END:VEVENT',
    ].join('\r\n');
    const data = [
      'BEGIN:VCALENDAR',
      occurrence('20270305'),
      occurrence('20270319'),
      occurrence('20270402'),
      'END:VCALENDAR',
    ].join('\r\n');

    const events = parseCalendarObjects({ data, url: '/cal/fortnightly.ics' }, { expanded: true });

    // The same blob read WITHOUT the flag also yields three: no block lacks a RECURRENCE-ID,
    // so the unexpanded path sees a resource of detached overrides and emits each of them.
    assert.equal(parseCalendarObjects({ data, url: '/cal/fortnightly.ics' }).length, 3);

    assert.equal(events.length, 3);
    assert.deepEqual(events.map(e => e.start), ['2027-03-05', '2027-03-19', '2027-04-02']);
    assert.deepEqual(events.map(e => e.recurrenceId), ['2027-03-05', '2027-03-19', '2027-04-02']);
    for (const e of events) {
      assert.equal(e.isRecurring, true);
      // An expanded occurrence has no rule of its own; the server already applied it.
      assert.equal(e.recurrenceRule, undefined);
      assert.equal(e.title, 'Fortnightly event');
    }
  });

  it('emits every occurrence when the first instance carries no RECURRENCE-ID', () => {
    // The shape Fastmail ACTUALLY returns when the requested window contains the series'
    // original DTSTART. Cyrus's expansion sets a RECURRENCE-ID only on instances after the
    // first, so block 0 arrives with its RRULE stripped and no RECURRENCE-ID at all. A
    // parser that looked for "the block without a RECURRENCE-ID" found one, called it the
    // series master, and threw the other four away — a five-year window over a yearly
    // birthday reported ONE event, and said nothing about the four it dropped.
    const firstInstance = [
      'BEGIN:VEVENT',
      'UID:birthday@fm',
      'DTSTART;VALUE=DATE:19940612',
      'SUMMARY:Birthday',
      'END:VEVENT',
    ].join('\r\n');
    const occurrence = (date: string) => [
      'BEGIN:VEVENT',
      'UID:birthday@fm',
      `DTSTART;VALUE=DATE:${date}`,
      `RECURRENCE-ID;VALUE=DATE:${date}`,
      'SUMMARY:Birthday',
      'END:VEVENT',
    ].join('\r\n');
    const data = [
      'BEGIN:VCALENDAR',
      firstInstance,
      occurrence('19950612'),
      occurrence('19960612'),
      occurrence('19970612'),
      occurrence('19980612'),
      'END:VCALENDAR',
    ].join('\r\n');

    const events = parseCalendarObjects({ data, url: '/cal/birthday.ics' }, { expanded: true });

    assert.equal(events.length, 5);
    assert.deepEqual(
      events.map(e => e.start),
      ['1994-06-12', '1995-06-12', '1996-06-12', '1997-06-12', '1998-06-12'],
    );
    // The first instance has no recurrenceId of its own — the server never set one — but it
    // is still an occurrence of a repeating series, so reporting it as a one-off would be
    // the same lie the dropped siblings told, one row smaller.
    assert.equal(events[0].recurrenceId, undefined);
    assert.equal(events[0].recurrenceRule, undefined);
    for (const e of events) assert.equal(e.isRecurring, true);
  });

  it('leaves recurrence fields off a lone expanded block, which a one-off and a series start share', () => {
    // An expanded blob holding exactly one block with no RECURRENCE-ID is genuinely
    // ambiguous: Cyrus emits a one-off event and a series' first-and-only in-window instance
    // identically. The PARSER claims nothing in either direction, which is the boundary this
    // test pins; the listing settles it a layer up by reading the stored resource (#155).
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:once@fm',
      'DTSTART:20270305T093000Z',
      'SUMMARY:One off',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');

    const events = parseCalendarObjects({ data, url: '/cal/once.ics' }, { expanded: true });

    assert.equal(events.length, 1);
    assert.equal(events[0].isRecurring, undefined);
  });

  it('marks every block of an expanded blob holding two, though neither carries a marker', () => {
    const block = (date: string) => [
      'BEGIN:VEVENT', 'UID:pair@fm', `DTSTART:${date}T093000Z`, 'SUMMARY:Pair', 'END:VEVENT',
    ].join('\r\n');
    const data = ['BEGIN:VCALENDAR', block('20270305'), block('20270312'), 'END:VCALENDAR'].join('\r\n');

    const events = parseCalendarObjects({ data, url: '/cal/pair.ics' }, { expanded: true });

    assert.deepEqual(events.map(e => e.isRecurring), [true, true]);
  });

  it('still returns only the master for the same blob when expansion was NOT requested', () => {
    // The shape decision comes from the CALLER, never from the payload. Without `expanded`
    // this is a series master followed by an override, and only the master is reported.
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:standup@fm',
      'DTSTART;VALUE=DATE:20190101',
      'RRULE:FREQ=WEEKLY;BYDAY=MO',
      'SUMMARY:Standup',
      'END:VEVENT',
      'BEGIN:VEVENT',
      'UID:standup@fm',
      'RECURRENCE-ID;VALUE=DATE:20190408',
      'DTSTART;VALUE=DATE:20190409',
      'SUMMARY:Standup moved',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');

    assert.equal(parseCalendarObjects({ data, url: '/cal/s.ics' }).length, 1);
    assert.equal(parseCalendarObjects({ data, url: '/cal/s.ics' }, { expanded: true }).length, 2);
  });

  it('returns only the master for an unexpanded series, carrying its RRULE', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:standup@fm',
      'DTSTART;VALUE=DATE:20190101',
      'RRULE:FREQ=WEEKLY;BYDAY=MO',
      'SUMMARY:Standup',
      'END:VEVENT',
      'BEGIN:VEVENT',
      'UID:standup@fm',
      'RECURRENCE-ID;VALUE=DATE:20190408',
      'DTSTART;VALUE=DATE:20190409',
      'SUMMARY:Standup moved',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');

    const events = parseCalendarObjects({ data, url: '/cal/standup.ics' });

    assert.equal(events.length, 1);
    assert.equal(events[0].title, 'Standup');
    assert.equal(events[0].start, '2019-01-01');
    assert.equal(events[0].isRecurring, true);
    assert.equal(events[0].recurrenceRule, 'FREQ=WEEKLY;BYDAY=MO');
    // No recurrenceId: this is the series shown at its original start, and the absence of
    // that field is what says so.
    assert.equal(events[0].recurrenceId, undefined);
  });

  it('picks the master even when an exception is serialised first', () => {
    // RFC 5545 fixes no component order, so another client can write the override ahead of
    // the master. Taking the first block would report the override as though it were the event.
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:standup@fm',
      'RECURRENCE-ID;VALUE=DATE:20190408',
      'DTSTART;VALUE=DATE:20190409',
      'SUMMARY:Standup moved',
      'END:VEVENT',
      'BEGIN:VEVENT',
      'UID:standup@fm',
      'DTSTART;VALUE=DATE:20190101',
      'RRULE:FREQ=WEEKLY;BYDAY=MO',
      'SUMMARY:Standup',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');

    const events = parseCalendarObjects({ data, url: '/cal/standup.ics' });

    assert.equal(events.length, 1);
    assert.equal(events[0].title, 'Standup');
    assert.equal(events[0].recurrenceRule, 'FREQ=WEEKLY;BYDAY=MO');
  });

  it('falls back to a single minimal event when the payload has no VEVENT', () => {
    const data = 'BEGIN:VCALENDAR\r\nVERSION:2.0\r\nEND:VCALENDAR';
    const events = parseCalendarObjects({ data, url: '/cal/empty.ics' });

    assert.equal(events.length, 1);
    assert.deepEqual(events[0], { id: '/cal/empty.ics', url: '/cal/empty.ics', title: 'Untitled', unreadable: true });
  });

  it('parses timed occurrences as datetimes and all-day occurrences as dates', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:mixed@fm',
      'DTSTART:20270305T093000Z',
      'DTEND:20270305T103000Z',
      'RECURRENCE-ID:20270305T093000Z',
      'SUMMARY:Timed',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');

    const events = parseCalendarObjects({ data, url: '/cal/mixed.ics' });
    assert.equal(events[0].start, '2027-03-05T09:30:00Z');
    assert.equal(events[0].end, '2027-03-05T10:30:00Z');
    assert.equal(events[0].recurrenceId, '2027-03-05T09:30:00Z');
  });

  it('leaves recurrence fields off a one-off event', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:once@fm',
      'DTSTART:20270305T093000Z',
      'SUMMARY:One off',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');

    const events = parseCalendarObjects({ data, url: '/cal/once.ics' });
    assert.equal(events.length, 1);
    assert.equal(events[0].isRecurring, undefined);
    assert.equal(events[0].recurrenceId, undefined);
    assert.equal(events[0].recurrenceRule, undefined);
  });

  it('parseCalendarObject returns the master, matching the single-event callers', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:standup@fm',
      'RECURRENCE-ID;VALUE=DATE:20190408',
      'SUMMARY:Standup moved',
      'END:VEVENT',
      'BEGIN:VEVENT',
      'UID:standup@fm',
      'DTSTART;VALUE=DATE:20190101',
      'RRULE:FREQ=WEEKLY',
      'SUMMARY:Standup',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');

    assert.equal(parseCalendarObject({ data, url: '/cal/s.ics' }).title, 'Standup');
  });
});
