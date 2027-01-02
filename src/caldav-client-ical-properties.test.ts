import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { parseCalendarObject } from './caldav-event-parse.js';
import { extractVEvent, insertBeforeEndVEvent } from './ical-components.js';
import {
  parseICalValue, parseAllICalProperties, replaceICalProperty, removeAllICalProperties,
} from './ical-properties.js';
import { formatDateTimeProperty } from './ical-write-dates.js';
import { FOLD_GUARD_MESSAGE } from './testing/caldav-client-helpers.js';

describe('formatDateTimeProperty (#157, #257)', () => {
  // #102: every consumer of tzidSource branches only on 'default' and 'configured', so this is
  // the only place 'stored' (as opposed to 'caller') is checked.
  const PARIS = { kind: 'zone', tzid: 'Europe/Paris', zone: 'Europe/Paris', source: 'stored' } as const;

  it('writes the target zone\'s TZID and reports where it came from', () => {
    const result = formatDateTimeProperty('DTSTART', '2026-04-01T09:30:00', PARIS, 'Europe/Paris', 'Europe/Paris', '\r\n');
    assert.equal(result.tzidSource, 'stored');
    assert.equal(result.line, 'DTSTART;TZID=Europe/Paris:20260401T093000');
  });

  it('writes a plain time read on another zone\'s clock as the same instant on the target\'s', () => {
    const result = formatDateTimeProperty('DTEND', '2027-03-17T19:00:00', PARIS, 'Australia/Sydney', 'Australia/Sydney', '\r\n');
    assert.equal(result.line, 'DTEND;TZID=Europe/Paris:20270317T090000');
    assert.equal(result.readAs, '2027-03-17T19:00:00 in time zone "Australia/Sydney"');
  });
});

describe('a VALARM\'s properties are its own, not the event\'s', () => {
  // An email alarm (RFC 5545 §3.6.6) carries DESCRIPTION, SUMMARY, ATTENDEE and DURATION; with
  // RFC 9074 it may carry a UID too.
  const alarm = [
    'BEGIN:VALARM',
    'UID:alarm-uid@fm',
    'ACTION:EMAIL',
    'TRIGGER:-PT15M',
    'REPEAT:3',
    'DURATION:PT5M',
    'SUMMARY:Alarm subject',
    'DESCRIPTION:This is an event reminder',
    'ATTENDEE:mailto:someone@example.com',
    'END:VALARM',
  ];
  const vevent = ['BEGIN:VEVENT', 'DTSTART;VALUE=DATE:20261010', ...alarm, 'END:VEVENT'].join('\r\n');
  const data = ['BEGIN:VCALENDAR', vevent, 'END:VCALENDAR'].join('\r\n');

  it('parseICalValue skips a VALARM\'s lines', () => {
    for (const key of ['DESCRIPTION', 'SUMMARY', 'DURATION', 'UID']) {
      assert.equal(parseICalValue(vevent, key), undefined, key);
    }
    assert.equal(parseICalValue(vevent, 'DTSTART'), '20261010');
  });

  it('parseAllICalProperties reads a repeated property named in lower case', () => {
    const lower = ['BEGIN:VEVENT', 'attendee:mailto:a@example.com', 'Attendee;CN=B:mailto:b@example.com', 'END:VEVENT'].join('\r\n');
    assert.deepEqual(parseAllICalProperties(lower, 'ATTENDEE'),
      ['attendee:mailto:a@example.com', 'Attendee;CN=B:mailto:b@example.com']);
  });

  it('parseAllICalProperties skips a VALARM\'s lines', () => {
    assert.deepEqual(parseAllICalProperties(vevent, 'ATTENDEE'), []);
  });

  it('finds the block\'s own lines behind a leading blank line', () => {
    assert.equal(parseICalValue('\r\nBEGIN:VEVENT\r\nSUMMARY:Own\r\nEND:VEVENT', 'SUMMARY'), 'Own');
  });

  it('skips a VALARM in a block of bare properties', () => {
    assert.equal(parseICalValue('SUMMARY:s\nBEGIN:VALARM\nDESCRIPTION:alarm\nEND:VALARM', 'DESCRIPTION'), undefined);
  });

  it('recognises component markers in any case (RFC 5545 §3.1)', () => {
    const lower = vevent.replace('BEGIN:VALARM', 'begin:valarm').replace('END:VALARM', 'End:VAlarm');
    assert.equal(parseICalValue(lower, 'DESCRIPTION'), undefined);
    assert.deepEqual(parseAllICalProperties(lower, 'ATTENDEE'), []);
  });

  it('the write helpers read a lower-case VALARM as the alarm\'s, as the reads do', () => {
    const lower = data.replace('BEGIN:VALARM', 'begin:valarm').replace('END:VALARM', 'end:valarm');
    const replaced = replaceICalProperty(lower, 'DESCRIPTION', 'DESCRIPTION:event text');
    assert.ok(replaced.includes('DESCRIPTION:This is an event reminder'), 'the alarm keeps its DESCRIPTION');
    assert.ok(replaced.indexOf('DESCRIPTION:event text') < replaced.indexOf('begin:valarm'),
      'the event\'s DESCRIPTION goes before the alarm');
    assert.equal(replaceICalProperty(lower, 'DESCRIPTION', null), lower, 'a clear leaves the alarm\'s DESCRIPTION');
    assert.equal(removeAllICalProperties(lower, 'ATTENDEE'), lower, 'the alarm keeps its ATTENDEE');
    assert.equal(removeAllICalProperties(lower, 'DURATION'), lower, 'the alarm keeps its DURATION');
    const inserted = insertBeforeEndVEvent(lower, 'SUMMARY:s');
    assert.ok(inserted.indexOf('SUMMARY:s') < inserted.indexOf('begin:valarm'), 'insert goes before the alarm');
  });

  it('finds a lower-case VEVENT on every path', () => {
    const lower = data.replace('BEGIN:VEVENT', 'begin:vevent').replace('END:VEVENT', 'end:vevent');
    assert.ok(extractVEvent(lower)?.startsWith('begin:vevent'));
    assert.ok(replaceICalProperty(lower, 'SUMMARY', 'SUMMARY:s').includes('SUMMARY:s'));
    assert.ok(insertBeforeEndVEvent(lower, 'SUMMARY:s').includes('SUMMARY:s'));
    assert.equal(removeAllICalProperties(lower, 'DTSTART').includes('DTSTART'), false);
  });

  it('still reads the event\'s own property that follows a VALARM', () => {
    const after = ['BEGIN:VEVENT', 'DTSTART;VALUE=DATE:20261010', ...alarm, 'ATTENDEE:mailto:guest@example.com', 'END:VEVENT'].join('\n');
    assert.deepEqual(parseAllICalProperties(after, 'ATTENDEE'), ['ATTENDEE:mailto:guest@example.com']);
  });

  it('parseCalendarObject reads no description, title, end, id or participant from the alarm', () => {
    const event = parseCalendarObject({ data, url: '/cal/alarm.ics' }, { includeParticipants: true, configuredZone: 'UTC' });
    assert.equal(event.description, undefined);
    assert.equal(event.title, 'Untitled');
    assert.equal(event.start, '2026-10-10');
    assert.equal(event.end, undefined, 'the alarm\'s DURATION is not the event\'s');
    assert.equal(event.id, '/cal/alarm.ics');
    assert.equal(event.participants, undefined);
  });
});

describe('the write helpers find the first VEVENT and its properties on whole lines', () => {
  const ev = (lines: string[]) => ['BEGIN:VCALENDAR', 'BEGIN:VEVENT', 'UID:w@fm', ...lines, 'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
  const ALARM = ['BEGIN:VALARM', 'ACTION:DISPLAY', 'TRIGGER:-PT1M', 'DESCRIPTION:R', 'END:VALARM'];
  const HELPERS: Array<[string, (data: string) => string]> = [
    ['replaceICalProperty', data => replaceICalProperty(data, 'SUMMARY', 'SUMMARY:s')],
    ['removeAllICalProperties', data => removeAllICalProperties(data, 'SUMMARY')],
    ['insertBeforeEndVEvent', data => insertBeforeEndVEvent(data, 'SUMMARY:s')],
  ];

  it('says which event cannot be read where one never ends, or that there is none', () => {
    for (const [, helper] of HELPERS) {
      assert.throws(() => helper('BEGIN:VCALENDAR\r\nEND:VCALENDAR'), { message: 'The calendar data cannot be read: it holds no event.' });
      assert.throws(() => helper('BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nSUMMARY:Lunch'), { message: 'The calendar data of "Lunch" cannot be read: an event in it, or a part of one such as a reminder, is never closed.' });
    }
  });

  it('writes a new line folded with LF in the payload\'s own line ending', () => {
    assert.ok(replaceICalProperty(ev([]), 'DESCRIPTION', 'DESCRIPTION:a\n b').includes('\r\nDESCRIPTION:a\r\n b\r\n'));
    assert.ok(insertBeforeEndVEvent(ev([]), 'X-A:a\n b').includes('\r\nX-A:a\r\n b\r\n'));
  });

  it('puts a new property before the first of several alarms', () => {
    const data = ev([...ALARM, ...ALARM]);
    for (const written of [insertBeforeEndVEvent(data, 'X-A:a'), replaceICalProperty(data, 'X-A', 'X-A:a')]) {
      assert.ok(written.indexOf('X-A:a') < written.indexOf('BEGIN:VALARM'), written);
    }
  });

  it('replaces and removes an event property that follows an alarm', () => {
    const data = ev([...ALARM, 'LOCATION:Room A']);
    const replaced = replaceICalProperty(data, 'LOCATION', 'LOCATION:Room B');
    assert.equal(replaced.split('LOCATION:').length - 1, 1, replaced);
    assert.ok(replaced.includes('LOCATION:Room B'));
    assert.ok(!removeAllICalProperties(data, 'LOCATION').includes('LOCATION'));
  });
});

describe('replaceICalProperty', () => {
  const simpleEvent = [
    'BEGIN:VCALENDAR',
    'BEGIN:VEVENT',
    'UID:test@fm',
    'SUMMARY:Original',
    'DTSTART:20260401T100000Z',
    'END:VEVENT',
    'END:VCALENDAR',
  ].join('\n');

  it('replaces an existing property', () => {
    const result = replaceICalProperty(simpleEvent, 'SUMMARY', 'SUMMARY:Updated');
    assert.ok(result.includes('SUMMARY:Updated'));
    assert.ok(!result.includes('SUMMARY:Original'));
  });

  it('preserves other properties when replacing', () => {
    const result = replaceICalProperty(simpleEvent, 'SUMMARY', 'SUMMARY:Updated');
    assert.ok(result.includes('UID:test@fm'));
    assert.ok(result.includes('DTSTART:20260401T100000Z'));
  });

  it('patches parameterized DTSTART (time zone form)', () => {
    const event = simpleEvent.replace('DTSTART:20260401T100000Z', 'DTSTART;TZID=Europe/Rome:20260401T100000');
    const result = replaceICalProperty(event, 'DTSTART', 'DTSTART;TZID=Europe/Rome:20260402T090000');
    assert.ok(result.includes('DTSTART;TZID=Europe/Rome:20260402T090000'));
    assert.ok(!result.includes('20260401'));
  });

  it('inserts a new property before END:VEVENT', () => {
    const result = replaceICalProperty(simpleEvent, 'LOCATION', 'LOCATION:Room A');
    assert.ok(result.includes('LOCATION:Room A'));
    const lines = result.split('\n');
    const locIdx = lines.findIndex(l => l === 'LOCATION:Room A');
    const endIdx = lines.findIndex(l => l === 'END:VEVENT');
    assert.ok(locIdx < endIdx);
  });

  it('removes a property when newLine is null', () => {
    const result = replaceICalProperty(simpleEvent, 'SUMMARY', null);
    assert.ok(!result.includes('SUMMARY'));
  });

  it('only patches first VEVENT in multi-VEVENT iCal', () => {
    const multiVevent = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:master@fm',
      'SUMMARY:Master',
      'END:VEVENT',
      'BEGIN:VEVENT',
      'UID:master@fm',
      'RECURRENCE-ID:20260401T100000Z',
      'SUMMARY:Exception',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');

    const result = replaceICalProperty(multiVevent, 'SUMMARY', 'SUMMARY:Updated Master');
    assert.ok(result.includes('SUMMARY:Updated Master'));
    assert.ok(result.includes('SUMMARY:Exception'));
  });

  it('skips properties inside VALARM', () => {
    const eventWithValarm = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:test@fm',
      'DESCRIPTION:Event description',
      'BEGIN:VALARM',
      'TRIGGER:-PT15M',
      'ACTION:DISPLAY',
      'DESCRIPTION:Reminder',
      'END:VALARM',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');

    const result = replaceICalProperty(eventWithValarm, 'DESCRIPTION', 'DESCRIPTION:Updated event');
    assert.ok(result.includes('DESCRIPTION:Updated event'));
    assert.ok(result.includes('DESCRIPTION:Reminder')); // VALARM DESCRIPTION preserved
  });

  it('does not touch VTIMEZONE DTSTART', () => {
    const eventWithTz = [
      'BEGIN:VCALENDAR',
      'BEGIN:VTIMEZONE',
      'TZID:Europe/Rome',
      'DTSTART:19700101T000000',
      'END:VTIMEZONE',
      'BEGIN:VEVENT',
      'DTSTART;TZID=Europe/Rome:20260401T100000',
      'SUMMARY:Test',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');

    const result = replaceICalProperty(eventWithTz, 'DTSTART', 'DTSTART;TZID=Europe/Rome:20260402T090000');
    assert.ok(result.includes('DTSTART:19700101T000000')); // VTIMEZONE preserved
    assert.ok(result.includes('DTSTART;TZID=Europe/Rome:20260402T090000'));
  });

  it('throws on missing BEGIN:VEVENT', () => {
    assert.throws(() => replaceICalProperty('no vevent', 'SUMMARY', 'SUMMARY:x'), /it holds no event/);
  });

  it('throws on empty input', () => {
    assert.throws(() => replaceICalProperty('', 'SUMMARY', 'SUMMARY:x'), /empty input/);
  });

  it('handles folded property lines', () => {
    const event = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'SUMMARY:Very long title that was',
      ' folded across two lines',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');

    const result = replaceICalProperty(event, 'SUMMARY', 'SUMMARY:Short');
    assert.ok(result.includes('SUMMARY:Short'));
    assert.ok(!result.includes('folded across'));
  });
});

describe('removeAllICalProperties', () => {
  it('removes multiple ATTENDEEs', () => {
    const event = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:test@fm',
      'SUMMARY:Test',
      'ATTENDEE;CN=Alice:mailto:alice@example.com',
      'ATTENDEE;CN=Bob:mailto:bob@example.com',
      'ORGANIZER;CN=Boss:mailto:boss@example.com',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');

    const result = removeAllICalProperties(event, 'ATTENDEE');
    assert.ok(!result.includes('ATTENDEE'));
    assert.ok(result.includes('ORGANIZER'));
    assert.ok(result.includes('SUMMARY:Test'));
  });

  it('handles folded ATTENDEE lines', () => {
    const event = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'ATTENDEE;CN=Very Long Name;PARTSTAT=ACCEPTED:mailto:long',
      ' name@example.com',
      'SUMMARY:Test',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');

    const result = removeAllICalProperties(event, 'ATTENDEE');
    assert.ok(!result.includes('ATTENDEE'));
    assert.ok(!result.includes('longname'));
    assert.ok(result.includes('SUMMARY:Test'));
  });

  it('preserves CRLF line endings', () => {
    const event = 'BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nATTENDEE:mailto:a@b.example\r\nSUMMARY:Test\r\nEND:VEVENT\r\nEND:VCALENDAR';
    const result = removeAllICalProperties(event, 'ATTENDEE');
    assert.ok(result.includes('\r\n'));
    assert.ok(!result.includes('ATTENDEE'));
  });

  it('preserves LF-only line endings', () => {
    const event = 'BEGIN:VCALENDAR\nBEGIN:VEVENT\nATTENDEE:mailto:a@b.example\nSUMMARY:Test\nEND:VEVENT\nEND:VCALENDAR';
    const result = removeAllICalProperties(event, 'ATTENDEE');
    assert.ok(!result.includes('\r\n'));
    assert.ok(!result.includes('ATTENDEE'));
  });
});

describe('replaceICalProperty insert position with VALARM', () => {
  it('inserts a new property before the first sub-component, not after it', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:u1',
      'DTSTART:20260320T093000Z',
      'BEGIN:VALARM',
      'TRIGGER:-PT15M',
      'END:VALARM',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');
    const out = replaceICalProperty(data, 'DESCRIPTION', 'DESCRIPTION:hello');
    const descIdx = out.indexOf('DESCRIPTION:hello');
    const alarmIdx = out.indexOf('BEGIN:VALARM');
    assert.ok(descIdx !== -1 && alarmIdx !== -1);
    assert.ok(descIdx < alarmIdx, 'property must precede VALARM per RFC 5545 ABNF');
    assert.equal(out.split('\n')[4], 'DESCRIPTION:hello', 'after the event\'s own properties');
  });

  it('insertBeforeEndVEvent inserts inside the VEVENT, after its properties, in a wrapped payload', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'VERSION:2.0',
      'BEGIN:VEVENT',
      'UID:u1',
      'DTSTART:20260320T093000Z',
      'BEGIN:VALARM',
      'TRIGGER:-PT15M',
      'END:VALARM',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');
    assert.deepEqual(insertBeforeEndVEvent(data, 'ATTENDEE:mailto:guest@example.com').split('\n'), [
      'BEGIN:VCALENDAR',
      'VERSION:2.0',
      'BEGIN:VEVENT',
      'UID:u1',
      'DTSTART:20260320T093000Z',
      'ATTENDEE:mailto:guest@example.com',
      'BEGIN:VALARM',
      'TRIGGER:-PT15M',
      'END:VALARM',
      'END:VEVENT',
      'END:VCALENDAR',
    ]);
  });
});

describe('VEVENT write helpers refuse a nested BEGIN: split across a fold', () => {
  // Neither physical line of `BEGI` / ` N:VALARM` reads as a BEGIN:, so a physical-line depth scan
  // would take END:VALARM for the end of the VEVENT and write inside the alarm.
  const splitFoldedAlarm = [
    'BEGIN:VCALENDAR', 'BEGIN:VEVENT', 'UID:split-fold@example.com', 'DTSTART:20260320T093000Z',
    'BEGI', ' N:VALARM', 'ACTION:EMAIL', 'ATTENDEE:mailto:alarm@example.com', 'TRIGGER:-PT15M',
    'END:VALARM', 'END:VEVENT', 'END:VCALENDAR',
  ].join('\n');

  it('insertBeforeEndVEvent refuses rather than inserting inside the alarm', () => {
    assert.throws(() => insertBeforeEndVEvent(splitFoldedAlarm, 'ATTENDEE:mailto:guest@example.com'), FOLD_GUARD_MESSAGE);
  });

  it('replaceICalProperty refuses rather than inserting an absent property inside the alarm', () => {
    assert.throws(() => replaceICalProperty(splitFoldedAlarm, 'LOCATION', 'LOCATION:Room 1'), FOLD_GUARD_MESSAGE);
  });

  it('removeAllICalProperties refuses rather than removing the alarm\'s own ATTENDEE', () => {
    assert.throws(() => removeAllICalProperties(splitFoldedAlarm, 'ATTENDEE'), FOLD_GUARD_MESSAGE);
  });
});
