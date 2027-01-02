// respond_to_calendar_event (#198): the PARTSTAT rewrite. Hosts and addresses are synthetic
// (`example.com`, `.invalid`).

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { setAttendeePartstat } from './ical-attendees.js';
import { ALIAS, invite, ME, ORGANISER } from './testing/caldav-respond-helpers.js';

const isMine = (address: string) => address === ME || address === ALIAS;

const unfolded = (text: string) => text.replace(/\r\n /g, '');

/** The text before and after `span`, so the rest of a payload can be compared whole. */
function outsideSpan(text: string, span: string): [string, string] {
  const at = text.indexOf(span);
  assert.ok(at !== -1, `span not found: ${JSON.stringify(span)}`);
  return [text.slice(0, at), text.slice(at + span.length)];
}

describe('setAttendeePartstat', () => {
  it('sets PARTSTAT on the matching line and leaves every other byte as stored', () => {
    const before = invite();
    const { data, answered } = setAttendeePartstat(before, isMine, 'ACCEPTED');
    assert.deepEqual(answered, [ME]);
    const oldLine = `ATTENDEE;CN=Me;PARTSTAT=NEEDS-ACTION;RSVP=TRUE:mailto:${ME}`;
    const newLine = `ATTENDEE;CN=Me;PARTSTAT=ACCEPTED;RSVP=TRUE:mailto:${ME}`;
    assert.deepEqual(outsideSpan(data, newLine), outsideSpan(before, oldLine));
  });

  it('adds PARTSTAT where the line has none, after the other parameters', () => {
    const before = invite({ attendees: [`ATTENDEE;CN=Me;RSVP=TRUE;SCHEDULE-STATUS=1.2:mailto:${ME}`] });
    const { data } = setAttendeePartstat(before, isMine, 'TENTATIVE');
    assert.ok(unfolded(data).includes(`ATTENDEE;CN=Me;RSVP=TRUE;SCHEDULE-STATUS=1.2;PARTSTAT=TENTATIVE:mailto:${ME}\r\n`));
  });

  it('keeps a quoted CN holding a semicolon, a colon and PARTSTAT= text intact', () => {
    const cn = '"Me; PARTSTAT=DECLINED: really"';
    const before = invite({ attendees: [`ATTENDEE;CN=${cn};PARTSTAT=NEEDS-ACTION:mailto:${ME}`] });
    const { data } = setAttendeePartstat(before, isMine, 'ACCEPTED');
    assert.ok(unfolded(data).includes(`ATTENDEE;CN=${cn};PARTSTAT=ACCEPTED:mailto:${ME}\r\n`), data);
  });

  it('unfolds a folded matching line, refolds it, and leaves the bytes around it alone', () => {
    const logical = `ATTENDEE;CN="${'A long display name '.repeat(4)}";PARTSTAT=NEEDS-ACTION;ROLE=REQ-PARTICIPANT:mailto:${ME}`;
    const folded = `${logical.slice(0, 75)}\r\n\t${logical.slice(75)}`;
    const before = invite({ attendees: [folded] });
    const { data, answered } = setAttendeePartstat(before, isMine, 'DECLINED');
    assert.deepEqual(answered, [ME]);
    const expected = logical.replace('PARTSTAT=NEEDS-ACTION', 'PARTSTAT=DECLINED');
    const refolded = data.slice(data.indexOf('ATTENDEE;CN="A long'), data.indexOf('\r\nEND:VEVENT'));
    assert.equal(refolded.replace(/\r\n /g, ''), expected);
    assert.ok(refolded.split('\r\n').every(l => Buffer.byteLength(l) <= 75));
    assert.deepEqual(outsideSpan(data, refolded), outsideSpan(before, folded));
  });

  it('answers every line that lists this account, under any of its addresses', () => {
    const before = invite({
      attendees: [
        `ATTENDEE;PARTSTAT=NEEDS-ACTION:MAILTO:${ME.toUpperCase()}`,
        `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${ALIAS.replace('@', '%40')}`,
        'ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:someone@example.invalid',
      ],
    });
    const { data, answered } = setAttendeePartstat(before, isMine, 'ACCEPTED');
    assert.deepEqual(answered, [ME, ALIAS]);
    assert.ok(data.includes(`ATTENDEE;PARTSTAT=ACCEPTED:MAILTO:${ME.toUpperCase()}\r\n`));
    assert.ok(data.includes(`ATTENDEE;PARTSTAT=ACCEPTED:mailto:${ALIAS.replace('@', '%40')}\r\n`));
    assert.ok(data.includes('ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:someone@example.invalid\r\n'));
  });

  it('leaves out a line that already carries the answer', () => {
    const before = invite({
      attendees: [`ATTENDEE;PARTSTAT=accepted:mailto:${ME}`, `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${ALIAS}`],
    });
    const { data, answered } = setAttendeePartstat(before, isMine, 'ACCEPTED');
    assert.deepEqual(answered, [ALIAS]);
    assert.ok(data.includes(`ATTENDEE;PARTSTAT=accepted:mailto:${ME}\r\n`));
    const unchanged = setAttendeePartstat(data, isMine, 'ACCEPTED');
    assert.deepEqual(unchanged.answered, []);
    assert.equal(unchanged.data, data);
  });

  it('never rewrites an ATTENDEE inside a VALARM, which names the alarm\'s recipient', () => {
    const alarm = ['BEGIN:VALARM', 'ACTION:EMAIL', `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${ME}`, 'TRIGGER:-PT15M', 'END:VALARM'];
    const before = invite({ attendees: [], extra: alarm });
    const result = setAttendeePartstat(before, isMine, 'ACCEPTED');
    assert.deepEqual(result.answered, []);
    assert.equal(result.data, before);
  });

  it('keeps mixed line endings byte for byte outside the spliced line, and refolds with that line\'s own ending', () => {
    const logical = `ATTENDEE;CN="${'Name '.repeat(14)}";PARTSTAT=NEEDS-ACTION:mailto:${ME}`;
    const lines = [
      'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', 'UID:mixed@example.invalid',
      'DTSTART:20990101T100000Z', `ORGANIZER:mailto:${ORGANISER}`,
    ];
    const before = `${lines.join('\r\n')}\n${logical}\nSUMMARY:x\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n`;
    const { data } = setAttendeePartstat(before, isMine, 'ACCEPTED');
    const start = data.indexOf('ATTENDEE;');
    const end = data.indexOf('\nSUMMARY:x');
    assert.equal(data.slice(0, start), before.slice(0, before.indexOf('ATTENDEE;')));
    assert.equal(data.slice(end), before.slice(before.indexOf('\nSUMMARY:x')));
    const spliced = data.slice(start, end);
    assert.ok(!spliced.includes('\r'), 'the spliced line is refolded with its own LF ending');
    assert.equal(spliced.replace(/\n /g, ''), logical.replace('NEEDS-ACTION', 'ACCEPTED'));
  });
});

describe('setAttendeePartstat, pinned exactly', () => {
  it('skips a continuation line at the very start', () => {
    assert.deepEqual(setAttendeePartstat(` stray\r\n${invite()}`, isMine, 'ACCEPTED').answered, [ME]);
  });

  it('reads BEGIN only at the start of a line, and leaves an alarm when its END is read', () => {
    const alarmFirst = invite({
      attendees: [],
      extra: ['BEGIN:VALARM', 'X-NOTE:BEGIN:VEVENT', `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${ALIAS}`, 'END:VALARM', `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${ME}`],
    });
    assert.deepEqual(setAttendeePartstat(alarmFirst, isMine, 'ACCEPTED').answered, [ME]);
  });

  it('unfolds a name split across three lines', () => {
    const data = invite({ attendees: [`ATTEN\r\n DE\r\n E;PARTSTAT=NEEDS-ACTION:mailto:${ME}`] });
    assert.deepEqual(setAttendeePartstat(data, isMine, 'ACCEPTED').answered, [ME]);
  });

  it('refolds a last line with no ending in the document\'s own line ending', () => {
    const logical = `ATTENDEE;CN="${'Name '.repeat(14)}";PARTSTAT=NEEDS-ACTION:mailto:${ME}`;
    const { data } = setAttendeePartstat(`BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\n${logical}`, isMine, 'ACCEPTED');
    const spliced = data.slice(data.indexOf('ATTENDEE;'));
    assert.ok(spliced.includes('\r\n '), 'refolded with CRLF');
    assert.equal(spliced.replace(/\r\n /g, ''), logical.replace('NEEDS-ACTION', 'ACCEPTED'));
  });
});
