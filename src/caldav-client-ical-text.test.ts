import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { extractVEvent } from './ical-components.js';
import { findValueBoundary } from './ical-line.js';
import { parseICalValue, parseAllICalProperties } from './ical-properties.js';
import { escapeICalText, quoteParamValue, unescapeICalText } from './ical-text.js';
import { extractTzidParam } from './ical-zone-params.js';

// requireNonEmpty / validateClearFields are owned by src/coerce.ts and covered
// there (including the InvalidInputError class the calendar tools depend on for
// their InvalidParams mapping), so they are not re-tested here.

describe('extractVEvent', () => {
  it('runs in linear time on a long whitespace run inside a line', () => {
    const n = 100_000;
    const started = performance.now();
    extractVEvent(`BEGIN:VCALENDAR\r\nBEGIN:VEVENT${' '.repeat(n)}x\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n`);
    const elapsed = performance.now() - started;
    assert.ok(elapsed < 1000, `took ${Math.round(elapsed)} ms`);
  });

  it('reads a BEGIN/END:VEVENT line with trailing spaces, tabs or a stray CR as the marker', () => {
    for (const tail of [' ', '\t', '\r', ' \t\r']) {
      const ical = `BEGIN:VCALENDAR\r\nBEGIN:VEVENT${tail}\r\nUID:u1\r\nEND:VEVENT${tail}\r\nEND:VCALENDAR\r\n`;
      const block = extractVEvent(ical);
      assert.ok(block?.includes('UID:u1'), JSON.stringify(tail));
    }
  });

  it('extracts VEVENT block from iCalendar data', () => {
    const ical = [
      'BEGIN:VCALENDAR',
      'BEGIN:VTIMEZONE',
      'TZID:Europe/Rome',
      'DTSTART:19700101T000000',
      'END:VTIMEZONE',
      'BEGIN:VEVENT',
      'SUMMARY:Test Event',
      'DTSTART;TZID=Europe/Rome:20260320T083000',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');

    const vevent = extractVEvent(ical);
    // Extraction returns null when it finds no VEVENT, and every assertion below
    // reads the block: say so here, so a regression that stops finding the block at
    // all reports that instead of a null dereference.
    assert.ok(vevent, 'expected a VEVENT block to be extracted');
    assert.ok(vevent.includes('SUMMARY:Test Event'));
    assert.ok(vevent.includes('DTSTART;TZID=Europe/Rome:20260320T083000'));
    assert.ok(!vevent.includes('VTIMEZONE'));
    assert.ok(!vevent.includes('TZID:Europe/Rome'));
  });

  it('returns null when the stored record holds no event', () => {
    const data = 'no vevent here';
    assert.equal(extractVEvent(data), null);
  });

  it('ignores VTIMEZONE DTSTART when extracting VEVENT', () => {
    const ical = [
      'BEGIN:VCALENDAR',
      'BEGIN:VTIMEZONE',
      'TZID:Europe/Rome',
      'BEGIN:STANDARD',
      'DTSTART:19701025T030000',
      'RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU',
      'END:STANDARD',
      'END:VTIMEZONE',
      'BEGIN:VEVENT',
      'DTSTART;TZID=Europe/Rome:20260320T083000',
      'SUMMARY:Meeting',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');

    const vevent = extractVEvent(ical);
    assert.ok(vevent, 'expected a VEVENT block to be extracted');
    // Should only have the VEVENT DTSTART, not the VTIMEZONE one
    const dtstartMatches = vevent.match(/DTSTART/g);
    assert.equal(dtstartMatches?.length, 1);
    assert.ok(vevent.includes('20260320T083000'));
  });
});

describe('parseICalValue', () => {
  it('handles simple KEY:value format', () => {
    const vevent = 'SUMMARY:Test Event\nDTSTART:20260320T083000Z';
    assert.equal(parseICalValue(vevent, 'SUMMARY'), 'Test Event');
    assert.equal(parseICalValue(vevent, 'DTSTART'), '20260320T083000Z');
  });

  it('handles parameterized KEY;TZID=...:value format', () => {
    const vevent = 'DTSTART;TZID=Europe/Rome:20260320T083000\nSUMMARY:Test';
    assert.equal(parseICalValue(vevent, 'DTSTART'), '20260320T083000');
  });

  it('handles VALUE=DATE format', () => {
    const vevent = 'DTSTART;VALUE=DATE:20260324\nDTEND;VALUE=DATE:20260325';
    assert.equal(parseICalValue(vevent, 'DTSTART'), '20260324');
    assert.equal(parseICalValue(vevent, 'DTEND'), '20260325');
  });

  it('returns undefined for missing keys', () => {
    const vevent = 'SUMMARY:Test';
    assert.equal(parseICalValue(vevent, 'LOCATION'), undefined);
  });

  // #102: RFC 5545 whitespace inside a property VALUE is significant, so a free-text
  // property must read back exactly as stored rather than silently losing padding.
  it('does not trim a free-text value', () => {
    const vevent = 'SUMMARY:  padded  ';
    assert.equal(parseICalValue(vevent, 'SUMMARY'), '  padded  ');
  });

  it('handles line folding (continuation lines)', () => {
    const vevent = 'DESCRIPTION:This is a long\n description that wraps\nSUMMARY:Test';
    assert.equal(parseICalValue(vevent, 'DESCRIPTION'), 'This is a longdescription that wraps');
  });

  // #102: a lone trailing `\r` (no following `\n`) is not a line break to `icalContentLines`,
  // so it survives inside the LAST physical line's text — including a folded continuation
  // line's — and only the first physical line got the `\r$` strip before unfolding.
  it('strips a lone trailing \\r left on the last folded continuation line', () => {
    const vevent = 'SUMMARY:abc\r\n more\r';
    assert.equal(parseICalValue(vevent, 'SUMMARY'), 'abcmore');
  });
});

describe('escapeICalText', () => {
  it('escapes backslashes', () => {
    assert.equal(escapeICalText('path\\to\\file'), 'path\\\\to\\\\file');
  });

  it('escapes semicolons', () => {
    assert.equal(escapeICalText('a;b;c'), 'a\\;b\\;c');
  });

  it('escapes commas', () => {
    assert.equal(escapeICalText('Room A, Building 1'), 'Room A\\, Building 1');
  });

  it('escapes newlines', () => {
    assert.equal(escapeICalText('line1\nline2'), 'line1\\nline2');
    assert.equal(escapeICalText('line1\r\nline2'), 'line1\\nline2');
  });

  it('leaves plain text unchanged', () => {
    assert.equal(escapeICalText('Team Standup'), 'Team Standup');
  });

  it('prevents ICS property injection via CRLF', () => {
    const malicious = 'Meeting\r\nATTENDEE:mailto:attacker@evil.com';
    const escaped = escapeICalText(malicious);
    // No literal newlines means the injected ATTENDEE stays inside the text value,
    // not on its own ICS property line
    assert.ok(!escaped.includes('\n'), 'escaped text must not contain literal newlines');
    assert.ok(!escaped.includes('\r'), 'escaped text must not contain literal carriage returns');
    assert.equal(escaped, 'Meeting\\nATTENDEE:mailto:attacker@evil.com');
  });

  it('prevents injection of extra VEVENT components', () => {
    const malicious = 'Meeting\r\nEND:VEVENT\r\nBEGIN:VEVENT\r\nSUMMARY:Injected';
    const escaped = escapeICalText(malicious);
    // No literal newlines means the injected properties stay inside the SUMMARY value
    assert.ok(!escaped.includes('\n'), 'escaped text must not contain literal newlines');
    assert.ok(!escaped.includes('\r'), 'escaped text must not contain literal carriage returns');
    // The entire payload is on one logical ICS line, so END:VEVENT can't terminate the block
    assert.ok(escaped.startsWith('Meeting\\n'), 'newlines should be escaped, not literal');
  });
});

describe('unescapeICalText', () => {
  it('unescapes newlines', () => {
    assert.equal(unescapeICalText('line1\\nline2'), 'line1\nline2');
    assert.equal(unescapeICalText('line1\\Nline2'), 'line1\nline2');
  });

  it('unescapes semicolons and commas', () => {
    assert.equal(unescapeICalText('a\\;b\\;c'), 'a;b;c');
    assert.equal(unescapeICalText('Room A\\, Building 1'), 'Room A, Building 1');
  });

  it('unescapes backslashes', () => {
    assert.equal(unescapeICalText('path\\\\to\\\\file'), 'path\\to\\file');
  });

  it('decodes an escaped backslash followed by "n" as a literal backslash + n, not a newline', () => {
    // "\\n" in iCal = an escaped backslash ("\\") followed by a literal "n".
    // A chained-replace implementation corrupts this into "\<newline>".
    assert.equal(unescapeICalText('\\\\n'), '\\n');
    assert.equal(unescapeICalText('C:\\\\next'), 'C:\\next');
  });

  it('handles literal backslash followed by comma', () => {
    assert.equal(unescapeICalText('\\\\,'), '\\,');
  });

  it('round-trips with escapeICalText', () => {
    for (const original of ['plain', 'a;b,c', 'line1\nline2', 'back\\slash', 'C:\\next', 'mix\n;,\\end']) {
      assert.equal(unescapeICalText(escapeICalText(original)), original);
    }
  });

  it('leaves plain text unchanged', () => {
    assert.equal(unescapeICalText('Team Standup'), 'Team Standup');
  });
});



describe('findValueBoundary', () => {
  it('finds colon in simple property', () => {
    assert.equal(findValueBoundary('SUMMARY:Test'), 7);
  });

  it('skips colons inside quoted parameter values', () => {
    const line = 'ATTENDEE;DELEGATED-FROM="mailto:boss@example.com";CN="Smith, John":mailto:john@example.com';
    const idx = findValueBoundary(line);
    assert.equal(line.substring(idx + 1), 'mailto:john@example.com');
  });

  it('handles ALTREP with URL', () => {
    const line = 'DESCRIPTION;ALTREP="http://example.com/desc":Plain text';
    const idx = findValueBoundary(line);
    assert.equal(line.substring(idx + 1), 'Plain text');
  });

  it('returns -1 when no colon found', () => {
    assert.equal(findValueBoundary('NOCOLON'), -1);
  });
});

describe('extractTzidParam', () => {
  it('extracts an unquoted TZID', () => {
    assert.equal(extractTzidParam('DTSTART;TZID=Europe/Paris:20260401T090000'), 'Europe/Paris');
  });

  it('extracts a quoted TZID, quotes included, AS STORED', () => {
    assert.equal(extractTzidParam('DTSTART;TZID="Custom/Zone":20260401T090000'), '"Custom/Zone"');
  });

  it('accepts a params-only string with no value boundary at all', () => {
    assert.equal(extractTzidParam('DTSTART;TZID=Europe/Paris'), 'Europe/Paris');
  });

  it('returns undefined when there is no TZID parameter', () => {
    assert.equal(extractTzidParam('DTSTART:20260401T090000'), undefined);
  });

  it('returns undefined, not empty string, for an empty TZID value', () => {
    assert.equal(extractTzidParam('DTSTART;TZID=;X-FOO=1:20260401T090000'), undefined);
  });

  it('ignores a ;TZID= trapped inside another parameter\'s quoted value', () => {
    assert.equal(
      extractTzidParam('DTSTART;X-FOO=";TZID=trap";TZID=Europe/Paris:20260401T090000'),
      'Europe/Paris',
    );
  });

  it('never matches a ;TZID= sitting in the property VALUE, only in the parameters', () => {
    assert.equal(extractTzidParam('DESCRIPTION:call re ;TZID=Europe/Paris'), undefined);
  });

  it('the first TZID parameter wins when one is repeated (malformed input)', () => {
    assert.equal(extractTzidParam('DTSTART;TZID=Europe/Paris;TZID=America/New_York:20260401T090000'), 'Europe/Paris');
  });
});

describe('parseAllICalProperties', () => {
  it('returns multiple ATTENDEEs', () => {
    const vevent = [
      'BEGIN:VEVENT',
      'ATTENDEE;CN=Alice:mailto:alice@example.com',
      'ATTENDEE;CN=Bob:mailto:bob@example.com',
      'SUMMARY:Test',
      'END:VEVENT',
    ].join('\n');
    const results = parseAllICalProperties(vevent, 'ATTENDEE');
    assert.equal(results.length, 2);
    assert.ok(results[0].includes('alice@'));
    assert.ok(results[1].includes('bob@'));
  });

  it('returns empty array when none found', () => {
    const vevent = 'BEGIN:VEVENT\nSUMMARY:Test\nEND:VEVENT';
    assert.deepEqual(parseAllICalProperties(vevent, 'ATTENDEE'), []);
  });

  it('handles folded ATTENDEE lines', () => {
    const vevent = [
      'BEGIN:VEVENT',
      'ATTENDEE;CN=Very Long Name;PARTSTAT=ACCEPTED:mailto:long',
      ' name@example.com',
      'SUMMARY:Test',
      'END:VEVENT',
    ].join('\n');
    const results = parseAllICalProperties(vevent, 'ATTENDEE');
    assert.equal(results.length, 1);
    assert.ok(results[0].includes('longname@example.com'));
  });

  it('handles CRLF input', () => {
    const vevent = 'BEGIN:VEVENT\r\nATTENDEE;CN=Alice:mailto:a@b.example\r\nEND:VEVENT';
    const results = parseAllICalProperties(vevent, 'ATTENDEE');
    assert.equal(results.length, 1);
    assert.ok(!results[0].includes('\r'));
  });

  it('does not match partial property names', () => {
    const vevent = 'BEGIN:VEVENT\nATTENDEE-X:foo\nATTENDEE:bar\nEND:VEVENT';
    const results = parseAllICalProperties(vevent, 'ATTENDEE');
    assert.equal(results.length, 1);
    assert.equal(results[0], 'ATTENDEE:bar');
  });
});

describe('quoteParamValue', () => {
  it('returns unquoted for simple values', () => {
    assert.equal(quoteParamValue('Alice'), 'Alice');
  });

  it('quotes values with comma', () => {
    assert.equal(quoteParamValue('Doe, John'), '"Doe, John"');
  });

  it('quotes values with semicolon', () => {
    assert.equal(quoteParamValue('A;B'), '"A;B"');
  });

  it('replaces double quotes with single quotes', () => {
    assert.equal(quoteParamValue('He said "hi"'), '"He said \'hi\'"');
  });

  it('strips newlines to prevent injection', () => {
    // Colon in result triggers DQUOTE quoting — that's correct
    assert.equal(quoteParamValue('Alice\r\nX-EVIL:payload'), '"Alice X-EVIL:payload"');
  });

  it('strips the remaining control characters and the C1 range', () => {
    assert.equal(quoteParamValue('Ali\x00ce\x07'), 'Alice');
    assert.equal(quoteParamValue('Ali\x1Bce'), 'Alice');
    assert.equal(quoteParamValue('Ali\x7Fce\x9B'), 'Alice');
  });

  it('strips the bidi overrides and isolates that would reorder the rendered name', () => {
    assert.equal(quoteParamValue('\u202EAlice'), 'Alice');
    assert.equal(quoteParamValue('Ali\u2066ce\u2069'), 'Alice');
  });

  it('strips lone surrogates and keeps a surrogate pair whole', () => {
    assert.equal(quoteParamValue('Ali\uD83Dce\uDE00'), 'Alice');
    assert.equal(quoteParamValue('Alice \ud83d\ude00'), 'Alice \ud83d\ude00');
  });

  it('keeps the plain left/right marks, which appear in real Arabic and Hebrew names', () => {
    // LRM/RLM carry no nesting scope and cannot reorder the text around them,
    // so stripping them would corrupt a legitimate name for no security gain.
    assert.equal(quoteParamValue('\u05D3\u05D5\u05D3\u200E'), '\u05D3\u05D5\u05D3\u200E');
    assert.equal(quoteParamValue('\u200F\u0645\u062D\u0645\u062F'), '\u200F\u0645\u062D\u0645\u062F');
  });

  it('keeps horizontal tab, which is legal in a quoted parameter value', () => {
    assert.equal(quoteParamValue('Ali\tce'), 'Ali\tce');
  });
});

describe('parseICalValue with CRLF and folded lines', () => {
  it('handles CRLF input with folded lines', () => {
    const vevent = 'DESCRIPTION:This is a long\r\n description that wraps\r\nSUMMARY:Test';
    assert.equal(parseICalValue(vevent, 'DESCRIPTION'), 'This is a longdescription that wraps');
  });

  it('uses quote-aware colon detection', () => {
    const vevent = 'ATTENDEE;DELEGATED-FROM="mailto:boss@example.com":mailto:alice@example.com\nSUMMARY:Test';
    assert.equal(parseICalValue(vevent, 'ATTENDEE'), 'mailto:alice@example.com');
  });
});

describe('escapeICalText control-character hardening', () => {
  it('escapes a bare CR as \\n instead of passing it through', () => {
    assert.equal(escapeICalText('Standup\rATTENDEE:mailto:x@example.com'),
      'Standup\\nATTENDEE:mailto:x@example.com');
  });

  it('still escapes CRLF and LF as \\n', () => {
    assert.equal(escapeICalText('a\r\nb\nc'), 'a\\nb\\nc');
  });

  it('strips other control characters', () => {
    assert.equal(escapeICalText('a\x00b\x08c\x7Fd'), 'abcd');
  });

  it('keeps horizontal tabs (legal in iCal TEXT)', () => {
    assert.equal(escapeICalText('a\tb'), 'a\tb');
  });

  it('strips C1 controls and the bidi overrides and isolates', () => {
    assert.equal(escapeICalText('a\u0085b\u009Fc\u202Ed\u2067e'), 'abcde');
  });

  it('keeps LRM and RLM', () => {
    assert.equal(escapeICalText('a\u200Eb\u200Fc'), 'a\u200Eb\u200Fc');
  });

  it('strips lone surrogates and keeps a surrogate pair whole', () => {
    assert.equal(escapeICalText('a\uD83Db\uDE00c\uDE00\uD83Dd'), 'abcd');
    assert.equal(escapeICalText('a\uD83D\uDE00b'), 'a\uD83D\uDE00b');
  });
});
