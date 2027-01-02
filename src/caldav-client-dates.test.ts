import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { parseICalDateAsUTC } from './caldav-window.js';
import { formatICalDate, validateAndFormatICalDate, toICalUTC } from './ical-dates.js';

describe('formatICalDate', () => {
  it('formats datetime without timezone', () => {
    assert.equal(formatICalDate('20260320T083000'), '2026-03-20T08:30:00');
  });

  it('formats datetime with Z suffix', () => {
    assert.equal(formatICalDate('20260320T083000Z'), '2026-03-20T08:30:00Z');
  });

  it('formats all-day date', () => {
    assert.equal(formatICalDate('20260324'), '2026-03-24');
  });

  it('returns undefined for undefined input', () => {
    assert.equal(formatICalDate(undefined), undefined);
  });

  it('returns cleaned string for unrecognized formats', () => {
    assert.equal(formatICalDate('something-else'), 'something-else');
  });

  it('strips carriage returns', () => {
    assert.equal(formatICalDate('20260320T083000\r'), '2026-03-20T08:30:00');
  });
});

describe('validateAndFormatICalDate', () => {
  it('accepts and formats date-only', () => {
    assert.equal(validateAndFormatICalDate('2026-04-18', 'start'), '20260418');
  });

  it('accepts and formats UTC datetime', () => {
    assert.equal(validateAndFormatICalDate('2026-04-18T10:00:00Z', 'start'), '20260418T100000Z');
  });

  it('accepts and normalizes positive offset to UTC', () => {
    assert.equal(validateAndFormatICalDate('2026-04-18T10:00:00+02:00', 'start'), '20260418T080000Z');
  });

  it('accepts and normalizes negative offset to UTC', () => {
    assert.equal(validateAndFormatICalDate('2026-04-18T10:00:00-05:00', 'start'), '20260418T150000Z');
  });

  it('accepts floating datetime (no zone)', () => {
    assert.equal(validateAndFormatICalDate('2026-04-18T10:00:00', 'start'), '20260418T100000');
  });

  it('accepts a colon-less offset', () => {
    assert.equal(validateAndFormatICalDate('2026-04-18T10:00:00+0200', 'start'), '20260418T080000Z');
  });

  it('refuses an hour, minute or second out of range in every form', () => {
    for (const value of [
      '2026-03-20T24:00:00', '2026-03-20T24:00:00Z', '2026-03-20T24:00:00+10:00',
      '2026-03-20T10:60:00', '2026-03-20T10:00:60', '2026-03-20T99:00:00',
    ]) {
      assert.throws(() => validateAndFormatICalDate(value, 'start'), /start has a time out of range/, value);
    }
    assert.equal(validateAndFormatICalDate('2026-03-20T23:59:59', 'start'), '20260320T235959');
  });

  it('refuses an offset the pattern admits but the Date parser cannot read, echoing the value', () => {
    for (const value of ['2026-01-01T10:00:00+12:3', '2026-01-01T10:00:00+123', '2026-01-01T10:00:00+99:99']) {
      assert.throws(
        () => validateAndFormatICalDate(` ${value} `, 'end'),
        (err: Error) => {
          assert.equal(err.name, 'InvalidInputError', value);
          assert.equal(err.message, `end is not a valid datetime (got: ${value})`);
          return true;
        },
      );
    }
  });

  it('rejects CRLF injection attempt', () => {
    assert.throws(
      () => validateAndFormatICalDate('2026-04-18T10:00:00Z\r\nATTENDEE:mailto:attacker@example.com', 'start'),
      /control characters/,
    );
  });

  it('rejects bare LF injection attempt', () => {
    assert.throws(
      () => validateAndFormatICalDate('2026-04-18T10:00:00Z\nATTENDEE:mailto:attacker@example.com', 'start'),
      /control characters/,
    );
  });

  it('rejects null byte', () => {
    assert.throws(
      () => validateAndFormatICalDate('2026-04-18T10:00:00Z\0', 'start'),
      /control characters/,
    );
  });

  it('rejects malformed date', () => {
    assert.throws(
      () => validateAndFormatICalDate('not-a-date', 'start'),
      /must be ISO-8601/,
    );
  });

  it('rejects extra trailing content', () => {
    assert.throws(
      () => validateAndFormatICalDate('2026-04-18T10:00:00Z bonus', 'start'),
      /must be ISO-8601/,
    );
  });

  it('rejects non-string input', () => {
    assert.throws(
      () => validateAndFormatICalDate(undefined as any, 'start'),
      /must be a string/,
    );
  });

  it('throws with field name in error', () => {
    try {
      validateAndFormatICalDate('garbage', 'event.end');
      assert.fail('should have thrown');
    } catch (e) {
      assert.match((e as Error).message, /event\.end/);
    }
  });

  it('rejects a day its month does not have, in either form', () => {
    // new Date() rolls 2026-02-31 forward to 3 March, so accepting it would create the
    // event on a day the caller never named and report success.
    assert.throws(() => validateAndFormatICalDate('2026-02-31', 'start'), /not a real calendar date/);
    assert.throws(() => validateAndFormatICalDate('2026-02-31T10:00:00Z', 'start'), /not a real calendar date/);
    assert.throws(() => validateAndFormatICalDate('2026-06-31T10:00:00', 'start'), /not a real calendar date/);
  });

  it('refuses year 0000, which RFC 5545 DATE and DATE-TIME cannot name', () => {
    assert.throws(() => validateAndFormatICalDate('0000-01-01', 'start'), /: start has year 0000; the year must be 0001-9999 \(got: 0000-01-01\)$/);
    assert.throws(() => validateAndFormatICalDate('0000-01-01T10:00:00Z', 'start'), /start has year 0000/);
    assert.equal(validateAndFormatICalDate('0001-01-01', 'start'), '00010101');
  });

  it('refuses an offset datetime that falls in year 0000 once converted to UTC', () => {
    assert.throws(
      () => validateAndFormatICalDate('0001-01-01T00:00:00+05:00', 'start'),
      /start falls in year 0000 once converted to UTC/,
    );
    assert.equal(validateAndFormatICalDate('0001-01-01T05:00:00+05:00', 'start'), '00010101T000000Z');
  });

  it('refuses an offset datetime that falls past year 9999 once converted to UTC', () => {
    assert.throws(
      () => validateAndFormatICalDate('9999-12-31T23:00:00-05:00', 'start'),
      /: start falls in year 10000 once converted to UTC; the year must be 0001-9999 \(got: /,
    );
    assert.equal(validateAndFormatICalDate('9999-12-31T18:59:59-05:00', 'start'), '99991231T235959Z');
  });

  it('classes every rejection as caller-fixable input', () => {
    for (const bad of ['garbage', '2026-02-31', '2026-04-18T10:00:00Z\r\nX', 42 as any]) {
      assert.throws(
        () => validateAndFormatICalDate(bad, 'start'),
        (err: unknown) => err instanceof Error && err.name === 'InvalidInputError',
      );
    }
  });

  it('trims surrounding whitespace before deciding the form', () => {
    // Untrimmed, ' 2026-04-18 ' misses the date-only shape and would be read as an
    // instant instead of an all-day value.
    assert.equal(validateAndFormatICalDate('  2026-04-18  ', 'start'), '20260418');
    assert.equal(validateAndFormatICalDate(' 2026-04-18T10:00:00Z ', 'start'), '20260418T100000Z');
  });
});

describe('toICalUTC', () => {
  it('converts timezone offset to UTC', () => {
    assert.equal(toICalUTC('2026-04-07T18:45:00+10:00'), '20260407T084500Z');
  });

  it('converts negative timezone offset to UTC', () => {
    assert.equal(toICalUTC('2026-04-07T08:45:00-05:00'), '20260407T134500Z');
  });

  it('handles UTC input (Z suffix)', () => {
    assert.equal(toICalUTC('2026-04-07T08:45:00Z'), '20260407T084500Z');
  });

  it('preserves floating time (no offset) without converting to UTC', () => {
    assert.equal(toICalUTC('2026-04-07T18:45:00'), '20260407T184500');
  });

  it('throws on invalid date input', () => {
    assert.throws(() => toICalUTC('not-a-date'), /Invalid date: "not-a-date"/);
  });

  it('handles midnight boundary crossing', () => {
    assert.equal(toICalUTC('2026-04-07T23:55:00+12:00'), '20260407T115500Z');
  });

  it('throws on date-only input', () => {
    assert.throws(() => toICalUTC('2026-04-01'), /date-only input must be handled by caller/);
  });
});

describe('parseICalDateAsUTC', () => {
  it('interprets naive datetimes as UTC regardless of process TZ', () => {
    const d = parseICalDateAsUTC('2026-03-20T09:30:00');
    assert.equal(d.getTime(), Date.UTC(2026, 2, 20, 9, 30, 0));
  });

  it('handles explicit Z', () => {
    assert.equal(parseICalDateAsUTC('2026-03-20T09:30:00Z').getTime(), Date.UTC(2026, 2, 20, 9, 30, 0));
  });

  it('handles offsets', () => {
    assert.equal(parseICalDateAsUTC('2026-03-20T10:30:00+01:00').getTime(), Date.UTC(2026, 2, 20, 9, 30, 0));
  });

  it('handles date-only as UTC midnight', () => {
    assert.equal(parseICalDateAsUTC('2026-03-20').getTime(), Date.UTC(2026, 2, 20));
  });
});
