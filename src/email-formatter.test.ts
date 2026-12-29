import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { simplifyEmail, formatAddress, toLocalIso, setDefaultTimezone, formatReplyDate, KEYWORD_FLAGS, bodyTextUnavailableReason, htmlValueMissing } from './email-formatter.js';
import { coerceRecipients, parseAddress } from './coerce.js';

describe('formatAddress', () => {
  it('formats name and email', () => {
    assert.equal(formatAddress({ name: 'Alice', email: 'alice@example.com' }), 'Alice <alice@example.com>');
  });

  it('returns email only when no name', () => {
    assert.equal(formatAddress({ email: 'bob@example.com' }), 'bob@example.com');
  });

  it('returns unknown for null/undefined', () => {
    assert.equal(formatAddress(null as any), 'unknown');
    assert.equal(formatAddress(undefined as any), 'unknown');
  });
});

describe('a person in a simplified email', () => {
  it('comes back through a recipient field as the one recipient with the same name', () => {
    for (const name of [
      'ann@example.com via List', 'old@example.com', 'Acme; Sales', 'Smith, John', '5" Pipe', 'Ann (ann@example.com)',
      'Bob <b>', '"Ann" and "Bob"', 'back\\slash, Co', 'plain\\slash', "'ann@example.com' via List",
    ]) {
      const stored = { name, email: 'list@example.com' };
      const email = simplifyEmail({ id: 'e1', from: [stored], to: [stored], cc: [stored], bcc: [stored], replyTo: [stored] });
      for (const shown of [email.from, email.to?.[0], email.cc?.[0], email.bcc?.[0], email.replyTo?.[0]]) {
        for (const to of [shown, [shown]]) {
          assert.deepEqual(coerceRecipients({ to }).to?.map(parseAddress), [stored], shown);
        }
      }
    }
  });

  it('is quoted only when the name holds a character that would be misread', () => {
    const from = (name: string) => simplifyEmail({ id: 'e1', from: [{ name, email: 'a@example.com' }] }).from;
    assert.equal(from("Ann O'Neil (Sales): 1"), "Ann O'Neil (Sales): 1 <a@example.com>");
    assert.equal(from('5" \\ Pipe'), '"5\\" \\\\ Pipe" <a@example.com>');
    // The attribution line of a quoted reply shows the name as stored.
    assert.equal(formatAddress({ name: 'Smith, John', email: 'a@example.com' }), 'Smith, John <a@example.com>');
  });
});

describe('toLocalIso', () => {
  const utc = '2026-03-01T12:00:00Z';

  it('renders a whole-hour zone with offset (Brisbane, +10:00)', () => {
    assert.equal(toLocalIso(utc, 'Australia/Brisbane'), '2026-03-01T22:00:00+10:00');
  });

  it('renders a half-hour zone (Kolkata, +05:30)', () => {
    assert.equal(toLocalIso(utc, 'Asia/Kolkata'), '2026-03-01T17:30:00+05:30');
  });

  it('renders a 45-minute zone (Eucla, +08:45)', () => {
    assert.equal(toLocalIso(utc, 'Australia/Eucla'), '2026-03-01T20:45:00+08:45');
  });

  it('renders UTC as +00:00, not Z', () => {
    assert.equal(toLocalIso(utc, 'UTC'), '2026-03-01T12:00:00+00:00');
  });

  it('applies the correct offset for a DST-inactive instant (New York, Jan, -05:00)', () => {
    assert.equal(toLocalIso('2026-01-15T12:00:00Z', 'America/New_York'), '2026-01-15T07:00:00-05:00');
  });

  it('applies the correct offset for a DST-active instant (New York, Jul, -04:00)', () => {
    assert.equal(toLocalIso('2026-07-15T12:00:00Z', 'America/New_York'), '2026-07-15T08:00:00-04:00');
  });

  it('renders an instant whose zone offset has seconds in UTC instead (Monrovia 1920, -00:44:30)', () => {
    const out = toLocalIso('1920-05-01T00:00:00Z', 'Africa/Monrovia');
    assert.equal(out, '1920-05-01T00:00:00+00:00');
    assert.equal(new Date(out).toISOString(), '1920-05-01T00:00:00.000Z');
  });

  it('returns the input unchanged when the rendered year passes 9999 (#258)', () => {
    assert.equal(toLocalIso('9999-12-31T23:59:59Z', 'Australia/Sydney'), '9999-12-31T23:59:59Z');
  });

  it('returns the input unchanged when the rendered year is not four digits (#258)', () => {
    assert.equal(toLocalIso('0001-01-01T00:00:00Z', 'UTC'), '0001-01-01T00:00:00Z');
  });

  it('falls back gracefully on an invalid timezone (never throws)', () => {
    let out: string | undefined;
    assert.doesNotThrow(() => {
      out = toLocalIso(utc, 'Not/ARealZone');
    });
    // Either the host-zone render or the untouched UTC string — never empty.
    assert.ok(typeof out === 'string' && out!.length > 0);
  });

  it('honors the module default set by setDefaultTimezone', () => {
    try {
      setDefaultTimezone('Asia/Kolkata');
      assert.equal(toLocalIso(utc), '2026-03-01T17:30:00+05:30');
      // Explicit option overrides the module default.
      assert.equal(toLocalIso(utc, 'Australia/Brisbane'), '2026-03-01T22:00:00+10:00');
    } finally {
      setDefaultTimezone(undefined);
    }
  });
});

describe('formatReplyDate', () => {
  it('renders the exact captured Fastmail format in local time with an ASCII space before AM/PM', () => {
    const s = formatReplyDate('2026-06-15T03:29:02Z', 'Australia/Sydney');
    assert.equal(s, 'Mon, Jun 15, 2026, at 1:29 PM');           // AEST +10, seasonally stable
    assert.equal(s.includes(String.fromCharCode(0x202f)), false); // no U+202F narrow no-break space
    assert.equal(s.includes(String.fromCharCode(0x00a0)), false); // no U+00A0 either
  });
  it('is local, not UTC — same instant, different hour, same weekday', () => {
    assert.equal(formatReplyDate('2026-06-15T03:29:02Z', 'UTC'), 'Mon, Jun 15, 2026, at 3:29 AM');
  });
  it('renders midnight as 12:14 AM (hour12 boundary), not 0:14 or 24:14', () => {
    // 2026-06-14T14:14Z is 2026-06-15 00:14 in Sydney (+10).
    assert.equal(formatReplyDate('2026-06-14T14:14:00Z', 'Australia/Sydney'), 'Mon, Jun 15, 2026, at 12:14 AM');
  });
  it('honors the module default timezone', () => {
    try {
      setDefaultTimezone('UTC');
      assert.equal(formatReplyDate('2026-06-15T03:29:02Z'), 'Mon, Jun 15, 2026, at 3:29 AM');
    } finally {
      setDefaultTimezone(undefined);
    }
  });
  it('returns "" (never "Invalid Date") for absent/unparseable input', () => {
    assert.equal(formatReplyDate(undefined, 'UTC'), '');
    assert.equal(formatReplyDate(null, 'UTC'), '');
    assert.equal(formatReplyDate('', 'UTC'), '');
    assert.equal(formatReplyDate('not-a-date', 'UTC'), '');
  });
  it('falls back to a working zone for a bad IANA name (never throws)', () => {
    // The fallback is the host's zone, so the expected text is derived from it rather than fixed.
    const s = formatReplyDate('2026-06-15T03:29:02Z', 'Not/AZone');
    assert.match(s, /^[A-Z][a-z]{2}, [A-Z][a-z]{2} \d{1,2}, 2026, at \d{1,2}:\d{2} [AP]M$/);
    assert.equal(s, formatReplyDate('2026-06-15T03:29:02Z', Intl.DateTimeFormat().resolvedOptions().timeZone));
  });
});

describe('simplifyEmail', () => {
  it('extracts all fields from a standard email', () => {
    const raw = {
      id: 'e1',
      threadId: 't1',
      messageId: ['msg-1@example.com'],
      references: ['msg-0@example.com'],
      subject: 'Hello',
      from: [{ name: 'Alice', email: 'alice@example.com' }],
      to: [{ name: 'Bob', email: 'bob@example.com' }],
      cc: [{ email: 'carol@example.com' }],
      bcc: [{ email: 'secret@example.com' }],
      receivedAt: '2026-03-01T12:00:00Z',
      inReplyTo: ['msg-0@example.com'],
      keywords: { $seen: true, $flagged: true },
      textBody: [{ partId: '1', type: 'text/plain' }],
      htmlBody: [{ partId: '2', type: 'text/html', size: 2210 }],
      bodyValues: {
        '1': { value: 'Hello world' },
        '2': { value: '<p>Hello world</p>' },
      },
      attachments: [
        { name: 'doc.pdf', type: 'application/pdf', size: 1024, blobId: 'b1' },
      ],
    };

    // Explicit timezone: the module default is process-global mutable state
    // shared across all tests in this single tsx process, so pin the zone here
    // to keep the date assertion deterministic regardless of host TZ.
    const result = simplifyEmail(raw, { timezone: 'Australia/Brisbane' });

    assert.equal(result.id, 'e1');
    assert.equal(result.threadId, 't1');
    assert.deepEqual(result.messageId, ['msg-1@example.com']);
    assert.deepEqual(result.references, ['msg-0@example.com']);
    assert.equal(result.subject, 'Hello');
    assert.equal(result.from, 'Alice <alice@example.com>');
    assert.deepEqual(result.to, ['Bob <bob@example.com>']);
    assert.deepEqual(result.cc, ['carol@example.com']);
    assert.deepEqual(result.bcc, ['secret@example.com']);
    // Brisbane is UTC+10 year-round (no DST): 12:00Z → 22:00+10:00 same day.
    assert.equal(result.date, '2026-03-01T22:00:00+10:00');
    assert.equal(result.isReply, true);
    assert.equal(result.isRead, true);
    assert.equal(result.isFlagged, true);
    assert.equal(result.bodyText, 'Hello world');
    // bodyHtml omitted by default, bodyHtmlSize (the HTML part's size in bytes) instead
    assert.equal(result.bodyHtml, undefined);
    assert.equal(result.bodyHtmlSize, 2210);
    assert.equal(result.attachments!.length, 1);
    assert.equal(result.attachments![0].name, 'doc.pdf');
    assert.equal(result.attachments![0].contentType, 'application/pdf');
    assert.equal(result.attachments![0].size, 1024);
    assert.equal(result.attachments![0].blobId, 'b1');
  });

  it('returns null bodyText for HTML-only email', () => {
    const raw = {
      id: 'e2',
      textBody: [],
      htmlBody: [{ partId: 'h', type: 'text/html' }],
      bodyValues: { h: { value: '<b>Bold</b>' } },
    };
    const result = simplifyEmail(raw);
    assert.equal(result.bodyText, undefined);
    assert.equal(result.bodyHtml, '<b>Bold</b>');
  });

  it('returns null bodyHtml for plain-text-only email', () => {
    const raw = {
      id: 'e3',
      textBody: [{ partId: 't', type: 'text/plain' }],
      htmlBody: [],
      bodyValues: { t: { value: 'Just text' } },
    };
    const result = simplifyEmail(raw);
    assert.equal(result.bodyText, 'Just text');
    assert.equal(result.bodyHtml, undefined);
  });

  it('omits bodies when bodyValues is missing', () => {
    const raw = {
      id: 'e4',
      textBody: [{ partId: '1', type: 'text/plain' }],
      htmlBody: [{ partId: '2', type: 'text/html' }],
    };
    const result = simplifyEmail(raw);
    assert.equal(result.bodyText, undefined);
    assert.equal(result.bodyHtml, undefined);
  });

  it('omits bodies when bodyValues is empty', () => {
    const raw = {
      id: 'e5',
      textBody: [{ partId: '1', type: 'text/plain' }],
      bodyValues: {},
    };
    const result = simplifyEmail(raw);
    assert.equal(result.bodyText, undefined);
  });

  it('concatenates multi-part text bodies', () => {
    const raw = {
      id: 'e6',
      textBody: [
        { partId: 'a', type: 'text/plain' },
        { partId: 'b', type: 'text/plain' },
      ],
      bodyValues: {
        a: { value: 'Part one' },
        b: { value: 'Part two' },
      },
    };
    const result = simplifyEmail(raw);
    assert.equal(result.bodyText, 'Part one\nPart two');
  });

  it('surfaces isTruncated flag', () => {
    const raw = {
      id: 'e7',
      textBody: [{ partId: 't', type: 'text/plain' }],
      bodyValues: { t: { value: 'Partial...', isTruncated: true } },
    };
    const result = simplifyEmail(raw);
    assert.match(result.bodyText!, /\[body truncated\]/);
  });

  it('surfaces isEncodingProblem flag', () => {
    const raw = {
      id: 'e8',
      textBody: [{ partId: 't', type: 'text/plain' }],
      bodyValues: { t: { value: 'Garbled', isEncodingProblem: true } },
    };
    const result = simplifyEmail(raw);
    assert.match(result.bodyText!, /\[encoding issues detected\]/);
  });

  it('handles email with attachments', () => {
    const raw = {
      id: 'e9',
      attachments: [
        { name: 'photo.jpg', type: 'image/jpeg', size: 5000, blobId: 'b1' },
        { type: 'image/png', size: 200, blobId: 'b2' },
      ],
    };
    const result = simplifyEmail(raw);
    assert.equal(result.attachments!.length, 2);
    assert.equal(result.attachments![0].contentType, 'image/jpeg');
    assert.equal(result.attachments![0].name, 'photo.jpg');
    assert.equal(result.attachments![1].name, undefined);
    assert.equal(result.attachments![1].contentType, 'image/png');
  });

  it('omits attachments when empty', () => {
    const raw = { id: 'e10' };
    const result = simplifyEmail(raw);
    assert.equal(result.attachments, undefined);
  });

  it('detects reply emails', () => {
    const raw = {
      id: 'e11',
      inReplyTo: ['msg-123@example.com'],
    };
    assert.equal(simplifyEmail(raw).isReply, true);
  });

  it('omits noise-when-false flags but keeps isRead', () => {
    const result = simplifyEmail({ id: 'e12', inReplyTo: [] });
    assert.equal(result.isReply, undefined, 'isReply false should be omitted');
    assert.equal(result.isRead, false, 'isRead false should be preserved (unread is meaningful)');
    assert.equal(result.isFlagged, undefined, 'isFlagged false should be omitted');
    assert.equal(result.isDraft, undefined, 'isDraft false should be omitted');
    assert.equal(result.isAnswered, undefined, 'isAnswered false should be omitted');
    assert.equal(result.isForwarded, undefined, 'isForwarded false should be omitted');
  });

  it('promotes $answered/$forwarded to isAnswered/isForwarded (#49)', () => {
    const result = simplifyEmail({ id: 'e13', keywords: { $answered: true, $forwarded: true } });
    assert.equal(result.isAnswered, true);
    assert.equal(result.isForwarded, true);
    // Promoted flags must NOT also leak into the non-standard passthrough map.
    assert.equal(result.keywords, undefined, 'standard keywords should be consumed by flags, not passed through');
  });

  it('single-source KEYWORD_FLAGS: every keyword promotes to its flag and is excluded from passthrough', () => {
    for (const [kw, flag] of Object.entries(KEYWORD_FLAGS)) {
      const result: any = simplifyEmail({ id: 'k1', keywords: { [kw]: true } });
      assert.equal(result[flag], true, `${kw} should promote to ${flag}`);
      assert.ok(
        result.keywords === undefined || result.keywords[kw] === undefined,
        `${kw} is standard and must not appear in the passthrough keywords map`,
      );
    }
  });

  it('reads a null address entry as unknown', () => {
    const result = simplifyEmail({ id: 'e1', from: [null], to: [null, { email: 'a@example.com' }] });
    assert.equal(result.from, 'unknown');
    assert.deepEqual(result.to, ['unknown', 'a@example.com']);
  });

  it('omits null/empty fields', () => {
    const result = simplifyEmail({ id: 'e15' });
    assert.equal(result.id, 'e15');
    assert.equal(result.subject, '(no subject)');
    assert.equal(result.from, 'unknown');
    // These should all be omitted, not present as null/[]
    assert.equal(result.to, undefined);
    assert.equal(result.cc, undefined);
    assert.equal(result.bcc, undefined);
    assert.equal(result.date, undefined);
    assert.equal(result.threadId, undefined);
    assert.equal(result.messageId, undefined);
    assert.equal(result.references, undefined);
    assert.equal(result.attachments, undefined);
  });

  it('includes references as a proper field', () => {
    const raw = {
      id: 'e19',
      references: ['msg-1@example.com', 'msg-2@example.com'],
    };
    const result = simplifyEmail(raw);
    assert.deepEqual(result.references, ['msg-1@example.com', 'msg-2@example.com']);
  });

  it('includes preview when present', () => {
    const raw = {
      id: 'e20',
      preview: 'Hey, just wanted to check in about...',
    };
    const result = simplifyEmail(raw);
    assert.equal(result.preview, 'Hey, just wanted to check in about...');
  });

  it('omits preview when absent', () => {
    const result = simplifyEmail({ id: 'e21' });
    assert.equal(result.preview, undefined);
  });

  it('includes hasAttachment when true and no attachments array', () => {
    const raw = {
      id: 'e22',
      hasAttachment: true,
    };
    const result = simplifyEmail(raw);
    assert.equal(result.hasAttachment, true);
  });

  it('omits hasAttachment when false', () => {
    const raw = {
      id: 'e23',
      hasAttachment: false,
    };
    const result = simplifyEmail(raw);
    assert.equal(result.hasAttachment, undefined);
  });

  it('drops hasAttachment when attachments array is present', () => {
    const raw = {
      id: 'e24',
      hasAttachment: true,
      attachments: [{ type: 'image/png', size: 100, blobId: 'b1' }],
    };
    const result = simplifyEmail(raw);
    assert.equal(result.hasAttachment, undefined);
    assert.equal(result.attachments!.length, 1);
  });

  // --- bodyHtml omission and bodyHtmlSize ---

  it('omits bodyHtml by default, provides bodyHtmlSize', () => {
    const raw = {
      id: 'e30',
      textBody: [{ partId: '1', type: 'text/plain' }],
      htmlBody: [{ partId: '2', type: 'text/html', size: 3100 }],
      bodyValues: {
        '1': { value: 'Plain text' },
        '2': { value: '<p>HTML content that is much longer</p>' },
      },
    };
    const result = simplifyEmail(raw);
    assert.equal(result.bodyText, 'Plain text');
    assert.equal(result.bodyHtml, undefined);
    assert.equal(result.bodyHtmlSize, 3100);
  });

  it('includes bodyHtml when includeHtml is true', () => {
    const raw = {
      id: 'e31',
      textBody: [{ partId: '1', type: 'text/plain' }],
      htmlBody: [{ partId: '2', type: 'text/html' }],
      bodyValues: {
        '1': { value: 'Plain text' },
        '2': { value: '<p>HTML</p>' },
      },
    };
    const result = simplifyEmail(raw, { includeHtml: true });
    assert.equal(result.bodyText, 'Plain text');
    assert.equal(result.bodyHtml, '<p>HTML</p>');
    assert.equal(result.bodyHtmlSize, undefined);
  });

  it('handles real HTML-only email (both arrays point to same text/html part)', () => {
    // Real JMAP behavior: HTML-only emails have both textBody and htmlBody
    // pointing to the same text/html part with the same partId
    const raw = {
      id: 'e32',
      textBody: [{ partId: '1', type: 'text/html' }],
      htmlBody: [{ partId: '1', type: 'text/html' }],
      bodyValues: {
        '1': { value: '<html><body><h1>Newsletter</h1></body></html>' },
      },
    };
    const result = simplifyEmail(raw);
    // bodyText should be null (no text/plain parts)
    assert.equal(result.bodyText, undefined);
    // bodyHtml auto-included as fallback since bodyText is null
    assert.equal(result.bodyHtml, '<html><body><h1>Newsletter</h1></body></html>');
    assert.equal(result.bodyHtmlSize, undefined);
  });

  it('plain-text-only email has no bodyHtml or bodyHtmlSize', () => {
    const raw = {
      id: 'e33',
      textBody: [{ partId: '1', type: 'text/plain' }],
      htmlBody: [{ partId: '1', type: 'text/plain' }],
      bodyValues: {
        '1': { value: 'Just plain text' },
      },
    };
    const result = simplifyEmail(raw);
    assert.equal(result.bodyText, 'Just plain text');
    assert.equal(result.bodyHtml, undefined);
    assert.equal(result.bodyHtmlSize, undefined);
  });

  // --- bodyTextSize (compact list/search hint, #59) ---

  it('emits bodyTextSize from textBody part sizes in compact mode (no bodyValues)', () => {
    // Compact shape: textBody structure with sizes but no bodyValues, so no body is
    // extracted — the hint tells an agent how much text exists behind the preview.
    const raw = {
      id: 'e40',
      preview: 'Hi, see the table below...',
      textBody: [{ partId: '1', type: 'text/plain', size: 48213 }],
    };
    const result = simplifyEmail(raw);
    assert.equal(result.bodyText, undefined);
    assert.equal(result.bodyTextSize, 48213);
  });

  it('sums multiple text parts for bodyTextSize', () => {
    const raw = {
      id: 'e41',
      textBody: [
        { partId: '1', type: 'text/plain', size: 100 },
        { partId: '2', type: 'text/plain', size: 250 },
      ],
    };
    assert.equal(simplifyEmail(raw).bodyTextSize, 350);
  });

  it('excludes inline image parts from bodyTextSize (upper bound is text only)', () => {
    // textBody can interleave image/* parts (inline images shown in the body flow);
    // counting them would re-introduce the size-is-inflated trap, so only text/* counts.
    const raw = {
      id: 'e42',
      textBody: [
        { partId: '1', type: 'text/plain', size: 500 },
        { partId: '2', type: 'image/png', size: 900000 },
      ],
    };
    assert.equal(simplifyEmail(raw).bodyTextSize, 500);
  });

  it('emits bodyHtmlSize, not bodyTextSize, for an HTML-only message in compact mode (#250)', () => {
    // textBody holds the html parts when there is no text/plain alternative.
    const raw = {
      id: 'e43',
      textBody: [
        { partId: '1', type: 'text/html', size: 12000 },
        { partId: '2', type: 'image/png', size: 90000 },
        { partId: '3', type: 'text/html', size: 500 },
      ],
    };
    const result = simplifyEmail(raw);
    assert.equal(result.bodyTextSize, undefined);
    assert.equal(result.bodyHtmlSize, 12500);
  });

  it('keeps bodyTextSize when a non-empty text/plain part sits beside an html part in compact mode', () => {
    const raw = {
      id: 'e48',
      textBody: [
        { partId: '1', type: 'text/plain', size: 40 },
        { partId: '2', type: 'text/html', size: 300 },
      ],
    };
    const result = simplifyEmail(raw);
    assert.equal(result.bodyTextSize, 340);
    assert.equal(result.bodyHtmlSize, undefined);
  });

  it('shows neither size for an empty text/plain alternative in compact mode', () => {
    // A multipart/alternative's textBody holds only its text/plain part.
    const result = simplifyEmail({ id: 'e49', textBody: [{ partId: '1', type: 'text/plain', size: 0 }] });
    assert.equal(result.bodyTextSize, undefined);
    assert.equal(result.bodyHtmlSize, undefined);
  });

  it('omits bodyTextSize once a body is present (verbose/get_email mode)', () => {
    const raw = {
      id: 'e44',
      textBody: [{ partId: '1', type: 'text/plain', size: 11 }],
      bodyValues: { '1': { value: 'Plain text' } },
    };
    const result = simplifyEmail(raw);
    assert.equal(result.bodyText, 'Plain text');
    assert.equal(result.bodyTextSize, undefined);
  });

  it('omits bodyTextSize when there is no text part or its size is zero', () => {
    assert.equal(simplifyEmail({ id: 'e45' }).bodyTextSize, undefined);
    assert.equal(
      simplifyEmail({ id: 'e46', textBody: [{ partId: '1', type: 'text/plain', size: 0 }] }).bodyTextSize,
      undefined
    );
    assert.equal(
      simplifyEmail({ id: 'e47', textBody: [{ partId: '1', type: 'image/png', size: 5000 }] }).bodyTextSize,
      undefined
    );
  });

  it('parts with no type field pass through (defensive)', () => {
    const raw = {
      id: 'e34',
      textBody: [{ partId: '1' }],
      bodyValues: {
        '1': { value: 'Content without type' },
      },
    };
    const result = simplifyEmail(raw);
    assert.equal(result.bodyText, 'Content without type');
  });

  it('formats replyTo addresses', () => {
    const raw = {
      id: 'e35',
      replyTo: [
        { name: 'Support', email: 'support@example.com' },
        { email: 'noreply@example.com' },
      ],
    };
    const result = simplifyEmail(raw);
    assert.deepEqual(result.replyTo, ['Support <support@example.com>', 'noreply@example.com']);
  });

});

// ==========================================================================
// Functional test issues — these tests document gaps found during live testing.
// Written as TDD: tests first, then fix the code.
// ==========================================================================

// ---------- inReplyTo preservation ----------

describe('simplifyEmail inReplyTo', () => {
  it('preserves inReplyTo Message-IDs', () => {
    const raw = {
      id: 'e-reply-1',
      subject: 'Re: Test',
      from: [{ email: 'a@b.example' }],
      inReplyTo: ['<msg-123@example.com>'],
    };
    const result = simplifyEmail(raw);
    assert.deepEqual(result.inReplyTo, ['<msg-123@example.com>']);
    assert.equal(result.isReply, true);
  });

  it('omits inReplyTo when null', () => {
    const raw = {
      id: 'e-reply-2',
      subject: 'Test',
      from: [{ email: 'a@b.example' }],
      inReplyTo: null,
    };
    const result = simplifyEmail(raw);
    assert.equal(result.inReplyTo, undefined);
    assert.equal(result.isReply, undefined); // false is omitted by addIf
  });
});

// ---------- non-standard keywords ----------

describe('simplifyEmail non-standard keywords', () => {
  it('surfaces non-standard keywords in verbose mode', () => {
    const raw = {
      id: 'e-kw-1',
      subject: 'Test',
      from: [{ email: 'a@b.example' }],
      keywords: {
        '$seen': true,
        '$flagged': true,
        '$canunsubscribe': true,
        '$x-me-annot-2': true,
        'custom-label': true,
      },
    };
    const result = simplifyEmail(raw, { includeHtml: true });
    assert.equal(result.isRead, true);
    assert.equal(result.isFlagged, true);
    assert.ok(result.keywords !== undefined, 'should surface non-standard keywords');
    assert.equal(result.keywords['$canunsubscribe'], true);
    assert.equal(result.keywords['$x-me-annot-2'], true);
    assert.equal(result.keywords['custom-label'], true);
  });

  it('omits keywords field when no non-standard keywords exist', () => {
    const raw = {
      id: 'e-kw-2',
      subject: 'Test',
      from: [{ email: 'a@b.example' }],
      keywords: { '$seen': true },
    };
    const result = simplifyEmail(raw);
    assert.equal(result.keywords, undefined);
  });

  it('surfaces non-standard keywords even in default mode', () => {
    const raw = {
      id: 'e-kw-3',
      subject: 'Test',
      from: [{ email: 'a@b.example' }],
      keywords: {
        '$seen': true,
        '$canunsubscribe': true,
      },
    };
    const result = simplifyEmail(raw);
    assert.ok(result.keywords !== undefined, 'should surface non-standard keywords in default mode too');
    assert.equal(result.keywords['$canunsubscribe'], true);
  });
});

// ---------- blobId and size ----------

describe('simplifyEmail blobId and size', () => {
  it('includes blobId when present', () => {
    const raw = {
      id: 'e-blob-1',
      subject: 'Test',
      from: [{ email: 'a@b.example' }],
      blobId: 'B-abc123',
    };
    const result = simplifyEmail(raw);
    assert.equal(result.blobId, 'B-abc123');
  });

  it('includes size when present', () => {
    const raw = {
      id: 'e-size-1',
      subject: 'Test',
      from: [{ email: 'a@b.example' }],
      size: 48210,
    };
    const result = simplifyEmail(raw);
    assert.equal(result.size, 48210);
  });

});

// ---------- attachment partId ----------

describe('simplifyEmail attachment partId', () => {
  it('includes partId in simplified attachments', () => {
    const raw = {
      id: 'e-att-1',
      subject: 'Test',
      from: [{ email: 'a@b.example' }],
      attachments: [
        { partId: 'part-1', blobId: 'B-123', type: 'application/pdf', size: 1024, name: 'doc.pdf' },
      ],
    };
    const result = simplifyEmail(raw);
    assert.equal(result.attachments![0].partId, 'part-1');
  });
});

describe('simplifyEmail mailboxes (#10)', () => {
  // Helper: attach _mailboxNames the way the client layer does (non-enumerable).
  function withNames(raw: any, names?: string[]): any {
    if (names !== undefined) {
      Object.defineProperty(raw, '_mailboxNames', { value: names, enumerable: false, configurable: true });
    }
    return raw;
  }
  const base = { id: 'm1', subject: 'Hi', from: [{ email: 'a@b.example' }] };

  it('emits a single mailbox name', () => {
    const result = simplifyEmail(withNames({ ...base }, ['Inbox']));
    assert.deepEqual(result.mailboxes, ['Inbox']);
  });

  it('emits multiple names for multi-membership (labels are mailboxes)', () => {
    const result = simplifyEmail(withNames({ ...base }, ['Inbox', 'Receipts']));
    assert.deepEqual(result.mailboxes, ['Inbox', 'Receipts']);
  });

  it('uses the real name even for a custom label (role is null)', () => {
    const result = simplifyEmail(withNames({ ...base }, ['🏷 Project X']));
    assert.deepEqual(result.mailboxes, ['🏷 Project X']);
  });

  it('omits mailboxes when _mailboxNames is an empty array', () => {
    const result = simplifyEmail(withNames({ ...base }, []));
    assert.equal('mailboxes' in result, false);
  });

  it('omits mailboxes when _mailboxNames is absent', () => {
    const result = simplifyEmail({ ...base });
    assert.equal('mailboxes' in result, false);
  });

  it('disambiguates a trashed draft: isDraft:true AND mailboxes:["Trash"]', () => {
    const result = simplifyEmail(withNames({ ...base, keywords: { $draft: true } }, ['Trash']));
    assert.equal(result.isDraft, true);
    assert.deepEqual(result.mailboxes, ['Trash']);
  });

  it('_mailboxNames is non-enumerable: absent from JSON/Object.keys but still readable', () => {
    const raw: any = withNames({ ...base }, ['Inbox']);
    assert.equal(JSON.stringify(raw).includes('_mailboxNames'), false);
    assert.equal(Object.keys(raw).includes('_mailboxNames'), false);
    assert.deepEqual(raw._mailboxNames, ['Inbox']); // property is still readable for the formatter
  });
});

describe('simplifyEmail roles + unresolvedMailboxIds (#49, #53)', () => {
  // Attach the non-enumerable info fields the way attachMailboxInfo does.
  function withInfo(raw: any, fields: { names?: string[]; roles?: string[]; unresolved?: string[] }): any {
    if (fields.names !== undefined) Object.defineProperty(raw, '_mailboxNames', { value: fields.names, enumerable: false, configurable: true });
    if (fields.roles !== undefined) Object.defineProperty(raw, '_mailboxRoles', { value: fields.roles, enumerable: false, configurable: true });
    if (fields.unresolved !== undefined) Object.defineProperty(raw, '_unresolvedMailboxIds', { value: fields.unresolved, enumerable: false, configurable: true });
    return raw;
  }
  const base = { id: 'r1', subject: 'Hi', from: [{ email: 'a@b.example' }] };

  it('surfaces roles from _mailboxRoles', () => {
    const result = simplifyEmail(withInfo({ ...base }, { names: ['Trash'], roles: ['trash'] }));
    assert.deepEqual(result.roles, ['trash']);
    assert.deepEqual(result.mailboxes, ['Trash']);
  });

  it('omits roles when empty/absent but keeps mailboxes (custom-folder-only message)', () => {
    const result = simplifyEmail(withInfo({ ...base }, { names: ['Receipts'] }));
    assert.equal('roles' in result, false);
    assert.deepEqual(result.mailboxes, ['Receipts']);
  });

  it('roles and mailboxes are independent sets (different lengths)', () => {
    const result = simplifyEmail(withInfo({ ...base }, { names: ['Inbox', 'Receipts'], roles: ['inbox'] }));
    assert.deepEqual(result.mailboxes, ['Inbox', 'Receipts']);
    assert.deepEqual(result.roles, ['inbox']); // Receipts has no role — not positionally aligned
  });

  it('includes inbox and drafts roles (no carve-out)', () => {
    const inbox = simplifyEmail(withInfo({ ...base }, { names: ['Inbox'], roles: ['inbox'] }));
    assert.deepEqual(inbox.roles, ['inbox']);
    const drafts = simplifyEmail(withInfo({ ...base, keywords: { $draft: true } }, { names: ['Drafts'], roles: ['drafts'] }));
    assert.deepEqual(drafts.roles, ['drafts']);
    assert.equal(drafts.isDraft, true);
  });

  it('axis independence: a draft filed in Trash is isDraft:true with roles:["trash"]', () => {
    const result = simplifyEmail(withInfo({ ...base, keywords: { $draft: true } }, { names: ['Trash'], roles: ['trash'] }));
    assert.equal(result.isDraft, true);
    assert.deepEqual(result.roles, ['trash']);
  });

  it('surfaces an unresolved id (never silently dropped) alongside resolved names', () => {
    const result = simplifyEmail(withInfo({ ...base }, { names: ['Inbox'], roles: ['inbox'], unresolved: ['mb-new'] }));
    assert.deepEqual(result.mailboxes, ['Inbox']);
    assert.deepEqual(result.unresolvedMailboxIds, ['mb-new']);
  });

  it('omits unresolvedMailboxIds when there are none', () => {
    const result = simplifyEmail(withInfo({ ...base }, { names: ['Inbox'], roles: ['inbox'] }));
    assert.equal('unresolvedMailboxIds' in result, false);
  });

  it('raw purity: none of the info fields are injected into JSON, but keywords survive', () => {
    const raw: any = withInfo({ ...base, keywords: { $answered: true } }, { names: ['Inbox'], roles: ['inbox'], unresolved: ['mb-x'] });
    const json = JSON.stringify(raw);
    assert.equal(json.includes('_mailboxNames'), false);
    assert.equal(json.includes('_mailboxRoles'), false);
    assert.equal(json.includes('_unresolvedMailboxIds'), false);
    assert.equal(json.includes('roles'), false);
    assert.ok(json.includes('$answered'), 'natural JMAP keyword stays in raw');
  });

  it('raw purity holds for the get_thread array case (raw:true serializes a list of emails)', () => {
    // raw:true on get_thread returns the array of raw email objects untouched; the
    // non-enumerable info fields must not leak from any element.
    const arr: any[] = [
      withInfo({ ...base, id: 'a', keywords: { $answered: true } }, { names: ['Inbox'], roles: ['inbox'] }),
      withInfo({ ...base, id: 'b' }, { names: ['Trash'], roles: ['trash'], unresolved: ['mb-x'] }),
    ];
    const json = JSON.stringify(arr);
    assert.equal(json.includes('_mailboxNames'), false);
    assert.equal(json.includes('_mailboxRoles'), false);
    assert.equal(json.includes('_unresolvedMailboxIds'), false);
    assert.ok(json.includes('$answered'), 'natural JMAP keyword stays in raw');
  });
});

describe('simplifyEmail — forwardedMessageId (#30)', () => {
  it('surfaces the X-Forwarded-Message-Id header as forwardedMessageId', () => {
    const raw = { id: 'e1', subject: 'Fwd: x', from: [{ email: 'a@b.example' }], 'header:X-Forwarded-Message-Id:asMessageIds': ['orig@example.com'] };
    const result = simplifyEmail(raw);
    assert.deepEqual(result.forwardedMessageId, ['orig@example.com']);
  });
  it('omits it when the header is absent or null (never an empty field)', () => {
    assert.equal(simplifyEmail({ id: 'e1', subject: 's', from: [] }).forwardedMessageId, undefined);
    assert.equal(simplifyEmail({ id: 'e1', subject: 's', from: [], 'header:X-Forwarded-Message-Id:asMessageIds': null }).forwardedMessageId, undefined);
  });
});

describe('simplifyEmail sentAt (#84)', () => {
  it('renders sentAt in local ISO with the timezone option, right after date', () => {
    const raw = {
      id: 'e1', subject: 's', from: [],
      receivedAt: '2026-03-01T12:00:00Z',
      sentAt: '2026-03-01T11:58:30Z',
    };
    // Brisbane is UTC+10 year-round, so the expected value holds on any host.
    const result = simplifyEmail(raw, { timezone: 'Australia/Brisbane' });
    assert.equal(result.sentAt, '2026-03-01T21:58:30+10:00');
    const keys = Object.keys(result);
    assert.equal(keys.indexOf('sentAt'), keys.indexOf('date') + 1);
  });
  it('omits it when the message has no Date header (sentAt null or absent)', () => {
    assert.equal('sentAt' in simplifyEmail({ id: 'e1', subject: 's', from: [], sentAt: null }), false);
    assert.equal('sentAt' in simplifyEmail({ id: 'e1', subject: 's', from: [] }), false);
  });
});

describe('simplifyEmail — sourceEmailId', () => {
  const SRC = 'header:X-Fastmail-MCP-Source-Id:asText';
  it('surfaces the X-Fastmail-MCP-Source-Id header as sourceEmailId, trimmed', () => {
    const raw = { id: 'd1', subject: 'Re: x', from: [{ email: 'a@b.example' }], [SRC]: ' Mabc123 ' };
    assert.equal(simplifyEmail(raw).sourceEmailId, 'Mabc123');
  });
  it('omits it when the header is absent, null, or blank (never an empty field)', () => {
    assert.equal(simplifyEmail({ id: 'd1', subject: 's', from: [] }).sourceEmailId, undefined);
    assert.equal(simplifyEmail({ id: 'd1', subject: 's', from: [], [SRC]: null }).sourceEmailId, undefined);
    assert.equal(simplifyEmail({ id: 'd1', subject: 's', from: [], [SRC]: '   ' }).sourceEmailId, undefined);
  });
});

describe('simplifyEmail — stripQuoted (#73)', () => {
  const withBodies = (text: string | null, html?: string) => {
    const raw: any = { id: 'e1', subject: 's', from: [{ email: 'a@b.example' }], bodyValues: {} };
    if (text !== null) {
      raw.textBody = [{ partId: 't', type: 'text/plain' }];
      raw.bodyValues.t = { value: text };
    }
    if (html) {
      raw.htmlBody = [{ partId: 'h', type: 'text/html' }];
      raw.bodyValues.h = { value: html };
    }
    return raw;
  };

  const quotedBody = 'My answer.\n\nOn Mon, Jun 15, 2026, Alice wrote:\n> the earlier conversation';

  it('leaves the body verbatim and emits no signal when the option is off', () => {
    const result = simplifyEmail(withBodies(quotedBody));
    assert.equal(result.bodyText, quotedBody);
    assert.equal(result.quotedBytesStripped, undefined);
    assert.equal(result.quotedStripSkipped, undefined);
  });

  it('strips the quote and reports the bytes removed', () => {
    const result = simplifyEmail(withBodies(quotedBody), { stripQuoted: true });
    assert.equal(result.bodyText, 'My answer.');
    assert.equal(
      result.quotedBytesStripped,
      Buffer.byteLength(quotedBody, 'utf8') - Buffer.byteLength('My answer.', 'utf8'),
    );
  });

  it('emits an explicit 0 when nothing matched, so "verbatim" is distinguishable from "stripped"', () => {
    const result = simplifyEmail(withBodies('A note with no quoted history.'), { stripQuoted: true });
    assert.equal(result.bodyText, 'A note with no quoted history.');
    assert.equal(result.quotedBytesStripped, 0);
  });

  it('leaves a verbose bodyHtml untouched — stripping is plain-text only', () => {
    const html = '<p>My answer.</p><blockquote type="cite">the earlier conversation</blockquote>';
    const result = simplifyEmail(withBodies(quotedBody, html), { stripQuoted: true, includeHtml: true });
    assert.equal(result.bodyText, 'My answer.');
    assert.equal(result.bodyHtml, html);
  });

  it('reports the skip (never a silent no-op) on an HTML-only message', () => {
    const result = simplifyEmail(withBodies(null, '<p>html only</p>'), { stripQuoted: true });
    assert.equal(result.quotedStripSkipped, 'no non-empty plain-text body to strip');
    assert.equal(result.quotedBytesStripped, undefined);
    // The html fallback for an html-only message is unaffected by the flag.
    assert.equal(result.bodyHtml, '<p>html only</p>');
  });

  it('reports the skip on a message with no body at all', () => {
    const result = simplifyEmail({ id: 'e1', subject: 's', from: [] }, { stripQuoted: true });
    assert.equal(result.quotedStripSkipped, 'no non-empty plain-text body to strip');
  });
});

describe('simplifyEmail — embedded image parts (#13)', () => {
  const textPart = { partId: '1', type: 'text/plain', size: 12 };
  const htmlPart = { partId: '2', type: 'text/html', size: 30 };
  const logo = {
    partId: '3', type: 'image/png', size: 4096, blobId: 'blob-logo', cid: 'logo@example.com',
  };

  it('lists a body-routed image that the JMAP attachments array omits', () => {
    // The shape where an embedded image is routed into the body lists instead: without
    // the union the message reports no parts at all despite visibly showing a picture.
    const result = simplifyEmail({
      id: 'e1', subject: 's', from: [],
      attachments: [],
      textBody: [textPart, logo],
      htmlBody: [htmlPart, logo],
    });
    assert.equal(result.attachments!.length, 1);
    assert.equal(result.attachments![0].blobId, 'blob-logo');
    assert.equal(result.attachments![0].isInline, true);
    assert.equal(result.attachments![0].cid, 'logo@example.com');
  });

  it('derives isInline from the sender disposition when the part sits in attachments', () => {
    const result = simplifyEmail({
      id: 'e1', subject: 's', from: [],
      attachments: [{ partId: '3', type: 'image/png', size: 10, blobId: 'b', disposition: 'inline', cid: 'c1' }],
      textBody: [textPart],
    });
    assert.equal(result.attachments![0].isInline, true);
    assert.equal(result.attachments![0].cid, 'c1');
  });

  it('omits isInline rather than emitting false for an ordinary attachment', () => {
    const result = simplifyEmail({
      id: 'e1', subject: 's', from: [],
      attachments: [{ partId: '4', type: 'application/pdf', size: 10, blobId: 'b', name: 'a.pdf', disposition: 'attachment' }],
    });
    assert.equal('isInline' in result.attachments![0], false);
  });

  it('omits cid rather than emitting an empty one', () => {
    const result = simplifyEmail({
      id: 'e1', subject: 's', from: [],
      attachments: [{ partId: '4', type: 'application/pdf', size: 10, blobId: 'b', cid: '' }],
    });
    assert.equal('cid' in result.attachments![0], false);
  });

  it('emits the cid VERBATIM, however long or odd', () => {
    // The value has to compare equal to the body reference and to download_attachment's
    // handle, so it is data in a JSON field and is never shortened or rewritten.
    const cid = `${'z'.repeat(300)}@host`;
    const result = simplifyEmail({
      id: 'e1', subject: 's', from: [],
      attachments: [{ partId: '4', type: 'image/png', size: 1, blobId: 'b', cid }],
    });
    assert.equal(result.attachments![0].cid, cid);
  });

  it('lists a part once when it is both attached and body-routed', () => {
    const result = simplifyEmail({
      id: 'e1', subject: 's', from: [],
      attachments: [logo],
      textBody: [textPart, logo],
      htmlBody: [htmlPart, logo],
    });
    assert.equal(result.attachments!.length, 1);
    assert.equal(result.attachments![0].isInline, true);
  });

  it('never lists the rendered body parts as attachments', () => {
    const result = simplifyEmail({
      id: 'e1', subject: 's', from: [],
      attachments: [],
      textBody: [textPart],
      htmlBody: [htmlPart],
    });
    assert.equal(result.attachments, undefined);
  });

  it('leaves compact list/search results untouched — no attachments property fetched', () => {
    const result = simplifyEmail({
      id: 'e1', subject: 's', from: [], hasAttachment: false,
      textBody: [textPart, logo],
    });
    assert.equal(result.attachments, undefined);
    assert.equal(result.hasAttachment, undefined);
  });

  it('can list parts on a message the server reports as hasAttachment:false', () => {
    // Fastmail's heuristic filters small decorative images out of hasAttachment; the
    // listing is the ground truth and is allowed to disagree.
    const result = simplifyEmail({
      id: 'e1', subject: 's', from: [], hasAttachment: false,
      attachments: [],
      htmlBody: [htmlPart, logo],
    });
    assert.equal(result.hasAttachment, undefined);
    assert.equal(result.attachments!.length, 1);
  });

  it('writes nothing back onto the raw email', () => {
    const raw: any = {
      id: 'e1', subject: 's', from: [],
      attachments: [],
      htmlBody: [htmlPart, logo],
    };
    const before = JSON.stringify(raw);
    simplifyEmail(raw);
    assert.equal(JSON.stringify(raw), before);
    assert.deepEqual(raw.attachments, []);
  });
});

describe('simplifyEmail — HTML-only messages read as converted text (#250)', () => {
  const CONVERT = { convertHtmlOnly: true };
  const HTML = '<p>Hello <b>there</b>, see <a href="https://docs.example/agenda">the agenda</a>.</p>';
  const CONVERTED = 'Hello there, see the agenda [https://docs.example/agenda].';
  // RFC 8621 puts the text/html part in textBody when there is no text/plain alternative.
  const htmlOnly = (html = HTML, extra: Record<string, any> = {}) => ({
    id: 'e1', subject: 's', from: [],
    textBody: [{ partId: 'h', type: 'text/html', size: 4096 }],
    htmlBody: [{ partId: 'h', type: 'text/html', size: 4096 }],
    bodyValues: { h: { value: html } },
    ...extra,
  });

  it('returns the HTML converted to text, flagged, with the HTML size in bytes and no HTML body', () => {
    const result = simplifyEmail(htmlOnly(), CONVERT);
    assert.equal(result.bodyText, CONVERTED);
    assert.equal(result.bodyTextFromHtml, true);
    assert.equal(result.bodyHtml, undefined);
    // From the part's size, not the value's length.
    assert.equal(result.bodyHtmlSize, 4096);
  });

  it('converts when the text/plain alternative is whitespace only', () => {
    const result = simplifyEmail({
      id: 'e1', subject: 's', from: [],
      textBody: [{ partId: 't', type: 'text/plain', size: 3 }],
      htmlBody: [{ partId: 'h', type: 'text/html', size: 500 }],
      bodyValues: { t: { value: ' \n ' }, h: { value: HTML } },
    }, CONVERT);
    assert.equal(result.bodyText, CONVERTED);
    assert.equal(result.bodyTextFromHtml, true);
    assert.equal(result.bodyHtmlSize, 500);
  });

  it('returns both the converted text and the HTML under includeHtml, with the size', () => {
    const result = simplifyEmail(htmlOnly(), { ...CONVERT, includeHtml: true });
    assert.equal(result.bodyText, CONVERTED);
    assert.equal(result.bodyTextFromHtml, true);
    assert.equal(result.bodyHtml, HTML);
    assert.equal(result.bodyHtmlSize, 4096);
  });

  it('returns no bodyText when the HTML converts to nothing, and the size but not the HTML', () => {
    const result = simplifyEmail(htmlOnly('<img src="https://img.example/banner.png">'), CONVERT);
    assert.equal(result.bodyText, undefined);
    assert.equal(result.bodyTextFromHtml, undefined);
    assert.equal(result.bodyHtml, undefined);
    assert.equal(result.bodyHtmlSize, 4096);
  });

  it('leaves the HTML-only fallback alone unless the caller asks for conversion', () => {
    const result = simplifyEmail(htmlOnly());
    assert.equal(result.bodyText, undefined);
    assert.equal(result.bodyTextFromHtml, undefined);
    assert.equal(result.bodyHtml, HTML);
  });

  it('leaves a draft unconverted: the HTML fallback, as before', () => {
    const result = simplifyEmail(htmlOnly(HTML, { keywords: { $draft: true } }), CONVERT);
    assert.equal(result.bodyText, undefined);
    assert.equal(result.bodyTextFromHtml, undefined);
    assert.equal(result.bodyHtml, HTML);
  });

  it("reports a draft's HTML size in bytes from its parts when the HTML is not returned", () => {
    const result = simplifyEmail(htmlOnly(HTML, { keywords: { $draft: true } }), { ...CONVERT, htmlFallback: false });
    assert.equal(result.bodyHtml, undefined);
    assert.equal(result.bodyHtmlSize, 4096);
  });

  it('strips quoted history from the converted text', () => {
    const quoted = '<p>Yes, Thursday works.</p><div>On Tue, A wrote:</div><blockquote type="cite"><p>Can you do Thursday?</p></blockquote>';
    const result = simplifyEmail(htmlOnly(quoted), { ...CONVERT, stripQuoted: true });
    assert.equal(result.bodyText, 'Yes, Thursday works.');
    assert.ok((result.quotedBytesStripped ?? 0) > 0);
    assert.equal(result.quotedStripSkipped, undefined);
  });

  it('counts a typeless htmlBody part toward bodyHtmlSize, as extractBody reads it', () => {
    const result = simplifyEmail({
      id: 'e1', subject: 's', from: [],
      textBody: [{ partId: 't', type: 'text/plain', size: 5 }],
      htmlBody: [{ partId: 'h', size: 70 }],
      bodyValues: { t: { value: 'Plain' }, h: { value: '<p>x</p>' } },
    }, CONVERT);
    assert.equal(result.bodyHtmlSize, 70);
  });
});

describe('HTML sizes and the missing-HTML test (#250)', () => {
  const CONVERT = { convertHtmlOnly: true };

  it('counts only sized HTML parts toward bodyHtmlSize, not the images htmlBody also lists', () => {
    const result = simplifyEmail({
      id: 'e1', subject: 's', from: [],
      textBody: [{ partId: 't', type: 'text/plain', size: 5 }],
      htmlBody: [
        { partId: 'h', type: 'text/html', size: 70 },
        { partId: 'img', type: 'image/png', size: 9000 },
        { partId: 'h2', type: 'text/html' },
      ],
      bodyValues: { t: { value: 'Plain' }, h: { value: '<p>x</p>' }, h2: { value: '<p>y</p>' } },
    });
    assert.equal(result.bodyHtmlSize, 70);
  });

  it('emits no bodyHtmlSize beside a returned HTML body that was not converted', () => {
    const result = simplifyEmail({
      id: 'e1', subject: 's', from: [],
      textBody: [{ partId: 't', type: 'text/plain', size: 5 }],
      htmlBody: [{ partId: 'h', type: 'text/html', size: 70 }],
      bodyValues: { t: { value: 'Plain' }, h: { value: '<p>x</p>' } },
    }, { ...CONVERT, includeHtml: true });
    assert.equal(result.bodyHtml, '<p>x</p>');
    assert.equal(result.bodyHtmlSize, undefined);
  });

  it('emits no bodyHtmlSize beside a converted text when the HTML size is unknown', () => {
    const result = simplifyEmail({
      id: 'e1', subject: 's', from: [],
      htmlBody: [{ partId: 'h', type: 'text/html' }],
      bodyValues: { h: { value: '<p>Hello</p>' } },
    }, { ...CONVERT, includeHtml: true });
    assert.equal(result.bodyTextFromHtml, true);
    assert.equal('bodyHtmlSize' in result, false);
  });

  it('ignores sizeless and typeless textBody parts in the compact size hints', () => {
    const result = simplifyEmail({
      id: 'e1',
      textBody: [{ partId: '1', type: 'text/html' }, { partId: '2', size: 900 }, { partId: '3', type: 'text/html', size: 500 }],
    });
    assert.equal(result.bodyHtmlSize, 500);
    assert.equal(result.bodyTextSize, undefined);
    const plain = simplifyEmail({
      id: 'e2',
      textBody: [{ partId: '1', type: 'text/plain', size: 40 }, { partId: '2', size: 900 }],
    });
    assert.equal(plain.bodyTextSize, 40);
  });

  const missing = (over: Record<string, any> = {}) => ({
    id: 'e1',
    textBody: [{ partId: 't', type: 'text/plain', size: 0 }],
    htmlBody: [{ partId: 'h', type: 'text/html', size: 300 }],
    bodyValues: { t: { value: '' } },
    ...over,
  });

  it('htmlValueMissing: an HTML part without a value on a message with no plain text', () => {
    assert.equal(htmlValueMissing(missing()), true);
  });

  it('htmlValueMissing: a message with no keywords at all still counts', () => {
    assert.equal(htmlValueMissing(missing({ keywords: undefined })), true);
  });

  it('htmlValueMissing: an image part, which never has a value, does not count', () => {
    const raw = missing({
      htmlBody: [{ partId: 'h', type: 'text/html', size: 300 }, { partId: 'img', type: 'image/png', size: 9000 }],
      bodyValues: { t: { value: '' }, h: { value: '<p>Hi</p>' } },
    });
    assert.equal(htmlValueMissing(raw), false);
  });

  it('htmlValueMissing: a part with no partId cannot be fetched, so it does not count', () => {
    assert.equal(htmlValueMissing(missing({ htmlBody: [{ type: 'text/html', size: 300 }] })), false);
  });

  it('htmlValueMissing: false for a draft and for a message with plain text', () => {
    assert.equal(htmlValueMissing(missing({ keywords: { $draft: true } })), false);
    assert.equal(htmlValueMissing(missing({ bodyValues: { t: { value: 'Plain' } } })), false);
  });
});

describe('bodyTextUnavailableReason (#250)', () => {
  const CONVERT = { convertHtmlOnly: true };
  const base = { id: 'e1', subject: 's', from: [] };
  const reason = (raw: any) => bodyTextUnavailableReason(raw, simplifyEmail(raw, CONVERT));

  it('is undefined when a bodyText is returned', () => {
    assert.equal(reason({ ...base, textBody: [{ partId: 't', type: 'text/plain' }], bodyValues: { t: { value: 'Hi' } } }), undefined);
  });

  it('names the blank conversion with the HTML size', () => {
    const raw = {
      ...base,
      htmlBody: [{ partId: 'h', type: 'text/html', size: 48211 }],
      bodyValues: { h: { value: '<img src="https://img.example/a.png">' } },
    };
    assert.equal(
      reason(raw),
      'The HTML has no readable text (it may hold only images or layout); read it with get_email fields:["bodyHtml"] (48211 bytes).',
    );
  });

  it('drops the parenthetical when the HTML size is unknown', () => {
    const raw = {
      ...base,
      htmlBody: [{ partId: 'h', type: 'text/html' }],
      bodyValues: { h: { value: '<img src="https://img.example/a.png">' } },
    };
    assert.equal(
      reason(raw),
      'The HTML has no readable text (it may hold only images or layout); read it with get_email fields:["bodyHtml"].',
    );
  });

  it('names a draft with HTML but no plain-text body', () => {
    const raw = {
      ...base, keywords: { $draft: true },
      htmlBody: [{ partId: 'h', type: 'text/html', size: 20 }],
      bodyValues: { h: { value: '<p>Draft</p>' } },
    };
    assert.equal(reason(raw), 'This draft has no plain-text body; get_email returns its HTML.');
  });

  it('names a draft whose HTML this read did not fetch, by its HTML size alone', () => {
    const raw = { ...base, keywords: { $draft: true }, htmlBody: [{ partId: 'h', type: 'text/html', size: 20 }], bodyValues: {} };
    assert.equal(reason(raw), 'This draft has no plain-text body; get_email returns its HTML.');
  });

  it('names a draft with HTML of unknown size', () => {
    const raw = { ...base, keywords: { $draft: true }, htmlBody: [{ partId: 'h', type: 'text/html' }], bodyValues: { h: { value: '<p>Draft</p>' } } };
    assert.equal(reason(raw), 'This draft has no plain-text body; get_email returns its HTML.');
  });

  it('names a draft with neither a text nor an HTML body as having no body', () => {
    assert.equal(
      reason({ ...base, keywords: { $draft: true }, textBody: [], htmlBody: [], bodyValues: {} }),
      'This message has no text or HTML body.',
    );
  });

  it('names a message with no text and no HTML body', () => {
    assert.equal(reason({ ...base, textBody: [], htmlBody: [], bodyValues: {} }), 'This message has no text or HTML body.');
  });
});

describe('listUnsubscribe from an encoded List-Unsubscribe header (#293)', () => {
  const RAW = 'header:List-Unsubscribe';
  const AS_URLS = 'header:List-Unsubscribe:asURLs';
  const HALF_DECODED = ['https://lists.example.com/list=5Fmanage/unsub?==?UTF-8?Q?scribe/AbCdEf=5FGhIjKl-mnOPqr=3D=3D'];
  const simplify = (headers: Record<string, unknown>) =>
    simplifyEmail({ id: 'e1', subject: 'S', from: [{ email: 'news@example.com' }], ...headers });

  it('decodes a header written as two adjacent encoded words', () => {
    const result = simplify({
      [AS_URLS]: HALF_DECODED,
      [RAW]: ' =?UTF-8?Q?<https://lists.example.com/list=5Fmanage/unsub?=\r\n =?UTF-8?Q?scribe/AbCdEf=5FGhIjKl-mnOPqr=3D=3D>?=',
    });
    assert.deepEqual(result.listUnsubscribe, ['https://lists.example.com/list_manage/unsubscribe/AbCdEf_GhIjKl-mnOPqr==']);
  });

  const ONE_URL = '<https://lists.example.com/u/a_b>';
  const word = (charset: string, bytes: Buffer) => `=?${charset}?B?${bytes.toString('base64')}?=`;

  const DECODED: Array<{ name: string; raw: string; asUrls: string[] | null; expected: string[] }> = [
    {
      name: 'one encoded word',
      raw: ' =?UTF-8?Q?<https://lists.example.com/a=5Fb>?=',
      asUrls: ['https://lists.example.com/a=5Fb'],
      expected: ['https://lists.example.com/a_b'],
    },
    {
      name: 'a base64 word, whose brackets the server cannot see',
      raw: ` ${word('UTF-8', Buffer.from(ONE_URL))}`,
      asUrls: null,
      expected: ['https://lists.example.com/u/a_b'],
    },
    {
      name: 'a lower-case charset and encoding letter',
      raw: ' =?utf-8?q?<https://lists.example.com/a=5fb>?=',
      asUrls: ['https://lists.example.com/a=5fb'],
      expected: ['https://lists.example.com/a_b'],
    },
    {
      name: 'a multi-byte character split across two Q words',
      raw: ' =?UTF-8?Q?<https://lists.example.com/caf=C3?=\r\n =?utf-8?q?=A9>?=',
      asUrls: ['https://lists.example.com/caf=C3?==?utf-8?q?=A9'],
      expected: ['https://lists.example.com/caf\u00e9'],
    },
    {
      name: 'a multi-byte character split across two base64 words',
      raw: ` ${word('UTF-8', Buffer.from('<https://lists.example.com/caf\u00e9>').subarray(0, 31))}\r\n ${word('UTF-8', Buffer.from('<https://lists.example.com/caf\u00e9>').subarray(31))}`,
      asUrls: null,
      expected: ['https://lists.example.com/caf\u00e9'],
    },
    {
      name: 'adjacent words of different charsets and encodings',
      raw: ` =?ISO-8859-1?Q?<https://lists.example.com/=E9?= =?UTF-8?Q?=C3=A9?=\t${word('UTF-8', Buffer.from('/z>'))}`,
      asUrls: null,
      expected: ['https://lists.example.com/\u00e9\u00e9/z'],
    },
    {
      name: 'two addresses in order, one of them written plainly and folded',
      raw: ' <mailto:leave@example.com?\r\n subject=stop>, =?UTF-8?Q?<https://lists.example.com/a=5Fb>?=',
      asUrls: ['mailto:leave@example.com?subject=stop', 'https://lists.example.com/a=5Fb'],
      expected: ['mailto:leave@example.com?subject=stop', 'https://lists.example.com/a_b'],
    },
    {
      name: 'plain text between two words, with a space inside the brackets as written',
      raw: ' =?UTF-8?Q?<https://lists.example.com/a=5F?= b/ =?UTF-8?Q?c=5Fd>?=',
      asUrls: ['https://lists.example.com/a=5F?=b/=?UTF-8?Q?c=5Fd'],
      expected: ['https://lists.example.com/a_b/c_d'],
    },
    {
      name: 'an encoded comment whose spaces fall outside the brackets',
      raw: ' <https://lists.example.com/a> =?UTF-8?Q?(web_page_<>)?=',
      asUrls: ['https://lists.example.com/a'],
      expected: ['https://lists.example.com/a'],
    },
    {
      name: 'a word folded in the middle of its text',
      raw: ' =?UTF-8?Q?<https://lists.example.com/a=5F\r\n \tb>?=',
      asUrls: ['https://lists.example.com/a=5Fb'],
      expected: ['https://lists.example.com/a_b'],
    },
    {
      name: 'base64 text sent without its padding',
      raw: ` ${word('UTF-8', Buffer.from('<https://lists.example.com/u/a_bc>')).replace(/=+\?=$/, '?=')}`,
      asUrls: null,
      expected: ['https://lists.example.com/u/a_bc'],
    },
    {
      name: 'two base64 words, the last sent without its padding',
      raw: ' =?UTF-8?B?PGh0dHBzOi8vbGlzdHMu?= =?UTF-8?B?ZXhhbXBsZS5jb20vdS9hX2JjPg?=',
      asUrls: null,
      expected: ['https://lists.example.com/u/a_bc'],
    },
    {
      name: 'a charset that carries a language',
      raw: ' =?UTF-8*en?Q?<https://lists.example.com/a=5Fb>?=',
      asUrls: ['https://lists.example.com/a=5Fb'],
      expected: ['https://lists.example.com/a_b'],
    },
    {
      name: 'a character split across two words, one of whose charsets carries a language',
      raw: ' =?UTF-8*en?Q?<https://lists.example.com/caf=C3?= =?UTF-8?Q?=A9>?=',
      asUrls: ['https://lists.example.com/caf=C3?==?UTF-8?Q?=A9'],
      expected: ['https://lists.example.com/caf\u00e9'],
    },
    {
      name: 'two addresses held in one word that starts partway through the first',
      raw: ' =?UTF-8?Q?<https://lists.example.com/a=5F?= =?UTF-8?Q?b>,_<https://lists.example.com/c=5Fd>?=',
      asUrls: ['https://lists.example.com/a=5F?==?UTF-8?Q?b', 'https://lists.example.com/c=5Fd'],
      expected: ['https://lists.example.com/a_b', 'https://lists.example.com/c_d'],
    },
    {
      name: 'a word folded in the middle with a bare line feed',
      raw: ' =?UTF-8?Q?<https://lists.example.com/a=5F\n b>?=',
      asUrls: ['https://lists.example.com/a=5Fb'],
      expected: ['https://lists.example.com/a_b'],
    },
    {
      name: 'two addresses with nothing between their brackets',
      raw: ' =?UTF-8?Q?<https://lists.example.com/a=5Fb><https://lists.example.com/c=5Fd>?=',
      asUrls: ['https://lists.example.com/a=5Fb', 'https://lists.example.com/c=5Fd'],
      expected: ['https://lists.example.com/a_b', 'https://lists.example.com/c_d'],
    },
    {
      name: 'the closed entry when another is never closed',
      raw: ' =?UTF-8?Q?<https://lists.example.com/a=5Fb>?=, <https://lists.example.com/unclosed',
      asUrls: ['https://lists.example.com/a=5Fb'],
      expected: ['https://lists.example.com/a_b'],
    },
  ];
  for (const { name, raw, asUrls, expected } of DECODED) {
    it(`decodes ${name}`, () => {
      assert.deepEqual(simplify({ [RAW]: raw, [AS_URLS]: asUrls }).listUnsubscribe, expected);
    });
  }

  // Every case has a server value that decoding would not produce, so a pass means the
  // server's array came back untouched.
  const SERVER = ['https://server-value.example.com/'];
  const PASSED_THROUGH: Array<[string, unknown]> = [
    ['there is no raw header', undefined],
    ['the raw header is null', null],
    ['the raw header is not a string', ['=?UTF-8?Q?<https://lists.example.com/a>?=']],
    ['the raw header holds no encoded word', ' <https://lists.example.com/other>'],
    ['a bare _ decodes to a space inside the brackets', ' =?UTF-8?Q?<https://lists.example.com/a_b>?='],
    ['one of two addresses decodes with a space in it', ' =?UTF-8?Q?<https://lists.example.com/a=5Fb>,<https://lists.example.com/c_d>?='],
    ['an encoded > leaves an unmatched one after a comma', ' =?UTF-8?Q?<https://lists.example.com/a=3E,b=5Fc>?='],
    ['a word holds a literal ?', ' =?UTF-8?Q?<https://lists.example.com/a?b=3Dc>?='],
    ['one word decodes and another does not', ' =?UTF-8?Q?<https://lists.example.com/a>?=, =?UTF-8?Q?<https://lists.example.com/a?b=3Dc>?='],
    ['the bytes are invalid in the charset', ' =?UTF-8?Q?<https://lists.example.com/=FF>?='],
    ['the charset is unknown', ' =?x-no-such-charset?Q?<https://lists.example.com/a=5Fb>?='],
    ['nothing decoded is between brackets', ' =?UTF-8?Q?https://lists.example.com/a=5Fb?='],
    ['the brackets are empty', ' =?UTF-8?Q?<>?='],
    ['an = is not followed by two hex digits', ' =?UTF-8?Q?<https://lists.example.com/a=5/b>?='],
    ['an = outside the brackets is not followed by two hex digits', ' =?UTF-8?Q?(a=5/b)<https://lists.example.com/a=5Fb>?='],
    ['a Q word holds a character outside ASCII', ' =?ISO-8859-1?Q?<https://lists.example.com/caf\u00e9>?='],
    ['base64 text starts with a character outside its alphabet', ` ${word('UTF-8', Buffer.from(ONE_URL)).replace('?B?', '?B?-')}`],
    ['base64 text is followed by a character outside its alphabet', ` ${word('UTF-8', Buffer.from(ONE_URL)).replace(/\?=$/, '-?=')}`],
    ['base64 text has one character too many', ` ${word('UTF-8', Buffer.from(ONE_URL)).replace(/\?=$/, 'A?=')}`],
    ...[46, 47].map((cut): [string, unknown] => {
      const text = Buffer.from('<https://lists.example.com/a_b>, <https://lists.example.com/c_d>').toString('base64');
      return [`base64 text is cut ${cut % 4} characters past a multiple of four and goes on in the next word`,
        ` =?ISO-8859-1?B?${text.slice(0, cut)}?= =?ISO-8859-1?B?${text.slice(cut)}?=`];
    }),
    ['plain folded URLs together look like an encoded word', ' <https://lists.example.com/?x=?utf-8?q?>,\r\n <https://lists.example.com/?=1>'],
    ['plain unfolded URLs together look like an encoded word', ' <https://lists.example.com/?x=?utf-8?q?>,<https://lists.example.com/?=1>'],
    ['a plain comment and URL together look like an encoded word', ' (=?utf-8?q?)\r\n <https://lists.example.com/?=1>'],
    ['an encoded > cuts an address short', ' =?UTF-8?Q?<https://lists.example.com/a=3Eb=5Fc>?='],
    ['an encoded > cuts short an address never closed', ' =?UTF-8?Q?<https://lists.example.com/a=3Eb=5Fc?='],
    ['an encoded < opens a second address inside the first', ' =?UTF-8?Q?<https://lists.example.com/a=3Cb>?='],
    ['a control character is decoded into an address', ' =?UTF-8?Q?<https://lists.example.com/a=1Bb>?='],
    ['a C1 control character is decoded into an address', ' =?UTF-8?Q?<https://lists.example.com/a=C2=85b>?='],
    ['an invisible character is decoded into an address', ' =?UTF-8?Q?<https://lists.example.com/a=E2=80=8Bb>?='],
    ['a text-direction override is decoded into an address', ' =?UTF-8?Q?<https://lists.example.com/a=E2=80=AEb>?='],
    ['base64 text holds a character outside its alphabet', ` ${word('UTF-8', Buffer.from(ONE_URL)).replace(/.\?=$/, '-?=')}`],
  ];
  for (const [name, raw] of PASSED_THROUGH) {
    it(`returns the server's value when ${name}`, () => {
      assert.equal(simplify({ [RAW]: raw, [AS_URLS]: SERVER }).listUnsubscribe, SERVER);
    });
  }

  it('omits the field when the header does not decode and the server gave null', () => {
    const result = simplify({ [RAW]: ' =?UTF-8?Q?=3Chttps://lists.example.com/a_b=3E?=', [AS_URLS]: null });
    assert.ok(!('listUnsubscribe' in result));
  });

  it('never emits the raw header', () => {
    const result = simplify({ [RAW]: ' <https://lists.example.com/a>', [AS_URLS]: ['https://lists.example.com/a'] });
    assert.deepEqual(Object.keys(result).filter((key) => /unsubscribe/i.test(key)), ['listUnsubscribe']);
  });
});
