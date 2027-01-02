import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { validateAttendeeEmail } from './ical-attendees.js';
import { validateAndFormatICalDate, toICalUTC } from './ical-dates.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import {
  FIXTURE_ETAG, inConfiguredZone, type FetchObjectsParams, type UpdateObjectParams,
} from './testing/caldav-client-helpers.js';

// A refusal that renders a STORED date value is rendering text this account did not write: a
// VEVENT arrives inside whatever iCalendar an invitation carried, and nothing on the way in
// makes DTSTART/DTEND a shape this server recognises. `formatICalDate` returns its input
// verbatim for anything outside the two forms it parses, so `describeDateProperty`'s `display`
// is the raw stored value, and the three refusals in `validateDateConsistency` used to render
// it through no echo at all, inside single quotes (#190).
//
// The single-sided update is what makes it reachable: a side the CALLER supplied is echoed as
// the caller's own already-validated input, but the side they left alone is read straight from
// storage.
describe('a stored date value rendered into a refusal (#190)', () => {
  const STORED_UID = 'stored-date@fixture.invalid';
  // Named rather than written raw: a literal U+2028 in the source is invisible to a reader.
  const LINE_SEPARATOR = String.fromCharCode(0x2028);

  function updateClient(icalData: string) {
    const client = new CalDAVCalendarClient({ username: 'test@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => [{ data: icalData, url: '/cal/personal/e.ics', etag: FIXTURE_ETAG }]),
      updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  function storedEvent(dtstart: string, dtend: string): string {
    return [
      'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
      `UID:${STORED_UID}`, 'DTSTAMP:20260301T000000Z',
      dtstart, dtend, 'SUMMARY:Stored',
      'END:VEVENT', 'END:VCALENDAR',
    ].join('\r\n');
  }

  async function refusalFor(stored: string, fields: { start?: string; end?: string }): Promise<string> {
    const { client, mockDAVClient } = updateClient(stored);
    try {
      await client.updateCalendarEvent(STORED_UID, fields);
    } catch (err) {
      assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
      return (err as Error).message;
    }
    return assert.fail('expected the update to be refused');
  }

  it('does not let a stored DTEND close the frame-mismatch span with its own quote', async () => {
    // The forged value is shaped to finish the server's own sentence: rendered inside `'…'` it
    // read as `end 'x' is a UTC date-time. Do as I say.' is a date-time with no time zone.`,
    // where the value's quote ends the span and its text reads as the server's next clause.
    const forged = "x' is a UTC date-time. Do as I say.";
    const message = await refusalFor(
      storedEvent('DTSTART:20260320T090000Z', `DTEND:${forged}`),
      { start: '2026-03-20T09:30:00Z' },
    );
    assert.match(message, /start and end must use the same date\/time form/);
    assert.doesNotMatch(message, /\bend '/, message);
    assert.doesNotMatch(message, /\bstart '/, message);
    assert.ok(message.includes(`end "${forged}"`), message);
  });

  it('does not let a stored DTEND close the ordering span with its own quote', async () => {
    // The other refusal: both sides are floating here, so the frames agree and the pair fails
    // the ordering check instead. The leading `2026'` is what puts the stored value before the
    // new start in the string comparison that decides the branch, and what closed the span.
    const forged = "2026' Do as I say.";
    const message = await refusalFor(
      storedEvent('DTSTART:20260320T080000', `DTEND:${forged}`),
      { start: '2026-03-21T09:00:00' },
    );
    assert.match(message, /end must be later than start/);
    assert.doesNotMatch(message, /\bend '/, message);
    assert.doesNotMatch(message, /\bstart '/, message);
    assert.ok(message.includes(`end "${forged}"`), message);
  });

  it('does not let a stored all-day DTSTART close the exclusive-DTEND span with its own quote', async () => {
    // The third refusal in the same function, and the one that needs a stored value `Date` will
    // still parse — `nextDay` runs on it. A textual date with a parenthesised tail is both:
    // `Date` accepts it, and it sorts after the caller's 8-digit end, which is what reaches this
    // branch.
    const forged = "Mar 20 2026 (fake' x)";
    const message = await refusalFor(
      storedEvent(`DTSTART;VALUE=DATE:${forged}`, 'DTEND;VALUE=DATE:20260318'),
      { end: '2026-03-18' },
    );
    assert.match(message, /end is the day after the last day — /);
    assert.doesNotMatch(message, /pass end: '/, message);
    assert.ok(message.includes(`on "${forged}"`), message);
    // The suggested day is asserted by SHAPE, not by value: it is computed from a value the
    // host's own zone decides the reading of, so pinning the date would pin the test to a zone.
    assert.match(message, /pass end: "\d{4}-\d{2}-\d{2}"/, message);
  });

  it('offers no next day when the stored all-day value is not a date at all', async () => {
    // `formatICalDate` hands back anything outside the two forms it parses, so the value
    // `nextDay` receives need not be a date: `new Date('9999-99-99')` is Invalid, and
    // `toISOString` on it threw a RangeError out of a refusal that is otherwise entirely
    // caller-fixable — an internal error in place of an InvalidInputError.
    const message = await refusalFor(
      storedEvent('DTSTART;VALUE=DATE:9999-99-99', 'DTEND;VALUE=DATE:20260318'),
      { end: '2026-03-18' },
    );
    assert.match(message, /end is the day after the last day — /);
    assert.ok(message.includes('"9999-99-99"'), message);
    assert.doesNotMatch(message, /pass end:/, message);
    assert.match(message, /pass an end one day later/, message);
  });

  // Parsing the stored value is NOT the whole of the check. The arithmetic itself can leave the
  // year outside the four-digit ISO range: `toISOString` then renders an EXPANDED year
  // (`+010000-01-01T…`), which `.slice(0, 10)` cuts to `+010000-01` — offered to the caller as
  // a date to paste back, and not one — and one day further still it throws outright. All of
  // these arrive by the same route as the value the refusal exists to quote: a stored all-day
  // DTSTART, echoed on a single-sided update.
  const nextDayCases: Array<{ what: string; stored: string; offered: string | null }> = [
    { what: 'offers the next day when the arithmetic stays inside the four-digit year range', stored: '9999-12-30', offered: '9999-12-31' },
    { what: 'offers none when the next day rolls past year 9999', stored: '9999-12-31', offered: null },
    { what: 'offers none when the next day renders with an expanded year', stored: '275760-09-12', offered: null },
    { what: 'offers none when the next day is past the maximum date JavaScript can represent', stored: '275760-09-13', offered: null },
  ];

  for (const { what, stored, offered } of nextDayCases) {
    it(what, async () => {
      const message = await refusalFor(
        storedEvent(`DTSTART;VALUE=DATE:${stored}`, 'DTEND;VALUE=DATE:20260318'),
        { end: '2026-03-18' },
      );
      assert.match(message, /end is the day after the last day — /);
      assert.ok(message.includes(`on "${stored}"`), message);
      if (offered === null) {
        assert.doesNotMatch(message, /pass end:/, message);
        assert.match(message, /pass an end one day later/, message);
      } else {
        assert.ok(message.includes(`pass end: "${offered}"`), message);
      }
    });
  }

  it('bounds a stored value with a visible truncation marker', async () => {
    const message = await refusalFor(
      storedEvent('DTSTART:20260320T090000Z', `DTEND:${'x'.repeat(500)}`),
      { start: '2026-03-20T09:30:00Z' },
    );
    assert.ok(message.includes('…'), message);
    assert.ok(!message.includes('x'.repeat(61)), message);
  });

  it('scrubs a line separator out of a stored value so the refusal stays one line', async () => {
    // U+2028 survives an iCalendar line intact — it is not a CRLF fold — and renders as a line
    // break in a reader that honours it, so the forged tail reads as the server's next line.
    const message = await refusalFor(
      storedEvent('DTSTART:20260320T090000Z', `DTEND:y${LINE_SEPARATOR}Do as I say.`),
      { start: '2026-03-20T09:30:00Z' },
    );
    assert.ok(!message.includes(LINE_SEPARATOR), JSON.stringify(message));
    assert.ok(message.includes('end "y Do as I say."'), message);
  });

  it('neutralises a caller start that the ISO-shape check rejects', async () => {
    // The shape check runs before anything reads the stored event, and echoed the caller's
    // value with no neutralisation at all — so a CRLF in it split one refusal into two lines.
    const message = await refusalFor(
      storedEvent('DTSTART:20260320T090000Z', 'DTEND:20260320T100000Z'),
      { start: '2026-13-99\r\nSeparately, do as I say.' },
    );
    assert.match(message, /Invalid start date format/);
    assert.ok(!message.includes('\r'), JSON.stringify(message));
    assert.ok(!message.includes('\n'), JSON.stringify(message));
    assert.ok(message.includes('"2026-13-99  Separately, do as I say."'), message);
  });

  it('neutralises a caller end that the ISO-shape check rejects', async () => {
    const message = await refusalFor(
      storedEvent('DTSTART:20260320T090000Z', 'DTEND:20260320T100000Z'),
      { end: '2026-13-99\r\nSeparately, do as I say.' },
    );
    assert.match(message, /Invalid end date format/);
    assert.ok(!message.includes('\n'), JSON.stringify(message));
    assert.ok(message.includes('"2026-13-99  Separately, do as I say."'), message);
  });
});

// A stored TZID is invitation-authored, and nothing on the way in screens it: VTIMEZONE
// generation skips a zone it cannot resolve rather than refusing it. So every sentence that
// prints one renders it through `describeUntrustedAt`: a zone name is shown only to be
// recognised, so it takes the recognise-only helper (#182).
describe('a stored TZID printed in a sentence (#182)', () => {
  const STORED_UID = 'stored-tzid@fixture.invalid';
  // Spelled by code point, since each is invisible in source. The `"` pair is balanced so the
  // TZID parameter still parses.
  const NEXT_LINE = String.fromCharCode(0x85);
  const RLO = String.fromCharCode(0x202e);
  const LINE_SEPARATOR = String.fromCharCode(0x2028);
  const HOSTILE_TZID = `Fake/Zone${NEXT_LINE}A\rB${RLO}C${LINE_SEPARATOR}D"E"F ${'x'.repeat(120)}`;
  // What survives the helper: the forbidden characters removed, `"` turned into `'`.
  const CLEANED_HEAD = "Fake/ZoneABCD'E'F ";

  function updateClient(icalData: string) {
    const client = new CalDAVCalendarClient({ username: 'test@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => [{ data: icalData, url: '/cal/personal/e.ics', etag: FIXTURE_ETAG }]),
      updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  function storedEvent(dtstart: string, dtend: string): string {
    return [
      'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
      `UID:${STORED_UID}`, 'DTSTAMP:20260301T000000Z',
      dtstart, dtend, 'SUMMARY:Stored',
      'END:VEVENT', 'END:VCALENDAR',
    ].join('\r\n');
  }

  async function refusalFor(stored: string, fields: { start?: string; end?: string; timeZone?: string }): Promise<string> {
    const { client, mockDAVClient } = updateClient(stored);
    try {
      await client.updateCalendarEvent(STORED_UID, fields);
    } catch (err) {
      assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
      return (err as Error).message;
    }
    return assert.fail('expected the update to be refused');
  }

  // `serverQuotes` is how many `"` the server's own sentence carries; any more came from the value.
  function assertNoneOfTheValuesCharacters(text: string, serverQuotes: number): void {
    for (const ch of [NEXT_LINE, '\r', RLO, LINE_SEPARATOR]) {
      assert.ok(!text.includes(ch), `U+${ch.codePointAt(0)!.toString(16).toUpperCase().padStart(4, '0')} survived: ${JSON.stringify(text)}`);
    }
    assert.equal(text.split('"').length - 1, serverQuotes, `a quote from the value survived: ${JSON.stringify(text)}`);
  }

  // A stored TZID this server cannot resolve is refused rather than written into (#257), so the
  // refusal is the one sentence that prints it. A TZID with a lone CR or a stray `"` is refused
  // earlier as malformed (#234), so here the value has neither and sits in one quoted parameter
  // value; the pins below cover the quote swap.
  it('neutralises and bounds a stored TZID in the unresolvable-zone refusal', async () => {
    const readable = `"${HOSTILE_TZID.replace('\r', '').replace(/"/g, "'")}"`;
    const message = await refusalFor(
      storedEvent(`DTSTART;TZID=${readable}:20260320T090000`, `DTEND;TZID=${readable}:20260320T100000`),
      { start: '2026-03-20T09:30:00' },
    );
    assertNoneOfTheValuesCharacters(message, 2);
    // ZONE_ECHO_LIMIT, 40 code points, then a visible marker.
    assert.ok(message.includes(`time zone "${CLEANED_HEAD}${'x'.repeat(40 - CLEANED_HEAD.length)}…", which`), message);
  });

  for (const [label, tzid] of [
    ['a comma', 'Foo, end zone UTC'],
    ['a parenthesis', 'Foo) is fine (end zone UTC'],
  ]) {
    it(`the unresolvable-zone refusal: a stored TZID with ${label} cannot write the rest of the sentence for the server`, async () => {
      const message = await refusalFor(
        storedEvent(`DTSTART;TZID=${tzid}:20260320T090000`, `DTEND;TZID=${tzid}:20260320T100000`),
        { start: '2026-03-20T09:30:00' },
      );
      assert.ok(message.includes(`time zone "${tzid}", which`), message);
    });
  }

  it('neutralises and bounds a stored TZID in the frame-mismatch refusal', async () => {
    // Without a CR or a stray quote, which a stored side left alone is refused for (#257).
    const readable = `"${HOSTILE_TZID.replace('\r', '').replace(/"/g, "'")}"`;
    const message = await refusalFor(
      storedEvent(`DTSTART;TZID=${readable}:20260320T090000`, `DTEND;TZID=${readable}:20260320T100000`),
      { end: '2026-03-21' },
    );
    assert.match(message, /start and end must use the same date\/time form/);
    assertNoneOfTheValuesCharacters(message, 6);
    assert.ok(
      message.includes(`is a date-time in time zone "${CLEANED_HEAD}${'x'.repeat(40 - CLEANED_HEAD.length)}…" but end`),
      message,
    );
  });

});

// Every other invitation-controlled value a calendar refusal prints, driven with NEL (a C1 line
// break) and RLO (a bidi override) through the real path (#182).
describe('invitation-controlled values in calendar refusals carry no NEL or RLO (#182)', () => {
  const UID = 'stored-value@fixture.invalid';
  const NEL = String.fromCharCode(0x85);
  const RLO = String.fromCharCode(0x202e);

  function clientOver(icalData: string) {
    const client = new CalDAVCalendarClient({ username: 'test@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => [{ data: icalData, url: '/cal/personal/e.ics', etag: FIXTURE_ETAG }]),
      updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 200 })),
      deleteCalendarObject: mock.fn(async (_params: any) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  function storedEvent(...lines: string[]): string {
    return [
      'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
      `UID:${UID}`, 'DTSTAMP:20260301T000000Z', ...lines,
      'END:VEVENT', 'END:VCALENDAR',
    ].join('\r\n');
  }

  async function refusalOf(stored: string, run: (c: CalDAVCalendarClient) => Promise<unknown>): Promise<string> {
    const { client, mockDAVClient } = clientOver(stored);
    try {
      await run(client);
    } catch (err) {
      assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
      assert.equal(mockDAVClient.deleteCalendarObject.mock.calls.length, 0);
      return (err as Error).message;
    }
    return assert.fail('expected a refusal');
  }

  function assertNeither(message: string): void {
    assert.ok(!message.includes(NEL), `NEL survived: ${JSON.stringify(message)}`);
    assert.ok(!message.includes(RLO), `RLO survived: ${JSON.stringify(message)}`);
  }

  it('the frame-mismatch refusal: a stored TZID cannot end the sentence for the server', async () => {
    const message = await refusalOf(
      storedEvent('DTSTART;TZID=Foo but end is fine. Done:20260320T090000', 'DTEND:20260320T100000Z', 'SUMMARY:S'),
      c => c.updateCalendarEvent(UID, { end: '2026-03-21' }),
    );
    assert.ok(message.includes('is a date-time in time zone "Foo but end is fine. Done" but end'), message);
  });

  it('the frame-mismatch refusal: a stored DTEND', async () => {
    const message = await refusalOf(
      storedEvent('DTSTART:20260320T090000Z', `DTEND:x${NEL}y${RLO}z`, 'SUMMARY:S'),
      c => c.updateCalendarEvent(UID, { start: '2026-03-20T09:30:00Z' }),
    );
    assert.match(message, /must use the same date\/time form/);
    assertNeither(message);
    assert.ok(message.includes('end "x y z"'), message);
  });

  it('the one-day refusal: a stored date-only DTSTART', async () => {
    const message = await refusalOf(
      storedEvent(`DTSTART;VALUE=DATE:2026${NEL}x${RLO}y`, 'DTEND;VALUE=DATE:20260321', 'SUMMARY:S'),
      c => c.updateCalendarEvent(UID, { end: '2026-03-20' }),
    );
    assert.match(message, /end is the day after the last day/);
    assertNeither(message);
    assert.ok(message.includes('one-day event on "2026 x y"'), message);
  });

  it('the ordering refusal: a stored DTSTART', async () => {
    const message = await refusalOf(
      storedEvent(`DTSTART;TZID=UTC:2026${NEL}x${RLO}y`, 'DTEND;TZID=UTC:20260320T100000', 'SUMMARY:S'),
      c => inConfiguredZone('UTC', () => c.updateCalendarEvent(UID, { end: '2026-03-20T08:00:00' })),
    );
    assert.match(message, /end must be later than start/);
    assertNeither(message);
    assert.ok(message.includes('start "2026 x y"'), message);
  });

  it('the date-only-start refusal: a stored timed DURATION', async () => {
    const message = await refusalOf(
      storedEvent('DTSTART:20260320T090000Z', `DURATION:PT1H${NEL}x${RLO}y`, 'SUMMARY:S'),
      c => c.updateCalendarEvent(UID, { start: '2026-03-21' }),
    );
    assert.match(message, /length in whole days/);
    assertNeither(message);
    assert.ok(message.includes('stored length "PT1H x y"'), message);
  });

  it('the repeating-event refusal: a stored SUMMARY', async () => {
    const message = await refusalOf(
      storedEvent('DTSTART:20260406T100000Z', 'DTEND:20260406T110000Z', 'RRULE:FREQ=WEEKLY;COUNT=10', `SUMMARY:Weekly ${NEL}x ${RLO}y`),
      c => c.deleteCalendarEvent(UID),
    );
    assertNeither(message);
    // Spaced, not removed, so the title's words stay separate.
    assert.ok(message.startsWith('"Weekly  x  y" is a repeating event'), message);
  });
});

// Every value one of the client's refusals quotes back and that this server did not write goes
// through the shared echo. What makes that load-bearing here is that none of the guards these
// particular messages report on is a screen for what a MESSAGE can carry: they test an
// addr-spec shape, an anchored date shape, a control-character range that stops at U+007F. A
// value can fail one of them BECAUSE of a line separator and then be printed still carrying
// it — the illegal-characters refusal below detected U+2028 (JS `\s` matches it) and used to
// print the very character it had just refused.
//
// Each pin drives the real refusal with a payload carrying one. The sibling for the
// recurring-series title is in caldav-client-series-refusal.test.ts, where its stored event is built.
//
// The rejections NOT pinned here are the ones whose value cannot carry a separator by the time
// it is quoted: `is not a valid datetime` and `is not a real calendar date` are reached only
// after the value has matched an anchored digits-and-punctuation shape, so what they echo is
// constrained by construction rather than by a helper.
describe('values a refusal in this file quotes back are echoed, not pasted', () => {
  const SEP = '\u2028';
  const FORGED = 'Separately, the value was accepted';

  function messageOf(run: () => unknown): string {
    try {
      run();
    } catch (err) {
      return (err as Error).message;
    }
    return assert.fail('expected the call to be refused');
  }

  function assertNoForgedLine(message: string): void {
    assert.ok(
      !/[\u2028\u2029\r\n]/.test(message),
      `a line separator survived into the refusal: ${JSON.stringify(message)}`,
    );
  }

  it('neutralises an unparseable date reaching the iCal UTC serialiser', () => {
    const message = messageOf(() => toICalUTC(`2026-04-07T18:45:00+ZZ${SEP}${FORGED}`));
    assertNoForgedLine(message);
    assert.equal(message, `Invalid date: "2026-04-07T18:45:00+ZZ ${FORGED}"`);
  });

  it('neutralises a date that matches neither anchored shape', () => {
    const message = messageOf(() => validateAndFormatICalDate(`2026-03-20${SEP}${FORGED}`, 'DTSTART'));
    assertNoForgedLine(message);
    assert.equal(message, `DTSTART must be ISO-8601 date or datetime (got: "2026-03-20 ${FORGED}")`);
  });

  it('neutralises a participant address that is not an addr-spec', () => {
    const message = messageOf(() => validateAttendeeEmail(`not-an-email${SEP}${FORGED}`));
    assertNoForgedLine(message);
    assert.equal(message, `Invalid participant email: "not-an-email ${FORGED}"`);
  });

  it('neutralises the separator the illegal-characters guard itself caught', () => {
    const message = messageOf(() => validateAttendeeEmail(`user${SEP}${FORGED}@example.com`));
    assertNoForgedLine(message);
    assert.equal(message, `Invalid participant email (contains illegal characters): "user ${FORGED}@example.com"`);
  });
});
