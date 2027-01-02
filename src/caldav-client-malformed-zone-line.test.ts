import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { callArguments } from './testing/mock-calls.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { setDefaultTimezone } from './email-formatter.js';
import { InvalidInputError } from './coerce.js';
import {
  FIXTURE_ETAG, type FetchObjectsParams, type UpdateObjectParams,
} from './testing/caldav-client-helpers.js';

// An update that inherits a stored zone reads it out of the stored line. When that line's
// parameters are malformed, what comes out is wrong, so the update is refused rather than
// writing a line built on it (#234).
describe('inheriting a zone from a malformed stored line (#234)', () => {
  const UID = 'malformed@fixture.invalid';
  // A plain value is read on the configured clock and stored on the stored zone's (#257); with
  // both Paris, the clock written is the clock passed.
  before(() => setDefaultTimezone('Europe/Paris'));
  after(() => setDefaultTimezone(undefined));

  function updateClient(icalData: string) {
    const client = new CalDAVCalendarClient({ username: 'test@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => [{ data: icalData, url: '/cal/personal/e.ics', etag: FIXTURE_ETAG }]),
      updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  function storedEvent(...lines: string[]): string {
    return [
      'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
      `UID:${UID}`, 'DTSTAMP:20260301T000000Z',
      ...lines, 'SUMMARY:Stored',
      'END:VEVENT', 'END:VCALENDAR',
    ].join('\r\n');
  }

  function writtenBy(mockDAVClient: ReturnType<typeof updateClient>['mockDAVClient']): string {
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 1);
    return callArguments(mockDAVClient.updateCalendarObject)[0].calendarObject.data.replace(/\r\n[ \t]/g, '');
  }

  async function refusalFor(stored: string, fields: Record<string, string>): Promise<Error> {
    const { client, mockDAVClient } = updateClient(stored);
    try {
      await client.updateCalendarEvent(UID, fields);
    } catch (err) {
      assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
      return err as Error;
    }
    return assert.fail('expected the update to be refused');
  }

  // The unmatched quote hides the value boundary, so the old value reads as part of the TZID.
  const SPILLED = storedEvent('DTSTART;TZID=A"B:20260401T100000', 'DTEND;TZID=Europe/Paris:20260401T110000');
  // The quote opened by X-A swallows the real TZID, so none is found and the new start would be
  // written floating.
  const HIDDEN = storedEvent('DTSTART;X-A="x;TZID=Europe/Paris:20260401T100000', 'DURATION:PT1H');

  it('refuses a start-only update that would inherit a TZID spilled into the stored value', async () => {
    const err = await refusalFor(SPILLED, { start: '2026-04-02T10:00:00' });
    assert.ok(err instanceof InvalidInputError, err.message);
    assert.match(err.message, /^The stored start is malformed/);
  });

  it('refuses a start-only update that would inherit from a line whose TZID the quoting hides', async () => {
    const err = await refusalFor(HIDDEN, { start: '2026-04-01T10:30:00' });
    assert.ok(err instanceof InvalidInputError, err.message);
    assert.match(err.message, /^The stored start is malformed/);
  });

  it('refuses an end-only update that would inherit from a malformed stored DTEND', async () => {
    const err = await refusalFor(
      storedEvent('DTSTART;TZID=Europe/Paris:20260401T100000', 'DTEND;TZID=A"B:20260401T110000'),
      { end: '2026-04-01T11:30:00' },
    );
    assert.ok(err instanceof InvalidInputError, err.message);
    assert.match(err.message, /^The stored end is malformed/);
  });

  it('refuses an end-only update on a DURATION event that would inherit from a malformed DTSTART', async () => {
    const err = await refusalFor(HIDDEN, { end: '2026-04-01T11:30:00' });
    assert.ok(err instanceof InvalidInputError, err.message);
    assert.match(err.message, /^The stored start is malformed/);
  });

  it('refuses to inherit a TZID carrying a lone CR', async () => {
    const err = await refusalFor(
      storedEvent('DTSTART;TZID=Europe/Pa\rris:20260401T100000', 'DTEND;TZID=Europe/Paris:20260401T110000'),
      { start: '2026-04-01T10:30:00' },
    );
    assert.ok(err instanceof InvalidInputError, err.message);
    assert.match(err.message, /^The stored start is malformed/);
  });

  it('names the stored property it could not read, which on the DURATION fallback is DTSTART', async () => {
    const fromDtend = await refusalFor(
      storedEvent('DTSTART;TZID=Europe/Paris:20260401T100000', 'DTEND;TZID=A"B:20260401T110000'),
      { end: '2026-04-01T11:30:00' },
    );
    assert.match(fromDtend.message, /stored end/);
    const fromDtstart = await refusalFor(HIDDEN, { end: '2026-04-01T11:30:00' });
    assert.match(fromDtstart.message, /stored start/);
    assert.doesNotMatch(fromDtstart.message, /DTEND/);
  });

  it('refuses stray quotes in an even number, which leave a value boundary to find', async () => {
    for (const line of [
      'DTSTART;X-A="a"b";TZID=Europe/Paris;X-B="c:20260401T100000',
      'DTSTART;X-A=a"b;TZID=Europe/Paris;X-C=d"e:20260401T100000',
    ]) {
      const err = await refusalFor(storedEvent(line, 'DURATION:PT1H'), { start: '2026-04-01T10:30:00' });
      assert.match(err.message, /^The stored start is malformed: a quote in its parameters is misplaced/, line);
    }
  });

  it('refuses a quote that does not open a value', async () => {
    const err = await refusalFor(
      storedEvent('DTSTART;X-A=a"b";TZID=Europe/Paris:20260401T100000', 'DURATION:PT1H'),
      { start: '2026-04-01T10:30:00' },
    );
    assert.match(err.message, /a quote in its parameters is misplaced/);
  });

  it('refuses a quote that does not close a value', async () => {
    const err = await refusalFor(
      storedEvent('DTSTART;X-A="a"b;TZID=Europe/Paris:20260401T100000', 'DURATION:PT1H'),
      { start: '2026-04-01T10:30:00' },
    );
    assert.match(err.message, /a quote in its parameters is misplaced/);
  });

  // Whitespace beside a parameter's name hides the parameter, so the zone was read as missing and
  // the new start written floating.
  for (const [shape, line] of [
    ['a space before the =', 'DTSTART;TZID =Europe/Paris:20260401T100000'],
    ['a space after the ;', 'DTSTART; TZID=Europe/Paris:20260401T100000'],
    ['a tab before the =', 'DTSTART;TZID\t=Europe/Paris:20260401T100000'],
    ['a tab after the ;', 'DTSTART;\tTZID=Europe/Paris:20260401T100000'],
  ]) {
    it(`refuses a parameter name with ${shape}`, async () => {
      const err = await refusalFor(storedEvent(line, 'DURATION:PT1H'), { start: '2026-04-01T10:30:00' });
      assert.match(err.message, /^The stored start is malformed: a parameter name has whitespace beside it/);
    });
  }

  // Whitespace on the value side round-trips: the stored spelling is written back as it was.
  for (const [shape, stored, written] of [
    ['a space after the =', 'DTSTART;TZID= Europe/Paris:20260401T100000', 'DTSTART;TZID= Europe/Paris:20260401T103000'],
    ['a tab after the =', 'DTSTART;TZID=\tEurope/Paris:20260401T100000', 'DTSTART;TZID=\tEurope/Paris:20260401T103000'],
    ['a space ending the previous value', 'DTSTART;X-A=b ;TZID=Europe/Paris:20260401T100000', 'DTSTART;TZID=Europe/Paris:20260401T103000'],
  ]) {
    it(`still inherits with ${shape}`, async () => {
      const { client, mockDAVClient } = updateClient(storedEvent(stored, 'DURATION:PT1H'));
      await client.updateCalendarEvent(UID, { start: '2026-04-01T10:30:00' });
      assert.ok(writtenBy(mockDAVClient).includes(`${written}\r\n`), shape);
    });
  }

  it('gives a line with no value its own reason', async () => {
    const err = await refusalFor(
      storedEvent('DTSTART;TZID=Europe/Paris', 'DTEND;TZID=Europe/Paris:20260401T110000'),
      { start: '2026-04-01T10:30:00' },
    );
    assert.match(err.message, /^The stored start is malformed: it has no value/);
  });

  it('echoes the time zone, not the parameter, of a line with a misplaced quote', async () => {
    const err = await refusalFor(storedEvent('DTSTART;TZID="Bad:20260401T100000', 'DURATION:PT1H'), { start: '2026-04-01T10:30:00' });
    assert.match(err.message, /^The stored start is malformed: a quote in its parameters is misplaced \(time zone "'Bad"\), so its time zone cannot be carried over/);
    assert.doesNotMatch(err.message, /TZID/);
  });

  it('echoes the time zone, not the parameter, of a line with whitespace beside a parameter name', async () => {
    const err = await refusalFor(storedEvent('DTSTART;TZID =Europe/Paris:20260401T100000', 'DURATION:PT1H'), { start: '2026-04-01T10:30:00' });
    assert.match(err.message, /^The stored start is malformed: a parameter name has whitespace beside it \(time zone "Europe\/Paris"\), so/);
    assert.doesNotMatch(err.message, /TZID/);
  });

  it('echoes the time zone, not another parameter whose name ends in TZID', async () => {
    for (const line of [
      'DTSTART;TZID="Bad;X-TZID=Decoy:20260401T100000',
      'DTSTART;X-TZID=Decoy;TZID="Bad:20260401T100000',
    ]) {
      const err = await refusalFor(storedEvent(line, 'DURATION:PT1H'), { start: '2026-04-01T10:30:00' });
      assert.match(err.message, /misplaced \(time zone "'Bad"\), so/, line);
    }
  });

  it('echoes nothing for a line with a misplaced quote and no time zone', async () => {
    const err = await refusalFor(storedEvent('DTSTART;X-A=a"b":20260401T100000', 'DURATION:PT1H'), { start: '2026-04-01T10:30:00' });
    assert.match(err.message, /^The stored start is malformed: a quote in its parameters is misplaced, so its time zone cannot be carried over/);
  });

  it('echoes the time zone of a line with a misplaced quote neutralised, quote-swapped and cut', async () => {
    const NEL = String.fromCharCode(0x85);
    const RLO = String.fromCharCode(0x202e);
    const LS = String.fromCharCode(0x2028);
    const tzid = `Fake/Zone${NEL}A\rB${RLO}C${LS}D"E"F ${'x'.repeat(60)}`;
    const err = await refusalFor(
      storedEvent(`DTSTART;TZID=${tzid}:20260401T100000`, 'DTEND;TZID=Europe/Paris:20260401T110000'),
      { start: '2026-04-01T10:30:00' },
    );
    for (const ch of [NEL, '\r', RLO, LS]) assert.ok(!err.message.includes(ch), JSON.stringify(err.message));
    // ZONE_ECHO_LIMIT is 40 code points; the server's own sentence carries the only two quotes.
    assert.ok(err.message.includes(`(time zone "Fake/ZoneABCD'E'F ${'x'.repeat(22)}…")`), err.message);
    assert.equal(err.message.split('"').length - 1, 2, err.message);
  });

  it('echoes a TZID carrying a control character neutralised and cut', async () => {
    const NEL = String.fromCharCode(0x85);
    const tzid = `Fake/Zone${NEL}A\rB ${'x'.repeat(60)}`;
    const err = await refusalFor(
      storedEvent(`DTSTART;TZID=${tzid}:20260401T100000`, 'DTEND;TZID=Europe/Paris:20260401T110000'),
      { start: '2026-04-01T10:30:00' },
    );
    assert.match(err.message, /^The stored start is malformed: its time zone contains a control character/);
    assert.ok(err.message.includes(`(time zone "Fake/ZoneAB ${'x'.repeat(28)}…")`), err.message);
  });

  it('still inherits around a quoted parameter value holding a colon and a semicolon', async () => {
    const { client, mockDAVClient } = updateClient(storedEvent(
      'DTSTART;X-NOTE="a:b;c";TZID=Europe/Paris:20260401T100000', 'DTEND;TZID=Europe/Paris:20260401T110000',
    ));
    await client.updateCalendarEvent(UID, { start: '2026-04-01T10:30:00' });
    assert.ok(writtenBy(mockDAVClient).includes('DTSTART;TZID=Europe/Paris:20260401T103000\r\n'));
  });

  it('still writes after an empty TZID= as before, and reads TZID="" as a zone it cannot resolve', async () => {
    const { client, mockDAVClient } = updateClient(storedEvent('DTSTART;TZID=:20260401T100000', 'DURATION:PT1H'));
    await client.updateCalendarEvent(UID, { start: '2026-04-01T10:30:00' });
    assert.ok(writtenBy(mockDAVClient).includes('DTSTART:20260401T103000\r\n'));
    const err = await refusalFor(storedEvent('DTSTART;TZID="":20260401T100000', 'DURATION:PT1H'), { start: '2026-04-01T10:30:00' });
    assert.match(err.message, /^The stored start is in time zone "", which this server cannot resolve/);
  });

  // Not malformed in #234's sense: the line reads, and its TZID names no zone this server can
  // resolve, so a value cannot be converted into it (#257).
  for (const [shape, zone] of [
    ['a balanced quoted Outlook-style TZID', '"(UTC+01:00) Amsterdam, Berlin, Bern, Rome, Stockholm, Vienna"'],
    ['an unquoted TZID containing a comma', 'Eastern Time (US & Canada), Bogota'],
  ]) {
    it(`reads ${shape}, refusing only the conversion`, async () => {
      const err = await refusalFor(
        storedEvent(`DTSTART;TZID=${zone}:20260401T100000`, `DTEND;TZID=${zone}:20260401T110000`),
        { start: '2026-04-01T10:30:00' },
      );
      assert.match(err.message, /^The stored start is in time zone ".+", which this server cannot resolve/);
    });
  }

  it('a title-only update on a malformed event succeeds and writes the stored lines back unchanged', async () => {
    for (const [stored, lines] of [
      [SPILLED, ['DTSTART;TZID=A"B:20260401T100000', 'DTEND;TZID=Europe/Paris:20260401T110000']],
      [HIDDEN, ['DTSTART;X-A="x;TZID=Europe/Paris:20260401T100000', 'DURATION:PT1H']],
    ] as const) {
      const { client, mockDAVClient } = updateClient(stored);
      await client.updateCalendarEvent(UID, { title: 'Renamed' });
      const written = writtenBy(mockDAVClient);
      for (const line of lines) assert.ok(written.includes(`${line}\r\n`), written);
    }
  });

  it('the first way through the refusal works: timeZone with both start and end', async () => {
    for (const stored of [SPILLED, HIDDEN]) {
      const { client, mockDAVClient } = updateClient(stored);
      await client.updateCalendarEvent(UID, { start: '2026-04-02T10:00:00', end: '2026-04-02T11:00:00', timeZone: 'Europe/Paris' });
      assert.ok(writtenBy(mockDAVClient).includes('DTSTART;TZID=Europe/Paris:20260402T100000\r\n'));
    }
  });

  it('refuses a Z pair too, which is stored on the clock of the zone it cannot read (#257)', async () => {
    for (const stored of [SPILLED, HIDDEN]) {
      const err = await refusalFor(stored, { start: '2026-04-02T08:00:00Z', end: '2026-04-02T09:00:00Z' });
      assert.match(err.message, /^The stored start is malformed/);
      assert.match(err.message, /Pass both start and end with no Z or offset and with timeZone, or both as date-only values\.$/);
    }
  });

  it('the second way through the refusal works: both start and end date-only', async () => {
    for (const stored of [SPILLED, HIDDEN]) {
      const { client, mockDAVClient } = updateClient(stored);
      await client.updateCalendarEvent(UID, { start: '2026-04-02', end: '2026-04-03' });
      assert.ok(writtenBy(mockDAVClient).includes('DTSTART;VALUE=DATE:20260402\r\n'));
    }
  });

  it('get_calendar_event still reads a malformed event', async () => {
    for (const stored of [SPILLED, HIDDEN]) {
      const { client } = updateClient(stored);
      const { event } = await client.getCalendarEventById(UID);
      assert.equal(event.id, UID);
    }
  });
});
