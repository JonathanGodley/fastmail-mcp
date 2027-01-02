import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { setDefaultTimezone } from './email-formatter.js';
import { toolJson } from './coerce.js';
import { formatCalendarEventList } from './response-formatters.js';
import { FIXTURE_ETAG, type FetchObjectsParams } from './testing/caldav-client-helpers.js';

// The caller-facing side of TRANSP (#194): a `transparency` parameter on create and
// update, `'transparency'` in `clearFields`, and the value on the read side.
//
// TWO VOCABULARIES, ONE BOUNDARY. A caller says `busy`/`free`; the record stores
// `TRANSP:OPAQUE`/`TRANSP:TRANSPARENT`. So the write assertions (caldav-client-transparency.test.ts)
// read the iCalendar
// spelling out of the payload and the parameter and response assertions read the caller
// spelling — a test asserting `'OPAQUE'` on a response field, or `transparency: 'opaque'` as an
// accepted argument, would be asserting the boundary had leaked.
//
// Precedence is the point of most of this: on create an explicit value overrides the frame's
// default on either frame, and on update `transparency` and `clearFields` are the ONLY things
// that write or remove the property — the #195 suite in that file pins what an update
// does when neither is
// passed, which is nothing at all.
describe('transparency: busy and free as caller values (#194)', () => {
  // A Z time is stored on the configured clock (#257).
  before(() => setDefaultTimezone('UTC'));
  after(() => setDefaultTimezone(undefined));

  function readClient(icalData: string) {
    const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => [{ data: icalData, url: '/cal/personal/e.ics', etag: FIXTURE_ETAG }]),
    });
    (client as any).client = mockDAVClient;
    return client;
  }

  function storedEvent(uid: string, lines: string[]): string {
    return [
      'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT',
      `UID:${uid}`, 'DTSTAMP:20260301T000000Z',
      ...lines, 'SUMMARY:Stored',
      'END:VEVENT', 'END:VCALENDAR',
    ].join('\r\n');
  }

  describe('read side', () => {
    it('get_calendar_event reports "busy" for an event with no TRANSP, derived from the RFC default', async () => {
      // The distinction this call exists to make: the record says nothing, and saying nothing
      // means OPAQUE per RFC 5545 §3.8.2.7. Reporting the field is what lets a caller tell that
      // apart from "this server did not look".
      const bare = storedEvent('bare@fm', ['DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z']);
      const { event } = await readClient(bare).getCalendarEventById('bare@fm');
      assert.equal(event.transparency, 'busy');
    });

    it('get_calendar_event reports the caller vocabulary, never the iCalendar spelling', async () => {
      const free = storedEvent('free@fm', ['DTSTART;VALUE=DATE:20261003', 'DTEND;VALUE=DATE:20261004', 'TRANSP:TRANSPARENT']);
      const { event } = await readClient(free).getCalendarEventById('free@fm');
      assert.equal(event.transparency, 'free');

      const busy = storedEvent('busy@fm', ['DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z', 'TRANSP:OPAQUE']);
      const { event: busyEvent } = await readClient(busy).getCalendarEventById('busy@fm');
      assert.equal(busyEvent.transparency, 'busy');
    });

    it('reads a stored value that carries padding', async () => {
      // parseICalValue deliberately does not trim (#102), so every call site that compares the
      // value against something has to. A `TRANSP: TRANSPARENT` written with a space after the
      // colon is legal iCalendar, and untrimmed it matches neither spelling and would be
      // reported verbatim as though the record held a token nobody recognises.
      const padded = storedEvent('pad@fm', ['DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z', 'TRANSP: TRANSPARENT ']);
      const { event } = await readClient(padded).getCalendarEventById('pad@fm');
      assert.equal(event.transparency, 'free');
    });

    it('reads the property whatever case the name and the value are written in', async () => {
      // RFC 5545 §3.1 makes property NAMES case-insensitive as well as values, and a generator
      // that writes `transp:transparent` is producing legal iCalendar. Read case-sensitively,
      // that event came back as a confident "busy" — the one answer that is neither the truth
      // nor an admission of not knowing — on an event the account is free during.
      const lower = storedEvent('lc@fm', ['DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z', 'transp:transparent']);
      const { event } = await readClient(lower).getCalendarEventById('lc@fm');
      assert.equal(event.transparency, 'free');

      // The value half, which is what the toUpperCase in readTransparency is for. Mixed case is
      // just as legal and comes back through the same lookup table.
      const mixed = storedEvent('mc@fm', ['DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z', 'TRANSP:Transparent']);
      const { event: mixedEvent } = await readClient(mixed).getCalendarEventById('mc@fm');
      assert.equal(mixedEvent.transparency, 'free');

      // And a folded line, since this read scans the unfolded lines rather than the raw text:
      // a continuation would otherwise leave the value truncated and reported verbatim.
      const folded = storedEvent('fold@fm', ['DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z', 'TRANSP:TRANSPA\r\n RENT']);
      const { event: foldedEvent } = await readClient(folded).getCalendarEventById('fold@fm');
      assert.equal(foldedEvent.transparency, 'free');
    });

    it('decides on the property name at the START of a content line, not on text inside one', async () => {
      // The name match is anchored, which is this repo's whole-content-lines rule applied to
      // one read. Unanchored, a DESCRIPTION that merely quotes the property would be found
      // first and its own text reported as the event's free/busy — an event's prose deciding
      // an availability answer. This event states no TRANSP at all, so it is busy.
      const prose = storedEvent('prose@fm', [
        'DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z',
        'DESCRIPTION:Agenda: agree whether we write TRANSP:TRANSPARENT on all-day events',
      ]);
      const { event } = await readClient(prose).getCalendarEventById('prose@fm');
      assert.equal(event.transparency, 'busy');
    });

    it('get_calendar_event still returns participants alongside the new field', async () => {
      // The transparency option rides in the same object literal as includeParticipants, so
      // this pins that participants are still asked for on the tool's own path — the participant
      // coverage elsewhere calls parseCalendarObject directly and would not notice.
      const withPeople = storedEvent('who@fm', [
        'DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z',
        'ATTENDEE;CN=Alice;PARTSTAT=ACCEPTED:mailto:alice@example.com',
      ]);
      const { event } = await readClient(withPeople).getCalendarEventById('who@fm');
      assert.equal(event.participants?.[0].email, 'alice@example.com');
      assert.equal(event.transparency, 'busy');
    });

    it('treats an empty TRANSP as an absent property rather than an unrecognised token', async () => {
      // `TRANSP:` with nothing after the colon states no value, so the RFC default applies and
      // the event is busy — a different case from `TRANSP:MAYBE` below, which states a value
      // this parser cannot interpret and is reported verbatim rather than answered for.
      const empty = storedEvent('empty@fm', ['DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z', 'TRANSP:']);
      const { event } = await readClient(empty).getCalendarEventById('empty@fm');
      assert.equal(event.transparency, 'busy');
    });

    it('get_calendar_event reports a stored token neither spelling covers, verbatim', async () => {
      // NOT folded into 'busy'. The grammar allows exactly two tokens, so this came from
      // something that ignored the spec, and reporting the default would state as a fact about
      // the event what is really this parser giving up.
      const odd = storedEvent('odd@fm', ['DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z', 'TRANSP:MAYBE']);
      const { event } = await readClient(odd).getCalendarEventById('odd@fm');
      assert.equal(event.transparency, 'MAYBE');
    });

    it('get_calendar_event reports it on a DURATION-based event too', async () => {
      // parseVEvent has TWO return paths — the DURATION-computed branch and the stored-DTEND
      // one — and the Fastmail client writes both end-shapes from one account. A field attached
      // on only one of them goes missing on whichever events happen to take the other.
      const dur = storedEvent('dur@fm', ['DTSTART:20261003T090000Z', 'DURATION:PT1H', 'TRANSP:TRANSPARENT']);
      setDefaultTimezone('UTC');
      try {
        const { event } = await readClient(dur).getCalendarEventById('dur@fm');
        assert.equal(event.end, '2026-10-03T10:00:00');
        assert.equal(event.transparency, 'free');
      } finally {
        setDefaultTimezone(undefined);
      }
    });

    it('list_calendar_events omits the field on a busy event and carries it on a free one', async () => {
      // The token-budget half of the split: most events are busy, so a row that says nothing is
      // busy. Both fixtures are in the same listing so the assertion is about the two rows
      // differing, not about the call having reported anything at all.
      const both = [
        storedEvent('lbusy@fm', ['DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z']),
        storedEvent('lfree@fm', ['DTSTART:20261003T110000Z', 'DTEND:20261003T120000Z', 'TRANSP:TRANSPARENT']),
      ];
      const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'test' });
      (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
        fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) =>
          both.map((data, i) => ({ data, url: `/cal/l${i}.ics`, etag: FIXTURE_ETAG }))),
      });
      const { events } = await client.getCalendarEvents(
        undefined, 50, '2026-10-03T00:00:00Z', '2026-10-04T00:00:00Z',
      );
      const byId = new Map(events.map(e => [e.id, e]));
      assert.equal(byId.get('lbusy@fm')?.transparency, undefined);
      assert.equal(byId.get('lfree@fm')?.transparency, 'free');
    });

    it('serialises transparency through the seam each tool renders with', async () => {
      // `transparency` is an ordinary field in the compact JSON, per docs/conventions.md.
      // Asserting on the rendered text rather than the object is what proves the field survives
      // the serialisation seam rather than stopping at the parser.
      const free = storedEvent('ser@fm', ['DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z', 'TRANSP:TRANSPARENT']);
      const { event } = await readClient(free).getCalendarEventById('ser@fm');
      assert.match(toolJson(event), /"transparency":"free"/);

      const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'test' });
      (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
        fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => [{ data: free, url: '/cal/personal/ser.ics', etag: FIXTURE_ETAG }]),
      });
      const result = await client.getCalendarEvents(undefined, 50, '2026-10-03T00:00:00Z', '2026-10-04T00:00:00Z');
      assert.match(formatCalendarEventList(result), /"transparency":"free"/);
    });

    // Hostile and malformed spellings of the one property, each read the way the rules above
    // say: the name is matched at the start of an unfolded content line, the value is trimmed
    // and case-folded, anything that states no value is the RFC default, and a token neither
    // spelling covers is reported verbatim.
    const D = ['DTSTART:20261003T090000Z', 'DTEND:20261003T100000Z'];
    const shapes: Array<[string, string[], string]> = [
      ['a name folded across two lines', [...D, 'TRAN\r\n SP:TRANSPARENT'], 'free'],
      ['a value folded with a tab', [...D, 'TRANSP:TRANSPA\r\n\tRENT'], 'free'],
      ['a value followed by a bare CR', [...D, 'TRANSP:TRANSPARENT\r'], 'free'],
      ['a parameter carrying a quoted colon', [...D, 'TRANSP;X-A="a:b":TRANSPARENT'], 'free'],
      ['a whitespace-only value', [...D, 'TRANSP:   '], 'busy'],
      ['a line with parameters and no value at all', [...D, 'TRANSP;VALUE=TEXT'], 'busy'],
      ['an X-TRANSP property', [...D, 'X-TRANSP:TRANSPARENT'], 'busy'],
      ['a TRANSPARENCY property', [...D, 'TRANSPARENCY:TRANSPARENT'], 'busy'],
      ['the token inside a LOCATION', [...D, 'LOCATION:TRANSP:TRANSPARENT room'], 'busy'],
      ['the token at the head of a folded DESCRIPTION continuation', [...D, 'DESCRIPTION:line one\r\n TRANSP:TRANSPARENT'], 'busy'],
      // Two TRANSP lines are outside the grammar (RFC 5545 §3.6.1 allows at most one); the
      // first content line is the one reported, as for every other single-valued read here.
      ['two TRANSP lines, first wins', [...D, 'TRANSP:TRANSPARENT', 'TRANSP:OPAQUE'], 'free'],
      // The flat read readTransparency documents: a TRANSP inside a VALARM is reported.
      ['a TRANSP inside a VALARM only (the documented flat read)', [...D, 'BEGIN:VALARM', 'TRIGGER:-PT10M', 'TRANSP:TRANSPARENT', 'END:VALARM'], 'free'],
    ];
    for (const [name, lines, want] of shapes) {
      it(`reads ${name} as ${want}`, async () => {
        const { event } = await readClient(storedEvent('shape@fm', lines)).getCalendarEventById('shape@fm');
        assert.equal(event.transparency, want);
      });
    }

    it('a continuation line at the head of the VEVENT block is text of the BEGIN line, not a property', async () => {
      // The fold-injection rule for structural scans (isFoldedContinuation): the block is still
      // found, and the folded-in TRANSP is not read as one.
      const data = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT\r\n TRANSP:TRANSPARENT', 'UID:lead@fm',
        'DTSTAMP:20260301T000000Z', ...D, 'SUMMARY:S', 'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
      const { event } = await readClient(data).getCalendarEventById('lead@fm');
      assert.equal(event.transparency, 'busy');
    });

    it('a verbatim token keeps a U+2028 inside it, since the value is reported as it is', async () => {
      const odd = storedEvent('u2028@fm', [...D, 'TRANSP:MAY\u2028BE']);
      const { event } = await readClient(odd).getCalendarEventById('u2028@fm');
      assert.equal(event.transparency, 'MAY\u2028BE');
    });
  });
});
