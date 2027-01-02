import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { CALENDAR_MAX_OCCURRENCES_PER_SERIES } from './caldav-window.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { setDefaultTimezone } from './email-formatter.js';
import {
  type DeleteObjectParams, type FetchObjectsParams, type UpdateObjectParams,
} from './testing/caldav-client-helpers.js';

describe('delete_calendar_event occurrence: one occurrence of a repeating event (#146)', () => {
  const CAL_URL = 'https://caldav.example.invalid/dav/calendars/user/probe/personal/';
  const OTHER_CAL_URL = 'https://caldav.example.invalid/dav/calendars/user/probe/work/';
  const EVENT_URL = CAL_URL + 'weekly.ics';
  const UID = 'weekly-146@example.com';
  const isInvalidInput = (err: unknown) => err instanceof Error && err.name === 'InvalidInputError';
  // A plain occurrence and the excluded value are read on the configured clock (#257).
  before(() => setDefaultTimezone('Australia/Sydney'));
  after(() => setDefaultTimezone(undefined));

  // The client's measured weekly series (docs/fastmail-action-availability.md), carrying every
  // part the write must leave alone: a VTIMEZONE, a VALARM, an override of ANOTHER occurrence,
  // an existing EXDATE and an unknown X- property. The VTIMEZONE's own RRULE and RDATE are its
  // daylight rules, not the event's, so they must not trip the series gates.
  const GOLDEN = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//Example//Fixture//EN',
    'BEGIN:VTIMEZONE',
    'TZID:Australia/Sydney',
    'BEGIN:STANDARD',
    'DTSTART:19700405T030000',
    'RRULE:FREQ=YEARLY;BYMONTH=4;BYDAY=1SU',
    'RDATE:19700405T030000',
    'TZOFFSETFROM:+1100',
    'TZOFFSETTO:+1000',
    'END:STANDARD',
    'END:VTIMEZONE',
    'BEGIN:VEVENT',
    `UID:${UID}`,
    'DTSTAMP:20260822T000000Z',
    'LAST-MODIFIED:20260822T000000Z',
    'DTSTART;TZID=Australia/Sydney:20260822T090000',
    'DURATION:PT1H',
    'RRULE:FREQ=WEEKLY;COUNT=4',
    'EXDATE;TZID=Australia/Sydney:20260912T090000',
    'X-EXAMPLE-NOTE:kept exactly as stored',
    'SUMMARY:Planning sync',
    'SEQUENCE:1',
    'BEGIN:VALARM',
    'ACTION:DISPLAY',
    'DESCRIPTION:Reminder',
    'TRIGGER:-PT15M',
    'END:VALARM',
    'END:VEVENT',
    'BEGIN:VEVENT',
    `UID:${UID}`,
    'RECURRENCE-ID;TZID=Australia/Sydney:20260829T090000',
    'DTSTAMP:20260822T000000Z',
    'DTSTART;TZID=Australia/Sydney:20260829T093000',
    'DURATION:PT1H',
    'SUMMARY:Planning sync',
    'SEQUENCE:1',
    'END:VEVENT',
    'END:VCALENDAR',
  ].join('\r\n');

  /** One instance the fake server's expansion can return, and the EXDATE line that removes it. */
  interface Instance { ms: number; lines: string[]; exdate?: string }
  const at = (iso: string) => Date.parse(iso);

  // What Fastmail's expansion returns for GOLDEN, in the measured form: every line Z-stamped,
  // the first instance with no RECURRENCE-ID, an override keeping its original RECURRENCE-ID.
  const GOLDEN_INSTANCES: Instance[] = [
    { ms: at('2026-08-21T23:00:00Z'), lines: ['DTSTART:20260821T230000Z'] },
    { ms: at('2026-08-28T23:00:00Z'), lines: ['RECURRENCE-ID:20260828T230000Z', 'DTSTART:20260828T233000Z'] },
    {
      ms: at('2026-09-04T23:00:00Z'),
      lines: ['RECURRENCE-ID:20260904T230000Z', 'DTSTART:20260904T230000Z'],
      exdate: 'EXDATE;TZID=Australia/Sydney:20260905T090000',
    },
  ];

  function expandedBlob(instances: Instance[], extra: string[] = []): string {
    const blocks = instances.map(i => ['BEGIN:VEVENT', `UID:${UID}`, ...i.lines, 'SUMMARY:Planning sync', ...extra, 'END:VEVENT'].join('\r\n'));
    return ['BEGIN:VCALENDAR', 'VERSION:2.0', ...blocks, 'END:VCALENDAR'].join('\r\n');
  }

  /**
   * A fake server: a read of the record answers with `stored`, or what the last PUT wrote; an expand query answers with the
   * instances inside its time range, minus any whose EXDATE the last PUT wrote, unless
   * `expand` overrides the answer.
   */
  function makeClient(stored: string, instances: Instance[], options: {
    expand?: (params: FetchObjectsParams, written: string | undefined) => DAVCalendarObjectLike[] | Promise<DAVCalendarObjectLike[]>;
    calendars?: Array<{ displayName: string; url: string }>;
    storedFor?: (calendarUrl: string) => DAVCalendarObjectLike[];
  } = {}) {
    let written: string | undefined;
    const client = new CalDAVCalendarClient({ username: 'test@example.com', password: 'test' });
    const mockDAVClient = makeMockDAVClient(options.calendars ?? [{ displayName: 'Personal', url: CAL_URL }], {
      fetchCalendarObjects: mock.fn(async (params: FetchObjectsParams) => {
        if (!params.expand) {
          return options.storedFor
            ? options.storedFor(String(params.calendar.url))
            : [{ data: written ?? stored, url: EVENT_URL, etag: '"stored-etag"' }];
        }
        if (options.expand) return options.expand(params, written);
        const from = Date.parse(params.timeRange!.start);
        const to = Date.parse(params.timeRange!.end);
        const live = instances.filter(i => i.ms >= from && i.ms < to && !(i.exdate && written?.includes(i.exdate)));
        return live.length === 0 ? [] : [{ data: expandedBlob(live), url: EVENT_URL, etag: '"stored-etag"' }];
      }),
      updateCalendarObject: mock.fn(async (params: UpdateObjectParams) => {
        written = params.calendarObject.data;
        return { status: 204 };
      }),
      deleteCalendarObject: mock.fn(async (_params: DeleteObjectParams) => ({ status: 204 })),
      // The follow-up read list_calendar_events makes of each listed resource's stored record.
      calendarMultiGet: mock.fn(async (params: { objectUrls?: string[] }) => (params.objectUrls ?? []).map(href => ({
        href, status: 200, ok: true, props: { getetag: '"stored-etag"', calendarData: { _cdata: stored } },
      }))),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }
  // `data` is absent when the server answers its calendar-data propstat with an error: tsdav
  // drops a non-2xx propstat's properties.
  type DAVCalendarObjectLike = { data?: string; url: string; etag: string };

  const assertNothingWritten = (mockDAVClient: ReturnType<typeof makeClient>['mockDAVClient']) => {
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0, 'updateCalendarObject was called');
    assert.equal(mockDAVClient.deleteCalendarObject.mock.calls.length, 0, 'deleteCalendarObject was called');
  };

  async function refuses(stored: string, occurrence: unknown, pattern: RegExp, instances = GOLDEN_INSTANCES) {
    const { client, mockDAVClient } = makeClient(stored, instances);
    await assert.rejects(() => client.deleteCalendarEvent(UID, occurrence), (err: unknown) => {
      assert.ok(isInvalidInput(err), `expected InvalidInputError, got ${err}`);
      assert.match((err as Error).message, pattern);
      assert.doesNotMatch((err as Error).message, /web interface|Fastmail client/i);
      assert.ok(!/[\r\n\u2028\u2029]/.test((err as Error).message), 'a line break reached the message');
      return true;
    });
    assertNothingWritten(mockDAVClient);
  }

  const ALL_DAY = [
    'BEGIN:VCALENDAR', 'VERSION:2.0',
    'BEGIN:VEVENT',
    `UID:${UID}`,
    'DTSTAMP:20260822T000000Z',
    'DTSTART;VALUE=DATE:20260822',
    'DURATION:P1D',
    'RRULE:FREQ=YEARLY;COUNT=3',
    'SUMMARY:Anniversary',
    'END:VEVENT',
    'END:VCALENDAR',
  ].join('\r\n');
  const ALL_DAY_INSTANCES: Instance[] = [
    { ms: at('2026-08-22T00:00:00Z'), lines: ['DTSTART;VALUE=DATE:20260822'] },
    { ms: at('2027-08-22T00:00:00Z'), lines: ['RECURRENCE-ID;VALUE=DATE:20270822', 'DTSTART;VALUE=DATE:20270822'], exdate: 'EXDATE;VALUE=DATE:20270822' },
    { ms: at('2028-08-22T00:00:00Z'), lines: ['RECURRENCE-ID;VALUE=DATE:20280822', 'DTSTART;VALUE=DATE:20280822'] },
  ];

  describe('refusals write nothing', () => {
    const SINGLE = [
      'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20260401T000000Z',
      'DTSTART:20260406T100000Z', 'DTEND:20260406T110000Z', 'SUMMARY:One-off', 'END:VEVENT', 'END:VCALENDAR',
    ].join('\r\n');

    it('occurrence on an event that does not repeat, in any spelling, never deletes it', async () => {
      for (const occurrence of ['2026-04-06T10:00:00Z', '', '   ', 42]) {
        await refuses(SINGLE, occurrence, /is not a repeating event, so it has no occurrences to delete\. Nothing was deleted\./);
      }
    });

    it('a null occurrence reads as omitted: the single event is deleted', async () => {
      const { client, mockDAVClient } = makeClient(SINGLE, []);
      await client.deleteCalendarEvent(UID, null);
      assert.equal(mockDAVClient.deleteCalendarObject.mock.calls.length, 1);
    });

    it('a malformed occurrence on a series is refused, never read as omitted', async () => {
      await refuses(GOLDEN, '', /occurrence must be a non-empty string; received a blank string/);
      await refuses(GOLDEN, '   ', /occurrence must be a non-empty string; received a blank string/);
      await refuses(GOLDEN, 5, /occurrence must be a non-empty string; received number/);
      await refuses(GOLDEN, ['2026-09-04T23:00:00Z'], /occurrence must be a non-empty string; received array/);
      await refuses(GOLDEN, 'next Thursday', /^occurrence must be ISO-8601 date or datetime \(got: "next Thursday"\)\. Nothing was deleted\.$/);
    });

    const mutate = (from: string, to: string) => {
      const out = GOLDEN.replace(from, to);
      assert.notEqual(out, GOLDEN, `the fixture edit matched: ${from}`);
      return out;
    };
    const SHAPE = /cannot be deleted here: .*Nothing was deleted\.$/;

    it('refuses a plain occurrence whose clock the configured zone skips, rather than reading it forward (#257)', async () => {
      const nightly = [
        'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20260801T000000Z',
        'DTSTART:20260901T163000Z', 'DURATION:PT1H', 'RRULE:FREQ=DAILY', 'SUMMARY:Night job', 'END:VEVENT', 'END:VCALENDAR',
      ].join('\r\n');
      // Sydney skips 02:00-03:00 on 4 October 2026; read forward, 02:30 is the 03:30 occurrence.
      await refuses(nightly, '2026-10-04T02:30:00', /does not exist in the configured time zone "Australia\/Sydney"/);
    });

    // A refusal no value of occurrence could fix, so it comes before the value is read.
    for (const [label, stored, reason] of [
      ['a master with overrides but no rule', mutate('RRULE:FREQ=WEEKLY;COUNT=4\r\n', ''), /not one series with a single repeat rule/],
      ['two blocks with no RECURRENCE-ID', mutate('RECURRENCE-ID;TZID=Australia/Sydney:20260829T090000\r\n', ''), /not one series with a single repeat rule/],
      ['two RRULEs on the master', mutate('RRULE:FREQ=WEEKLY;COUNT=4', 'RRULE:FREQ=WEEKLY;COUNT=4\r\nRRULE:FREQ=DAILY;COUNT=2'), /not one series with a single repeat rule/],
      ['an RRULE on an override', mutate('DTSTART;TZID=Australia/Sydney:20260829T093000', 'DTSTART;TZID=Australia/Sydney:20260829T093000\r\nRRULE:FREQ=DAILY;COUNT=2'), /not one series with a single repeat rule/],
      ['a start whose value cannot be read', mutate('DTSTART;TZID=Australia/Sydney:20260822T090000', 'DTSTART;TZID=Australia/Sydney:soon'), /its start cannot be read/],
      ['a master with no DTSTART', mutate('DTSTART;TZID=Australia/Sydney:20260822T090000\r\n', ''), /: its start cannot be read/],
      ['a master with two DTSTARTs', mutate('DTSTART;TZID=Australia/Sydney:20260822T090000',
        'DTSTART;TZID=Australia/Sydney:20260822T090000\r\nDTSTART;TZID=Australia/Sydney:20260823T090000'), /: its start cannot be read/],
      ['an ATTENDEE on the master', mutate('SUMMARY:Planning sync\r\nSEQUENCE:1\r\nBEGIN:VALARM', 'SUMMARY:Planning sync\r\nATTENDEE:mailto:guest@example.com\r\nSEQUENCE:1\r\nBEGIN:VALARM'), /it lists attendees but no organizer/],
      ['an ORGANIZER on an override', mutate('DTSTART;TZID=Australia/Sydney:20260829T093000', 'DTSTART;TZID=Australia/Sydney:20260829T093000\r\nORGANIZER:mailto:host@example.com'), /someone else organises it, or part of it, and its parts do not all name the same organizer/],
      ['an RDATE', mutate('DURATION:PT1H\r\nRRULE', 'DURATION:PT1H\r\nRDATE;TZID=Australia/Sydney:20261003T090000\r\nRRULE'), /: it lists extra occurrence dates, which this server cannot verify/],
      ['an EXRULE', mutate('DURATION:PT1H\r\nRRULE', 'DURATION:PT1H\r\nEXRULE:FREQ=MONTHLY\r\nRRULE'), /: it excludes occurrences by a rule, which this server cannot verify/],
      ['a start in a zone ICU cannot resolve', mutate('DTSTART;TZID=Australia/Sydney:20260822T090000', 'DTSTART;TZID=Mars/Olympus_Mons:20260822T090000'), /time zone "Mars\/Olympus_Mons" is not one this server can resolve/],
      ['a start whose TZID parameter is malformed', mutate('DTSTART;TZID=Australia/Sydney:20260822T090000', 'DTSTART;TZID=Austra"lia/Sydney:20260822T090000'), /time zone parameter on its start cannot be read/],
      // The parameter is not recognised at all, so the start would otherwise read as floating.
      ['a start whose TZID name has whitespace beside it', mutate('DTSTART;TZID=Australia/Sydney:20260822T090000', 'DTSTART;TZID =Australia/Sydney:20260822T090000'), /time zone parameter on its start cannot be read/],
      ['a RECURRENCE-ID with RANGE', mutate('RECURRENCE-ID;TZID=Australia/Sydney:20260829T090000', 'RECURRENCE-ID;RANGE=THISANDFUTURE;TZID=Australia/Sydney:20260829T090000'), /: an edited occurrence applies to a range of occurrences/],
      ['an unreadable RECURRENCE-ID', mutate('RECURRENCE-ID;TZID=Australia/Sydney:20260829T090000', 'RECURRENCE-ID:soon'), /: which occurrence an edited occurrence "soon" replaces cannot be read\. Nothing/],
      ['an unreadable RECURRENCE-ID with a parameter', mutate('RECURRENCE-ID;TZID=Australia/Sydney:20260829T090000', 'RECURRENCE-ID;VALUE=DATE-TIME:garbage'), /: which occurrence an edited occurrence "garbage" replaces cannot be read\. Nothing/],
      // Neither carries a value to echo, so the reason names none.
      ['an edited occurrence whose RECURRENCE-ID sits only in its alarm', mutate('RECURRENCE-ID;TZID=Australia/Sydney:20260829T090000\r\nDTSTAMP:20260822T000000Z', 'DTSTAMP:20260822T000000Z\r\nBEGIN:VALARM\r\nACTION:DISPLAY\r\nTRIGGER:-PT5M\r\nRECURRENCE-ID:20260829T090000\r\nEND:VALARM'), /: which occurrence an edited occurrence replaces cannot be read\. Nothing/],
      ['a RECURRENCE-ID with no value', mutate('RECURRENCE-ID;TZID=Australia/Sydney:20260829T090000', 'RECURRENCE-ID;TZID=Australia/Sydney'), /: which occurrence an edited occurrence replaces cannot be read\. Nothing/],
      ['a date RECURRENCE-ID on a timed series', mutate('RECURRENCE-ID;TZID=Australia/Sydney:20260829T090000', 'RECURRENCE-ID;VALUE=DATE:20260829'), /cannot be read/],
    ] as Array<[string, string, RegExp]>) {
      it(`refuses ${label}, before reading the value`, async () => {
        // A malformed value too: the shape refusal must win.
        await refuses(stored, 'not a date', SHAPE);
        await refuses(stored, '2026-09-04T23:00:00Z', reason);
      });
    }

    // A component the per-block scan cannot see past must not hide a line from the gates.
    const NESTED = /it is stored in a malformed form/;
    const afterMasterSequence = (lines: string[]) => mutate('SEQUENCE:1\r\nBEGIN:VALARM', ['SEQUENCE:1', ...lines, 'BEGIN:VALARM'].join('\r\n'));
    for (const [label, stored, reason] of [
      ['an ORGANIZER and ATTENDEE after a VEVENT nested in an X- component',
        afterMasterSequence(['BEGIN:X-WRAP', 'BEGIN:VEVENT', 'END:VEVENT', 'END:X-WRAP', 'ORGANIZER:mailto:host@example.com', 'ATTENDEE:mailto:guest@example.com']), NESTED],
      ['an ATTENDEE after a VEVENT nested in a VALARM',
        mutate('TRIGGER:-PT15M\r\nEND:VALARM', 'TRIGGER:-PT15M\r\nBEGIN:VEVENT\r\nEND:VEVENT\r\nEND:VALARM\r\nATTENDEE:mailto:guest@example.com'), NESTED],
      ['an RDATE and a second RRULE after a nested VEVENT',
        afterMasterSequence(['BEGIN:X-WRAP', 'BEGIN:VEVENT', 'END:VEVENT', 'END:X-WRAP', 'RDATE;TZID=Australia/Sydney:20261003T090000', 'RRULE:FREQ=DAILY']), NESTED],
      // In the last block, so no later VEVENT opens outside the VCALENDAR: only the order check sees it.
      ['an ATTENDEE after a stray END:VEVENT in an X- component',
        mutate('SEQUENCE:1\r\nEND:VEVENT\r\nEND:VCALENDAR', 'SEQUENCE:1\r\nBEGIN:X-WRAP\r\nEND:VEVENT\r\nEND:X-WRAP\r\nATTENDEE:mailto:guest@example.com\r\nEND:VEVENT\r\nEND:VCALENDAR'), NESTED],
      ['an event whose outermost component is not a VCALENDAR',
        GOLDEN.replace('BEGIN:VCALENDAR', 'BEGIN:X-ROOT').replace('END:VCALENDAR', 'END:X-ROOT'), NESTED],
      ['an ATTENDEE in a top-level X- component',
        mutate('END:VTIMEZONE', 'END:VTIMEZONE\r\nBEGIN:X-WRAP\r\nATTENDEE:mailto:guest@example.com\r\nEND:X-WRAP'), /it lists attendees but no organizer/],
      ['an RRULE in a top-level X- component',
        mutate('END:VTIMEZONE', 'END:VTIMEZONE\r\nBEGIN:X-WRAP\r\nRRULE:FREQ=DAILY\r\nEND:X-WRAP'), /not one series with a single repeat rule/],
      // A marker with parameters reads as a property line, so the VTIMEZONE would seem still open.
      ['an RRULE after an END marker carrying parameters',
        mutate('END:VTIMEZONE', 'END;X-P=1:VTIMEZONE\r\nRRULE:FREQ=DAILY\r\nEND:VTIMEZONE'), NESTED],
      ['a second event opened and closed by markers carrying parameters',
        mutate('END:VTIMEZONE', 'END:VTIMEZONE\r\nBEGIN;X-P=1:VEVENT\r\nUID:other@example.com\r\nDTSTART:20260823T090000Z\r\nEND;X-P=1:VEVENT'), NESTED],
      ['an ATTENDEE in the top-level VTIMEZONE',
        mutate('TZOFFSETTO:+1000', 'TZOFFSETTO:+1000\r\nATTENDEE:mailto:guest@example.com'), /it lists attendees but no organizer/],
      ['an RDATE in a VTIMEZONE nested in the master',
        mutate('SEQUENCE:1\r\nBEGIN:VALARM', 'SEQUENCE:1\r\nBEGIN:VTIMEZONE\r\nRDATE;TZID=Australia/Sydney:20261003T090000\r\nEND:VTIMEZONE\r\nBEGIN:VALARM'), /extra occurrence dates/],
    ] as Array<[string, string, RegExp]>) {
      it(`refuses ${label}`, async () => {
        await refuses(stored, '2026-09-04T23:00:00Z', reason);
      });
    }

    it('refuses a frame mismatch either way rather than converting', async () => {
      await refuses(GOLDEN, '2026-09-05', /the series has a time of day, so a date alone does not say which occurrence/);
      await refuses(ALL_DAY, '2027-08-22T00:00:00Z', /the series is all-day, so its occurrences are dates/, ALL_DAY_INSTANCES);
    });

    // Both are real occurrences (a BYHOUR rule or a clock change puts one there), so neither
    // refusal may say the value names no occurrence.
    it('declines an occurrence away from the series\' own start time of day', async () => {
      const byHour = mutate('RRULE:FREQ=WEEKLY;COUNT=4', 'RRULE:FREQ=WEEKLY;COUNT=4;BYHOUR=9,15');
      await refuses(byHour, '2026-09-05T15:00:00', /^occurrence "2026-09-05T15:00:00" of "Planning sync" is not at the series' own start time of day, and this server only removes occurrences at that time\. Nothing was deleted\.$/);
    });

    it('declines the second pass through a repeated hour', async () => {
      const newYork = mutate('DTSTART;TZID=Australia/Sydney:20260822T090000', 'DTSTART;TZID=America/New_York:20261025T013000')
        .replace('RRULE:FREQ=WEEKLY;COUNT=4', 'RRULE:FREQ=DAILY');
      // 01:30 on 1 Nov 2026 happens twice in New York: 05:30Z (EDT), then 06:30Z (EST).
      await refuses(newYork, '2026-11-01T06:30:00Z', /^occurrence "2026-11-01T06:30:00Z" of "Planning sync" falls in the second pass through an hour the clocks repeat, which an exclusion in the series' zone cannot name\. Nothing was deleted\./);
    });

    it('refuses when the server\'s expansion lacks the resource or the occurrence', async () => {
      // A week the rule never reaches (COUNT=4), so no instance is listed there.
      await refuses(GOLDEN, '2026-09-18T23:00:00Z', /is not a current occurrence/);
      // The resource missing from the answer altogether.
      const { client, mockDAVClient } = makeClient(GOLDEN, GOLDEN_INSTANCES, { expand: () => [] });
      await assert.rejects(() => client.deleteCalendarEvent(UID, '2026-09-04T23:00:00Z'), /is not a current occurrence/);
      assertNothingWritten(mockDAVClient);
    });

    it('reads only the resolved resource\'s response', async () => {
      const { client, mockDAVClient } = makeClient(GOLDEN, GOLDEN_INSTANCES, {
        expand: () => [{ data: expandedBlob(GOLDEN_INSTANCES), url: CAL_URL + 'other.ics', etag: '"x"' }],
      });
      await assert.rejects(() => client.deleteCalendarEvent(UID, '2026-09-04T23:00:00Z'), /is not a current occurrence/);
      assertNothingWritten(mockDAVClient);
    });

    it('refuses an answer over the per-series cap, or one the server did not expand', async () => {
      const dense: Instance[] = Array.from({ length: CALENDAR_MAX_OCCURRENCES_PER_SERIES + 1 }, () => GOLDEN_INSTANCES[2]);
      const over = makeClient(GOLDEN, GOLDEN_INSTANCES, { expand: () => [{ data: expandedBlob(dense), url: EVENT_URL, etag: '"e"' }] });
      await assert.rejects(() => over.client.deleteCalendarEvent(UID, '2026-09-04T23:00:00Z'), (err: Error) => {
        assert.ok(isInvalidInput(err));
        assert.match(err.message, new RegExp(`more than the ${CALENDAR_MAX_OCCURRENCES_PER_SERIES} this server will read`));
        return true;
      });
      assertNothingWritten(over.mockDAVClient);

      const unexpanded = makeClient(GOLDEN, GOLDEN_INSTANCES, {
        expand: () => [{ data: expandedBlob([GOLDEN_INSTANCES[2]], ['RRULE:FREQ=WEEKLY;COUNT=4']), url: EVENT_URL, etag: '"e"' }],
      });
      await assert.rejects(() => unexpanded.client.deleteCalendarEvent(UID, '2026-09-04T23:00:00Z'), /did not expand/);
      assertNothingWritten(unexpanded.mockDAVClient);
    });

    // The stored VTIMEZONE is what the calendar server expands with; this server resolves the
    // zone with its own data. A disagreement puts the exclusion on another occurrence, or on none.
    const zoneDisagreement = (zone: string, rule: string, offset: string) => [
      'BEGIN:VCALENDAR', 'VERSION:2.0',
      'BEGIN:VTIMEZONE', `TZID:${zone}`, 'BEGIN:STANDARD', 'DTSTART:19700101T000000',
      `TZOFFSETFROM:${offset}`, `TZOFFSETTO:${offset}`, 'END:STANDARD', 'END:VTIMEZONE',
      'BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20260801T000000Z', `DTSTART;TZID=${zone}:20260810T090000`,
      'DURATION:PT1H', rule, 'SUMMARY:Island call', 'END:VEVENT', 'END:VCALENDAR',
    ].join('\r\n');

    async function undoes(stored: string, occurrence: string, instances: Instance[], why: string) {
      const { client, mockDAVClient } = makeClient(stored, instances);
      await assert.rejects(() => client.deleteCalendarEvent(UID, occurrence), {
        message: `Nothing was deleted: occurrence "${occurrence}" of "Island call" could not be deleted as asked, because after the write the calendar server ${why}. The series was put back as it was.`,
      });
      const sent = mockDAVClient.updateCalendarObject.mock.calls.map(c => c.arguments[0].calendarObject.data);
      assert.equal(sent.length, 2);
      assert.equal(sent[1], stored);
    }

    it('undoes a write the stored zone placed a day from where this server reads it', async () => {
      // Kiritimati is UTC+14 to ICU; the stored VTIMEZONE says UTC-10, so the server's instances
      // fall a day after this server's reading of the start.
      const kiritimati = zoneDisagreement('Pacific/Kiritimati', 'RRULE:FREQ=WEEKLY', '-1000');
      await undoes(kiritimati, '2026-08-24T19:00:00Z', [
        { ms: at('2026-08-10T19:00:00Z'), lines: ['DTSTART:20260810T190000Z'] },
        { ms: at('2026-08-17T19:00:00Z'), lines: ['RECURRENCE-ID:20260817T190000Z', 'DTSTART:20260817T190000Z'] },
        { ms: at('2026-08-24T19:00:00Z'), lines: ['RECURRENCE-ID:20260824T190000Z', 'DTSTART:20260824T190000Z'], exdate: 'EXDATE;TZID=Pacific/Kiritimati:20260824T090000' },
      ], 'still lists that occurrence');
    });

    it('undoes a write that removed the next day\'s occurrence instead', async () => {
      // Honolulu is UTC-10 to ICU; the stored VTIMEZONE says UTC+14, a day apart.
      const honolulu = zoneDisagreement('Pacific/Honolulu', 'RRULE:FREQ=DAILY', '+1400');
      const exclusion = 'EXDATE;TZID=Pacific/Honolulu:20260812T090000';
      await undoes(honolulu, '2026-08-12T19:00:00Z', [
        { ms: at('2026-08-09T19:00:00Z'), lines: ['DTSTART:20260809T190000Z'] },
        { ms: at('2026-08-11T19:00:00Z'), lines: ['RECURRENCE-ID:20260811T190000Z', 'DTSTART:20260811T190000Z'], exdate: exclusion },
        { ms: at('2026-08-12T19:00:00Z'), lines: ['RECURRENCE-ID:20260812T190000Z', 'DTSTART:20260812T190000Z'] },
      ], 'still lists that occurrence');
    });

    it('refuses an occurrence the series already excludes, compared parsed', async () => {
      // The fake lists it anyway, as a server reading the zone differently could.
      const listed: Instance[] = [...GOLDEN_INSTANCES, { ms: at('2026-09-11T23:00:00Z'), lines: ['RECURRENCE-ID:20260911T230000Z', 'DTSTART:20260911T230000Z'] }];
      await refuses(GOLDEN, '2026-09-11T23:00:00Z', /is already deleted: the series excludes it\. Nothing was deleted\./, listed);
      const inList = mutate('EXDATE;TZID=Australia/Sydney:20260912T090000', 'EXDATE;TZID=Australia/Sydney:20260801T090000,20260912T090000');
      await refuses(inList, '2026-09-12T09:00:00', /is already deleted: the series excludes it\. Nothing was deleted\./, listed);
    });

    it('refuses before the write when any block in an answer has a date that cannot be read', async () => {
      const unreadable = (lines: string[]) => ({ ms: 0, lines });
      for (const [label, extra, window] of [
        // Beside the target, in the target's window.
        ['a RECURRENCE-ID', unreadable(['RECURRENCE-ID;TZID=Nowhere/Zone:20260905T090000', 'DTSTART:20260904T230000Z']), 'target'],
        // Beside the first instance, in the first instance's window.
        ['a bare DTSTART', unreadable(['DTSTART:soon']), 'first'],
      ] as Array<[string, Instance, string]>) {
        const { client, mockDAVClient } = makeClient(GOLDEN, GOLDEN_INSTANCES, {
          expand: (params) => {
            const from = Date.parse(params.timeRange!.start);
            const to = Date.parse(params.timeRange!.end);
            const live = GOLDEN_INSTANCES.filter(i => i.ms >= from && i.ms < to);
            const isTarget = live.some(i => i === GOLDEN_INSTANCES[2]);
            if ((window === 'target') === isTarget) live.push(extra);
            return [{ data: expandedBlob(live), url: EVENT_URL, etag: '"e"' }];
          },
        });
        await assert.rejects(() => client.deleteCalendarEvent(UID, '2026-09-04T23:00:00Z'), (err: Error) => {
          assert.ok(isInvalidInput(err), label);
          assert.match(err.message, /cannot be used: the answer holds an occurrence whose date cannot be read\. Nothing was deleted\./, label);
          return true;
        });
        assertNothingWritten(mockDAVClient);
      }
    });

    it('refuses before the write when the answer holds the resource without calendar data', async () => {
      const { client, mockDAVClient } = makeClient(GOLDEN, GOLDEN_INSTANCES, { expand: () => [{ data: undefined, url: EVENT_URL, etag: '"e"' }] });
      await assert.rejects(() => client.deleteCalendarEvent(UID, '2026-09-04T23:00:00Z'), (err: Error) => {
        assert.ok(isInvalidInput(err));
        assert.match(err.message, /cannot be used: the answer holds the series without any event data\. Nothing was deleted\./);
        return true;
      });
      assertNothingWritten(mockDAVClient);
    });

    it('gives the ambiguity refusal first when the id names two records', async () => {
      const { client, mockDAVClient } = makeClient(GOLDEN, GOLDEN_INSTANCES, {
        calendars: [{ displayName: 'Personal', url: CAL_URL }, { displayName: 'Work', url: OTHER_CAL_URL }],
        storedFor: (url) => [{ data: GOLDEN, url: url + 'weekly.ics', etag: '"e"' }],
      });
      await assert.rejects(() => client.deleteCalendarEvent(UID, 'not a date'), /names 2 records/);
      assertNothingWritten(mockDAVClient);
    });
  });

  describe('a call that names no part of a series is refused, and says whether occurrence would work', () => {
    it('offers occurrence when the series qualifies', async () => {
      const { client, mockDAVClient } = makeClient(GOLDEN, GOLDEN_INSTANCES);
      await assert.rejects(() => client.deleteCalendarEvent(UID), (err: Error) => {
        assert.ok(isInvalidInput(err));
        assert.match(err.message, /occurrence for one: the recurrenceId of that occurrence's list_calendar_events row, or its start for the first occurrence, whose row has no recurrenceId; or fromOccurrence, with that recurrenceId, for one other than the first and every later one\. Nothing was deleted\./);
        return true;
      });
      assertNothingWritten(mockDAVClient);
    });

    it('gives the reason instead when it does not', async () => {
      const meeting = GOLDEN.replace('SUMMARY:Planning sync\r\nSEQUENCE:1\r\nBEGIN:VALARM', 'SUMMARY:Planning sync\r\nATTENDEE:mailto:guest@example.com\r\nSEQUENCE:1\r\nBEGIN:VALARM');
      const { client, mockDAVClient } = makeClient(meeting, GOLDEN_INSTANCES);
      await assert.rejects(() => client.deleteCalendarEvent(UID), (err: Error) => {
        assert.match(err.message, /occurrence would be refused: it lists attendees but no organizer, so whether anyone would be mailed is unknown\. fromOccurrence would be refused: it lists attendees but no organizer, so whether anyone would be mailed is unknown\. Nothing was deleted\. get_calendar_event still works/);
        assert.doesNotMatch(err.message, /pass (occurrence|series)/i);
        assert.doesNotMatch(err.message, /web interface|Fastmail client/i);
        return true;
      });
      assertNothingWritten(mockDAVClient);
    });

    it('update\'s refusal names occurrence as the way to change one', async () => {
      const { client } = makeClient(GOLDEN, GOLDEN_INSTANCES);
      await assert.rejects(() => client.updateCalendarEvent(UID, { title: 'New' }), (err: Error) => {
        assert.match(err.message, /occurrence for one: the recurrenceId of that occurrence's list_calendar_events row, or its start for the first occurrence/);
        return true;
      });
    });
  });
});
