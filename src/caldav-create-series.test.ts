// create_calendar_event's repeat rule (#146): what is refused, what is stored, and a read of it
// passed back.

import { describe, it, mock, before, after } from 'node:test';
import assert from 'node:assert/strict';
import type { DAVClient } from 'tsdav';
import { CalDAVCalendarClient } from './caldav-client.js';
import { newSeriesRule } from './caldav-new-times.js';
import { seriesEndMs } from './caldav-series-end.js';
import { describeCreateCalendarEventResult } from './caldav-write-text.js';
import { recurrenceRuleLine } from './ical-recurrence-rule.js';
import type { CalendarRecurrenceRule } from './caldav-types.js';
import { InvalidInputError } from './coerce.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { SeriesTooLongError } from './recurrence-step.js';
import { makeMockDAVClient, scheduleAddressStubs } from './testing/caldav-mock.js';
import { callArguments } from './testing/mock-calls.js';

type CreateObjectParams = Parameters<DAVClient['createCalendarObject']>[0];

const LOGIN = 'owner@example.com';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone('Australia/Sydney'); });
after(() => setDefaultTimezone(zoneBefore));

/** A client whose reads answer with whatever was last created. */
function makeClient() {
  let stored: string | undefined;
  const client = new CalDAVCalendarClient({ username: LOGIN, password: 'x' });
  const dav = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
    ...scheduleAddressStubs([`mailto:${LOGIN}`]),
    fetchCalendarObjects: mock.fn(async () => (stored === undefined ? [] : [{ data: stored, url: '/cal/personal/e.ics', etag: '"e"' }])),
    createCalendarObject: mock.fn(async (p: CreateObjectParams) => { stored = p.iCalString as string; return { status: 201 }; }),
  });
  (client as any).client = dav;
  return { client, dav };
}

type CreateFields = Parameters<CalDAVCalendarClient['createCalendarEvent']>[0];
const TIMED = { calendarId: 'Personal', title: 'Planning', start: '2027-01-02T09:00:00', end: '2027-01-02T10:00:00' };
const ALL_DAY = { ...TIMED, start: '2027-01-17', end: '2027-01-18' };

/** The record a create sent, with the values it generates replaced by fixed ones. */
async function created(fields: Partial<CreateFields>, base: CreateFields = TIMED) {
  const { client, dav } = makeClient();
  const result = await client.createCalendarEvent({ ...base, ...fields });
  const data = callArguments(dav.createCalendarObject)[0].iCalString as string;
  const lines = data
    .replace(/^UID:\d+-\w+@fastmail-mcp/m, 'UID:u').replace(/^UID:[0-9a-f-]{36}/gm, 'UID:a')
    .replace(/^(DTSTAMP|LAST-MODIFIED):\d{8}T\d{6}Z/gm, '$1:now')
    // The zone's name comes from this Node's own locale data.
    .replace(/^TZNAME:.*/gm, 'TZNAME:n').split('\r\n');
  return { client, result, data, lines, event: lines.slice(lines.indexOf('BEGIN:VEVENT'), lines.indexOf('END:VEVENT') + 1) };
}

const HEAD = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//fastmail-mcp//CalDAV//EN'];
const DEFAULTS_FLAG = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE';
const block = (...lines: string[]) => ['BEGIN:VEVENT', 'UID:u', 'DTSTAMP:now', 'LAST-MODIFIED:now', ...lines, 'END:VEVENT'];
const NINE = ['DTSTART;TZID=Australia/Sydney:20270102T090000', 'DTEND;TZID=Australia/Sydney:20270102T100000'];
/** The same as a repeating event stores it: a start and a length. */
const NINE_LONG = [NINE[0], 'DURATION:PT1H'];
const REMINDER = ['BEGIN:VALARM', 'UID:a', 'TRIGGER;RELATED=START:-PT30M', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
const ORGANISED = [
  'ORGANIZER;CN=owner@example.com:mailto:owner@example.com',
  'ATTENDEE;CN=owner@example.com;PARTSTAT=ACCEPTED:mailto:owner@example.com',
  'ATTENDEE;CN=Guest;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:guest@example.com',
];
const GUESTS = [{ email: 'guest@example.com', name: 'Guest' }];

describe('create_calendar_event without a repeat rule', () => {
  const definition = (tzid: string, until: string, ...parts: Array<[string, string, string, string, string]>) => [
    'BEGIN:VTIMEZONE', `TZID:${tzid}`, `X-LIC-LOCATION:${tzid}`, `TZUNTIL:${until}`,
    ...parts.flatMap(([kind, from, to, start, rule]) => [
      `BEGIN:${kind}`, 'TZNAME:n', `TZOFFSETFROM:${from}`, `TZOFFSETTO:${to}`, `DTSTART:${start}`, `RRULE:FREQ=YEARLY;${rule}`, `END:${kind}`,
    ]),
    'END:VTIMEZONE',
  ];
  const SYDNEY = definition('Australia/Sydney', '20270101T230000Z',
    ['STANDARD', '+1100', '+1000', '20080406T030000', 'BYMONTH=4;BYDAY=1SU'], ['DAYLIGHT', '+1000', '+1100', '20081005T020000', 'BYMONTH=10;BYDAY=1SU']);
  const NEW_YORK = definition('America/New_York', '20270102T150000Z',
    ['DAYLIGHT', '-0500', '-0400', '20070311T020000', 'BYMONTH=3;BYDAY=2SU'], ['STANDARD', '-0400', '-0500', '20071104T020000', 'BYMONTH=11;BYDAY=1SU']);
  const cases: Array<[string, Partial<CreateFields>, CreateFields, string[]]> = [
    ['timed', {}, TIMED, [...SYDNEY, ...block(...NINE, 'SUMMARY:Planning', DEFAULTS_FLAG)]],
    ['timed, a rule passed as null', { recurrenceRule: null }, TIMED, [...SYDNEY, ...block(...NINE, 'SUMMARY:Planning', DEFAULTS_FLAG)]],
    ['timed, a blank rule', { recurrenceRule: ' ' }, TIMED, [...SYDNEY, ...block(...NINE, 'SUMMARY:Planning', DEFAULTS_FLAG)]],
    ['every optional field', {
      participants: GUESTS, reminders: [{ amount: 30, unit: 'minutes' }], description: 'D', location: 'L', transparency: 'free',
    }, TIMED, [...SYDNEY, ...block(...NINE, 'SUMMARY:Planning', 'TRANSP:TRANSPARENT', 'DESCRIPTION:D', 'LOCATION:L', ...ORGANISED, ...REMINDER)]],
    ['all-day', {}, ALL_DAY, block('DTSTART;VALUE=DATE:20270117', 'DTEND;VALUE=DATE:20270118', 'SUMMARY:Planning', 'TRANSP:TRANSPARENT', DEFAULTS_FLAG)],
    ['written in UTC', { start: '2027-04-04T02:30:00+10:00', end: '2027-04-04T02:45:00+10:00' }, TIMED,
      block('DTSTART:20270403T163000Z', 'DTEND:20270403T164500Z', 'SUMMARY:Planning', DEFAULTS_FLAG)],
    ['in another zone', { timeZone: 'America/New_York' }, TIMED, [...NEW_YORK,
      ...block('DTSTART;TZID=America/New_York:20270102T090000', 'DTEND;TZID=America/New_York:20270102T100000', 'SUMMARY:Planning', DEFAULTS_FLAG)]],
    ['floating', { timeZone: ' Floating ' }, TIMED, block('DTSTART:20270102T090000', 'DTEND:20270102T100000', 'SUMMARY:Planning', DEFAULTS_FLAG)],
    // Sydney skips 02:00 to 03:00 that day and repeats it on 4 April; a clock with no zone does neither.
    ['floating, at a time daylight saving skips', { timeZone: 'floating', start: '2027-10-03T02:30:00', end: '2027-10-03T02:45:00' }, TIMED,
      block('DTSTART:20271003T023000', 'DTEND:20271003T024500', 'SUMMARY:Planning', DEFAULTS_FLAG)],
  ];
  for (const [name, fields, base, expected] of cases) {
    it(`writes this whole record: ${name}`, async () => {
      assert.deepEqual((await created(fields, base)).lines, [...HEAD, ...expected, 'END:VCALENDAR', '']);
    });
  }
});

/** The id of the one event `client` created. */
async function onlyId(client: CalDAVCalendarClient): Promise<string> {
  const [object] = await (client as any).client.fetchCalendarObjects();
  return /^UID:(.*)$/m.exec(object.data)![1].trim();
}

/** The stored rule, without its property name. */
const storedRule = (event: string[]) => event.join('\r\n').replace(/\r\n[ \t]/g, '').split('\r\n').filter(l => l.startsWith('RRULE')).join('|').replace('RRULE:', '');
const definitionEnds = (lines: string[]) => lines.filter(l => l.startsWith('TZUNTIL:')).map(l => l.slice(8));

describe('create_calendar_event with a repeat rule', () => {
  // 2 January 2027 is a Saturday, 19 January a Tuesday and 29 January the last Friday of its month.
  const TUESDAY = { start: '2027-01-19T09:00:00', end: '2027-01-19T10:00:00' };
  const LAST_FRIDAY = { start: '2027-01-29T09:00:00', end: '2027-01-29T10:00:00' };
  const NEW_YORK = { timeZone: 'America/New_York' };
  const accepted: Array<[string, unknown, string, Partial<CreateFields>?, CreateFields?]> = [
    ['weekly, forever', { frequency: 'weekly' }, 'FREQ=WEEKLY'],
    ['daily', { frequency: 'daily' }, 'FREQ=DAILY'],
    ['monthly on the start\'s day', { frequency: 'monthly', count: 3 }, 'FREQ=MONTHLY;COUNT=3'],
    ['yearly', { frequency: 'yearly' }, 'FREQ=YEARLY'],
    ['weekly on the start\'s own weekday, named', { frequency: 'weekly', byDay: ['saturday'] }, 'FREQ=WEEKLY'],
    ['weekly on chosen weekdays', { frequency: 'weekly', byDay: ['saturday', 'sunday'], count: 10 }, 'FREQ=WEEKLY;BYDAY=SA,SU;COUNT=10'],
    ['weekdays in any order, one twice', { frequency: 'weekly', byDay: ['sunday', 'saturday', 'monday', 'sunday'] }, 'FREQ=WEEKLY;BYDAY=MO,SA,SU'],
    ['every weekday', { frequency: 'weekly', byDay: ['friday', 'thursday', 'wednesday', 'tuesday', 'monday', 'sunday', 'saturday'] }, 'FREQ=WEEKLY;BYDAY=MO,TU,WE,TH,FR,SA,SU'],
    ['the largest interval', { frequency: 'daily', interval: 999_999_999 }, 'FREQ=DAILY;INTERVAL=999999999'],
    ['an ordinal weekday', { frequency: 'monthly', byDay: ['3rd tuesday'], until: '2027-06-30' }, 'FREQ=MONTHLY;BYDAY=3TU;UNTIL=20270630T135959Z', TUESDAY],
    ['the last weekday', { frequency: 'monthly', byDay: ['last friday'] }, 'FREQ=MONTHLY;BYDAY=-1FR', LAST_FRIDAY],
    ['the 5th of a weekday, which not every month has', { frequency: 'monthly', byDay: ['5th friday'], count: 3 }, 'FREQ=MONTHLY;BYDAY=5FR;COUNT=3', LAST_FRIDAY],
    ['an interval', { frequency: 'weekly', interval: 2, byDay: ['saturday', 'sunday'], count: 4 }, 'FREQ=WEEKLY;INTERVAL=2;BYDAY=SA,SU;COUNT=4'],
    ['an interval of 1', { frequency: 'weekly', interval: 1 }, 'FREQ=WEEKLY'],
    ['an end date, in summer time', { frequency: 'weekly', until: '2027-02-27' }, 'FREQ=WEEKLY;UNTIL=20270227T125959Z'],
    ['an end time', { frequency: 'weekly', until: '2027-02-27T09:00:00' }, 'FREQ=WEEKLY;UNTIL=20270226T220000Z'],
    ['an end instant', { frequency: 'weekly', until: '2027-02-27T09:00:00-05:00' }, 'FREQ=WEEKLY;UNTIL=20270227T140000Z'],
    // The date is a day of the event's zone; the time is on the configured clock, which a read shows it on.
    ['an end date in another zone', { frequency: 'weekly', until: '2027-02-27' }, 'FREQ=WEEKLY;UNTIL=20270228T045959Z', NEW_YORK],
    ['an end time in another zone', { frequency: 'weekly', until: '2027-02-27T09:00:00' }, 'FREQ=WEEKLY;UNTIL=20270226T220000Z', NEW_YORK],
    // Clocks in Sao Paulo went back from 0:00 to 23:00 as 17 February 2018 ended.
    ['an end date whose last hour comes twice', { frequency: 'daily', until: '2018-02-17' }, 'FREQ=DAILY;UNTIL=20180218T025959Z',
      { start: '2018-02-10T09:00:00', end: '2018-02-10T10:00:00', timeZone: 'America/Sao_Paulo' }],
    ['all-day, an end date', { frequency: 'weekly', until: '2027-02-07' }, 'FREQ=WEEKLY;UNTIL=20270207T000000Z', {}, ALL_DAY],
    ['all-day, forever', { frequency: 'yearly' }, 'FREQ=YEARLY', {}, ALL_DAY],
    ['an end instant with an offset as start may spell it', { frequency: 'weekly', until: '2027-02-27T09:00:00+1000' }, 'FREQ=WEEKLY;UNTIL=20270226T230000Z'],
    ['lenient spellings', JSON.stringify({ frequency: ' Weekly ', interval: '2', byDay: 'Saturday, SUNDAY', count: ' 14', until: null, byMonth: null }), 'FREQ=WEEKLY;INTERVAL=2;BYDAY=SA,SU;COUNT=14'],
    ['a padded end date', { frequency: 'daily', until: ' 2027-02-27 ' }, 'FREQ=DAILY;UNTIL=20270227T125959Z'],
  ];
  for (const [name, recurrenceRule, stored, fields = {}, base = TIMED] of accepted) {
    it(`stores ${name}, and the same again for the rule a read gives back`, async () => {
      const { client, event, result } = await created({ ...fields, recurrenceRule }, base);
      assert.equal(storedRule(event), stored);
      const { event: read } = await client.getCalendarEventById(result.eventId);
      assert.equal(read.unparsedRecurrenceRule, undefined);
      const again = await created({ ...fields, recurrenceRule: read.recurrenceRule }, base);
      assert.deepEqual(again.lines, (await created({ ...fields, recurrenceRule }, base)).lines);
    });
  }

  it('takes back an end shown with an offset, where the configured clock repeats that hour', async () => {
    setDefaultTimezone('America/Sao_Paulo');
    try {
      const { client, event, result } = await created({ start: '2018-02-10T09:00:00', end: '2018-02-10T10:00:00', recurrenceRule: { frequency: 'daily', until: '2018-02-17' } });
      const { event: read } = await client.getCalendarEventById(result.eventId);
      assert.deepEqual(read.recurrenceRule, { frequency: 'daily', until: '2018-02-17T23:59:59-03:00' });
      const at = { start: '2018-02-10T09:00:00', zone: 'America/Sao_Paulo', untilZone: 'America/Sao_Paulo' };
      assert.equal(recurrenceRuleLine(read.recurrenceRule!, at), `RRULE:${storedRule(event)}`);
    } finally {
      setDefaultTimezone('Australia/Sydney');
    }
  });

  it('reads back in the spelling it takes', async () => {
    const read = async (recurrenceRule: CalendarRecurrenceRule, fields = {}) => {
      const { client, result } = await created({ ...fields, recurrenceRule });
      return (await client.getCalendarEventById(result.eventId)).event.recurrenceRule;
    };
    assert.deepEqual(await read({ frequency: 'monthly', byDay: ['last friday'], interval: 2, count: 3 }, LAST_FRIDAY),
      { frequency: 'monthly', interval: 2, byDay: ['last friday'], count: 3 });
    assert.deepEqual(await read({ frequency: 'weekly', until: '2027-02-27' }), { frequency: 'weekly', until: '2027-02-27T23:59:59' });
  });

  describe('the whole event block', () => {
    const event = async (fields: Partial<CreateFields>, base = TIMED) => (await created(fields, base)).event;

    it('weekly, forever', async () => {
      assert.deepEqual(await event({ recurrenceRule: { frequency: 'weekly' } }),
        block(...NINE_LONG, 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', DEFAULTS_FLAG));
    });
    it('weekly on two weekdays, counted', async () => {
      assert.deepEqual(await event({ recurrenceRule: { frequency: 'weekly', byDay: ['saturday', 'sunday'], count: 10 } }),
        block(...NINE_LONG, 'RRULE:FREQ=WEEKLY;BYDAY=SA,SU;COUNT=10', 'SUMMARY:Planning', DEFAULTS_FLAG));
    });
    it('monthly on an ordinal weekday until a date', async () => {
      assert.deepEqual(await event({ ...TUESDAY, recurrenceRule: { frequency: 'monthly', byDay: ['3rd tuesday'], until: '2027-06-30' } }),
        block('DTSTART;TZID=Australia/Sydney:20270119T090000', 'DURATION:PT1H',
          'RRULE:FREQ=MONTHLY;BYDAY=3TU;UNTIL=20270630T135959Z', 'SUMMARY:Planning', DEFAULTS_FLAG));
    });
    it('all-day until a date, free and with no time zone definition', async () => {
      const { lines } = await created({ recurrenceRule: { frequency: 'weekly', until: '2027-02-07' } }, ALL_DAY);
      assert.deepEqual(lines, [...HEAD, ...block('DTSTART;VALUE=DATE:20270117', 'DURATION:P1D',
        'RRULE:FREQ=WEEKLY;UNTIL=20270207T000000Z', 'SUMMARY:Planning', 'TRANSP:TRANSPARENT', DEFAULTS_FLAG), 'END:VCALENDAR', '']);
    });
    it('with guests, who are invited even when the series has ended', async () => {
      const { event: written, data, result } = await created({ recurrenceRule: { frequency: 'weekly', count: 2 }, participants: GUESTS,
        start: '2020-01-04T09:00:00', end: '2020-01-04T10:00:00' });
      assert.deepEqual(written, block('DTSTART;TZID=Australia/Sydney:20200104T090000', 'DURATION:PT1H',
        'RRULE:FREQ=WEEKLY;COUNT=2', 'SUMMARY:Planning', ...ORGANISED, DEFAULTS_FLAG));
      assert.equal(seriesEndMs(data, 'Australia/Sydney'), Date.UTC(2020, 0, 10, 23));
      assert.deepEqual(result.scheduling, { notify: true, source: 'default', reason: 'create', role: 'organised' });
    });
    it('with reminders', async () => {
      assert.deepEqual(await event({ recurrenceRule: { frequency: 'daily', count: 2 }, reminders: [{ amount: 30, unit: 'minutes' }] }),
        block(...NINE_LONG, 'RRULE:FREQ=DAILY;COUNT=2', 'SUMMARY:Planning', ...REMINDER));
    });
  });

  it('writes a time zone definition that covers the whole series', async () => {
    const ends = async (recurrenceRule: unknown, fields: Partial<CreateFields> = {}) => definitionEnds((await created({ ...fields, recurrenceRule })).lines);
    assert.deepEqual(await ends({ frequency: 'weekly', count: 20 }), ['20270515T000000Z']);
    // An hour after the last second of the day.
    assert.deepEqual(await ends({ frequency: 'weekly', until: '2027-05-15' }), ['20270515T145959Z']);
    const { lines } = await created({ recurrenceRule: { frequency: 'weekly' } });
    assert.deepEqual(definitionEnds(lines), []);
    assert.equal(lines.filter(l => l.startsWith('RRULE:FREQ=YEARLY;')).length, 2);
    // New York's dates changed in 2007, so its changes are listed, for 36,600 days from the first start.
    assert.deepEqual(await ends({ frequency: 'weekly' }, { ...NEW_YORK, start: '2005-01-10T09:00:00', end: '2005-01-10T10:00:00' }), ['21050327T140000Z']);
  });

  it('sends no header about default reminders, which only an update of a stored series needs', async () => {
    const { client, dav } = makeClient();
    await client.createCalendarEvent({ ...TIMED, recurrenceRule: { frequency: 'weekly' } });
    const sent = dav.createCalendarObject.mock.calls[0].arguments[0] as { headers?: Record<string, string> };
    assert.equal(sent.headers?.['X-Cyrus-rewrite-usedefaultalerts'], undefined);
  });

  it('says only what it says for a single event', async () => {
    const [series, single] = [await created({ recurrenceRule: { frequency: 'weekly' } }), await created({})];
    assert.equal(describeCreateCalendarEventResult(series.result), describeCreateCalendarEventResult(single.result));
  });

  it('takes a series the caller asks for in UTC, which repeats on UTC days', async () => {
    const { event } = await created({ timeZone: 'UTC', recurrenceRule: { frequency: 'weekly', byDay: ['saturday', 'sunday'] } });
    assert.deepEqual(event.filter(l => /^(DTSTART|DTEND|DURATION|RRULE)/.test(l)),
      ['DTSTART;TZID=UTC:20270102T090000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;BYDAY=SA,SU']);
  });

  describe('refuses, writing nothing', () => {
    const refuses = async (recurrenceRule: unknown, message: string | RegExp, fields: Partial<CreateFields> = {}, base = TIMED, kind: new (...a: any[]) => Error = InvalidInputError) => {
      const { client, dav } = makeClient();
      await assert.rejects(client.createCalendarEvent({ ...base, ...fields, recurrenceRule }), (err: Error) => {
        assert.ok(err instanceof kind, `${err.name}: ${err.message}`);
        if (typeof message === 'string') assert.equal(err.message, message);
        else assert.match(err.message, message);
        return true;
      });
      assert.equal(dav.createCalendarObject.mock.callCount(), 0);
    };
    const shape = 'recurrenceRule must be an object such as {"frequency": "weekly", "byDay": ["monday"], "count": 10}.';
    const taken = ' A new series takes frequency, interval, byDay, and count or until.';

    const UNTIL_FORMS = 'Pass a date (2027-06-30) or a time spelled 2027-06-30T09:00:00, 2027-06-30T09:00:00Z or 2027-06-30T09:00:00+10:00.';

    it('a value that is not an object', async () => {
      for (const value of ['weekly', '[]', [], 5, true, '"weekly"', 'null']) await refuses(value, shape);
    });
    it('each part, by name', async () => {
      await refuses({}, 'recurrenceRule.frequency must be daily, weekly, monthly or yearly.');
      await refuses({ frequency: 'hourly' }, 'recurrenceRule.frequency must be daily, weekly, monthly or yearly.');
      await refuses({ frequency: 5 }, 'recurrenceRule.frequency must be daily, weekly, monthly or yearly.');
      await refuses({ frequency: 'daily', interval: 0 }, 'recurrenceRule.interval must be a whole number of 1 or more.');
      await refuses({ frequency: 'daily', interval: 1.5 }, 'recurrenceRule.interval must be a whole number of 1 or more.');
      await refuses({ frequency: 'daily', interval: 1_000_000_000 }, 'recurrenceRule.interval must be at most 999999999.');
      await refuses({ frequency: 'daily', count: 'ten' }, 'recurrenceRule.count must be a whole number of 1 or more.');
      await refuses({ frequency: 'daily', count: 2, until: '2027-02-07' }, 'recurrenceRule.count cannot be given together with until.');
      await refuses({ frequency: 'daily', until: '2027-01-01' }, 'recurrenceRule.until is before the start.');
      await refuses({ frequency: 'daily', until: '2027-02-30' }, `recurrenceRule.until is not a real calendar date (got: 2027-02-30). ${UNTIL_FORMS}`);
      await refuses({ frequency: 'daily', until: 5 }, `recurrenceRule.until must be a string. ${UNTIL_FORMS}`);
      for (const until of ['2027-02-27T09:00', '2027-02-27T09:00:00.000Z']) {
        await refuses({ frequency: 'daily', until }, `recurrenceRule.until must be ISO-8601 date or datetime (got: "${until}"). ${UNTIL_FORMS}`);
      }
      await refuses({ frequency: 'daily', byDay: ['saturday'] }, 'recurrenceRule.byDay is supported only on a weekly or monthly rule.');
      await refuses({ frequency: 'weekly', byDay: ['monday'] }, 'recurrenceRule.byDay must include the weekday of the start, a saturday on the clock of "Australia/Sydney".');
      await refuses({ frequency: 'weekly', byDay: [] }, 'recurrenceRule.byDay must include the weekday of the start, a saturday on the clock of "Australia/Sydney".');
      await refuses({ frequency: 'weekly', byDay: ['SA'] }, 'recurrenceRule.byDay must list weekdays by name, such as "monday", on a weekly rule.');
      await refuses({ frequency: 'weekly', byDay: [6] }, 'recurrenceRule.byDay[0] must be a string; received number.');
      await refuses({ frequency: 'monthly', byDay: ['2nd saturday'] }, 'recurrenceRule.byDay must be the weekday of the month the start falls on, a saturday on the clock of "Australia/Sydney".');
      await refuses({ frequency: 'weekly', until: '2027-02-07T09:00:00' }, 'recurrenceRule.until must be a real date.', {}, ALL_DAY);
    });
    it('every other part a read can show, and one it cannot, cleaned', async () => {
      for (const [part, value] of Object.entries({ byMonth: ['january'], byMonthDay: [2], byYearDay: [2], byWeekNo: [1], byHour: [9], byMinute: [0], bySecond: [0],
        bySetPosition: [1], firstDayOfWeek: 'sunday', rscale: 'gregorian', skip: 'omit' })) {
        await refuses({ frequency: 'monthly', [part]: value }, `recurrenceRule "${part}" is not supported.${taken}`);
      }
      await refuses({ frequency: 'weekly', 'x"\u2028y': 1 }, `recurrenceRule "x'y" is not supported.${taken}`);
    });
    it('a weekday that is the start\'s only on another clock', async () => {
      // 10:00Z on Friday is Friday evening in Sydney; 20:00Z is Saturday morning.
      const friday = { start: '2027-01-01T20:00:00Z', end: '2027-01-01T21:00:00Z' };
      await refuses({ frequency: 'weekly', byDay: ['friday'] }, /must include the weekday of the start/, friday);
      assert.equal(storedRule((await created({ ...friday, recurrenceRule: { frequency: 'weekly', byDay: ['saturday', 'sunday'] } })).event), 'FREQ=WEEKLY;BYDAY=SA,SU');
    });
    it('a series with an end too far to write, all-day ones included', async () => {
      const span = /more than 36600 days .* from its first start/;
      for (const base of [TIMED, ALL_DAY]) {
        await refuses({ frequency: 'weekly', count: 5300 }, span, {}, base, SeriesTooLongError);
        await refuses({ frequency: 'daily', count: 999_999_999_999 }, span, {}, base, SeriesTooLongError);
        assert.equal(storedRule((await created({ recurrenceRule: { frequency: 'weekly', count: 5229 } }, base)).event), 'FREQ=WEEKLY;COUNT=5229');
      }
      // The last start may be exactly the longest span away.
      assert.equal(storedRule((await created({ recurrenceRule: { frequency: 'daily', count: 36_601 } }, ALL_DAY)).event), 'FREQ=DAILY;COUNT=36601');
      await refuses({ frequency: 'daily', count: 36_602 }, span, {}, ALL_DAY, SeriesTooLongError);
      // The last start is in reach and the last end is not.
      await refuses({ frequency: 'daily', count: 36_601 }, span, {}, TIMED, SeriesTooLongError);
      const late = { start: '9999-12-01T09:00:00', end: '9999-12-01T10:00:00' };
      await refuses({ frequency: 'weekly', count: 100 }, /runs past the year 9999/, late, TIMED, SeriesTooLongError);
      await refuses({ frequency: 'weekly', until: '9999-12-31' }, /runs past the year 9999/, { ...late, ...NEW_YORK }, TIMED, SeriesTooLongError);
    });
  });
});

it('recurrenceRuleLine names a start it cannot read', () => {
  assert.throws(() => recurrenceRuleLine({ frequency: 'daily' }, { start: 'soon' }),
    { message: 'start must be a real date, or a date and time with no Z or offset.' });
});

describe('a repeating event the write refuses is refused by newSeriesRule in the same words', () => {
  const SECOND_PASS = /^A repeating event cannot start in the hour that repeats when daylight saving ends, and start ".*" falls in its second pass in time zone "Australia\/Sydney"\. Pick another time\.$/;
  const SKIPPED_END = /^A repeating event cannot end at "2027-10-03T02:30:00": daylight saving skips that time that day in time zone "Australia\/Sydney"\. Pass another end\.$/;
  const late = { start: '2027-04-04T02:30:00+10:00', end: '2027-04-04T03:30:00+10:00' };
  const skipped = { start: '2027-10-03T02:30:00', end: '2027-10-03T04:00:00' };
  const cases: Array<[string, Partial<CreateFields>, unknown, RegExp]> = [
    ['a start in the second pass, monthly', { start: '2029-04-01T02:30:00+10:00', end: '2029-04-01T03:30:00+10:00' }, { frequency: 'monthly', count: 6 }, SECOND_PASS],
    ['a start in the second pass, weekly', late, { frequency: 'weekly', byDay: ['saturday', 'sunday'], count: 4 }, SECOND_PASS],
    ['both in the second pass, until that day', { start: late.start, end: '2027-04-04T02:45:00+10:00' }, { frequency: 'daily', until: '2027-04-04' }, SECOND_PASS],
    ['an end when a skipped start really falls', { start: skipped.start, end: '2027-10-03T03:30:00' }, { frequency: 'daily', count: 3 },
      /^end must be later than start.*start "2027-10-03T02:30:00" \(no such clock in time zone "Australia\/Sydney", which skips it when daylight saving starts, so it falls at 2027-10-03T03:30:00 there; read as 2027-10-03T03:30:00 in time zone "Australia\/Sydney"\)/],
    ['an end when a start in a skipped half hour really falls', { timeZone: 'Australia/Lord_Howe', start: '2027-10-03T02:00:00', end: '2027-10-03T02:30:00' }, { frequency: 'weekly' }, /^end must be later than start.*so it falls at 2027-10-03T02:30:00 there/],
    ['an end in the skipped hour', { start: '2027-10-03T01:30:00', end: '2027-10-03T02:30:00' }, { frequency: 'weekly', count: 10 }, SKIPPED_END],
    ['a last end out of reach', {}, { frequency: 'daily', count: 36_601 }, /runs for more than 36600 days/],
    ['a start too early for a time zone definition', { start: '0001-01-06T09:00:00', end: '0001-01-06T10:00:00' }, { frequency: 'weekly' }, /must start on or after 3 January of year 2/],
    ['an end past the year 9999 in UTC', { timeZone: 'America/New_York', start: '9999-12-31T21:00:00', end: '9999-12-31T22:00:00' }, { frequency: 'weekly' }, /must end before year 10000/],
    ['an event 200 years long', { end: '2227-01-02T10:00:00' }, { frequency: 'yearly' }, /^Event spans \d+ days/],
    ['an end before the start', { end: '2027-01-01T10:00:00' }, { frequency: 'weekly' }, /^end must be later than start/],
    ['a rule the start does not fit', {}, { frequency: 'weekly', byDay: ['monday'] }, /must include the weekday of the start/],
  ];
  for (const [name, fields, recurrenceRule, message] of cases) {
    it(name, async () => {
      const event = { ...TIMED, ...fields, recurrenceRule };
      const { client, dav } = makeClient();
      let refusal = '';
      await assert.rejects(client.createCalendarEvent(event), (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, message);
        refusal = err.message;
        return true;
      });
      assert.equal(dav.createCalendarObject.mock.callCount(), 0);
      assert.throws(() => newSeriesRule(event), { message: refusal });
    });
  }
  it('a single event at a skipped time is still moved forward, and a series may start in the first pass', async () => {
    assert.ok((await created(skipped)).lines.includes('DTSTART;TZID=Australia/Sydney:20271003T033000'));
    const first = await created({ start: '2027-04-04T02:30:00', end: '2027-04-04T02:45:00', recurrenceRule: { frequency: 'daily' } });
    assert.ok(first.lines.includes('DTSTART;TZID=Australia/Sydney:20270404T023000'));
  });
});

describe('the length a repeating event is stored with', () => {
  const lengthOf = (event: string[]) => event.filter(l => /^(DTEND|DURATION)/.test(l));
  const crosses = (length: string) => ` Each occurrence lasts ${length}: the first one runs across a daylight-saving change, so others can end at another clock time.`;
  const weekly = { recurrenceRule: { frequency: 'weekly' } };

  it('is the time that passes, in hours, minutes and seconds, or whole days on an all-day event', async () => {
    const cases: Array<[Partial<CreateFields>, string, string]> = [
      [{ end: '2027-01-02T14:00:00' }, 'DURATION:PT5H', ''], [{ end: '2027-01-02T11:30:00' }, 'DURATION:PT2H30M', ''],
      [{ end: '2027-01-02T09:45:30' }, 'DURATION:PT45M30S', ''],
      // A day would be 23 or 25 hours across a change.
      [{ end: '2027-01-03T09:00:00' }, 'DURATION:PT24H', ''], [{ end: '2027-01-03T11:00:00' }, 'DURATION:PT26H', ''],
      // Sydney has 02:00 to 03:00 twice on 4 April 2027 and not at all on 3 October.
      [{ start: '2027-04-03T23:00:00', end: '2027-04-04T03:00:00' }, 'DURATION:PT5H', crosses('5 hours')],
      [{ start: '2027-10-02T23:00:00', end: '2027-10-03T05:30:00' }, 'DURATION:PT5H30M', crosses('5 hours 30 minutes')],
      [{ start: '2027-10-03T01:00:00', end: '2027-10-04T03:00:00' }, 'DURATION:PT25H', crosses('25 hours')],
      // The second pass, named by its offset, beside a start of either form.
      [{ start: '2027-04-04T01:30:00', end: '2027-04-04T02:30:00+10:00' }, 'DURATION:PT2H', crosses('2 hours')],
      [{ start: '2027-04-04T02:45:00', end: '2027-04-04T02:15:00+10:00' }, 'DURATION:PT30M', crosses('30 minutes')],
    ];
    for (const [fields, line, said] of cases) {
      await assert.doesNotReject(created({ ...fields, ...weekly }), line);
      const { event, result } = await created({ ...fields, ...weekly });
      assert.deepEqual(lengthOf(event), [line]);
      assert.equal(describeCreateCalendarEventResult(result).endsWith(said || '").'), true, `${line}: ${describeCreateCalendarEventResult(result)}`);
    }
    assert.deepEqual(lengthOf((await created({ start: '2027-10-02', end: '2027-10-05', ...weekly }, ALL_DAY)).event), ['DURATION:P3D']);
    assert.deepEqual(lengthOf((await created({ start: '2027-04-03T23:00:00', end: '2027-04-04T03:00:00' })).event), ['DTEND;TZID=Australia/Sydney:20270404T030000'], 'a single event keeps its end');
  });

  it('an end in the second pass is said as the clock and offset it is, in the zone of the event', async () => {
    const { result } = await created({ start: '2027-04-04T01:30:00', end: '2027-04-04T02:30:00+10:00', ...weekly });
    assert.deepEqual(result.end, { kind: 'zoned', zone: 'Australia/Sydney', time: '2027-04-04T02:30:00+10:00' });
  });
});

it('an all-day series and a single event may run across a daylight-saving change', async () => {
  const allDay = await created({ start: '2027-10-02', end: '2027-10-04', recurrenceRule: { frequency: 'weekly' } }, ALL_DAY);
  assert.equal(storedRule(allDay.event), 'FREQ=WEEKLY');
  const night = await created({ start: '2027-10-02T22:00:00', end: '2027-10-03T06:00:00' });
  assert.ok(night.lines.includes('DTEND;TZID=Australia/Sydney:20271003T060000'));
});

describe('a floating series', () => {
  const FLOATING = { timeZone: 'floating' };

  it('is stored as a clock and a length, with no zone and no definition', async () => {
    const { lines, result } = await created({ ...FLOATING, recurrenceRule: { frequency: 'weekly', until: '2027-02-06' } });
    assert.deepEqual(lines, [...HEAD, ...block('DTSTART:20270102T090000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;UNTIL=20270206T235959Z', 'SUMMARY:Planning', DEFAULTS_FLAG), 'END:VCALENDAR', '']);
    assert.equal(describeCreateCalendarEventResult(result), ' Start 2027-01-02T09:00:00 (written floating, with no zone); end 2027-01-02T10:00:00 (written floating, with no zone).');
  });

  it('ends on its own clock, and reads back as a rule that stores the same again', async () => {
    for (const [until, stored, shown] of [
      ['2027-02-07', '20270207T235959Z', '2027-02-07T23:59:59'],
      ['2027-02-07T09:00:00', '20270207T090000Z', '2027-02-07T09:00:00'],
    ]) {
      const { event, client } = await created({ ...FLOATING, recurrenceRule: { frequency: 'daily', until } });
      assert.equal(storedRule(event), `FREQ=DAILY;UNTIL=${stored}`);
      const { event: read } = await client.getCalendarEventById(await onlyId(client));
      assert.equal(read.floating, true);
      assert.deepEqual(read.recurrenceRule, { frequency: 'daily', until: shown });
      assert.equal(storedRule((await created({ ...FLOATING, recurrenceRule: read.recurrenceRule })).event), `FREQ=DAILY;UNTIL=${stored}`);
      const planned = newSeriesRule({ ...TIMED, ...FLOATING, recurrenceRule: { frequency: 'daily', until } });
      assert.equal(planned?.rule.until, until);
      assert.equal(planned?.untilZone, undefined, 'the prompt names no zone');
    }
  });

  it('counts its occurrences on its own clock', async () => {
    await created({ ...FLOATING, recurrenceRule: { frequency: 'daily', until: '2027-01-02T09:00:00' } });
    await assert.rejects(created({ ...FLOATING, recurrenceRule: { frequency: 'daily', until: '2027-01-02T08:59:59' } }), /recurrenceRule\.until is before the start/);
  });

  it('refuses a value that names a moment or a date, and an until that names a moment', async () => {
    for (const recurrenceRule of [undefined, { frequency: 'weekly' }]) {
      await assert.rejects(created({ ...FLOATING, start: '2027-01-02T09:00:00Z', recurrenceRule }), /timeZone cannot be combined with a start that already carries Z or a UTC offset/);
      await assert.rejects(created({ ...FLOATING, end: '2027-01-02T10:00:00+11:00', recurrenceRule }), /timeZone cannot be combined with an end that already carries Z or a UTC offset/);
      await assert.rejects(created({ ...FLOATING, recurrenceRule }, ALL_DAY), /timeZone cannot be combined with a date-only start/);
    }
    await assert.rejects(created({ ...FLOATING, recurrenceRule: { frequency: 'daily', until: '2027-02-07T09:00:00Z' } }),
      /^InvalidInputError: recurrenceRule\.until must be a real date, or a date and time with no Z or offset, because the times of this event have no time zone/);
  });
});

describe('a repeating event whose start daylight saving skips', () => {
  const timesOf = (event: string[]) => event.filter(l => /^(DTSTART|DTEND|DURATION)/.test(l));
  const lasts = (length: string) => ` Each occurrence lasts ${length}: daylight saving skips the start of the first one, which falls later that day, so others can end at another clock time.`;

  it('is stored as the time given, and lasts from when it really falls', async () => {
    const cases: Array<[Partial<CreateFields>, string[], string]> = [
      [{ start: '2027-10-03T02:30:00', end: '2027-10-03T04:30:00' }, ['DTSTART;TZID=Australia/Sydney:20271003T023000', 'DURATION:PT1H'],
        ` Start 2027-10-03T03:30:00 (written in zone "Australia/Sydney" as 2027-10-03T02:30:00); end 2027-10-03T04:30:00 (written in zone "Australia/Sydney").${lasts('1 hour')}`],
      [{ start: '2027-10-03T02:00:00', end: '2027-10-03T02:45:00', timeZone: 'Australia/Lord_Howe' }, ['DTSTART;TZID=Australia/Lord_Howe:20271003T020000', 'DURATION:PT15M'],
        ` Start 2027-10-03T01:30:00 (written in zone "Australia/Lord_Howe" as 2027-10-03T02:00:00); end 2027-10-03T01:45:00 (written in zone "Australia/Lord_Howe" as 2027-10-03T02:45:00).${lasts('15 minutes')}`],
      [{ start: '2027-03-14T02:30:00', end: '2027-03-14T04:30:00', timeZone: 'America/New_York' }, ['DTSTART;TZID=America/New_York:20270314T023000', 'DURATION:PT1H'],
        ` Start 2027-03-14T18:30:00 (written in zone "America/New_York" as 2027-03-14T02:30:00); end 2027-03-14T19:30:00 (written in zone "America/New_York" as 2027-03-14T04:30:00).${lasts('1 hour')}`],
    ];
    for (const [fields, times, said] of cases) {
      const { event, result } = await created({ ...fields, recurrenceRule: { frequency: 'weekly' } });
      assert.deepEqual(timesOf(event), times);
      assert.equal(describeCreateCalendarEventResult(result), said);
    }
  });

  it('is read back at the time it falls at, and its rule and definition are as for any other start', async () => {
    const { client, event, data, result } = await created({ start: '2027-10-03T02:30:00', end: '2027-10-03T04:30:00', recurrenceRule: { frequency: 'weekly', until: '2027-10-17T02:30:00' } });
    const read = (await client.getCalendarEventById(result.eventId)).event;
    assert.deepEqual([read.start, read.end], ['2027-10-03T03:30:00', '2027-10-03T04:30:00']);
    assert.ok(event.includes('RRULE:FREQ=WEEKLY;UNTIL=20271016T153000Z'), event.join('\n'));
    const plain = await created({ start: '2027-10-03T03:30:00', end: '2027-10-03T04:30:00', recurrenceRule: { frequency: 'weekly', until: '2027-10-17T02:30:00' } });
    const definition = (text: string) => text.split('BEGIN:VEVENT')[0];
    assert.equal(definition(data), definition(plain.data));
  });

  it('is told to the approval preview with the time it really falls at', () => {
    const planned = (fields: object) => newSeriesRule({ ...TIMED, end: '2027-10-03T04:30:00', recurrenceRule: { frequency: 'weekly' }, ...fields })?.skippedStart;
    assert.deepEqual(planned({ start: '2027-10-03T02:30:00' }), { falls: '2027-10-03T03:30:00', clock: '2027-10-03T02:30:00', zone: 'Australia/Sydney' });
    assert.equal(planned({ start: '2027-10-03T03:30:00' }), undefined);
  });
});
