// create_calendar_event's repeat rule (#146): what is refused, what is stored, and a read of it
// passed back.

import { describe, it, mock, before, after } from 'node:test';
import assert from 'node:assert/strict';
import type { DAVClient } from 'tsdav';
import { CalDAVCalendarClient, describeCreateCalendarEventResult, recurrenceRuleLine, seriesEndMs } from './caldav-client.js';
import type { CalendarRecurrenceRule } from './caldav-client.js';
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
const REMINDER = ['BEGIN:VALARM', 'UID:a', 'TRIGGER;RELATED=START:-PT30M', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
const ORGANISED = [
  'ORGANIZER;CN=owner@example.com:mailto:owner@example.com',
  'ATTENDEE;CN=owner@example.com;PARTSTAT=ACCEPTED:mailto:owner@example.com',
  'ATTENDEE;CN=Guest:mailto:guest@example.com',
];
const GUESTS = [{ email: 'guest@example.com', name: 'Guest' }];

describe('create_calendar_event without a repeat rule', () => {
  const definition = (tzid: string, until: string, kind: string, start: string, from: string, to: string) => [
    'BEGIN:VTIMEZONE', `TZID:${tzid}`, `TZUNTIL:${until}`, `BEGIN:${kind}`, `DTSTART:${start}`,
    `TZOFFSETFROM:${from}`, `TZOFFSETTO:${to}`, 'TZNAME:n', `END:${kind}`, 'END:VTIMEZONE',
  ];
  const SYDNEY = definition('Australia/Sydney', '20270101T230000Z', 'DAYLIGHT', '20261004T020000', '+1000', '+1100');
  const NEW_YORK = definition('America/New_York', '20270102T150000Z', 'STANDARD', '20261101T020000', '-0400', '-0500');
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
  ];
  for (const [name, fields, base, expected] of cases) {
    it(`writes this whole record: ${name}`, async () => {
      assert.deepEqual((await created(fields, base)).lines, [...HEAD, ...expected, 'END:VCALENDAR', '']);
    });
  }
});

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
    ['written in UTC', { frequency: 'daily', until: '2027-04-05' }, 'FREQ=DAILY;UNTIL=20270405T235959Z', { start: '2027-04-04T02:30:00+10:00', end: '2027-04-04T02:45:00+10:00' }],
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
        block(...NINE, 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', DEFAULTS_FLAG));
    });
    it('weekly on two weekdays, counted', async () => {
      assert.deepEqual(await event({ recurrenceRule: { frequency: 'weekly', byDay: ['saturday', 'sunday'], count: 10 } }),
        block(...NINE, 'RRULE:FREQ=WEEKLY;BYDAY=SA,SU;COUNT=10', 'SUMMARY:Planning', DEFAULTS_FLAG));
    });
    it('monthly on an ordinal weekday until a date', async () => {
      assert.deepEqual(await event({ ...TUESDAY, recurrenceRule: { frequency: 'monthly', byDay: ['3rd tuesday'], until: '2027-06-30' } }),
        block('DTSTART;TZID=Australia/Sydney:20270119T090000', 'DTEND;TZID=Australia/Sydney:20270119T100000',
          'RRULE:FREQ=MONTHLY;BYDAY=3TU;UNTIL=20270630T135959Z', 'SUMMARY:Planning', DEFAULTS_FLAG));
    });
    it('all-day until a date, free and with no time zone definition', async () => {
      const { lines } = await created({ recurrenceRule: { frequency: 'weekly', until: '2027-02-07' } }, ALL_DAY);
      assert.deepEqual(lines, [...HEAD, ...block('DTSTART;VALUE=DATE:20270117', 'DTEND;VALUE=DATE:20270118',
        'RRULE:FREQ=WEEKLY;UNTIL=20270207T000000Z', 'SUMMARY:Planning', 'TRANSP:TRANSPARENT', DEFAULTS_FLAG), 'END:VCALENDAR', '']);
    });
    it('with guests, who are invited even when the series has ended', async () => {
      const { event: written, data, result } = await created({ recurrenceRule: { frequency: 'weekly', count: 2 }, participants: GUESTS,
        start: '2020-01-04T09:00:00', end: '2020-01-04T10:00:00' });
      assert.deepEqual(written, block('DTSTART;TZID=Australia/Sydney:20200104T090000', 'DTEND;TZID=Australia/Sydney:20200104T100000',
        'RRULE:FREQ=WEEKLY;COUNT=2', 'SUMMARY:Planning', ...ORGANISED, DEFAULTS_FLAG));
      assert.equal(seriesEndMs(data, 'Australia/Sydney'), Date.UTC(2020, 0, 10, 23));
      assert.deepEqual(result.scheduling, { notify: true, source: 'default', reason: 'create', role: 'organised' });
    });
    it('with reminders', async () => {
      assert.deepEqual(await event({ recurrenceRule: { frequency: 'daily', count: 2 }, reminders: [{ amount: 30, unit: 'minutes' }] }),
        block(...NINE, 'RRULE:FREQ=DAILY;COUNT=2', 'SUMMARY:Planning', ...REMINDER));
    });
  });

  it('writes a time zone definition that covers the whole series', async () => {
    const ends = async (recurrenceRule: unknown) => definitionEnds((await created({ recurrenceRule })).lines);
    assert.deepEqual(await ends({ frequency: 'weekly', count: 20 }), ['20270515T000000Z']);
    assert.deepEqual(await ends({ frequency: 'weekly', until: '2027-05-15' }), ['20270515T000000Z']);
    // 36,600 days from the first start.
    assert.deepEqual(await ends({ frequency: 'weekly' }), ['21270318T220000Z']);
  });

  it('says only what it says for a single event', async () => {
    const [series, single] = [await created({ recurrenceRule: { frequency: 'weekly' } }), await created({})];
    assert.equal(describeCreateCalendarEventResult(series.result), describeCreateCalendarEventResult(single.result));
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
      await refuses({ frequency: 'daily', until: '2027-02-30' }, 'recurrenceRule.until must be a real date, or a date and time.');
      await refuses({ frequency: 'daily', byDay: ['saturday'] }, 'recurrenceRule.byDay is supported only on a weekly or monthly rule.');
      await refuses({ frequency: 'weekly', byDay: ['monday'] }, 'recurrenceRule.byDay must include the weekday of the start.');
      await refuses({ frequency: 'weekly', byDay: [] }, 'recurrenceRule.byDay must include the weekday of the start.');
      await refuses({ frequency: 'weekly', byDay: ['SA'] }, 'recurrenceRule.byDay must list weekdays by name, such as "monday", on a weekly rule.');
      await refuses({ frequency: 'weekly', byDay: [6] }, 'recurrenceRule.byDay[0] must be a string; received number.');
      await refuses({ frequency: 'monthly', byDay: ['2nd saturday'] }, 'recurrenceRule.byDay must be the weekday of the month the start falls on.');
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
    it('a series with an end too far to write, all-day and UTC ones included', async () => {
      const span = /more than 36600 days .* from its first start/;
      const inUtc = { start: '2027-04-04T02:30:00+10:00', end: '2027-04-04T02:45:00+10:00' };
      for (const [fields, base] of [[{}, TIMED], [{}, ALL_DAY], [inUtc, TIMED]] as Array<[object, CreateFields]>) {
        await refuses({ frequency: 'weekly', count: 5300 }, span, fields, base, SeriesTooLongError);
        await refuses({ frequency: 'daily', count: 999_999_999_999 }, span, fields, base, SeriesTooLongError);
        assert.equal(storedRule((await created({ ...fields, recurrenceRule: { frequency: 'weekly', count: 5229 } }, base)).event), 'FREQ=WEEKLY;COUNT=5229');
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

// Create writes no floating event, so only the rule itself is reached.
describe('recurrenceRuleLine for a floating series', () => {
  const at = { start: '2027-01-02T09:00:00', untilZone: 'Australia/Sydney' };
  it('ends on the series\' own clock', () => {
    const line = (until: string) => recurrenceRuleLine({ frequency: 'daily', until }, at);
    assert.equal(line('2027-02-07'), 'RRULE:FREQ=DAILY;UNTIL=20270207T235959');
    assert.equal(line('2027-02-07T09:00:00'), 'RRULE:FREQ=DAILY;UNTIL=20270207T090000');
    assert.equal(line('2027-02-06T22:00:00Z'), 'RRULE:FREQ=DAILY;UNTIL=20270207T090000');
  });
  it('reads back as a rule that stores the same again', async () => {
    const { client, dav } = makeClient();
    const rule = recurrenceRuleLine({ frequency: 'daily', until: '2027-02-07' }, at);
    dav.fetchCalendarObjects.mock.mockImplementation(async () => [{ url: '/cal/personal/f.ics', etag: '"f"', data: [
      'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', 'UID:f', 'DTSTART:20270102T090000', 'DTEND:20270102T100000', rule, 'END:VEVENT', 'END:VCALENDAR'].join('\r\n') }]);
    const { event } = await client.getCalendarEventById('f');
    assert.equal(event.floating, true);
    assert.deepEqual(event.recurrenceRule, { frequency: 'daily', until: '2027-02-07T23:59:59' });
    assert.equal(recurrenceRuleLine(event.recurrenceRule!, at), rule);
  });
});
