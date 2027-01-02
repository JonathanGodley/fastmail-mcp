import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { presentCalendarEvent } from './caldav-event-display.js';
import type { CalendarEvent } from './caldav-types.js';
import { DAVClient } from 'tsdav';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { setDefaultTimezone } from './email-formatter.js';
import { withEtags, type FetchObjectsParams } from './testing/caldav-client-helpers.js';

describe('calendar reads show every time on the configured zone\'s clock, the event\'s own zone beside it (#257)', () => {
  const CAL = '/cal/personal/';
  before(() => setDefaultTimezone('Australia/Sydney'));
  after(() => setDefaultTimezone(undefined));

  const vcal = (...lines: string[]) => ['BEGIN:VCALENDAR', ...lines, 'END:VCALENDAR'].join('\r\n');
  const vevent = (uid: string, ...lines: string[]) =>
    vcal('BEGIN:VEVENT', `UID:${uid}`, ...lines, 'SUMMARY:Planning', 'END:VEVENT');

  function readClient(objects: Array<{ data: string; url: string }>) {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const stored = Object.fromEntries(objects.map(o => [o.url, o.data]));
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: CAL }], {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => withEtags(objects)),
      calendarMultiGet: mock.fn(async (p: Parameters<DAVClient['calendarMultiGet']>[0]) =>
        (p.objectUrls ?? []).map(href => ({
          href, status: 200, ok: true, props: { getetag: '"e1"', calendarData: { _cdata: stored[href] } },
        }))),
    });
    (client as any).client = mockDAVClient;
    return client;
  }

  async function getOne(uid: string, ...lines: string[]): Promise<CalendarEvent> {
    const { event } = await readClient([{ url: `${CAL}${uid}.ics`, data: vevent(uid, ...lines) }]).getCalendarEventById(uid);
    return event;
  }

  it('shows a RECURRENCE-ID on the configured clock, whatever frame it is stored in', async () => {
    const rid = async (line: string) => (await getOne('rid-1', line,
      'DTSTART;TZID=Pacific/Auckland:20270317T100000', 'DTEND;TZID=Pacific/Auckland:20270317T110000')).recurrenceId;
    // 09:00 in Auckland (+13) on 17 March 2027 is 07:00 in Sydney (+11).
    assert.equal(await rid('RECURRENCE-ID;TZID=Pacific/Auckland:20270317T090000'), '2027-03-17T07:00:00');
    assert.equal(await rid('RECURRENCE-ID:20270316T200000Z'), '2027-03-17T07:00:00');
    assert.equal(await rid('RECURRENCE-ID;TZID=Australia/Sydney:20270317T070000'), '2027-03-17T07:00:00');
    assert.equal(await rid('RECURRENCE-ID;VALUE=DATE:20270317'), '2027-03-17');
  });

  it('shows a floating RECURRENCE-ID, and one in a zone this server cannot resolve, as written', async () => {
    const rid = async (line: string) => (await getOne('rid-2', line, 'DTSTART:20271003T100000Z')).recurrenceId;
    // Sydney skips 02:00-03:00 on 3 October 2027, so read on the configured clock this would move.
    assert.equal(await rid('RECURRENCE-ID:20271003T023000'), '2027-10-03T02:30:00');
    assert.equal(await rid('RECURRENCE-ID;TZID=Example/Nowhere:20271003T023000'), '2027-10-03T02:30:00');
  });

  describe('recurrenceDates, each value read in its own RDATE line\'s frame', () => {
    const rdates = async (...lines: string[]) =>
      (await getOne('rdate-1', 'DTSTART;TZID=Australia/Sydney:20270310T090000', ...lines)).recurrenceDates;

    it('shows a zoned or UTC value on the configured clock', async () => {
      // 09:00 in Auckland (+13) in March 2027 is 07:00 in Sydney (+11); so is 20:00Z the day before.
      assert.equal(await rdates('RDATE;TZID=Pacific/Auckland:20270317T090000,20270324T090000'), '2027-03-17T07:00:00,2027-03-24T07:00:00');
      assert.equal(await rdates('RDATE:20270316T200000Z'), '2027-03-17T07:00:00');
    });

    it('reads a quoted TZID, and a line folded inside a value', async () => {
      assert.equal(
        await rdates('RDATE;TZID="Pacific/Auckland":20270317T090000,2027032\r\n 4T090000'),
        '2027-03-17T07:00:00,2027-03-24T07:00:00',
      );
    });

    it('joins every line, each in its own frame', async () => {
      assert.equal(
        await rdates('RDATE;TZID=Pacific/Auckland:20270317T090000', 'RDATE:20270323T200000Z', 'RDATE;VALUE=DATE:20270331'),
        '2027-03-17T07:00:00,2027-03-24T07:00:00,2027-03-31',
      );
    });

    it('converts each date-time end of a period, and keeps a duration', async () => {
      assert.equal(
        await rdates('RDATE;VALUE=PERIOD:20270316T200000Z/20270316T210000Z,20270323T200000Z/PT1H'),
        '2027-03-17T07:00:00/2027-03-17T08:00:00,2027-03-24T07:00:00/PT1H',
      );
    });

    it('keeps a floating clock, and one in a zone this server cannot resolve, as written', async () => {
      // Sydney skips 02:00-03:00 on 3 October 2027, so read on the configured clock 02:30 would move.
      assert.equal(await rdates('RDATE:20271003T023000'), '2027-10-03T02:30:00');
      assert.equal(await rdates('RDATE;TZID=Example/Nowhere:20271003T023000'), '2027-10-03T02:30:00');
    });

    it('shows a value in the configured zone\'s repeated hour by the same rule as a start', async () => {
      // Sydney repeats 02:00-03:00 on 4 April 2027; 16:30Z the day before is the second 02:30.
      assert.equal(await rdates('RDATE:20270403T163000Z'), '2027-04-04T02:30:00+10:00');
    });

    it('lists no text from a line whose value it cannot find, and no empty or padded value', async () => {
      assert.equal(await rdates('RDATE;TZID="Pacific/Auckland:20270311T090000', 'RDATE:20270316T200000Z'), '2027-03-17T07:00:00');
      assert.equal(await rdates('RDATE:20270316T200000Z,,  20270323T200000Z'), '2027-03-17T07:00:00,2027-03-24T07:00:00');
    });

    it('strips only the quotes that enclose a TZID, leaving a zone named with inner quotes unresolved', async () => {
      assert.equal(await rdates('RDATE;TZID=Pacific/Auck"la"nd:20270311T090000'), '2027-03-11T09:00:00');
    });
  });

  describe('recurrenceRule, written out for the reader', () => {
    const read = async (rule: string, start = 'DTSTART;TZID=Australia/Sydney:20270310T090000') => {
      const event = await getOne('rrule-1', start, rule);
      return { rule: event.recurrenceRule, unparsed: event.unparsedRecurrenceRule, isRecurring: event.isRecurring };
    };

    it('names the frequency, the weekdays and their ordinals, and leaves out the defaults', async () => {
      assert.deepEqual((await read('RRULE:FREQ=WEEKLY;INTERVAL=2;BYDAY=MO,-1FR,+2MO,-2FR;WKST=SU')).rule, {
        frequency: 'weekly',
        interval: 2,
        byDay: ['monday', 'last friday', '2nd monday', '2nd-last friday'],
        firstDayOfWeek: 'sunday',
      });
      assert.deepEqual((await read('RRULE:FREQ=MONTHLY;INTERVAL=1;BYDAY=1MO;WKST=MO')).rule, { frequency: 'monthly', byDay: ['1st monday'] });
    });

    it('spells every ordinal', async () => {
      assert.deepEqual((await read('RRULE:FREQ=YEARLY;BYDAY=3WE,11TH,21MO,22TU,23WE,-12FR,53SA')).rule?.byDay,
        ['3rd wednesday', '11th thursday', '21st monday', '22nd tuesday', '23rd wednesday', '12th-last friday', '53rd saturday']);
      assert.deepEqual((await read('RRULE:FREQ=YEARLY;BYDAY=4MO,13TU')).rule?.byDay, ['4th monday', '13th tuesday']);
    });

    it('names every month', async () => {
      assert.deepEqual((await read('RRULE:FREQ=YEARLY;BYMONTH=1,2,3,4,5,6,7,8,9,10,11,12')).rule?.byMonth, [
        'january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december',
      ]);
    });

    it('reads an INTERVAL and a COUNT of more than one digit', async () => {
      assert.deepEqual((await read('RRULE:FREQ=WEEKLY;INTERVAL=12;COUNT=10')).rule, { frequency: 'weekly', interval: 12, count: 10 });
    });

    it('carries every other part, with numbers as numbers', async () => {
      assert.deepEqual(
        (await read('RRULE:RSCALE=CHINESE;FREQ=YEARLY;BYMONTH=3,3L;BYMONTHDAY=1,-1;BYYEARDAY=100;BYWEEKNO=-53;BYHOUR=9;BYMINUTE=0,30;BYSECOND=60;BYSETPOS=-1;COUNT=5;SKIP=FORWARD')).rule,
        {
          frequency: 'yearly',
          byMonth: ['3', '3 (leap)'],
          byMonthDay: [1, -1],
          byYearDay: [100],
          byWeekNo: [-53],
          byHour: [9],
          byMinute: [0, 30],
          bySecond: [60],
          bySetPosition: [-1],
          count: 5,
          rscale: 'chinese',
          skip: 'forward',
        },
      );
    });

    it('reads part names and values in any case', async () => {
      assert.deepEqual((await read('RRULE:freq=Weekly;byday=mo,-1fr;wkst=su')).rule,
        { frequency: 'weekly', byDay: ['monday', 'last friday'], firstDayOfWeek: 'sunday' });
      assert.deepEqual((await read('RRULE:rscale=Chinese;freq=yearly;bymonth=3l;skip=Forward')).rule,
        { frequency: 'yearly', byMonth: ['3 (leap)'], rscale: 'chinese', skip: 'forward' });
      assert.equal((await read('RRULE:FREQ=DAILY;until=20270316t200000z')).rule?.until, '2027-03-17T07:00:00');
    });

    it('numbers the months of a calendar other than the Gregorian one, which may have a 13th', async () => {
      assert.deepEqual((await read('RRULE:RSCALE=COPTIC;FREQ=YEARLY;BYMONTH=13')).rule?.byMonth, ['13']);
      assert.deepEqual((await read('RRULE:RSCALE=HEBREW;FREQ=YEARLY;BYMONTH=5L,12')).rule?.byMonth, ['5 (leap)', '12']);
      // A Gregorian rscale is the default calendar: months by name, and no 13th.
      assert.deepEqual((await read('RRULE:RSCALE=Gregorian;FREQ=YEARLY;BYMONTH=3')).rule?.byMonth, ['march']);
      assert.equal((await read('RRULE:RSCALE=GREGORIAN;FREQ=YEARLY;BYMONTH=13')).unparsed, 'RSCALE=GREGORIAN;FREQ=YEARLY;BYMONTH=13');
    });

    it('accepts every number at the ends of its range', async () => {
      assert.deepEqual(
        (await read('RRULE:FREQ=YEARLY;BYMONTH=1,12;BYMONTHDAY=-31,31;BYYEARDAY=-366,366;BYWEEKNO=-53,53;BYHOUR=0,23;BYMINUTE=0,59;BYSECOND=0,60;BYSETPOS=-366,366;BYDAY=53MO,-53SU;COUNT=1')).rule,
        {
          frequency: 'yearly',
          byDay: ['53rd monday', '53rd-last sunday'],
          byMonth: ['january', 'december'],
          byMonthDay: [-31, 31],
          byYearDay: [-366, 366],
          byWeekNo: [-53, 53],
          byHour: [0, 23],
          byMinute: [0, 59],
          bySecond: [0, 60],
          bySetPosition: [-366, 366],
          count: 1,
        },
      );
    });

    it('shows `until` by the display rule: a UTC instant on the configured clock, a floating clock or a date as stored', async () => {
      // 20:00Z on 16 March 2027 is 07:00 on the 17th in Sydney (+11).
      assert.equal((await read('RRULE:FREQ=DAILY;UNTIL=20270316T200000Z')).rule?.until, '2027-03-17T07:00:00');
      // Sydney skips 02:00-03:00 on 3 October 2027, so read on the configured clock this would move.
      assert.equal((await read('RRULE:FREQ=DAILY;UNTIL=20271003T023000', 'DTSTART:20270910T023000')).rule?.until, '2027-10-03T02:30:00');
      assert.equal((await read('RRULE:FREQ=DAILY;UNTIL=20270317', 'DTSTART;VALUE=DATE:20270310')).rule?.until, '2027-03-17');
    });

    it('shows an all-day series\' `until` as its stored date, whatever time is stored with it', async () => {
      const allDay = 'DTSTART;VALUE=DATE:20270110';
      for (const until of ['20270207T000000Z', '20270207T235959Z', '20270207T120000', '20270207']) {
        assert.equal((await read(`RRULE:FREQ=WEEKLY;UNTIL=${until}`, allDay)).rule?.until, '2027-02-07', until);
      }
      const shown = presentCalendarEvent(
        { id: 'a', url: 'a', title: 'A', start: '2027-01-10', recurrenceRule: 'FREQ=WEEKLY;UNTIL=20270207T000000Z' }, 'America/New_York');
      assert.equal(shown.recurrenceRule?.until, '2027-02-07');
    });

    describe('returns a rule it cannot read whole, as stored, in place of the fields', () => {
      for (const [why, rule] of [
        ['a part no RFC defines', 'FREQ=WEEKLY;X-EXAMPLE=1'],
        ['an unknown frequency', 'FREQ=FORTNIGHTLY'],
        ['no FREQ', 'INTERVAL=2;BYDAY=MO'],
        ['a part given twice', 'FREQ=WEEKLY;FREQ=DAILY'],
        ['an empty part', 'FREQ=WEEKLY;;BYDAY=MO'],
        ['a part with no value', 'FREQ=WEEKLY;BYDAY'],
        ['a part with no name', 'FREQ=WEEKLY;=MO'],
        ['a space around a part', 'FREQ=WEEKLY; BYDAY=MO'],
        ['both COUNT and UNTIL', 'FREQ=DAILY;COUNT=2;UNTIL=20270317'],
        ['INTERVAL 0', 'FREQ=WEEKLY;INTERVAL=0'],
        ['COUNT 0', 'FREQ=WEEKLY;COUNT=0'],
        ['an unknown weekday', 'FREQ=WEEKLY;BYDAY=XX'],
        ['a weekday ordinal of 0', 'FREQ=MONTHLY;BYDAY=0MO'],
        ['a weekday ordinal of 54', 'FREQ=YEARLY;BYDAY=54MO'],
        ['a sign with no ordinal', 'FREQ=MONTHLY;BYDAY=-MO'],
        ['month 0', 'FREQ=YEARLY;BYMONTH=0'],
        ['month 13', 'FREQ=YEARLY;BYMONTH=13'],
        ['BYMONTHDAY 0', 'FREQ=MONTHLY;BYMONTHDAY=0'],
        ['BYMONTHDAY 32', 'FREQ=MONTHLY;BYMONTHDAY=32'],
        ['BYYEARDAY 367', 'FREQ=YEARLY;BYYEARDAY=367'],
        ['BYWEEKNO 54', 'FREQ=YEARLY;BYWEEKNO=54'],
        ['BYHOUR 24', 'FREQ=DAILY;BYHOUR=24'],
        ['BYMINUTE 60', 'FREQ=DAILY;BYMINUTE=60'],
        ['BYSECOND 61', 'FREQ=DAILY;BYSECOND=61'],
        ['a signed BYHOUR', 'FREQ=DAILY;BYHOUR=-1'],
        ['BYSETPOS 367', 'FREQ=MONTHLY;BYDAY=MO;BYSETPOS=367'],
        ['an unknown WKST', 'FREQ=WEEKLY;WKST=XX'],
        ['an RSCALE that is not a token', 'RSCALE=CHI NESE;FREQ=YEARLY'],
        ['an unknown SKIP', 'RSCALE=CHINESE;FREQ=YEARLY;SKIP=SIDEWAYS'],
        ['an UNTIL of another shape', 'FREQ=DAILY;UNTIL=2027-03-17'],
        ['an UNTIL that is no real date', 'FREQ=DAILY;UNTIL=20271345T000000Z'],
        // A day its month does not have, and hour 24, which a date parser rolls forward (#257).
        ['an UNTIL on 30 February, timed', 'FREQ=DAILY;UNTIL=20270230T230000Z'],
        ['an UNTIL on 30 February, as a date', 'FREQ=DAILY;UNTIL=20270230'],
        ['an UNTIL at hour 24', 'FREQ=DAILY;UNTIL=20270310T240000Z'],
        ['an INTERVAL in exponent form', 'FREQ=WEEKLY;INTERVAL=1e5'],
        ['a BYMONTHDAY with a prefix', 'FREQ=MONTHLY;BYMONTHDAY=x5'],
        ['a BYMONTHDAY with a suffix', 'FREQ=MONTHLY;BYMONTHDAY=5x'],
        ['a BYDAY with a prefix', 'FREQ=WEEKLY;BYDAY=xMO'],
        ['a BYDAY with a suffix', 'FREQ=WEEKLY;BYDAY=MOx'],
        ['a BYMONTH with a prefix', 'FREQ=YEARLY;BYMONTH=x3'],
        ['a BYMONTH with a suffix', 'FREQ=YEARLY;BYMONTH=3x'],
        ['a BYMONTH of three digits', 'FREQ=YEARLY;BYMONTH=123'],
        ['a BYMONTH that is no number, under another calendar', 'RSCALE=CHINESE;FREQ=YEARLY;BYMONTH=X'],
        ['a signed BYMINUTE', 'FREQ=DAILY;BYMINUTE=-5'],
        ['a signed BYSECOND', 'FREQ=DAILY;BYSECOND=-5'],
        ['a SKIP with a prefix', 'RSCALE=CHINESE;FREQ=YEARLY;SKIP=XOMIT'],
        ['a SKIP with a suffix', 'RSCALE=CHINESE;FREQ=YEARLY;SKIP=OMITX'],
      ] as const) {
        it(why, async () => {
          const { rule: parsed, unparsed, isRecurring } = await read(`RRULE:${rule}`);
          assert.equal(parsed, undefined);
          assert.equal(unparsed, rule);
          assert.equal(isRecurring, true);
        });
      }
    });

    it('keeps the UTC start of a series master whose rule it cannot read', async () => {
      const { start } = await getOne('rrule-2', 'DTSTART:20270310T020000Z', 'RRULE:FREQ=WEEKLY;X-EXAMPLE=1');
      assert.equal(start, '2027-03-10T02:00:00Z');
    });
  });
});
