// A change to floating time where a stored form is odd or malformed, where the rule cannot be stepped, and beside
// calls that do not ask for it (#328). What it stores otherwise is in caldav-switch-to-floating.test.ts.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { type UpdateEventFields } from './caldav-write-results.js';
import { updateCalendarEventContent } from './caldav-write-text.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, property } from './testing/caldav-expansion.js';
import { SYDNEY, UID, at, makeSeriesServer, record, vevent } from './testing/caldav-series-server.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const HOUR = 'DURATION:PT1H';
const inZone = (zone: string) => (name: string, clock: string) => `${name};TZID=${zone}:${clock}`;
const [tokyo, probe] = ['Asia/Tokyo', 'Probe/Unlisted'].map(inZone);
const plain = (name: string, clock: string) => `${name}:${clock}`;
const utc = (name: string, clock: string) => `${name}:${clock}Z`;
const day = (name: string, date: string) => `${name};VALUE=DATE:${date}`;
const once = (...lines: string[]) => vevent(...lines, 'SUMMARY:Once', 'SEQUENCE:3');
const own = (...lines: string[]) => vevent(...lines, 'SUMMARY:Offsite', 'SEQUENCE:3');
const series = (rule: string, ...lines: string[]) => vevent(...lines, `RRULE:${rule}`, 'SUMMARY:Planning', 'SEQUENCE:3');
const FLOATING = { timeZone: 'floating' };
const ALL = { series: true, ...FLOATING };

/** Makes a change that must be accepted and written once: the start, end, length and name each block then has. */
async function change(blocks: string[][], fields: UpdateEventFields, starts: string[] = []) {
  const { client, writes } = makeSeriesServer(record(blocks), { starts });
  const result = await client.updateCalendarEvent(UID, fields).catch((err: Error) => assert.fail(`refused: ${err.message}`));
  assert.equal(result.unconfirmed, undefined);
  const sent = writes.flatMap(({ body }) => eventBlocks(body!.join('\r\n')));
  const times = sent.map(block => ['RECURRENCE-ID', 'DTSTART', 'DTEND', 'DURATION'].flatMap(name => property(block, name) ?? []));
  return { result, sent, times, text: updateCalendarEventContent(result, '')[0].text };
}

async function refusal(blocks: string[][], fields: UpdateEventFields): Promise<string> {
  const { client, writes } = makeSeriesServer(record(blocks), { starts: [] });
  const message = await client.updateCalendarEvent(UID, fields).then(() => assert.fail('the call was not refused'), (err: Error) => err.message);
  assert.deepEqual(writes, []);
  return message;
}

describe('an event of no length', () => {
  const [one, two] = ['2027-01-07T13:00:00', '2027-01-07T12:00:00'];
  const forms = {
    'that does not repeat': { scope: {}, make: (end: string) => once(at('DTSTART', '20270107T130000'), at('DTEND', end)) },
    'that repeats': { scope: { series: true }, make: (end: string) => series('FREQ=WEEKLY', at('DTSTART', '20270107T130000'), at('DTEND', end)) },
  };
  for (const [name, { scope, make }] of Object.entries(forms)) {
    const none = make('20270107T130000');

    it(`${name} keeps having none on floating time`, async () => {
      for (const times of [{}, { start: one, end: one }]) {
        const [block] = (await change([none], { ...scope, ...FLOATING, ...times })).times;
        assert.equal(block[0], 'DTSTART:20270107T130000');
        assert.ok(['DTEND:20270107T130000', 'DURATION:PT0S'].includes(block[1]), block[1]);
      }
    });

    it(`${name} is refused an end before its start, or one at its start in a zone, and one with a length an end at its start`, async () => {
      assert.match(await refusal([none], { ...scope, ...FLOATING, start: one, end: two }), /must be (after|later than)/);
      assert.match(await refusal([none], { ...scope, start: one, end: one }), /must be (after|later than)/);
      assert.match(await refusal([make('20270107T140000')], { ...scope, ...FLOATING, start: one, end: one }), /must be (after|later than)/);
    });
  }

  it('is not taken for one where the stored end cannot be read', async () => {
    assert.match(await refusal([once(at('DTSTART', '20270107T130000'), at('DTEND', '20270230T130000'))], { ...FLOATING, start: one, end: one }), /must be (after|later than)/);
  });
});

describe('an event that ends after the year 9999', () => {
  it('goes on floating time with its length, and no end is told', async () => {
    const { times, text } = await change([once(at('DTSTART', '99991231T233000'), HOUR)], FLOATING);
    assert.deepEqual(times, [['DTSTART:99991231T233000', HOUR]]);
    assert.match(text, /Start 9999-12-31T23:30:00 \(written floating, with no zone\)\.$/);
  });
});

describe('a stored time from which no clock can be kept', () => {
  const why = (side: string) => `timeZone "floating" was passed with no times, and the stored ${side} cannot be read, so there is no clock time to keep. Pass both start and end, as plain clock times. Nothing was changed.`;

  it('refuses the change, naming the side', async () => {
    assert.equal(await refusal([once(at('DTEND', '20270107T140000'))], FLOATING), why('start'));
    // A space before a parameter's "=" hides that parameter from a reader.
    assert.equal(await refusal([once(`DTSTART;X-A =1;TZID=${SYDNEY}:20270107T130000`, at('DTEND', '20270107T140000'))], FLOATING), why('start'));
    assert.equal(await refusal([once(at('DTSTART', '20270107T130000'), at('DTEND', '20270230T140000'))], FLOATING), why('end'));
  });
});

describe('the end of the rule of a series put on floating time', () => {
  const ruled = (line: string) => vevent(at('DTSTART', '20270107T130000'), HOUR, line, 'SUMMARY:Planning', 'SEQUENCE:3');
  const ruleOf = async (line: string) => property((await change([ruled(line)], ALL)).sent[0], 'RRULE');

  it('is found first in the rule, with spaces round it, and not in a parameter of its name', async () => {
    assert.equal(await ruleOf('RRULE:UNTIL=20270204T020000Z;FREQ=WEEKLY'), 'RRULE:UNTIL=20270204T130000Z;FREQ=WEEKLY');
    assert.equal(await ruleOf('RRULE:FREQ=WEEKLY;UNTIL=20270204 ;INTERVAL=2'), 'RRULE:FREQ=WEEKLY;UNTIL=20270204T235959Z;INTERVAL=2');
    assert.equal(await ruleOf('RRULE;UNTIL=20200101:FREQ=WEEKLY;UNTIL=20270204'), 'RRULE;UNTIL=20200101:FREQ=WEEKLY;UNTIL=20270204T235959Z');
  });

  it('refuses the change where it cannot be read', async () => {
    assert.match(await refusal([ruled('RRULE:FREQ=WEEKLY;UNTIL=x20270204')], ALL), /the end of its repeat rule is stored in a form that cannot be moved with the series/);
  });

  it('is the end of its date for an all-day series put at midnight, whatever time it is stored with', async () => {
    const days = series('FREQ=DAILY;UNTIL=20270204T000000Z', day('DTSTART', '20270107'), 'DURATION:P1D');
    const { sent } = await change([days], { ...ALL, start: '2027-01-07T00:00:00', end: '2027-01-07T01:00:00' });
    assert.deepEqual([property(sent[0], 'DTSTART'), property(sent[0], 'RRULE')], ['DTSTART:20270107T000000', 'RRULE:FREQ=DAILY;UNTIL=20270204T235959Z']);
  });

  it('is no bar in a zone this server cannot resolve where the call gives the whole rule', async () => {
    const { sent } = await change([series('FREQ=WEEKLY;UNTIL=20270301T080000Z', probe('DTSTART', '20270107T130000'), HOUR)], { ...ALL, recurrenceRule: { frequency: 'weekly' } });
    assert.deepEqual([property(sent[0], 'DTSTART'), property(sent[0], 'RRULE')], ['DTSTART:20270107T130000', 'RRULE:FREQ=WEEKLY']);
  });
});

describe('a rule this server cannot step, where an edited occurrence keeps its start', () => {
  const stored = (rule: string, start: string) => [series(rule, at('DTSTART', '20270101T130000'), HOUR), own(at('RECURRENCE-ID', '20270103T130000'), start, HOUR)];
  const unchecked = /its repeat rule is not one this server can step through, and the edited occurrence of 2027-01-03T13:00:00 has a start of its own/;

  it('refuses floating time where the rule might give one that start', async () => {
    for (const [rule, clock] of [
      ['FREQ=DAILY;BYHOUR=13,16', '20270101T130000'], // The series' own first start.
      ['FREQ=HOURLY ;INTERVAL=5', '20270114T080000'], ['freq=hourly;interval=5', '20270114T080000'],
      ['FREQ=MINUTELY;INTERVAL=5', '20270114T082500'], ['FREQ=SECONDLY;INTERVAL=5', '20270114T082505'],
      ['FREQ=DAILY;BYMINUTE=0,30', '20270114T133000'], ['FREQ=DAILY;BYSECOND=0,30', '20270114T130030'],
    ]) assert.match(await refusal(stored(rule, utc('DTSTART', clock)), ALL), unchecked, rule);
  });

  it('takes floating time where the start is at a minute or second the rule cannot give', async () => {
    for (const [rule, clock] of [['FREQ=MINUTELY;INTERVAL=5', '20270114T082505'], ['FREQ=DAILY;BYMINUTE=0,30', '20270114T131500'], ['FREQ=DAILY;BYSECOND=0,30', '20270114T130015']]) {
      assert.equal((await change(stored(rule, utc('DTSTART', clock)), ALL)).times[1][1], `DTSTART:${clock}Z`, rule);
    }
  });

  it('refuses it beside a new clock whatever that start is', async () => {
    assert.match(await refusal(stored('FREQ=MONTHLY;BYMONTHDAY=1,3', at('DTSTART', '20270103T150000')), { ...ALL, start: '2027-01-01T14:00:00', end: '2027-01-01T15:00:00' }), unchecked);
  });

  it('refuses it where the start cannot be placed, also from UTC', async () => {
    for (const line of [at, utc]) {
      assert.match(await refusal([series('FREQ=WEEKLY', line('DTSTART', '20270107T130000'), HOUR), own(line('RECURRENCE-ID', '20270121T130000'), probe('DTSTART', '20270121T150000'), HOUR)], ALL),
        /the start of the edited occurrence of [\dT:-]+ cannot be placed among the series' occurrences/);
    }
  });
});

describe('how many starts are shared, as a listing shows them', () => {
  const sharedBy = async (blocks: string[][], fields: UpdateEventFields) => (await change(blocks, { series: true, ...fields })).result.series?.sharedStarts;

  it('is told of a series put on floating time', async () => {
    const both = ['20270121', '20270128'].map(date => own(at('RECURRENCE-ID', `${date}T130000`), at('DTSTART', '20270122T150000'), HOUR));
    assert.equal(await sharedBy([series('FREQ=WEEKLY', at('DTSTART', '20270107T130000'), HOUR), ...both], FLOATING), 1);
  });

  it('counts the two passes of a repeated hour as two starts, or one for a series with no zone', async () => {
    // Sydney shows 2:30 twice on 4 April 2027: at 15:30 and at 16:30 UTC on the 3rd.
    const [first, second] = ['20270403T153000', '20270403T163000'].map(clock => utc('DTSTART', clock));
    const inUtc = series('FREQ=DAILY', utc('DTSTART', '20270330T163000'), HOUR);
    const from = (date: string, start: string) => own(utc('RECURRENCE-ID', `${date}T163000`), start, HOUR);
    const rule = { recurrenceRule: { frequency: 'daily', count: 30 } } as const;
    assert.equal(await sharedBy([inUtc, from('20270405', second), from('20270406', first), from('20270407', first)], rule), 2);

    const floating = series('FREQ=DAILY', 'DTSTART:20270330T023000', HOUR);
    const named = (date: string, start: string) => own(`RECURRENCE-ID:${date}T023000`, start, HOUR);
    assert.equal(await sharedBy([floating, named('20270405', second), named('20270406', first)], rule), 1);
  });

  it('counts a date and midnight of it as one', async () => {
    const days = series('FREQ=DAILY', day('DTSTART', '20270107'), 'DURATION:P1D');
    const edited = [own(day('RECURRENCE-ID', '20270120'), day('DTSTART', '20270114'), 'DURATION:P1D'), own(day('RECURRENCE-ID', '20270121'), 'DTSTART:20270114T000000', HOUR)];
    assert.equal(await sharedBy([days, ...edited], { recurrenceRule: { frequency: 'daily', count: 30 } }), 1);
  });
});

describe('an edited occurrence of a series that starts in no zone and ends in one', () => {
  const mixed = (rule = 'FREQ=WEEKLY') => series(rule, 'DTSTART:20270107T130000', at('DTEND', '20270107T140000'));
  const ending = (end: string) => own('RECURRENCE-ID:20270121T130000', 'DTSTART:20270121T130000', end);
  const longer = ending(at('DTEND', '20270121T150000'));

  it('keeps the zone of its end in a call that does not take the series\' off', async () => {
    assert.deepEqual((await change([mixed(), longer], { series: true, title: 'New' })).times[1], ['RECURRENCE-ID:20270121T130000', 'DTSTART:20270121T130000', at('DTEND', '20270121T150000')]);
    // With times, such an occurrence is refused rather than put on a length.
    assert.match(await refusal([mixed(), longer], { series: true, start: '2027-01-07T13:00:00', end: '2027-01-07T14:00:00' }), /An edited occurrence of this event starts in no time zone and ends in "Australia\/Sydney"/);
  });

  it('keeps its own length when it alone goes on floating time', async () => {
    const { times } = await change([mixed(), longer], { occurrence: '2027-01-21T13:00:00', ...FLOATING }, ['20270107T130000', '20270114T130000', '20270121T130000', '20270128T130000']);
    assert.deepEqual(times[1], ['RECURRENCE-ID:20270121T130000', 'DTSTART:20270121T130000', 'DURATION:PT2H']);
  });

  it('refuses the change where its end cannot be read', async () => {
    assert.match(await refusal([mixed(), ending(at('DTEND', '20270230T140000'))], ALL),
      /the stored end of the edited occurrence of 2027-01-21T13:00:00 cannot be read\. Change that occurrence first, passing both start and end/);
  });

  it('is not taken for one as long as the series where its end is malformed', async () => {
    for (const end of ['DTEND;VALUE=DATE:20270121T140000', 'DTEND:20270121TZ140000']) {
      const { times, result } = await change([mixed(), ending(end)], { ...ALL, start: '2027-01-07T13:00:00', end: '2027-01-07T15:00:00' });
      assert.deepEqual(times[1], ['RECURRENCE-ID:20270121T130000', 'DTSTART:20270121T130000', end]);
      assert.deepEqual(result.series?.length, { before: '1 hour', after: '2 hours', keepOwn: 1 });
    }
  });

  it('is as long by its clocks where the series ends in UTC', async () => {
    const { times, result } = await change([series('FREQ=WEEKLY', 'DTSTART:20270107T130000', 'DTEND:20270107T140000Z'), ending(HOUR)], { ...ALL, start: '2027-01-07T13:00:00', end: '2027-01-07T15:00:00' });
    assert.equal(times[1][2], 'DURATION:PT2H');
    assert.deepEqual(result.series?.length, { before: '1 hour', after: '2 hours' });
  });
});

describe('a series that starts and ends in two named zones', () => {
  const across = series('FREQ=WEEKLY', at('DTSTART', '20270107T130000'), tokyo('DTEND', '20270107T140000'));

  it('has its start\'s zone told alone when it goes on floating time', async () => {
    const { result, text } = await change([across], ALL);
    assert.equal(result.series?.endZone, undefined);
    assert.doesNotMatch(text, /end was stored in time zone/);
  });

  it('is refused it where an edited occurrence is stored so too', async () => {
    const edited = own(at('RECURRENCE-ID', '20270121T130000'), at('DTSTART', '20270121T150000'), tokyo('DTEND', '20270121T160000'));
    assert.match(await refusal([across, edited], ALL), /Put the end of the occurrence of 2027-01-21T13:00:00 in its start's time zone first/);
  });
});

describe('a change to other than floating time', () => {
  it('takes along, in its own zone, an occurrence in another zone at the digits of a name at the later clock of a skipped hour', async () => {
    // Sydney's clocks go from 2:00 to 3:00 on 3 October 2027.
    const nights = series('FREQ=DAILY', at('DTSTART', '20271001T023000'), HOUR);
    const edited = own(at('RECURRENCE-ID', '20271003T033000'), tokyo('DTSTART', '20271003T033000'), tokyo('DTEND', '20271003T043000'));
    const { times, result } = await change([nights, edited], { series: true, start: '2027-10-01T05:00:00', end: '2027-10-01T06:00:00' });
    assert.deepEqual(times[1], [at('RECURRENCE-ID', '20271003T050000'), tokyo('DTSTART', '20271003T060000'), HOUR]);
    // 6:00 in Tokyo is 8:00 in Sydney.
    assert.deepEqual(result.series?.tookAlong, [{ of: '2027-10-03T03:30:00', start: '2027-10-03T08:00:00' }]);
  });

  describe('of a series with an occurrence at 3:30 in another form, on a day its 2:30 is skipped', () => {
    const nights = series('FREQ=DAILY', at('DTSTART', '20271001T023000'), HOUR);
    const newYork = inZone('America/New_York');
    const [late, own230] = ['20271003T033000', '20271003T023000'];
    const at5 = { start: '2027-10-01T05:00:00', end: '2027-10-01T06:00:00' };
    const unmoved = { start: '2027-10-01T02:30:00', end: '2027-10-01T03:30:00' };
    const cases: Array<[string, typeof tokyo, string, UpdateEventFields, string, string]> = [
      ['moves one with no zone with the clock', plain, late, at5, at('RECURRENCE-ID', '20271003T050000'), plain('DTSTART', '20271003T060000')],
      ['moves one in UTC with the clock', utc, late, at5, at('RECURRENCE-ID', '20271003T050000'), utc('DTSTART', '20271003T060000')],
      ['leaves one in Tokyo named at 2:30 when the clock moves', tokyo, own230, at5, at('RECURRENCE-ID', '20271003T050000'), tokyo('DTSTART', late)],
      ['moves one in Tokyo with the date', tokyo, late, { start: '2027-10-02T02:30:00', end: '2027-10-02T03:30:00', moveSeriesTo: true }, at('RECURRENCE-ID', '20271004T023000'), tokyo('DTSTART', '20271004T033000')],
      ['moves one in Tokyo, which stays there, with the clock and to another zone', tokyo, late, { ...at5, timeZone: 'America/New_York' }, newYork('RECURRENCE-ID', '20271003T050000'), tokyo('DTSTART', '20271003T060000')],
      ['leaves one in Tokyo when only the zone changes', tokyo, late, { ...unmoved, timeZone: 'America/New_York' }, newYork('RECURRENCE-ID', own230), tokyo('DTSTART', late)],
      ['leaves one in Tokyo when the series only goes on floating time', tokyo, late, FLOATING, plain('RECURRENCE-ID', own230), tokyo('DTSTART', late)],
    ];
    for (const [what, form, name, fields, nameAfter, startAfter] of cases) {
      it(what, async () => {
        const { times } = await change([nights, own(at('RECURRENCE-ID', name), form('DTSTART', late), HOUR)], { series: true, ...fields });
        assert.deepEqual(times[1], [nameAfter, startAfter, HOUR]);
      });
    }

    it('refuses to move one that ends in another zone than it starts in', async () => {
      const starts: Array<[string, string]> = [[tokyo('DTSTART', late), 'time zone "Asia/Tokyo"'], [utc('DTSTART', late), 'time zone "UTC"'], [plain('DTSTART', late), 'no time zone']];
      for (const [start, zone] of starts) {
        const message = await refusal([nights, own(at('RECURRENCE-ID', late), start, at('DTEND', '20271003T163000'))], { series: true, ...at5 });
        assert.ok(message.includes(`An edited occurrence of this event starts in ${zone} and ends in "Australia/Sydney", `), message);
      }
    });

    it('names one whose start is in a zone that cannot be resolved, and says what to do first', async () => {
      const wanted = 'the start of the edited occurrence of 2027-10-03T03:30:00 is stored in a form that cannot be moved with the series. Give it another start in Fastmail first. Nothing was changed.';
      const message = await refusal([nights, own(at('RECURRENCE-ID', late), probe('DTSTART', late), HOUR)], { series: true, ...at5 });
      assert.ok(message.endsWith(wanted), message);
    });

    it('names one in such a zone at the series\' own clock too', async () => {
      const wanted = 'the start of the edited occurrence of 2027-10-05T02:30:00 is stored in a form that cannot be moved with the series. Give it another start in Fastmail first. Nothing was changed.';
      const message = await refusal([nights, own(at('RECURRENCE-ID', '20271005T023000'), probe('DTSTART', '20271005T023000'), HOUR)], { series: true, ...at5 });
      assert.ok(message.endsWith(wanted), message);
    });

    it('does not advise another start for one whose name cannot be moved either', async () => {
      // A day on, both would be in the year 10000.
      const last = own(at('RECURRENCE-ID', '99991231T023000'), at('DTSTART', '99991231T023000'), HOUR);
      const message = await refusal([nights, last], { series: true, start: '2027-10-02T02:30:00', moveSeriesTo: true });
      assert.match(message, /: a deleted or edited occurrence of it is stored in a form that cannot be moved with the series\. Nothing was changed\.$/);
    });

    it('moves one in Tokyo with it and every later one, and says so', async () => {
      const weekly = series('FREQ=WEEKLY', at('DTSTART', '20270919T023000'), HOUR);
      const starts = ['20270919T023000', '20270926T023000', late, '20271010T023000'];
      const { sent, result } = await change([weekly, own(at('RECURRENCE-ID', late), tokyo('DTSTART', late), HOUR)],
        { fromOccurrence: '2027-09-26T02:30:00', start: '2027-09-26T05:00:00', end: '2027-09-26T06:00:00' }, starts);
      const edited = sent.find(block => property(block, 'RECURRENCE-ID') !== undefined)!;
      assert.deepEqual([property(edited, 'RECURRENCE-ID'), property(edited, 'DTSTART')], [at('RECURRENCE-ID', '20271003T050000'), tokyo('DTSTART', '20271003T060000')]);
      assert.deepEqual(result.series?.tookAlong, [{ of: '2027-10-03T03:30:00', start: '2027-10-03T08:00:00' }]);
    });
  });

  it('does not say an occurrence moved with a series that becomes all-day', async () => {
    const { result } = await change([series('FREQ=WEEKLY', at('DTSTART', '20270107T130000'), HOUR), own(at('RECURRENCE-ID', '20270121T130000'), tokyo('DTSTART', '20270121T150000'), HOUR)], { series: true, start: '2027-01-07' });
    assert.equal(result.series?.tookAlong, undefined);
    assert.equal(result.series?.switched?.edited?.length, 1);
  });

  it('names no zone in refusing another date for a series that has none', async () => {
    const message = await refusal([series('FREQ=WEEKLY', 'DTSTART:20270107T130000', HOUR)], { series: true, start: '2027-01-14T13:00:00' });
    assert.match(message, /its first occurrence starts at 2027-01-07T13:00:00, and the start passed is on another date\. start and end are the first occurrence's own times/);
  });

  it('tells once of the occurrence a series was split at, which moved in a zone of its own', async () => {
    const starts = ['07', '14', '21', '28'].map(date => `202701${date}T130000`);
    const edited = own(at('RECURRENCE-ID', '20270121T130000'), tokyo('DTSTART', '20270121T130000'), HOUR);
    const { result } = await change([series('FREQ=WEEKLY', at('DTSTART', starts[0]), HOUR), edited], { fromOccurrence: '2027-01-21T13:00:00', start: '2027-01-21T14:00:00' }, starts);
    assert.equal(result.split?.keeps?.now?.start, '2027-01-21T16:00:00');
    assert.equal(result.series?.tookAlong, undefined);
  });
});

describe('part of a series, put on floating time from one whose end is in the second pass of a repeated hour', () => {
  it('has the length before told by the clocks stored', async () => {
    // At 16:30 UTC on 3 April 2027 Sydney shows 2:30 for the second time, so that end is worked out as a length of three and a half hours.
    const starts = ['20260704', '20270403', '20270410'].map(date => `${date}T130000`);
    const nights = series('FREQ=WEEKLY', 'DTSTART:20260704T130000', at('DTEND', '20260705T023000'));
    const { result } = await change([nights], { fromOccurrence: '2027-04-03T13:00:00', ...FLOATING, start: '2027-04-03T13:00:00', end: '2027-04-03T16:30:00' }, starts);
    assert.deepEqual(result.series?.length, { before: '13 hours 30 minutes', after: '3 hours 30 minutes' });
  });
});
