// Changing and removing a whole repeating event's repeat rule, and giving a rule to an event that has
// none (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { updateCalendarEventContent } from './caldav-write-text.js';
import type { CalendarRecurrenceRule } from './caldav-types.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import {
  accepted, ALARM, at, BOUNDED, change, changeAll, changed, definitionOf, EDITED, FOLLOWER, GUEST,
  inserted, LOGIN, makeServer, OURS, OWN, record, refuses, refusesAll, renumbered, SERIES, SINGLE,
  sorted, swapped, SYDNEY, title, UID, vevent,
} from './testing/caldav-whole-series-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

describe('update_calendar_event series: the repeat rule', () => {
  it('a new rule keeps the exclusions and edited occurrences as stored', async () => {
    const { blocks, data } = await changeAll(EDITED, { recurrenceRule: { frequency: 'weekly', interval: 2 } });
    assert.deepEqual(sorted(blocks), sorted([changed(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;INTERVAL=2' }), renumbered(FOLLOWER), renumbered(OWN)]));
    assert.equal(definitionOf(data), definitionOf(EDITED));
  });

  it('the rule a read shows, passed back, is no new rule, however it is stored', async () => {
    const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
    const tuesdays = (rule: string) => vevent(at('DTSTART', '20270105T090000'), 'DURATION:PT1H', `RRULE:${rule}`, 'SUMMARY:Planning', 'SEQUENCE:3');
    const allDay = vevent(day('DTSTART', '20270107'), 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;UNTIL=20270318T115959Z', 'SUMMARY:Planning', 'SEQUENCE:3');
    const onTuesday = (start: string) => vevent(at('RECURRENCE-ID', '20270112T090000'), start, 'DURATION:PT1H', 'SEQUENCE:3');
    const shared = onTuesday(at('DTSTART', '20270119T090000'));
    const cases: Array<[string[][], CalendarRecurrenceRule]> = [
      [[tuesdays('FREQ=WEEKLY;BYDAY=TU'), shared], { frequency: 'weekly', byDay: ['tuesday'] }],
      [[tuesdays('FREQ=WEEKLY;BYDAY=TU'), shared], { frequency: 'weekly', interval: 1 }],
      [[tuesdays('FREQ=WEEKLY;BYDAY=TU;UNTIL=20270302T080000Z'), shared], { frequency: 'weekly', byDay: ['tuesday'], until: '2027-03-02T19:00:00' }],
      [[tuesdays('FREQ=WEEKLY;BYDAY=TU'), onTuesday('DTSTART;TZID=AUS Eastern Standard Time:20270114T090000')], { frequency: 'weekly', byDay: ['tuesday'] }],
      [[allDay], { frequency: 'weekly', until: '2027-03-18' }],
      [[tuesdays('FREQ=DAILY;BYHOUR=9,15')], { frequency: 'daily', byHour: [9, 15] }],
    ];
    for (const [blocks, rule] of cases) {
      const stored = record(blocks);
      const shown = (await accepted(makeServer(stored).client.getCalendarEventById(UID))).event.recurrenceRule;
      if (rule.interval === undefined) assert.deepEqual(shown, rule);
      const { client, puts } = makeServer(stored);
      assert.deepEqual((await accepted(client.updateCalendarEvent(UID, { series: true, recurrenceRule: rule }))).unchanged, { of: 'series' }, JSON.stringify(rule));
      assert.equal(puts.length, 0);
      const titled = await changeAll(stored, { title, recurrenceRule: rule });
      assert.deepEqual(titled.blocks[0].filter(line => line.startsWith('RRULE')), blocks[0].filter(line => line.startsWith('RRULE')));
      assert.ok(titled.blocks[0].includes('SUMMARY:New'));
    }
    // An end that takes in the rest of its day is another rule.
    const longer = await changeAll(record([tuesdays('FREQ=WEEKLY;BYDAY=TU;UNTIL=20270302T080000Z')]), { recurrenceRule: { frequency: 'weekly', until: '2027-03-02' } });
    assert.ok(longer.blocks[0].includes('RRULE:FREQ=WEEKLY;UNTIL=20270302T125959Z'));
  });

  it('in a zone this server cannot resolve is kept or taken off, whatever form its end has, and a move names the zone', async () => {
    for (const zone of ['AUS Eastern Standard Time', 'Made/Up']) {
      for (const ending of ['COUNT=9', 'UNTIL=20270302T120000Z', 'UNTIL=20270302T120000', 'UNTIL=20270302']) {
        const rule = `RRULE:FREQ=DAILY;${ending}`;
        const stored = record([vevent(`DTSTART;TZID=${zone}:20270222T010000`, 'DURATION:PT1H', rule, 'SUMMARY:Planning', 'SEQUENCE:3', ...ALARM)], []);
        const shown = (await accepted(makeServer(stored).client.getCalendarEventById(UID))).event.recurrenceRule!;
        for (const fields of [{ title }, { reminders: [], replaceReminders: true }, { title, recurrenceRule: shown }]) {
          const { blocks } = await changeAll(stored, fields);
          assert.ok(blocks[0].includes(rule), `${zone} ${ending}`);
          await accepted(makeServer(stored).client.planCalendarUpdate(UID, { series: true, ...fields }));
        }
        const { client, puts } = makeServer(stored);
        assert.deepEqual((await accepted(client.updateCalendarEvent(UID, { series: true, recurrenceRule: shown }))).unchanged, { of: 'series' });
        assert.equal(puts.length, 0);
        const { blocks } = await changeAll(stored, { clearFields: ['recurrenceRule'] });
        assert.ok(!blocks[0].some(line => line.startsWith('RRULE')));
        const cannot = new RegExp(`its times are in time zone "${zone}", which this server cannot resolve\\. Nothing was changed\\.$`);
        const both = { start: '2027-02-22T05:00:00', end: '2027-02-22T06:00:00' };
        for (const fields of [{ start: both.start }, { start: '2027-02-24T01:00:00', moveSeriesTo: true }, { ...both, timeZone: 'Asia/Tokyo' }]) await refusesAll(stored, fields, cannot);
      }
    }
  });

  it('is in the plan only where it is a new one, so that the prompt describes no rule the call leaves alone', async () => {
    const planned = async (rule: string, recurrenceRule: CalendarRecurrenceRule) => {
      const stored = record([vevent(at('DTSTART', '20270121T090000'), 'DURATION:PT1H', `RRULE:${rule}`, 'SUMMARY:Planning', 'SEQUENCE:3')]);
      return (await accepted(makeServer(stored).client.planCalendarUpdate(UID, { series: true, title, recurrenceRule }))).repeats;
    };
    assert.equal(await planned('FREQ=DAILY;BYHOUR=9,15', { frequency: 'daily', byHour: [9, 15] }), undefined);
    assert.equal(await planned('FREQ=MONTHLY;BYDAY=TH;BYSETPOS=3', { frequency: 'monthly', byDay: ['thursday'], bySetPosition: [3] }), undefined);
    assert.equal(await planned('FREQ=MONTHLY;BYMONTHDAY=21,25', { frequency: 'monthly', byMonthDay: [21, 25] }), undefined);
    assert.equal(await planned('FREQ=YEARLY;BYMONTH=1,7', { frequency: 'yearly', byMonth: ['january', 'july'] }), undefined);
    assert.equal(await planned('FREQ=WEEKLY;BYDAY=TH', { frequency: 'weekly' }), undefined);
    assert.equal((await planned('FREQ=DAILY;BYHOUR=9,15', { frequency: 'daily' }))?.rule.frequency, 'daily');
  });

  it('a stored end with no Z is on the series\' own clock when a passed one is compared with it', async () => {
    const NEW_YORK = 'America/New_York';
    for (const [configured, zone, otherZ, otherOffset, ownZ] of [
      [SYDNEY, NEW_YORK, '2027-03-02T01:00:00Z', '2027-03-02T12:00:00+11:00', '2027-03-02T17:00:00Z'],
      [NEW_YORK, SYDNEY, '2027-03-02T17:00:00Z', '2027-03-02T12:00:00-05:00', '2027-03-02T01:00:00Z'],
    ]) {
      setDefaultTimezone(configured);
      try {
        const stored = record([vevent(`DTSTART;TZID=${zone}:20270225T090000`, 'DURATION:PT1H', 'RRULE:FREQ=DAILY;UNTIL=20270302T120000', 'SUMMARY:Planning', 'SEQUENCE:3')], []);
        for (const until of [otherZ, otherOffset]) {
          const { blocks } = await changeAll(stored, { recurrenceRule: { frequency: 'daily', until } });
          assert.ok(blocks[0].includes(`RRULE:FREQ=DAILY;UNTIL=${otherZ.replace(/[-:]/g, '')}`), `${zone} ${until}: ${blocks[0].join('\n')}`);
        }
        // The value a read shows, alone or beside a part spelled out, and the moment it is.
        const { event } = await accepted(makeServer(stored).client.getCalendarEventById(UID));
        assert.deepEqual(event.recurrenceRule, { frequency: 'daily', until: '2027-03-02T12:00:00' });
        for (const rule of [event.recurrenceRule!, { ...event.recurrenceRule!, interval: 1 }, { frequency: 'daily', until: ownZ }]) {
          const { client, puts } = makeServer(stored);
          assert.deepEqual((await accepted(client.updateCalendarEvent(UID, { series: true, recurrenceRule: rule }))).unchanged, { of: 'series' }, `${zone} ${rule.until}`);
          assert.equal(puts.length, 0);
        }
      } finally {
        setDefaultTimezone(SYDNEY);
      }
    }
  });

  it('a passed end with the digits of a stored one is a new end where it is another moment', async () => {
    const NEW_YORK = 'America/New_York';
    const weekly = (start: string, end: string) => record([vevent(start, 'DURATION:PT1H', `RRULE:FREQ=WEEKLY;UNTIL=${end}`, 'SUMMARY:Planning', 'SEQUENCE:3')], []);
    const newYork = `DTSTART;TZID=${NEW_YORK}:20270121T090000`;
    const asked = (until: string) => ({ recurrenceRule: { frequency: 'weekly', until } });
    for (const configured of [SYDNEY, NEW_YORK]) {
      setDefaultTimezone(configured);
      try {
        const stored = weekly(newYork, '20270318T093000');
        const { blocks } = await changeAll(stored, asked('2027-03-18T09:30:00Z'));
        assert.ok(blocks[0].includes('RRULE:FREQ=WEEKLY;UNTIL=20270318T093000Z'), blocks[0].join('\n'));
        const plan = await accepted(makeServer(stored).client.planCalendarUpdate(UID, { series: true, ...asked('2027-03-18T09:30:00Z') }));
        assert.equal(plan.unchanged, undefined);
        assert.deepEqual([plan.repeats?.rule.until, plan.repeats?.untilZone], ['2027-03-18T05:30:00', NEW_YORK]);
      } finally {
        setDefaultTimezone(SYDNEY);
      }
    }
    // The same moment, and either form of a floating series' end, is the end it has.
    for (const [stored, until] of [
      [weekly(newYork, '20270318T093000'), '2027-03-18T13:30:00Z'],
      [weekly(newYork, '20270318T133000Z'), '2027-03-18T13:30:00Z'],

      [weekly('DTSTART:20270121T090000', '20270318T093000Z'), '2027-03-18T09:30:00'],
    ]) {
      const plan = await accepted(makeServer(stored).client.planCalendarUpdate(UID, { series: true, ...asked(until) }));
      assert.deepEqual([plan.unchanged, plan.repeats], [{ of: 'series' }, undefined], `${until} ${stored}`);
    }
  });

  it('a write is confirmed where the server stores the new end in another form of the same moment', async () => {
    const newYork = ['DTSTART;TZID=America/New_York:20270121T090000', '2027-03-18T13:30:00Z'];
    const floating = ['DTSTART:20270121T090000', '2027-03-18T13:30:00'];
    for (const [[start, until], to, confirmed] of [
      [newYork, 'UNTIL=20270318T093000', true],
      [newYork, 'UNTIL=20270318T133000', false],
      [floating, 'UNTIL=20270318T133000', true],
      [floating, 'UNTIL=20270318T133000Z', true],
      [floating, 'UNTIL=20270318T093000', false],
    ] as const) {
      const stored = record([vevent(start, 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3')], []);
      const { client } = makeServer(stored, undefined, (land, sent) => {
        assert.match(sent!, /UNTIL=20270318T133000Z?\r/);
        land(sent!.replace(/UNTIL=20270318T133000Z?/, to));
        return { status: 204 };
      });
      const result = await accepted(client.updateCalendarEvent(UID, { series: true, recurrenceRule: { frequency: 'weekly', until } }));
      assert.equal(result.unconfirmed === undefined, confirmed, `${start} ${to}`);
    }
  });

  it('is checked and written against the start this call leaves, whose own end-of-day form it takes', async () => {
    const { blocks } = await changeAll(record([SERIES]), { start: '2027-01-08T09:00:00', moveSeriesTo: true, recurrenceRule: '{"frequency":"weekly","count":5}' });
    assert.ok(blocks[0].includes('RRULE:FREQ=WEEKLY;COUNT=5'));
    const ended = await changeAll(record([SERIES]), { recurrenceRule: { frequency: 'weekly', until: '2027-02-28' }, start: '2027-01-07T11:00:00' });
    assert.ok(ended.blocks[0].includes('RRULE:FREQ=WEEKLY;UNTIL=20270228T125959Z'));
    await refusesAll(EDITED, { recurrenceRule: { frequency: 'weekly', byDay: ['friday'] } }, /recurrenceRule\.byDay must include the weekday of the start/);
    await refusesAll(EDITED, { recurrenceRule: { frequency: 'yearly', count: 200 } }, /runs for more than 36600 days/);
  });

  it('a bounded definition is made again to reach the new rule\'s last occurrence', async () => {
    const { data } = await changeAll(record([swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;COUNT=4' })], BOUNDED), { recurrenceRule: { frequency: 'weekly', count: 10 } });
    assert.match(definitionOf(data), /^TZUNTIL:20270310T230000Z\r$/m);
  });

  it('taken off, leaves one event at the first start and returns the record', async () => {
    const { blocks, data, result } = await changeAll(EDITED, { clearFields: ['recurrenceRule'] });
    assert.deepEqual(sorted(blocks), sorted([changed(SERIES, { RRULE: undefined, EXDATE: undefined })]));
    assert.match(definitionOf(data), /^TZUNTIL:20270106T230000Z\r$/m);
    assert.deepEqual(result.stoppedRepeating, { start: '2027-01-07T09:00:00', dropped: { exclusions: 1, edited: 2 }, previousICalendar: `${EDITED}\r\n` });
    const content = updateCalendarEventContent(result, ' NOTE');
    assert.equal(content[0].text, `Calendar event updated. Event ID: "${UID}". One event is left, starting 2027-01-07T09:00:00. Dropped with the repeat rule: 2 edited occurrences and 1 exclusion for deleted occurrences. NOTE`);
    const unread = await changeAll(record([swapped(SERIES, { DTSTART: at('DTSTART', '20271307T090000') })]), { clearFields: ['recurrenceRule'] });
    assert.match(updateCalendarEventContent(unread.result, '')[0].text, / One event is left, with a start that cannot be read\. Dropped with the repeat rule: /);
    assert.deepEqual(JSON.parse(content[1].text), { previousICalendar: `${EDITED}\r\n` });
    const twice = swapped(SERIES, { EXDATE: at('EXDATE', '20270121T090000,20270304T090000') });
    const counts = await changeAll(record([inserted(twice, 'EXDATE:20270120T220000Z')]), { clearFields: ['recurrenceRule'] });
    assert.deepEqual(counts.result.stoppedRepeating?.dropped, { exclusions: 2, edited: 0 }, 'one occurrence excluded twice is one');
    const bare = await changeAll(record([swapped(SERIES, { EXDATE: undefined })]), { clearFields: ['recurrenceRule'], title });
    assert.ok(bare.blocks[0].includes('SUMMARY:New'));
    assert.match(updateCalendarEventContent(bare.result, '')[0].text, /Dropped with the repeat rule: no edited or deleted occurrences\.$/);
  });

  it('taken off leaves the series\' own first occurrence, though it was deleted or edited, and says so', async () => {
    const clearFields = ['recurrenceRule'];
    const left = sorted([changed(SERIES, { RRULE: undefined, EXDATE: undefined })]);
    const first = at('RECURRENCE-ID', '20270107T090000');
    const cases: Array<[string[][], 'deleted' | 'edited' | 'unknown' | undefined, RegExp]> = [
      [[swapped(SERIES, { EXDATE: 'EXDATE:20270121T220000Z,20270106T220000Z' })], 'deleted', / It is the series' original first occurrence, which had been deleted on its own\.$/],
      [[SERIES, swapped(OWN, { RECURRENCE: first, DTSTART: at('DTSTART', '20270107T140000') })], 'edited', / It is the series' original first occurrence, not the edited one that stood in its place\.$/],
      [[swapped(SERIES, { EXDATE: 'EXDATE;TZID=Nowhere/Land:20270121T090000' })], 'unknown', / An exclusion or edited occurrence was stored in a form that cannot be read, so whether the first occurrence had been deleted or edited is not known\.$/],
      [[SERIES, swapped(OWN, { RECURRENCE: 'RECURRENCE-ID;TZID=Nowhere/Land:20270211T090000' })], 'unknown', / is not known\.$/],
      [[swapped(SERIES, { EXDATE: `EXDATE;TZID=Nowhere/Land:20270121T090000\r\n${at('EXDATE', '20270107T090000')}` })], 'deleted', / which had been deleted on its own\.$/],
      [[SERIES, OWN], undefined, /Dropped with the repeat rule: 1 edited occurrence and 1 exclusion for deleted occurrences\.$/],
    ];
    for (const [blocks, firstWas, said] of cases) {
      const written = await changeAll(record(blocks), { clearFields });
      assert.deepEqual(sorted(written.blocks), left);
      assert.equal(written.result.stoppedRepeating?.dropped.firstWas, firstWas);
      assert.equal(written.result.stoppedRepeating?.previousICalendar, `${record(blocks)}\r\n`);
      assert.match(updateCalendarEventContent(written.result, '')[0].text, said);
      assert.equal((await accepted(makeServer(record(blocks)).client.planCalendarUpdate(UID, { series: true, clearFields }))).series?.dropped?.firstWas, firstWas);
    }
  });

  it('beside a repeat taken off, new reminders are said to end the defaults of the one event left', async () => {
    const { result } = await changeAll(record([inserted(SERIES, 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE')]), { clearFields: ['recurrenceRule'], reminders: [], replaceReminders: true });
    assert.match(updateCalendarEventContent(result, '')[0].text, / The event no longer follows its calendar's default reminders: /);
  });

  it('beside a repeat taken off, an end in the second pass of a repeated hour is refused with a clock start, as on any single event', async () => {
    // Sydney has 02:00 to 03:00 twice on 4 April 2027.
    const times = { start: '2027-04-04T01:30:00', end: '2027-04-04T02:30:00+10:00' };
    const single = makeServer(record([SINGLE]));
    const refusal = await single.client.updateCalendarEvent(UID, times).then(() => 'accepted', (err: Error) => err.message);
    assert.match(refusal, /second pass|repeat/);
    await assert.rejects(() => makeServer(EDITED).client.updateCalendarEvent(UID, { series: true, clearFields: ['recurrenceRule'], ...times }), { message: refusal });
  });

  it('beside a repeat taken off, a change is made as on an event that does not repeat', async () => {
    const off = async (stored: string, fields: UpdateEventFields) => {
      const { blocks, data, result } = await changeAll(stored, { clearFields: ['recurrenceRule'], ...fields });
      assert.equal(blocks.length, 1);
      return { block: blocks[0], data, result, times: blocks[0].filter(l => /^(DTSTART|DTEND|DURATION)/.test(l)) };
    };
    const ended = record([swapped(SERIES, { DURATION: at('DTEND', '20270107T100000') }), OWN]);
    // Another date needs no moveSeriesTo, and passing it changes nothing.
    const later = { start: '2027-01-09T11:00:00', end: '2027-01-09T12:30:00' };
    for (const moveSeriesTo of [undefined, true]) {
      assert.deepEqual((await off(ended, { ...later, moveSeriesTo })).times, [at('DTSTART', '20270109T110000'), at('DTEND', '20270109T123000')]);
    }
    assert.deepEqual((await off(EDITED, { start: later.start })).times, [at('DTSTART', '20270109T110000'), 'DURATION:PT1H']);
    // Another zone, with that zone's definition.
    const tokyo = await off(ended, { ...later, timeZone: 'Asia/Tokyo' });
    assert.deepEqual(tokyo.times, ['DTSTART;TZID=Asia/Tokyo:20270109T110000', 'DTEND;TZID=Asia/Tokyo:20270109T123000']);
    assert.match(definitionOf(tokyo.data), /TZID:Asia\/Tokyo\r/);
    assert.doesNotMatch(definitionOf(tokyo.data), /TZID:Australia/);
    // Timed to all-day and back: free/busy stays.
    const allDay = await off(ended, { start: '2027-01-09', end: '2027-01-11' });
    assert.deepEqual(allDay.times, ['DTSTART;VALUE=DATE:20270109', 'DTEND;VALUE=DATE:20270111']);
    assert.ok(allDay.block.includes('TRANSP:OPAQUE'));
    const day = record([vevent('DTSTART;VALUE=DATE:20270117', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp', 'TRANSP:TRANSPARENT')], []);
    const timed = await off(day, later);
    assert.deepEqual(timed.times, [at('DTSTART', '20270109T110000'), at('DTEND', '20270109T123000')]);
    assert.ok(timed.block.includes('TRANSP:TRANSPARENT'));
    await refusesAll(ended, { clearFields: ['recurrenceRule'], start: '2027-01-09', end: '2027-01-11', reminders: [], replaceReminders: true },
      /changes the event between all-day and timed, and reminders are written differently on each/);
    // Nothing of the times is rewritten where none are passed, an end in another zone included.
    const flight = 'DTEND;TZID=Asia/Tokyo:20270107T170000';
    assert.deepEqual((await off(record([swapped(SERIES, { DURATION: flight })]), { title })).times, [at('DTSTART', '20270107T090000'), flight]);
    // A skipped start moves forward, where a series refuses one.
    assert.equal((await off(ended, { start: '2027-10-03T02:30:00', end: '2027-10-03T04:00:00' })).times[0], at('DTSTART', '20271003T033000'));
  });

  it('is still not taken off a series this server cannot change as a whole', async () => {
    const clearFields = ['recurrenceRule'];
    for (const [stored, why] of [
      [record([inserted(SERIES, at('RDATE', '20270110T090000'))]), /it lists extra occurrence dates/],
      [record([inserted(SERIES, 'EXRULE:FREQ=MONTHLY')]), /exclu/],
      [record([SERIES, swapped(OWN, { 'RECURRENCE-ID': `RECURRENCE-ID;RANGE=THISANDFUTURE;TZID=${SYDNEY}:20270211T090000` })]), /every later/],
      [record([inserted(SERIES, 'ORGANIZER:mailto:boss@example.com', GUEST)]), /someone else organises it/], [record([swapped(SERIES, { SEQUENCE: 'SEQUENCE:x' })]), /revision number/],
    ] as Array<[string, RegExp]>) await refusesAll(stored, { clearFields }, why);
  });

  it('is refused both set and cleared, cleared on an event that has none, or passed for one occurrence', async () => {
    const recurrenceRule = { frequency: 'daily' };
    const clearFields = ['recurrenceRule'];
    await refusesAll(EDITED, { recurrenceRule, clearFields }, /cannot both set and clear recurrenceRule/);
    await refuses(record([SINGLE]), { clearFields }, /^"Once" is not a repeating event, so it has no recurrenceRule to clear\./);
    const occurrence = '2027-01-28T09:00:00';
    for (const fields of [{ recurrenceRule }, { clearFields }]) await refuses(EDITED, { occurrence, ...fields }, /^recurrenceRule cannot be passed with occurrence/);
    await refuses(EDITED, { recurrenceRule }, /so the call must say which part of it is changed/);
  });
});

describe('update_calendar_event: making an event repeat', () => {
  const recurrenceRule = { frequency: 'weekly', count: 5 };

  it('sends the default-reminders header only on a write to a stored series', async () => {
    const { client, puts } = makeServer(record([inserted(SINGLE, 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE')]));
    await accepted(client.updateCalendarEvent(UID, { recurrenceRule, reminders: [{ amount: 1, unit: 'hours' }] }));
    assert.equal(puts[0].headers?.['X-Cyrus-rewrite-usedefaultalerts'], undefined);
    assert.ok((puts[0].calendarObject.data as string).includes('X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE'), 'the server ends them itself there');
    const single = makeServer(record([SINGLE]));
    await accepted(single.client.updateCalendarEvent(UID, { title }));
    assert.equal(single.puts[0].headers?.['X-Cyrus-rewrite-usedefaultalerts'], undefined);
  });

  it('adds the rule, raises the number and covers the last occurrence, with no scope', async () => {
    const { blocks, data, result } = await change(record([SINGLE], BOUNDED), { recurrenceRule });
    assert.deepEqual(sorted(blocks), sorted([changed(SINGLE, { DTEND: 'DURATION:PT1H' }, 'RRULE:FREQ=WEEKLY;COUNT=5')]));
    assert.match(definitionOf(data), /^TZUNTIL:20270203T230000Z\r$/m);
    assert.equal(result.scheduling, undefined);
  });

  it('mails nobody on an event of ours, whatever notify says', async () => {
    const own = await change(record([inserted(SINGLE, OURS, `ATTENDEE:mailto:${LOGIN}`)]), { recurrenceRule, notify: true });
    assert.equal(own.result.scheduling?.notify, false);
  });

  it('drops an exclusion left over from before', async () => {
    const { blocks } = await change(record([inserted(SINGLE, at('EXDATE', '20270114T090000'))]), { recurrenceRule });
    assert.deepEqual(sorted(blocks), sorted([changed(SINGLE, { DTEND: 'DURATION:PT1H' }, 'RRULE:FREQ=WEEKLY;COUNT=5')]));
  });

  it('an all-day event, and one whose times change in the same call', async () => {
    const day = vevent('DTSTART;VALUE=DATE:20270117', 'DTEND;VALUE=DATE:20270118', 'SEQUENCE:3');
    assert.ok((await change(record([day], []), { recurrenceRule: { frequency: 'monthly', until: '2027-06-30' } })).blocks[0].includes('RRULE:FREQ=MONTHLY;UNTIL=20270630T000000Z'));
    const days = (...end: string[]) => record([vevent('DTSTART;VALUE=DATE:20270105', ...end, 'SEQUENCE:3')], []);
    const cases: Array<[string, UpdateEventFields, string]> = [
      [days('DTEND;VALUE=DATE:20270106'), {}, 'DURATION:P1D'], [days('DTEND;VALUE=DATE:20270107'), {}, 'DURATION:P2D'],
      [days('DTEND;VALUE=DATE:20270106'), { start: '2027-01-05', end: '2027-01-08' }, 'DURATION:P3D'],
      [days('DURATION:P2D'), { end: '2027-01-09' }, 'DURATION:P4D'], [days(), { end: '2027-01-07' }, 'DURATION:P2D'],
      [days('DTEND;VALUE=DATE:20270107'), { start: '2027-01-12' }, 'DURATION:P2D'],
      [record([SINGLE]), { start: '2027-01-05', end: '2027-01-06' }, 'DURATION:P1D'],
      [days('DTEND;VALUE=DATE:20270106'), { start: '2027-01-05T09:00:00', end: '2027-01-06T10:00:00' }, 'DURATION:PT25H'],
    ];
    for (const [stored, fields, length] of cases) {
      const { blocks } = await change(stored, { recurrenceRule: { frequency: 'weekly' }, ...fields });
      assert.deepEqual(blocks[0].filter(l => /^(DTEND|DURATION)/.test(l)), [length], JSON.stringify(fields));
    }
    const moved = await change(record([SINGLE]), { recurrenceRule: { frequency: 'weekly', byDay: ['friday'] }, start: '2027-01-08T09:00:00', end: '2027-01-08T10:00:00' });
    assert.ok(moved.blocks[0].includes('RRULE:FREQ=WEEKLY') && moved.blocks[0].includes(at('DTSTART', '20270108T090000')));
  });

  it('is refused for times create refuses, stored or passed', async () => {
    const utc = record([vevent('DTSTART:20270106T220000Z', 'DTEND:20270106T230000Z', 'SEQUENCE:3')], []);
    await refuses(utc, { recurrenceRule }, /^This event's times are stored in UTC[\s\S]*Pass a new start or end too, /);
    const passed = await change(utc, { recurrenceRule, start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00' });
    assert.ok(passed.blocks[0].includes(at('DTSTART', '20270107T090000')));
    const stored = (from: string, to: string) => record([vevent(at('DTSTART', from), at('DTEND', to), 'SEQUENCE:3')]);
    await refuses(stored('20271003T010000', '20271003T023000'), { recurrenceRule }, /^A repeating event cannot end at "2027-10-03T02:30:00", as this one is stored: daylight saving skips that time that day in time zone "Australia\/Sydney"\. Pass another end too\. Nothing was changed\.$/);
    // A passed end is judged itself, though it names the moment the skipped one is read as.
    const night = stored('20271002T230000', '20271003T023000');
    const kept = await change(night, { recurrenceRule, end: '2027-10-03T03:30:00' });
    assert.ok(kept.blocks[0].includes('DURATION:PT3H30M'));
    await refuses(night, { recurrenceRule, start: '2027-10-02T23:00:00' }, /^A repeating event cannot end at "2027-10-03T02:30:00", as this one is stored/);
    await refuses(record([SINGLE]), { recurrenceRule: { frequency: 'hourly' } }, /recurrenceRule\.frequency must be/);
    await refuses(record([SINGLE]), { recurrenceRule: { frequency: 'yearly', count: 200 } }, /runs for more than 36600 days/);
  });

  it('stores a length, which a start alone keeps', async () => {
    const lengthOf = async (block: string[], fields: UpdateEventFields = {}) => {
      const { blocks, result } = await change(record([block]), { recurrenceRule, ...fields });
      return [blocks[0].filter(l => /^(DTSTART|DTEND|DURATION)/.test(l)), updateCalendarEventContent(result, '')[0].text] as const;
    };
    assert.deepEqual((await lengthOf(SINGLE, { start: '2027-01-07T09:30:00' }))[0], [at('DTSTART', '20270107T093000'), 'DURATION:PT1H']);
    assert.deepEqual((await lengthOf(SINGLE, { end: '2027-01-07T11:30:00' }))[0], [at('DTSTART', '20270107T090000'), 'DURATION:PT2H30M']);
    for (const kept of ['DURATION:P1D', undefined]) assert.deepEqual((await lengthOf(swapped(SINGLE, { DTEND: kept })))[0], [at('DTSTART', '20270107T090000'), ...(kept ? [kept] : [])]);
    const [night, said] = await lengthOf(swapped(SINGLE, { DTSTART: at('DTSTART', '20270403T230000'), DTEND: at('DTEND', '20270404T030000') }));
    assert.deepEqual(night, [at('DTSTART', '20270403T230000'), 'DURATION:PT5H']);
    assert.match(said, / Each occurrence lasts 5 hours: /);
    // An end in another zone cannot be kept in a length.
    const zones = /^This event starts in time zone "Australia\/Sydney" and ends in "(Asia\/Tokyo|UTC)", and a repeating event keeps a length/;
    for (const end of ['DTEND;TZID=Asia/Tokyo:20270107T170000', 'DTEND:20270106T230000Z']) {
      const flight = swapped(SINGLE, { DTEND: end });
      await refuses(record([flight]), { recurrenceRule }, zones);
      await refuses(record([flight]), { recurrenceRule, start: '2027-01-07T08:00:00' }, zones);
      const both = { start: '2027-01-07T10:00:00', end: '2027-01-07T11:00:00', timeZone: 'Asia/Tokyo' };
      assert.deepEqual((await lengthOf(flight, both))[0], ['DTSTART;TZID=Asia/Tokyo:20270107T100000', 'DURATION:PT1H']);
    }
  });

  it('is refused for an invitation', async () => {
    await refuses(record([inserted(SINGLE, 'ORGANIZER:mailto:boss@example.com', `ATTENDEE:mailto:${LOGIN}`)]), { recurrenceRule }, /is organised by someone else/);
  });
});
