// Deleting one occurrence of a repeating event, against a server that lists what is stored (#146).
// Refusals of the series' shape and of the value are tested in
// caldav-client-delete-occurrence-refusals.test.ts.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { expand, property, valueOf } from './testing/caldav-expansion.js';
import {
  at, deletes, FOURTH, FOURTH_EDITED, inserted, instant, LOGIN, makeServer, record, refuses, SERIES,
  swapped, SYDNEY, THURSDAYS, UID, vevent,
} from './testing/caldav-occurrence-delete-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));
/** The rows the calendar server lists of what is now stored: the start each occurrence had, by where it is. */
const listed = (data: string, starts: string[]) => expand(data, starts, Date.parse('2026-01-01'), Date.parse('2110-01-01')).map(b => valueOf(property(b, 'DTSTART')!));

describe('deleting one occurrence: another must be found first', () => {
  const yearly = (start: string, rule = 'FREQ=YEARLY') => vevent(`DTSTART;VALUE=DATE:${start}`, 'DURATION:P1D', `RRULE:${rule}`, 'SUMMARY:Leap', 'SEQUENCE:0');
  const widest = (windows: Array<{ start: string; end: string }>) => Math.max(...windows.map(w => (Date.parse(w.end) - Date.parse(w.start)) / 86_400_000));

  it('a dense series is not expanded far', async () => {
    const daily = vevent(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', 'RRULE:FREQ=DAILY', 'SUMMARY:Daily', 'SEQUENCE:0');
    const { windows } = await deletes(record(daily), ['07', '08', '09', '10'].map(d => `202701${d}T090000`), '2027-01-08T09:00:00');
    assert.ok(widest(windows) < 21, `${widest(windows)} days`);
  });

  it('eight years on, across 2100, which has no 29 February', async () => {
    const leap = ['20920229', '20960229', '21040229'];
    const { windows } = await deletes(record(inserted(yearly('20920229'), 'EXDATE;VALUE=DATE:20920229')), leap, '2096-02-29');
    assert.ok(widest(windows) > 8 * 365);
    // The same the other way.
    await deletes(record(inserted(yearly('20960229', 'FREQ=YEARLY;UNTIL=21050101T000000Z'))), leap.slice(1), '2104-02-29');
  });

  it('eight times the interval of a yearly rule, and no further', async () => {
    const stored = record(yearly('20280229', 'FREQ=YEARLY;INTERVAL=3'));
    await deletes(stored, ['20280229', '20400229'], '2028-02-29');
    await refuses(stored, ['20280229', '20530101'], '2028-02-29', 'occurrence "2028-02-29" of "Leap" cannot be deleted by itself here: no other occurrence was found before 2052-03-18, where this server stops looking, '
      + 'so the series could be left empty. Nothing was deleted. To delete the whole series, pass series: true in place of occurrence.');
    // Not times the interval of any other rule.
    await refuses(record(yearly('20280229', 'FREQ=DAILY;INTERVAL=4000')), ['20280229', '20390211'], '2028-02-29', /found before 2036-03-06, where/);
  });

  it('on both sides, and the message says so where the series started before that', async () => {
    const sparse = record(inserted(yearly('20280201', 'FREQ=DAILY;INTERVAL=4000'), 'EXDATE;VALUE=DATE:20280201'));
    await refuses(sparse, ['20280201', '20390114', '20491227'], '2039-01-14', /no other occurrence was found from 2031-01-08 to 2047-01-20, where this server stops looking/);
  });

  it('a rule that matches no date but the start is not said to have one occurrence left', async () => {
    await refuses(record(yearly('20270822', 'FREQ=YEARLY;BYMONTH=2;BYMONTHDAY=30')), ['20270822'], '2027-08-22', /no other occurrence was found before 2035-08-28/);
    // Its end says where to stop.
    await refuses(record(yearly('20270822', 'FREQ=YEARLY;BYMONTH=2;BYMONTHDAY=30;UNTIL=20300101T000000Z')), ['20270822'], '2027-08-22', /is the only occurrence left of "Leap"/);
  });

  it('never past the year 9999', async () => {
    const { windows } = await refuses(record(yearly('99960229', 'FREQ=YEARLY;INTERVAL=2000000000')), ['99960229'], '9996-02-29', /no other occurrence was found before 9999-12-31, where/);
    assert.ok(windows.every(w => /^\d{4}-/.test(w.start) && /^\d{4}-/.test(w.end)));
  });

  it('an edited one moved away counts, where it now is', async () => {
    const far = vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20290601T090000'), 'DURATION:PT1H', 'SUMMARY:Far', 'SEQUENCE:1');
    const rest = inserted(SERIES, ...['14', '21'].map(d => at('EXDATE', `202701${d}T090000`)));
    const { sent } = await deletes(record(rest, far), THURSDAYS, '2027-01-07T09:00:00');
    assert.deepEqual(listed(sent, THURSDAYS), [instant('2029-05-31T23:00:00Z')]);
  });

  it('an answer that cannot be used on the way refuses', async () => {
    await refuses(record(SERIES), THURSDAYS, FOURTH, /cannot be used: the answer holds an occurrence whose date cannot be read/,
      { shows: blocks => (blocks.length > 1 ? [...blocks, ['BEGIN:VEVENT', 'DTSTART:soon', 'END:VEVENT']] : blocks) });
  });
});

describe('deleting one occurrence: refusals of its own', () => {
  const twice = (start: string) => (blocks: string[][]) => blocks.flatMap(b => (property(b, 'RECURRENCE-ID') === `RECURRENCE-ID:${instant(start)}` ? [b, b] : [b]));

  it('one the server lists twice, but not one beside another it lists twice', async () => {
    await refuses(record(SERIES), THURSDAYS, FOURTH, /cannot be used: the answer holds one occurrence more than once\./, { shows: twice('2027-01-27T22:00:00Z') });
    await deletes(record(SERIES), THURSDAYS, FOURTH, { shows: twice('2027-01-20T22:00:00Z') });
  });

  it('not for an end this server cannot read, which stops an update', async () => {
    const ends = swapped(SERIES, 'DURATION:PT1H', at('DTEND', '20270107T100000'));
    const shows = (blocks: string[][]) => blocks.map(b => b.map(l => l.replace(/^DTEND:.*/, 'DTEND:soon')));
    await deletes(record(ends), THURSDAYS, FOURTH, { shows });
    await assert.rejects(() => makeServer(record(ends), THURSDAYS, { shows }).client.updateCalendarEvent(UID, { occurrence: FOURTH, title: 'x' }), /The end of that occurrence cannot be read/);
  });

  it('two edited copies of it', async () => {
    await refuses(record(SERIES, FOURTH_EDITED, FOURTH_EDITED), THURSDAYS, FOURTH, /cannot be deleted here: it stores more than one edited copy of that occurrence\./);
  });

  it('a number this server cannot raise, even where this delete would not raise it', async () => {
    const stuck = inserted(swapped(SERIES, 'SEQUENCE:0', 'SEQUENCE:2147483647'), at('EXDATE', '20270107T090000'));
    await refuses(record(stuck), THURSDAYS, FOURTH, /cannot be deleted here: the revision number stored on it is not one this server can raise\./);
  });

  it('someone else\'s series that this account is not on; not one it organises alone, nor an email reminder', async () => {
    const ours = `ORGANIZER:mailto:${LOGIN}`;
    await refuses(record(inserted(SERIES, 'ORGANIZER:mailto:host@example.com')), THURSDAYS, FOURTH, /cannot be deleted here: this account is not among the attendees of that occurrence, so there is no answer to decline it with\./);
    const { puts } = await deletes(record(inserted(SERIES, ours)), THURSDAYS, FOURTH);
    assert.equal(puts[0].headers?.['Scheduling-Enabled'], 'F');
    await deletes(record(inserted(SERIES, 'BEGIN:VALARM', 'ACTION:EMAIL', 'TRIGGER:-PT15M', `ATTENDEE:mailto:${LOGIN}`, 'SUMMARY:x', 'DESCRIPTION:x', 'END:VALARM')), THURSDAYS, FOURTH);
  });
});

it('one is said to have moved by where a listing shows it, not by its digits', async () => {
  const starts = ['05', '06', '07', '08', '09', '10', '11', '12'].map(d => `202701${d}T233000`);
  const series = vevent('DTSTART:20270105T233000', 'DURATION:PT30M', 'RRULE:FREQ=DAILY;COUNT=8', 'SUMMARY:Nightly', 'SEQUENCE:0');
  const on = '2027-01-08T23:30:00';
  // Sydney is 11 hours ahead: the first has the floating clock's digits and is shown elsewhere, the second the reverse.
  for (const [own, now] of [['20270108T233000Z', '2027-01-09T10:30:00'], ['20270108T123000Z', undefined]] as const) {
    const edited = vevent('RECURRENCE-ID:20270108T233000', `DTSTART:${own}`, 'DURATION:PT30M', 'SUMMARY:e', 'SEQUENCE:0');
    const { client } = makeServer(record(series, edited), starts);
    const row = (await client.getCalendarEvents(undefined, 50, '2027-01-04', '2027-01-15')).events.find(e => e.title === 'e');
    assert.equal(row?.start, now ?? on, 'the premise: where a listing shows it');
    const expected = { on, title: 'e', ...(now && { now }) };
    assert.deepEqual((await client.planCalendarDelete(UID, undefined, undefined, on)).occurrence, expected);
    assert.deepEqual((await client.planCalendarUpdate(UID, { occurrence: on, title: 'x' })).occurrence, expected);
    assert.equal((await client.planCalendarUpdate(UID, { fromOccurrence: on, title: 'x' })).series?.from?.now, now);
  }
});

it('a dry run says which occurrence, its own title and where it is, and writes nothing', async () => {
  const { client, puts } = makeServer(record(SERIES, swapped(FOURTH_EDITED, 'SUMMARY:Planning', 'SUMMARY:Own\\, long')), THURSDAYS);
  const plan = async (occurrence: string) => (await client.planCalendarDelete(UID, undefined, undefined, occurrence)).occurrence;
  assert.deepEqual(await plan(FOURTH), { on: FOURTH, title: 'Own, long', now: '2027-01-28T14:00:00' });
  assert.deepEqual(await plan('2027-01-07T09:00:00'), { on: '2027-01-07T09:00:00', title: 'Planning' });
  assert.equal(puts.length, 0);
});

// Every way of having deleted some of the first three, with at most one edited, on three kinds of series.
it('fromOccurrence on the last one points at occurrence exactly where occurrence takes it', async () => {
  const tally: Record<string, number> = {};
  const frames = [
    { rule: 'FREQ=WEEKLY;COUNT=4', name: (start: string) => `;TZID=${SYDNEY}:${start}`, starts: THURSDAYS },
    { rule: 'FREQ=WEEKLY;COUNT=4', name: (start: string) => `:${start}`, starts: THURSDAYS },
    // About ten years apart, so none is near enough to another at its own start.
    { rule: 'FREQ=WEEKLY;INTERVAL=520;COUNT=4', name: (start: string) => `:${start}`, starts: ['20270107', '20361225', '20461213', '20561130'].map(d => `${d}T090000`) },
  ];
  for (const { rule, name, starts } of frames) {
    for (let mask = 0; mask < 8; mask++) {
      const deleted = starts.slice(0, 3).filter((_, i) => mask & (1 << i)).map(start => `EXDATE${name(start)}`);
      const series = vevent(`DTSTART${name(starts[0])}`, 'DURATION:PT1H', `RRULE:${rule}`, ...deleted, 'SUMMARY:Planning', 'SEQUENCE:1');
      const edits = starts.flatMap(from => [...starts, from.replace('T09', 'T14')].map(to => vevent(`RECURRENCE-ID${name(from)}`, `DTSTART${name(to)}`, 'DURATION:PT1H', 'SUMMARY:Own', 'SEQUENCE:1')));
      for (const edit of [undefined, ...edits]) {
        const stored = record(series, ...(edit ? [edit] : []));
        const last = starts[3].replace(/^(....)(..)(..)T(..)(..)(..)$/, '$1-$2-$3T$4:$5:$6');
        const refusal = await makeServer(stored, starts).client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence: last }).then(() => assert.fail('accepted'), (err: Error) => err.message);
        const taken = await makeServer(stored, starts).client.deleteCalendarEvent(UID, last).then(r => r.occurrence?.failure ?? 'taken', (err: Error) => err.message);
        const said = /Pass occurrence in place/.test(refusal) ? 'occurrence' : /delete it in Fastmail/.test(refusal) ? 'Fastmail' : /pass series: true in place/.test(refusal) ? 'series' : refusal;
        assert.equal(said === 'occurrence', taken === 'taken', `${stored}\n${refusal}\n${taken}`);
        if (said === 'series') assert.match(taken, /pass series: true in place/);
        tally[said] = (tally[said] ?? 0) + 1;
      }
    }
  }
  assert.deepEqual(Object.keys(tally).sort(), ['Fastmail', 'occurrence', 'series'], JSON.stringify(tally));
});

describe('one never edited is never said to have moved', () => {
  const days = ['05', '06', '07', '08', '09', '10', '11', '12'].map(d => `202701${d}`);
  const timed = days.map(d => `${d}T090000`);
  const frames: Array<[of: string, start: string, starts: string[], on: string, told: string]> = [
    ['a floating', 'DTSTART:20270105T090000', timed, '2027-01-08T09:00:00', '2027-01-08T09:00:00 (floating, no time zone)'],
    ['a zoned', at('DTSTART', '20270105T090000'), timed, '2027-01-08T09:00:00', '2027-01-08T09:00:00 (written in zone "Australia/Sydney")'],
    // 09:00 UTC is 20:00 in Sydney.
    ['a UTC', 'DTSTART:20270105T090000Z', timed.map(t => `${t}Z`), '2027-01-08T20:00:00', '2027-01-08T20:00:00 (written in UTC as 2027-01-08T09:00:00Z)'],
    ['an all-day', 'DTSTART;VALUE=DATE:20270105', days, '2027-01-08', '2027-01-08 (all-day, no time component)'],
  ];
  for (const [of, start, starts, on, told] of frames) {
    const stored = record(vevent(start, of === 'an all-day' ? 'DURATION:P1D' : 'DURATION:PT30M', 'RRULE:FREQ=DAILY;COUNT=8', 'SUMMARY:Standup', 'SEQUENCE:0'));

    it(`${of} series: the prompt shows the date named`, async () => {
      const { client } = makeServer(stored, starts);
      assert.deepEqual((await client.planCalendarDelete(UID, undefined, undefined, on)).occurrence, { on, title: 'Standup' });
      assert.deepEqual((await client.planCalendarUpdate(UID, { occurrence: on, title: 'x' })).occurrence, { on, title: 'Standup' });
      assert.equal((await client.planCalendarUpdate(UID, { fromOccurrence: on, title: 'x' })).series?.from?.now, undefined);
    });

    it(`${of} series: the result names the date deleted`, async () => {
      const { text } = await deletes(stored, starts, on);
      assert.ok(text.endsWith(`Excluded occurrence: ${told}.`), text);
    });
  }
});

describe('fromOccurrence on the last one, and how far off another may be', () => {
  async function asked(stored: string, starts: string[], last: string) {
    const refusal = async (call: Promise<unknown>) => call.then(() => 'taken', (err: Error) => err.message);
    const { client } = makeServer(stored, starts);
    return {
      from: await refusal(client.planCalendarDelete(UID, undefined, undefined, undefined, last)),
      change: await refusal(client.planCalendarUpdate(UID, { fromOccurrence: last, title: 'x' })),
      one: await refusal(client.planCalendarDelete(UID, undefined, undefined, last)),
    };
  }
  const every = (interval: number, count: number, ...lines: string[]) =>
    record(vevent(at('DTSTART', '20270401T090000'), 'DURATION:PT1H', `RRULE:FREQ=DAILY;INTERVAL=${interval};COUNT=${count}`, ...lines, 'SUMMARY:Planning', 'SEQUENCE:0'));
  const TAKES = /Pass occurrence in place of fromOccurrence/;
  const CANNOT = /This server cannot delete that one by itself, because no other occurrence is near enough for it to find: delete it in Fastmail/;

  it('both go by one bound, the hours at each end of it included', async () => {
    // 2,928 days on the clock, and an hour more in fact: daylight saving ended between them.
    const inside = await asked(every(2928, 2), ['20270401T090000', '20350407T090000'], '2035-04-07T09:00:00');
    assert.match(inside.from, TAKES);
    assert.equal(inside.one, 'taken');
    const outside = await asked(every(2929, 2), ['20270401T090000', '20350408T090000'], '2035-04-08T09:00:00');
    assert.match(outside.from, CANNOT);
    assert.match(outside.one, /no other occurrence was found/);
    // A change needs no other one near it.
    assert.match(outside.change, TAKES);
  });

  it('one that started before the bound is not near, though it was still on at it', async () => {
    const { from, one } = await asked(every(2929, 2).replace('DURATION:PT1H', 'DURATION:P3D'), ['20270401T090000', '20350408T090000'], '2035-04-08T09:00:00');
    assert.match(from, CANNOT);
    assert.match(one, /no other occurrence was found/);
  });

  it('a deleted one is not another, and an exclusion by date alone deletes none from a timed series', async () => {
    // At 11:00 in Sydney, midnight UTC, which is where that date alone would be placed.
    const starts = ['20270401T110000', '20341130T110000', '20420731T110000'];
    for (const [line, from, one] of [[at('EXDATE', '20341130T110000'), CANNOT, /no other occurrence was found/], ['EXDATE;VALUE=DATE:20341130', TAKES, /^taken$/]] as const) {
      const said = await asked(every(2800, 3, line).replace('20270401T090000', '20270401T110000'), starts, '2042-07-31T11:00:00');
      assert.match(said.from, from);
      assert.match(said.one, one);
    }
  });
});
