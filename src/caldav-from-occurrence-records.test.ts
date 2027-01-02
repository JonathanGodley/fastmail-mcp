// Changing and deleting one occurrence of a repeating event and every later one (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { updateCalendarEventContent } from './caldav-write-text.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import {
  accepted, ALARM, at, cut, EARLIER, EDITED, eventBlocks, FOURTH, inserted, kept, LATER, makeServer,
  record, refuses, ruleOf, SERIES, sorted, split, swapped, SYDNEY, THURSDAYS, title, UID, vevent,
} from './testing/caldav-from-occurrence-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));
/** `block` as the new series has it: at the number the original had. */
const moved = (block: string[], changes: Record<string, string | undefined> = {}) =>
  inserted(swapped(block, { 'DTSTAMP': 'DTSTAMP:now', [`UID:${UID}`]: 'UID:NEW', ...changes }), 'LAST-MODIFIED:now', `RELATED-TO;RELTYPE=FIRST:${UID}`);

describe('fromOccurrence: the two records a change leaves', () => {
  it('ends the original before the occurrence, and starts a new series there with the change', async () => {
    const { earlier, later, creates, puts, newId, result, original, created } = await split(EDITED, THURSDAYS, { fromOccurrence: FOURTH, title });
    assert.deepEqual(sorted(earlier), sorted([
      kept(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270126T220000Z', [at('EXDATE', '20270211')]: undefined }),
      kept(EARLIER),
    ]));
    assert.deepEqual(sorted(later), sorted([
      moved(SERIES, { DTSTART: at('DTSTART', '20270128T090000'), [at('EXDATE', '20270121')]: undefined, SUMMARY: 'SUMMARY:Planning\\, long' }),
      moved(LATER),
    ]));
    assert.equal(creates[0].filename, `${newId}.ics`);
    assert.equal(puts[0].calendarObject.etag, '"v0"');
    for (const { headers } of [creates[0], puts[0]]) {
      assert.equal(headers?.['Scheduling-Enabled'], 'F');
      assert.equal(headers?.['X-Cyrus-rewrite-usedefaultalerts'], 'F');
    }
    assert.deepEqual(result.split, { at: FOURTH, ends: { until: '2027-01-27T09:00:00' }, parts: { exclusions: 1, edited: 1 }, newEventId: newId });
    assert.equal(result.eventId, UID);
    // The original now has an end, so its definition gets one; the new series has none, and keeps the one it had.
    assert.match(original, /TZUNTIL:2027/);
    assert.ok(created.startsWith(record([SERIES]).split('BEGIN:VEVENT')[0]));
  });

  it('an earlier occurrence moved past the cut stays with the original, and a later one moved before it goes', async () => {
    const past = vevent(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '20270302T090000'), 'DURATION:PT1H', 'SUMMARY:Planning', 'SEQUENCE:3');
    const before = vevent(at('RECURRENCE-ID', '20270218T090000'), at('DTSTART', '20270112T090000'), 'DURATION:PT1H', 'SUMMARY:Planning', 'SEQUENCE:3');
    const { earlier, later } = await split(record([SERIES, past, before]), THURSDAYS, { fromOccurrence: FOURTH, title });
    assert.deepEqual(sorted(earlier.slice(1)), sorted([kept(past)]));
    assert.ok(later.some(b => b.includes(at('RECURRENCE-ID', '20270218T090000')) && b.includes(at('DTSTART', '20270112T090000'))));
    assert.equal(later.length, 2);
  });

  it('an exclusion line with several dates is shared out', async () => {
    const joined = swapped(SERIES, { [at('EXDATE', '20270121')]: at('EXDATE', '20270121T090000,20270211T090000'), [at('EXDATE', '20270211')]: undefined });
    const { earlier, later, result } = await split(record([joined]), THURSDAYS, { fromOccurrence: FOURTH, title });
    const exclusions = (blocks: string[][]) => blocks[0].filter(l => l.startsWith('EXDATE'));
    assert.deepEqual([exclusions(earlier), exclusions(later)], [[at('EXDATE', '20270121T090000')], [at('EXDATE', '20270211T090000')]]);
    assert.deepEqual(result.split?.parts, { exclusions: 1, edited: 0 });
  });

  it('an exclusion stored twice is counted once', async () => {
    const twice = inserted(SERIES, at('EXDATE', '20270211T090000'));
    assert.deepEqual((await split(record([twice]), THURSDAYS, { fromOccurrence: FOURTH, title })).result.split?.parts, { exclusions: 1, edited: 0 });
  });

  it('the new series is stamped as of the write, also by a change that raises no number', async () => {
    const { later } = await split(EDITED, THURSDAYS, { fromOccurrence: FOURTH, transparency: 'free' });
    for (const block of later) assert.deepEqual(block.filter(l => /^(DTSTAMP|LAST-MODIFIED)/.test(l)).sort(), ['DTSTAMP:now', 'LAST-MODIFIED:now']);
  });

  it('the edited occurrences of the new series are in an order the server lists all of them in', async () => {
    // The first moves to the start the second has left, which the server lists only after the second.
    const taker = vevent(at('RECURRENCE-ID', '20270204T090000'), at('DTSTART', '20270218T090000'), 'DURATION:PT1H', 'SUMMARY:Taker', 'SEQUENCE:3');
    const leaver = vevent(at('RECURRENCE-ID', '20270218T090000'), at('DTSTART', '20270219T090000'), 'DURATION:PT1H', 'SUMMARY:Leaver', 'SEQUENCE:3');
    const { later } = await split(record([SERIES, taker, leaver]), THURSDAYS, { fromOccurrence: FOURTH, title });
    assert.deepEqual(later.slice(1).map(b => b.find(l => l.startsWith('SUMMARY'))), ['SUMMARY:Leaver', 'SUMMARY:Taker']);
  });

  it('the occurrence named may itself be edited, and stays so in the new series', async () => {
    const chosen = vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270130T140000'), 'DURATION:PT1H', 'SUMMARY:Planning', 'LOCATION:Room 2', 'SEQUENCE:3');
    const { later, result } = await split(record([SERIES, chosen]), THURSDAYS, { fromOccurrence: FOURTH, title });
    assert.deepEqual(sorted(later), sorted([
      moved(SERIES, { DTSTART: at('DTSTART', '20270128T090000'), [at('EXDATE', '20270121')]: undefined, SUMMARY: 'SUMMARY:Planning\\, long' }),
      moved(chosen, { SUMMARY: 'SUMMARY:Planning\\, long' }),
    ]));
    assert.deepEqual(result.split?.parts, { exclusions: 1, edited: 1 });
    const plan = await makeServer(record([SERIES, chosen]), THURSDAYS).client.planCalendarUpdate(UID, { fromOccurrence: FOURTH, title });
    assert.equal(plan.series?.from?.now, '2027-01-30T14:00:00');
  });

  it('a chain keeps the link to its first series, and any other link', async () => {
    const linked = inserted(SERIES, 'RELATED-TO;RELTYPE=FIRST:the-first@example.com', 'RELATED-TO;RELTYPE=NEXT:stale@example.com', 'RELATED-TO;RELTYPE=PARENT:p@example.com', 'RELATED-TO:plain@example.com');
    const { earlier, later } = await split(record([linked]), THURSDAYS, { fromOccurrence: FOURTH, title });
    const links = (block: string[]) => block.filter(l => l.startsWith('RELATED-TO')).sort();
    const others = ['RELATED-TO:plain@example.com', 'RELATED-TO;RELTYPE=PARENT:p@example.com'];
    assert.deepEqual(links(earlier[0]), [...others, 'RELATED-TO;RELTYPE=FIRST:the-first@example.com', 'RELATED-TO;RELTYPE=NEXT:NEW'].sort());
    assert.deepEqual(links(later[0]), [...others, 'RELATED-TO;RELTYPE=FIRST:the-first@example.com', 'RELATED-TO;RELTYPE=NEXT:stale@example.com'].sort());
  });

  it('a series on the calendar\'s default reminders stays on them, sent without the ones the server supplied', async () => {
    const own = ['BEGIN:VALARM', 'UID:own-1', 'TRIGGER;RELATED=START:-PT1H', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
    const supplied = ['BEGIN:VALARM', 'UID:default-1', 'TRIGGER;RELATED=START:-PT10M', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE', 'END:VALARM'];
    const follows = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE';
    const master = inserted(SERIES.filter(l => !ALARM.includes(l) || l === 'END:VEVENT'), follows, ...supplied);
    const other = inserted(LATER, ...own);
    const { later, earlier } = await split(record([master, other]), THURSDAYS, { fromOccurrence: FOURTH, title });
    assert.ok(later[0].includes(follows));
    assert.ok(!later[0].includes('BEGIN:VALARM'), 'the new series is sent without them');
    assert.ok(earlier[0].includes('UID:default-1'), 'the original keeps its own as stored');
    assert.ok(own.every(l => later[1].includes(l)));
  });
});

describe('fromOccurrence: where the original series ends', () => {
  const rule = (block: string[], value: string) => swapped(block, { 'RRULE:': `RRULE:${value}` });
  const PLAIN = SERIES.filter(l => !l.startsWith('EXDATE'));
  const cutAt = async (block: string[], starts: string[], from: string, definition?: string[]) => {
    const { blocks, result } = await cut(record([block], definition), starts, from);
    return [ruleOf(blocks[0]), result.from!.ends, result.from!.remaining];
  };
  const day = vevent('DTSTART;VALUE=DATE:20270107', 'DTEND;VALUE=DATE:20270108', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp', 'SEQUENCE:0');
  const days = THURSDAYS.map(d => d.slice(0, 8));
  const floating = vevent('DTSTART:20270107T090000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Medicine', 'SEQUENCE:0');

  it('with no end: the day before at that clock time, in UTC, or that date for an all-day series', async () => {
    assert.deepEqual(await cutAt(PLAIN, THURSDAYS, FOURTH), ['FREQ=WEEKLY;UNTIL=20270126T220000Z', { until: '2027-01-27T09:00:00' }, undefined]);
    assert.deepEqual(await cutAt(day, days, '2027-01-28', []), ['FREQ=WEEKLY;UNTIL=20270127T000000Z', { until: '2027-01-27' }, undefined]);
  });

  it('the day before is on the series\' own clock across a daylight-saving change', async () => {
    // The clock goes back early on 4 April, so 24 hours before that occurrence is 10:00 the day before.
    const daily = rule(swapped(PLAIN, { DTSTART: at('DTSTART', '20270401T090000') }), 'FREQ=DAILY');
    const starts = ['20270401', '20270402', '20270403', '20270404', '20270405'].map(d => `${d}T090000`);
    assert.equal((await cutAt(daily, starts, '2027-04-04T09:00:00'))[0], 'FREQ=DAILY;UNTIL=20270402T220000Z');
  });

  it('with a count: the occurrences before it, deleted ones counted', async () => {
    const counted = rule(SERIES, 'FREQ=WEEKLY;COUNT=8');
    assert.deepEqual(await cutAt(counted, THURSDAYS, FOURTH), ['FREQ=WEEKLY;COUNT=3', { count: 3 }, 5]);
    const { later, result, text } = await split(record([counted]), THURSDAYS, { fromOccurrence: FOURTH, title });
    assert.equal(ruleOf(later[0]), 'FREQ=WEEKLY;COUNT=5');
    assert.equal(result.split?.remaining, 5);
    assert.match(text, /now ends after 3 occurrences, deleted ones counted\. The new series has the 5 occurrences that were left, deleted ones counted\./);
  });

  it('with an end date: the previous occurrence\'s own start while it stands, and otherwise as with no end', async () => {
    const until = rule(SERIES, 'FREQ=WEEKLY;UNTIL=20270225T125959Z');
    // The third is deleted, the fourth is not.
    assert.deepEqual(await cutAt(until, THURSDAYS, FOURTH), ['FREQ=WEEKLY;UNTIL=20270126T220000Z', { until: '2027-01-27T09:00:00' }, undefined]);
    assert.deepEqual(await cutAt(until, THURSDAYS, '2027-02-04T09:00:00'), ['FREQ=WEEKLY;UNTIL=20270127T220000Z', { until: FOURTH }, undefined]);
    const allDay = rule(day, 'FREQ=WEEKLY;UNTIL=20270225');
    assert.deepEqual((await cutAt(allDay, days, '2027-01-28', [])).slice(0, 2), ['FREQ=WEEKLY;UNTIL=20270121T000000Z', { until: '2027-01-21' }]);
    const { later } = await split(record([until]), THURSDAYS, { fromOccurrence: FOURTH, title });
    assert.equal(ruleOf(later[0]), 'FREQ=WEEKLY;UNTIL=20270225T125959Z', 'the new series keeps the old end');
  });

  it('an edited previous occurrence stands, and the end takes its original start', async () => {
    const until = rule(PLAIN, 'FREQ=WEEKLY;UNTIL=20270225T125959Z');
    const third = vevent(at('RECURRENCE-ID', '20270121T090000'), at('DTSTART', '20270122T150000'), 'DURATION:PT1H', 'SUMMARY:Moved', 'SEQUENCE:3');
    const { blocks } = await cut(record([until, third]), THURSDAYS, FOURTH);
    assert.equal(ruleOf(blocks[0]), 'FREQ=WEEKLY;UNTIL=20270120T220000Z');
  });

  it('an exclusion that is only a date does not count a timed previous occurrence as deleted', async () => {
    const dated = inserted(rule(PLAIN, 'FREQ=WEEKLY;UNTIL=20270225T125959Z'), 'EXDATE;VALUE=DATE:20270121');
    assert.equal((await cutAt(dated, THURSDAYS, FOURTH))[0], 'FREQ=WEEKLY;UNTIL=20270120T220000Z');
  });

  it('a previous occurrence that daylight saving skips is still in the series', async () => {
    const nightly = rule(swapped(PLAIN, { DTSTART: at('DTSTART', '20270919T023000') }), 'FREQ=WEEKLY;UNTIL=20271107T125959Z');
    const starts = ['20270919', '20270926', '20271003', '20271010'].map(d => `${d}T023000`);
    // It falls at 03:30 at +11, which is the instant the end names.
    assert.equal((await cutAt(nightly, starts, '2027-10-10T02:30:00'))[0], 'FREQ=WEEKLY;UNTIL=20271002T163000Z');
  });

  it('a delete does not ask for a length that only a new series would need', async () => {
    const mixed = record([swapped(PLAIN, { 'DURATION:': 'DTEND;VALUE=DATE:20270108' })]);
    assert.equal(ruleOf((await cut(mixed, THURSDAYS, FOURTH, { expands: record([PLAIN]) })).blocks[0]), 'FREQ=WEEKLY;UNTIL=20270126T220000Z');
    await refuses(mixed, THURSDAYS, FOURTH, /has no length for a repeating event to keep\. Change the series first/, 'update', { expands: record([PLAIN]) });
  });

  it('a floating series ends at the same clock time as one in a zone, on its own clock', async () => {
    assert.deepEqual((await cutAt(floating, THURSDAYS, FOURTH, [])).slice(0, 2), ['FREQ=WEEKLY;UNTIL=20270127T090000Z', { until: '2027-01-27T09:00:00' }]);
    assert.equal((await cutAt(rule(floating, 'FREQ=WEEKLY;UNTIL=20270225T235959Z'), THURSDAYS, FOURTH, []))[0], 'FREQ=WEEKLY;UNTIL=20270121T090000Z');
    assert.equal((await cutAt(rule(floating, 'FREQ=WEEKLY;COUNT=8'), THURSDAYS, FOURTH, []))[0], 'FREQ=WEEKLY;COUNT=3');
  });

  it('a series stored in UTC is cut on the UTC clock', async () => {
    const utc = vevent('DTSTART:20270106T220000Z', 'DTEND:20270106T230000Z', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Call', 'SEQUENCE:0');
    const starts = ['20270106', '20270113', '20270120', '20270127'].map(d => `${d}T220000Z`);
    assert.equal((await cutAt(utc, starts, FOURTH, []))[0], 'FREQ=WEEKLY;UNTIL=20270126T220000Z');
    const { later } = await split(record([utc], []), starts, { fromOccurrence: FOURTH, title });
    assert.deepEqual(later[0].filter(l => l.startsWith('DT') && !l.startsWith('DTSTAMP')), ['DTSTART:20270127T220000Z', 'DTEND:20270127T230000Z']);
  });

  it('an occurrence at a time daylight saving skips keeps the series\' clock time, not the one it falls at', async () => {
    const nightly = vevent(at('DTSTART', '20270919T023000'), at('DTEND', '20270919T033000'), 'RRULE:FREQ=WEEKLY', 'SUMMARY:Backup', 'SEQUENCE:3');
    const starts = ['20270919', '20270926', '20271003', '20271010'].map(d => `${d}T023000`);
    const { earlier, later } = await split(record([nightly]), starts, { fromOccurrence: '2027-10-03T03:30:00', title });
    assert.equal(ruleOf(earlier[0]), 'FREQ=WEEKLY;UNTIL=20271001T163000Z');
    assert.ok(later[0].includes(at('DTSTART', '20271003T023000')), later[0].join('|'));
  });

  it('where the first one meets a clock change, the length is stored, as a whole series given that start has it', async () => {
    const times = (block: string[]) => block.filter(l => /^(DTSTART|DTEND|DURATION)/.test(l));
    const third = vevent(at('DTSTART', '20270915T023000'), at('DTEND', '20270915T033000'), 'RRULE:FREQ=DAILY;INTERVAL=3', 'SUMMARY:Backup', 'SEQUENCE:3');
    const starts = ['0915', '0918', '0921', '0924', '0927', '0930', '1003', '1006'].map(d => `2027${d}T023000`);
    const wanted = [at('DTSTART', '20271003T023000'), 'DURATION:PT1H'];
    const { later } = await split(record([third]), starts, { fromOccurrence: '2027-10-03T03:30:00', title });
    assert.deepEqual(times(later[0]), wanted);
    const whole = makeServer(record([third]), starts);
    await accepted(whole.client.updateCalendarEvent(UID, { series: true, start: '2027-10-03T02:30:00', moveSeriesTo: true }));
    assert.deepEqual(times(eventBlocks(whole.puts[0].calendarObject.data as string)[0]), wanted);
  });

  it('one with no length has that stored too where daylight saving skips the first start', async () => {
    const times = (block: string[]) => block.filter(l => /^(DTSTART|DTEND|DURATION)/.test(l));
    const empty = vevent(at('DTSTART', '20270915T023000'), at('DTEND', '20270915T023000'), 'RRULE:FREQ=DAILY;INTERVAL=3', 'SUMMARY:Backup', 'SEQUENCE:3');
    const starts = ['0915', '0918', '0921', '0924', '0927', '0930', '1003', '1006'].map(d => `2027${d}T023000`);
    const { later } = await split(record([empty]), starts, { fromOccurrence: '2027-10-03T03:30:00', title });
    assert.deepEqual(times(later[0]), [at('DTSTART', '20271003T023000'), 'DURATION:PT0S']);
  });

  it('an end in another zone than the start stays an end where daylight saving skips the first start', async () => {
    const abroad = vevent(at('DTSTART', '20270915T023000'), 'DTEND;TZID=Asia/Tokyo:20270915T023000', 'RRULE:FREQ=DAILY;INTERVAL=3', 'SUMMARY:Backup', 'SEQUENCE:3');
    const starts = ['0915', '0918', '0921', '0924', '0927', '0930', '1003', '1006'].map(d => `2027${d}T023000`);
    const { later } = await split(record([abroad]), starts, { fromOccurrence: '2027-10-03T03:30:00', title });
    assert.deepEqual(later[0].filter(l => /^(DTSTART|DTEND|DURATION)/.test(l)), [at('DTSTART', '20271003T023000'), 'DTEND;TZID=Asia/Tokyo:20271003T023000']);
  });

  it('an end stored as an end moves with the start, in the form it had', async () => {
    const times = async (block: string[], starts: string[], from: string, definition?: string[]) =>
      (await split(record([block], definition), starts, { fromOccurrence: from, title })).later[0].filter(l => /^(DTSTART|DTEND|DURATION)/.test(l));
    const ended = swapped(PLAIN, { 'DURATION:': at('DTEND', '20270107T103000') });
    assert.deepEqual(await times(ended, THURSDAYS, FOURTH), [at('DTSTART', '20270128T090000'), at('DTEND', '20270128T103000')]);
    assert.deepEqual(await times(day, days, '2027-01-28', []), ['DTSTART;VALUE=DATE:20270128', 'DTEND;VALUE=DATE:20270129']);
    assert.deepEqual(await times(swapped(floating, { 'DURATION:': 'DTEND:20270107T100000' }), THURSDAYS, FOURTH, []), ['DTSTART:20270128T090000', 'DTEND:20270128T100000']);
  });
});

describe('fromOccurrence: the change on the new series', () => {
  const timesOf = (block: string[]) => block.filter(l => /^(DTSTART|DTEND|DURATION|EXDATE|RECURRENCE-ID)/.test(l));

  it('another date moves the later part, its deleted and edited occurrences with it, with no moveSeriesTo', async () => {
    const { later, earlier, text, result } = await split(EDITED, THURSDAYS, { fromOccurrence: FOURTH, start: '2027-01-29T11:00:00' });
    assert.deepEqual(timesOf(later[0]), [at('DTSTART', '20270129T110000'), 'DURATION:PT1H', at('EXDATE', '20270212T110000')]);
    // One with a start of its own keeps it.
    assert.deepEqual(timesOf(later[1]), [at('RECURRENCE-ID', '20270219T110000'), at('DTSTART', '20270218T093000'), 'DURATION:PT2H']);
    assert.deepEqual(timesOf(earlier[0]), [at('DTSTART', '20270107T090000'), 'DURATION:PT1H', at('EXDATE', '20270121T090000')]);
    assert.equal(result.start?.time, '2027-01-29T11:00:00');
    assert.match(text, /^Calendar event updated\. Event ID: "series-146@example\.com"\. The occurrence of 2027-01-28T09:00:00 and every later one are now a series of their own, event ID "\S+@fastmail-mcp", which has the change\. The original series keeps the earlier ones and now ends on 2027-01-27T09:00:00\. Moved to the new series: 1 edited occurrence and 1 exclusion for deleted occurrences\. In the new series: The first start was /);
  });

  it('a new rule counts from the new series\' start, and the stored one passed back keeps what was left', async () => {
    const counted = record([swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;COUNT=8' })]);
    const ruleFor = async (recurrenceRule: UpdateEventFields['recurrenceRule']) => ruleOf((await split(counted, THURSDAYS, { fromOccurrence: FOURTH, title, recurrenceRule })).later[0]);
    assert.equal(await ruleFor({ frequency: 'weekly', count: 8 }), 'FREQ=WEEKLY;COUNT=5');
    assert.equal(await ruleFor({ frequency: 'weekly', count: 3 }), 'FREQ=WEEKLY;COUNT=3');
    assert.equal(await ruleFor({ frequency: 'daily' }), 'FREQ=DAILY');
    const { result, text } = await split(counted, THURSDAYS, { fromOccurrence: FOURTH, title, recurrenceRule: { frequency: 'weekly', count: 3 } });
    assert.equal(result.split?.remaining, undefined, 'the ones left of the old rule are not what the new one gives');
    assert.doesNotMatch(text, /that were left/);
  });

  it('a counted series takes its own rule passed back beside another date', async () => {
    const counted = record([swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;COUNT=8' })]);
    const { later } = await split(counted, THURSDAYS, { fromOccurrence: FOURTH, start: '2027-01-29T09:00:00', recurrenceRule: { frequency: 'weekly', count: 8 } });
    assert.equal(ruleOf(later[0]), 'FREQ=WEEKLY;COUNT=5');
  });

  it('another time zone, and a switch to all-day, reach the new series alone', async () => {
    const zoned = await split(EDITED, THURSDAYS, { fromOccurrence: FOURTH, start: '2027-01-28T09:00:00', end: '2027-01-28T10:00:00', timeZone: 'Asia/Tokyo' });
    assert.ok(zoned.later[0].includes('DTSTART;TZID=Asia/Tokyo:20270128T090000'));
    assert.ok(zoned.earlier[0].includes(at('DTSTART', '20270107T090000')));
    assert.ok(zoned.created.includes('TZID:Asia/Tokyo') && !zoned.original.includes('Tokyo'));
    const { later, earlier } = await split(record([SERIES]), THURSDAYS, { fromOccurrence: FOURTH, start: '2027-01-28' });
    assert.ok(later[0].includes('DTSTART;VALUE=DATE:20270128'), later[0].join('|'));
    assert.ok(earlier[0].includes(at('DTSTART', '20270107T090000')));
    const floating = record([swapped(SERIES, { DTSTART: 'DTSTART:20270107T090000', EXDATE: undefined })], []);
    const floated = await split(floating, THURSDAYS, { fromOccurrence: FOURTH, start: '2027-01-28' });
    assert.ok(floated.later[0].includes('DTSTART;VALUE=DATE:20270128'), floated.later[0].join('|'));
    assert.ok(floated.earlier[0].includes('DTSTART:20270107T090000'));
  });

  it('reminders and cleared fields reach the new series alone', async () => {
    const stored = record([inserted(SERIES, 'LOCATION:Room 1')]);
    const { later, earlier } = await split(stored, THURSDAYS, { fromOccurrence: FOURTH, clearFields: ['location'], reminders: [], replaceReminders: true });
    assert.ok(!later[0].some(l => l.startsWith('LOCATION') || l === 'BEGIN:VALARM'));
    assert.ok(earlier[0].includes('LOCATION:Room 1') && earlier[0].includes('UID:alarm-1'));
  });

  it('a switch to all-day takes a reminder this server cannot write off the new series alone, and returns it', async () => {
    const odd = ['BEGIN:VALARM', 'UID:odd-1', 'TRIGGER;RELATED=START:-PT90S', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
    for (const [reminders, left] of [[undefined, []], [[{ daysBefore: 1, at: '18:00' }], ['TRIGGER;RELATED=START:-PT6H']]] as const) {
      const { later, earlier, result } = await split(record([inserted(SERIES, ...odd)]), THURSDAYS, { fromOccurrence: FOURTH, start: '2027-01-28', ...(reminders && { reminders: [...reminders] }) });
      assert.deepEqual(later[0].filter(l => l.startsWith('TRIGGER')), left);
      assert.ok(earlier[0].includes('UID:odd-1'), 'the original keeps it');
      assert.deepEqual(JSON.parse(updateCalendarEventContent(result, '')[1].text).removedReminders, [ALARM, odd].map(a => a.join('\r\n')));
    }
  });
});

describe('fromOccurrence: values the event already has', () => {
  const COUNTED = record([swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;COUNT=8' })]);
  async function unchanged(stored: string, fields: UpdateEventFields, of: 'series' | 'occurrence') {
    const { client, log } = makeServer(stored, THURSDAYS);
    const result = await accepted(client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, ...fields }));
    assert.deepEqual(log, []);
    assert.deepEqual([result.unchanged, result.split], [{ of }, undefined]);
    assert.deepEqual((await client.planCalendarUpdate(UID, { fromOccurrence: FOURTH, ...fields })).unchanged, { of });
  }

  it('what a read of an ordinary occurrence shows, passed back, writes nothing', async () => {
    const shown = { title: 'Planning', start: FOURTH, end: '2027-01-28T10:00:00', transparency: 'busy', reminders: [{ amount: 15, unit: 'minutes' }] } as UpdateEventFields;
    await unchanged(record([SERIES]), shown, 'series');
    await unchanged(COUNTED, { ...shown, recurrenceRule: { frequency: 'weekly', count: 8 } }, 'series');
  });

  it('a text stored with a space or a line break at its end, passed back as a read gives it, writes nothing', async () => {
    const stored = (end: string) => record([inserted(swapped(SERIES, { SUMMARY: `SUMMARY:Planning${end}` }), `DESCRIPTION:Bring notes${end}`, `LOCATION:Level 3${end}`)]);
    for (const [end, shown] of [[' ', ' '], ['\\n', '\n']]) {
      for (const fields of [{ title: `Planning${shown}` }, { description: `Bring notes${shown}` }, { location: `Level 3${shown}` }]) await unchanged(stored(end), fields, 'series');
    }
  });

  it('a line moved from the end of the description to the start of the location is a change', async () => {
    const stored = inserted(SERIES, 'DESCRIPTION:Agenda\\nRoom 2', 'LOCATION:Level 3');
    const { client, log, creates } = makeServer(record([stored]), THURSDAYS);
    const { unchanged: same } = await accepted(client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, description: 'Agenda', location: 'Room 2\nLevel 3' }));
    assert.deepEqual([same, log], [undefined, ['create', 'update']]);
    const [later] = eventBlocks(creates[0].iCalString);
    assert.ok(later.includes('DESCRIPTION:Agenda') && later.includes('LOCATION:Room 2\\nLevel 3'));
  });

  it('goes by the series, and not by an edited occurrence', async () => {
    const own = vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T140000'), 'DURATION:PT1H', 'SUMMARY:own', 'SEQUENCE:3');
    const stored = record([SERIES, own]);
    // The series' title is no change, though that occurrence has another.
    await unchanged(stored, { title: 'Planning', start: FOURTH }, 'series');
    // That occurrence's title is one, and the later ones take it.
    const { client, log } = makeServer(stored, THURSDAYS);
    const result = await client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, title: 'own' });
    assert.deepEqual([result.unchanged, log], [undefined, ['create', 'update']]);
    const { later, result: named } = await split(stored, THURSDAYS, { fromOccurrence: FOURTH, title: 'own', recurrenceRule: { frequency: 'daily' } });
    assert.deepEqual([later[0].includes('SUMMARY:own'), ruleOf(later[0])], [true, 'FREQ=DAILY']);
    assert.equal(named.split?.keeps, undefined, 'the title passed is the one it has');
  });
});
