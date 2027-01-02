// Changing and deleting one occurrence of a repeating event and every later one (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { SeriesWriteError } from './caldav-record-write.js';
import { deleteCalendarEventContent } from './caldav-write-text.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import {
  ALARM, answers, at, cut, EARLIER, EDITED, EVENT_URL, FOURTH, inserted, kept, LATER, lost, makeServer,
  record, recordIn, ruleOf, SERIES, sorted, split, swapped, SYDNEY, THURSDAYS, title, UID, vevent,
  type OnWrite, type ServerOptions,
} from './testing/caldav-from-occurrence-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

describe('fromOccurrence: an occurrence edited on its own, as in the web app', () => {
  // The series and the edit the app was measured on.
  const x = vevent(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SUMMARY:x', 'SEQUENCE:1');
  const own = vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T140000'), 'DURATION:PT1H', 'SUMMARY:own', 'SEQUENCE:1');
  const stored = record([x, own]);
  const short = (block: string[]) => block.filter(l => /^(RECURRENCE-ID|DTSTART|DURATION|SUMMARY)/.test(l));

  it('a new title is the later ones\', and that one keeps its own', async () => {
    const { earlier, later, text, result, newId } = await split(stored, THURSDAYS, { fromOccurrence: FOURTH, title: 'NEW' });
    assert.equal(earlier.length, 1);
    assert.deepEqual(later.map(short), [[at('DTSTART', '20270128T090000'), 'DURATION:PT1H', 'SUMMARY:NEW'],
      [at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T140000'), 'DURATION:PT1H', 'SUMMARY:own']]);
    assert.deepEqual(result.split?.keeps, { what: ['title'], under: FOURTH });
    assert.ok(text.includes(`event ID "${newId}". The later ones have the change. The one of ${FOURTH} was edited on its own and keeps its own title. To change it, pass that event ID with occurrence "${FOURTH}". The original series`), text);
    assert.doesNotMatch(text, /which has the change/);
  });

  it('a new time is the later ones\', and that one stays, stored under the new start', async () => {
    const fields = { fromOccurrence: FOURTH, start: '2027-01-28T11:00:00', end: '2027-01-28T12:00:00' };
    const { later, text, result } = await split(stored, THURSDAYS, fields);
    assert.deepEqual(later.map(short), [[at('DTSTART', '20270128T110000'), 'DURATION:PT1H', 'SUMMARY:x'],
      [at('RECURRENCE-ID', '20270128T110000'), at('DTSTART', '20270128T140000'), 'DURATION:PT1H', 'SUMMARY:own']]);
    assert.deepEqual(result.split?.keeps, { what: ['start'], under: '2027-01-28T11:00:00' });
    assert.match(text, /keeps its own start\. To change it, pass that event ID with occurrence "2027-01-28T11:00:00"\./);
    const plan = await makeServer(stored, THURSDAYS).client.planCalendarUpdate(UID, fields);
    assert.deepEqual([plan.series?.firstStart, plan.series?.from?.now, plan.series?.from?.keeps?.what],
      [{ before: FOURTH, after: '2027-01-28T11:00:00' }, '2027-01-28T14:00:00', ['start']]);
  });

  // A daily series whose 8 January was edited to an afternoon of its own.
  const EIGHTH = '2027-01-08T09:00:00';
  const days = Array.from({ length: 12 }, (_, i) => `202701${String(5 + i).padStart(2, '0')}T090000`);
  const daily = vevent(at('DTSTART', '20270105T090000'), 'DURATION:PT1H', 'RRULE:FREQ=DAILY;COUNT=12', 'SUMMARY:x', 'SEQUENCE:1');
  const editedOn = (date: string, clock: string) => vevent(at('RECURRENCE-ID', `202701${date}T090000`), at('DTSTART', clock), 'DURATION:PT1H', 'SUMMARY:own', 'SEQUENCE:1');
  const both = async (fields: UpdateEventFields, ...blocks: string[][]) => {
    const stored = record([daily, ...blocks]);
    const { text, result } = await split(stored, days, { fromOccurrence: EIGHTH, ...fields });
    return { text, result, plan: await makeServer(stored, days).client.planCalendarUpdate(UID, { fromOccurrence: EIGHTH, ...fields }) };
  };

  it('a start of its own that a new time zone moves is told once, as what it becomes', async () => {
    const fields = { start: EIGHTH, end: '2027-01-08T09:30:00', timeZone: 'Asia/Tokyo' };
    const { text, result, plan } = await both(fields, editedOn('08', '20270108T140000'));
    // 14:00 in Tokyo is 16:00 in Sydney, and 09:00 there is 11:00.
    const own = { what: [], now: { start: '2027-01-08T16:00:00' }, under: '2027-01-08T11:00:00' };
    assert.deepEqual(result.split?.keeps, own);
    assert.ok(text.includes(` The later ones have the change. The one of ${EIGHTH} was edited on its own and now starts at 2027-01-08T16:00:00. To change it, pass that event ID with occurrence "2027-01-08T11:00:00".`), text);
    assert.equal(text.split('2027-01-08T16:00:00').length, 2, text);
    assert.deepEqual([plan.series?.from?.keeps, plan.series?.zone?.retimed], [own, undefined]);
    // Another one is told among the edited ones still.
    const two = await both(fields, editedOn('08', '20270108T140000'), editedOn('10', '20270110T150000'));
    assert.deepEqual(two.result.series?.zone?.retimed, [{ of: '2027-01-10T09:00:00', start: '2027-01-10T17:00:00' }]);
  });

  it('a start of its own that a switch to all-day or timed changes is told once, as what it becomes', async () => {
    const { text, result, plan } = await both({ start: '2027-01-06' }, editedOn('08', '20270108T140000'));
    const own = { what: [], now: { start: '2027-01-08' }, under: '2027-01-06' };
    assert.deepEqual(result.split?.keeps, own);
    assert.match(text, / was edited on its own and now starts at 2027-01-08\. To change it, pass that event ID with occurrence "2027-01-06"\./);
    assert.deepEqual([plan.series?.from?.keeps, plan.series?.switched?.edited], [own, undefined]);
    // One stored in Los Angeles goes by its date there, a day before the one a listing showed.
    const abroad = await both({ start: '2027-01-07' }, swapped(editedOn('08', ''), { DTSTART: 'DTSTART;TZID=America/Los_Angeles:20270108T140000' }));
    assert.deepEqual(abroad.result.split?.keeps?.now, { start: '2027-01-08' });
    assert.equal(abroad.result.series?.switched?.redated, undefined, 'not told again among those now on another date');
    const allDay = [vevent('DTSTART;VALUE=DATE:20270105', 'DURATION:P1D', 'RRULE:FREQ=DAILY;COUNT=12', 'SUMMARY:x', 'SEQUENCE:1'),
      vevent('RECURRENCE-ID;VALUE=DATE:20270108', 'DTSTART;VALUE=DATE:20270109', 'DURATION:P1D', 'SUMMARY:own', 'SEQUENCE:1')];
    const timed = (await split(record(allDay, []), days.map(d => d.slice(0, 8)), { fromOccurrence: '2027-01-08', start: EIGHTH })).result;
    assert.deepEqual(timed.split?.keeps?.now, { start: '2027-01-09T00:00:00' });
    assert.equal(timed.series?.switched?.midnight, undefined, 'nor among those now at midnight');
    const away = await both({ start: '2027-01-08', title: 'NEW' }, editedOn('08', '20270109T140000'));
    assert.deepEqual(away.result.split?.keeps, { what: ['title'], now: { start: '2027-01-09' }, under: '2027-01-08' });
    assert.match(away.text, / keeps its own title, and now starts at 2027-01-09\. /);
    // On the date the series has there, it has nothing of its own left.
    assert.equal((await both({ start: '2027-01-08' }, editedOn('08', '20270108T140000'))).result.split?.keeps, undefined);
  });

  it('a length of its own in hours, which an all-day series does not show, is not one it keeps', async () => {
    const long = swapped(editedOn('08', '20270108T090000'), { 'DURATION:': 'DURATION:PT30H' });
    const { text, result, plan } = await both({ start: '2027-01-08', end: '2027-01-10' }, long);
    assert.deepEqual(result.split?.keeps, { what: [], now: { length: '1 day' }, under: '2027-01-08' });
    assert.match(text, / was edited on its own and now lasts 1 day\. /);
    assert.deepEqual([result.series?.length, plan.series?.length], Array(2).fill({ before: '1 hour', after: '2 days' }), 'nor counted among those that do');
    // With a day for each, it has the series' length.
    const day = await both({ start: '2027-01-08' }, long);
    assert.deepEqual([day.result.split?.keeps, day.result.series?.length], [undefined, { before: '1 hour', after: '1 day' }]);
    // Whole days are shown as before.
    const days = await both({ start: '2027-01-08' }, swapped(long, { 'DURATION:': 'DURATION:P2D' }));
    assert.deepEqual([days.result.split?.keeps?.what, days.result.series?.length?.keepOwn], [['length'], 1]);
  });

  it('one that had no length of its own takes none from the count of those that keep theirs', async () => {
    const renamed = swapped(own, { DTSTART: at('DTSTART', '20270128T090000') });
    const long = vevent(at('RECURRENCE-ID', '20270204T090000'), at('DTSTART', '20270204T090000'), 'DURATION:P2D', 'SUMMARY:x', 'SEQUENCE:1');
    const { text } = await split(record([x, renamed, long]), THURSDAYS, { fromOccurrence: FOURTH, start: '2027-01-28' });
    assert.match(text, / 1 edited occurrence keeps its own length\./);
  });

  it('names each value passed that it keeps, and none that it takes', async () => {
    const keeps = async (edited: string[], fields: UpdateEventFields, series = x) =>
      (await split(record([series, edited]), THURSDAYS, { fromOccurrence: FOURTH, ...fields })).result.split?.keeps?.what;
    const placed = inserted(x, 'LOCATION:Room 1', 'DESCRIPTION:Agenda');
    const all = inserted(swapped(own, { 'DURATION:': 'DURATION:PT2H' }), 'LOCATION:Hall', 'DESCRIPTION:Mine', 'TRANSP:TRANSPARENT', ...ALARM);
    assert.deepEqual(await keeps(all, { title: 'NEW', description: 'd', clearFields: ['location'], transparency: 'busy', start: '2027-01-28T11:00:00', end: '2027-01-28T12:30:00', reminders: [{ amount: 1, unit: 'hours' }] } as UpdateEventFields, placed),
      ['title', 'description', 'location', 'free/busy', 'start', 'length', 'reminders']);
    // Edited in its location alone, it follows a new title and a new time.
    const elsewhere = vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T090000'), 'DURATION:PT1H', 'SUMMARY:x', 'LOCATION:Hall', 'SEQUENCE:1');
    assert.equal(await keeps(elsewhere, { title: 'NEW', start: '2027-01-28T11:00:00' }), undefined);
    // Another edited occurrence is not the one named.
    assert.equal(await keeps(LATER, { title: 'NEW' }), undefined);
  });
});

describe('fromOccurrence: a move back onto dates the original still has, as in the web app', () => {
  const DAYS = ['05', '06', '07', '08', '09', '10', '11', '12'].map(d => `202701${d}T090000`);
  const daily = vevent(at('DTSTART', '20270105T090000'), 'DURATION:PT1H', 'RRULE:FREQ=DAILY;COUNT=8', 'SUMMARY:x', 'SEQUENCE:0');
  const day = (n: string) => `2027-01-${n}T09:00:00`;
  const move = (block: string[][], start: string) => split(record(block), DAYS, { fromOccurrence: day('08'), start });

  it('is taken, the original is cut by the occurrence named, and the dates both have are told', async () => {
    for (const [to, both] of [['07', ['2027-01-07']], ['06', ['2027-01-06', '2027-01-07']]] as const) {
      const { earlier, later, result, text } = await move([daily], day(to));
      assert.deepEqual([ruleOf(earlier[0]), ruleOf(later[0])], ['FREQ=DAILY;COUNT=3', 'FREQ=DAILY;COUNT=5']);
      assert.ok(later[0].includes(at('DTSTART', `202701${to}T090000`)));
      assert.deepEqual(result.split?.bothOn, { count: both.length, first: [...both] });
      assert.ok(text.includes(` Both series now have an occurrence on ${both.join(', ')}.`), text);
      const plan = await makeServer(record([daily]), DAYS).client.planCalendarUpdate(UID, { fromOccurrence: day('08'), start: day(to) });
      assert.deepEqual(plan.series?.from?.bothOn, result.split?.bothOn);
    }
  });

  it('goes by what each series lists: deleted ones, moved ones, and no more than twenty by name', async () => {
    const both = async (block: string[][], to: string) => (await move(block, day(to))).result.split?.bothOn?.first;
    assert.deepEqual(await both([inserted(daily, at('EXDATE', '20270106T090000'))], '06'), ['2027-01-07']);
    const away = vevent(at('RECURRENCE-ID', '20270106T090000'), at('DTSTART', '20270109T150000'), 'DURATION:PT1H', 'SUMMARY:x', 'SEQUENCE:0');
    assert.deepEqual(await both([daily, away], '06'), ['2027-01-07', '2027-01-09']);
    assert.equal(await both([daily], '09'), undefined, 'a move on shares none');
    const long = swapped(daily, { 'RRULE:': 'RRULE:FREQ=DAILY;COUNT=60' });
    const starts = Array.from({ length: 60 }, (_, i) => new Date(Date.UTC(2027, 0, 5 + i, 9)).toISOString().replace(/[-:]|\.\d{3}Z/g, ''));
    const { text, result } = await split(record([long]), starts, { fromOccurrence: '2027-02-04T09:00:00', start: day('05') });
    assert.deepEqual([result.split?.bothOn?.count, result.split?.bothOn?.first.length], [30, 20]);
    assert.match(text, /, 2027-01-24, …and 10 more\./);
  });

  it('names every date they share, one an edited occurrence of the new series is on before its start included', async () => {
    const twelve = swapped(daily, { 'RRULE:': 'RRULE:FREQ=DAILY;COUNT=12' });
    const starts = Array.from({ length: 12 }, (_, i) => `202701${String(5 + i).padStart(2, '0')}T090000`);
    const early = vevent(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '20270106T093000'), 'DURATION:PT1H', 'SUMMARY:x', 'SEQUENCE:0');
    const moved = await split(record([twelve, early]), starts, { fromOccurrence: day('12'), start: day('11') });
    assert.deepEqual(moved.result.split?.bothOn, { count: 2, first: ['2027-01-06', '2027-01-11'] });
  });

  it('names a date they share after a change that moves nothing', async () => {
    const early = vevent(at('RECURRENCE-ID', '20270111T090000'), at('DTSTART', '20270106T093000'), 'DURATION:PT1H', 'SUMMARY:x', 'SEQUENCE:0');
    const { text } = await split(record([daily, early]), DAYS, { fromOccurrence: day('08'), title });
    assert.match(text, / Both series now have an occurrence on 2027-01-06\.$/m);
  });

  it('goes by the dates a listing shows', async () => {
    // 09:00 in Los Angeles is the next day in Sydney.
    const abroad = vevent('DTSTART;TZID=America/Los_Angeles:20270105T090000', 'DURATION:PT1H', 'RRULE:FREQ=DAILY;COUNT=8', 'SUMMARY:x', 'SEQUENCE:0');
    const { result } = await split(record([abroad], []), DAYS, { fromOccurrence: '2027-01-09T04:00:00', start: '2027-01-08T04:00:00' });
    assert.deepEqual(result.split?.bothOn?.first, ['2027-01-08']);
    const allDay = vevent('DTSTART;VALUE=DATE:20270105', 'RRULE:FREQ=DAILY;COUNT=8', 'SUMMARY:x', 'SEQUENCE:0');
    const days = await split(record([allDay], []), DAYS.map(d => d.slice(0, 8)), { fromOccurrence: '2027-01-08', start: '2027-01-07' });
    assert.deepEqual(days.result.split?.bothOn?.first, ['2027-01-07']);
  });

  it('is refused, as a move on is, where a deleted occurrence is past the last year its date can be written in', async () => {
    const far = record([inserted(daily, 'EXDATE:99991231T235959Z')]);
    for (const start of [day('10'), day('06')]) {
      const { client, log } = makeServer(far, DAYS);
      const outcome = await client.updateCalendarEvent(UID, { fromOccurrence: day('08'), start }).then(() => 'accepted', (err: Error) => err.message);
      assert.match(outcome, /a deleted or edited occurrence of it is stored in a form that cannot be moved with the series\. Nothing was changed\.$/, start);
      assert.deepEqual(log, []);
    }
  });
});

describe('delete_calendar_event fromOccurrence', () => {
  it('ends the series, drops the later edits and hands the record back', async () => {
    const { blocks, content, result, creates, deletes, puts } = await cut(EDITED, THURSDAYS, FOURTH);
    assert.deepEqual(sorted(blocks), sorted([
      kept(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270126T220000Z', [at('EXDATE', '20270211')]: undefined }), kept(EARLIER),
    ]));
    assert.equal(creates.length + deletes.length, 0);
    assert.equal(puts[0].calendarObject.etag, '"v0"');
    assert.equal(puts[0].headers?.['Scheduling-Enabled'], 'F');
    assert.equal(content[0].text, `Deleted the occurrence of 2027-01-28T09:00:00 and every later one from a repeating event. Event ID: "${UID}", resource url: "${EVENT_URL}". `
      + 'The series now ends on 2027-01-27T09:00:00. Edited and deleted occurrences dropped with them: 1 edited occurrence and 1 exclusion for deleted occurrences.');
    assert.equal(content.length, 2);
    assert.equal(recordIn(content[1].text), EDITED.replace(/\r\n/g, '\n'));
    assert.deepEqual(result.from?.parts, { exclusions: 1, edited: 1 });
  });

  it('an edited occurrence can be named, which is not possible with occurrence', async () => {
    const { result, blocks } = await cut(EDITED, THURSDAYS, '2027-02-18T09:00:00');
    assert.deepEqual(result.from?.parts, { exclusions: 0, edited: 1 });
    assert.equal(blocks.length, 2);
  });

  it('is told apart: refused, unchanged, and not known, each with the record', async () => {
    const run = (options: ServerOptions) => makeServer(EDITED, THURSDAYS, options).client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence: FOURTH });
    for (const [onUpdate, message] of [[answers(412), /server returned 412/], [lost(false), /read as unchanged just afterwards, but the write may still land/]] as const) {
      await assert.rejects(() => run({ onUpdate }), (err: unknown) => {
        assert.ok(err instanceof SeriesWriteError);
        assert.match(err.message, message);
        assert.match(err.previousICalendar, /BEGIN:VCALENDAR/);
        return true;
      });
    }
    const other: OnWrite = (land) => { land(EDITED.replace('SUMMARY:Planning', 'SUMMARY:Other')); return { status: 204 }; };
    const content = deleteCalendarEventContent(await run({ onUpdate: other }), '');
    assert.match(content[0].text, /^Not confirmed: the delete of the occurrence of 2027-01-28T09:00:00 and every later one of "Planning" was sent, and what the calendar server now holds is neither/);
    assert.match(content[1].text, /previousICalendar/);
  });
});
