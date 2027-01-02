// Changing and deleting one occurrence of a repeating event and every later one (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { SeriesWriteError } from './caldav-record-write.js';
import { updateCalendarEventContent } from './caldav-write-text.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { InvalidInputError } from './coerce.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { dataProp, multistatus, resp } from './testing/caldav-fake-server.js';
import {
  accepted, answers, at, EARLIER, EDITED, EVENT_URL, FOURTH, inserted, lands, LOGIN, lost, makeServer,
  record, recordIn, refuses, SERIES, split, swapped, SYDNEY, THURSDAYS, title, UID, vevent, type OnWrite,
  type ServerOptions,
} from './testing/caldav-from-occurrence-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));
/** Stores it, then answers as a server does to the same request sent again. */
const storedButAnswers = (status: number): OnWrite => (land) => { land(); return { status }; };
async function refusesFields(stored: string, starts: string[], fields: UpdateEventFields, pattern: RegExp) {
  const { client, log } = makeServer(stored, starts);
  await assert.rejects(() => client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, ...fields }), (err: unknown) => {
    assert.ok(err instanceof InvalidInputError, `expected InvalidInputError, got ${err}`);
    assert.match(err.message, pattern);
    return true;
  });
  assert.deepEqual(log, []);
}

describe('fromOccurrence: what is refused', () => {
  const rule = (value: string, block = SERIES) => record([swapped(block, { 'RRULE:': `RRULE:${value}` })]);

  it('is one of three choices, and null is none', async () => {
    const { client, log } = makeServer(record([SERIES]), THURSDAYS);
    await assert.rejects(() => client.updateCalendarEvent(UID, { title, fromOccurrence: null }), /so the call must say which part[\s\S]*; or fromOccurrence, with that recurrenceId, for one other than the first and every later one\. Nothing was changed\./);
    await assert.rejects(() => client.updateCalendarEvent(UID, { title, fromOccurrence: FOURTH, occurrence: FOURTH }), /^InvalidInputError: occurrence and fromOccurrence were both passed/);
    await assert.rejects(() => client.updateCalendarEvent(UID, { title, fromOccurrence: FOURTH, occurrence: FOURTH, series: true }), /^InvalidInputError: series and occurrence and fromOccurrence were all passed/);
    await assert.rejects(() => client.deleteCalendarEvent(UID, undefined, undefined, { series: true, fromOccurrence: FOURTH }), /^InvalidInputError: series and fromOccurrence were both passed/);
    assert.deepEqual(log, []);
  });

  it('on an event that does not repeat', async () => {
    const single = record([vevent(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', 'SUMMARY:Once')]);
    await refuses(single, THURSDAYS, FOURTH, /^fromOccurrence was passed, but "Once" is not a repeating event[\s\S]*call again without fromOccurrence\.$/);
  });

  it('the first occurrence, the last, and one that is not an occurrence', async () => {
    const counted = rule('FREQ=WEEKLY;COUNT=8');
    await refuses(counted, THURSDAYS, '2027-01-07T09:00:00', /^"Planning" is a repeating event, but one occurrence of it and every later one cannot be (changed|deleted) here: that is its first occurrence\. To (change|delete) every occurrence, pass series: true in place of fromOccurrence/);
    await refuses(counted, THURSDAYS, '2027-02-25T09:00:00', /that is its last occurrence\. Pass occurrence in place of fromOccurrence/);
    const four = vevent(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Planning', 'SEQUENCE:3');
    const lastEdited = record([four, vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T110000'), 'DURATION:PT1H', 'SUMMARY:Own', 'SEQUENCE:3')]);
    const loose = record([swapped(four, { DTSTART: 'DTSTART:20270107T090000' })], []);
    for (const stored of [lastEdited, loose]) {
      await refuses(stored, THURSDAYS.slice(0, 4), FOURTH, /that is its last occurrence\. Pass occurrence in place of fromOccurrence/);
    }
    await refuses(rule('FREQ=WEEKLY;UNTIL=20270225T125959Z'), THURSDAYS, '2027-02-25T09:00:00', /that is its last occurrence/);
    await refuses(counted, THURSDAYS, '2027-01-29T09:00:00', /fromOccurrence "2027-01-29T09:00:00" (is not a current|does not name an) occurrence of/);
    await refuses(counted, THURSDAYS, '2027-01-21T09:00:00', /fromOccurrence "2027-01-21T09:00:00" /);
    await refuses(counted, THURSDAYS, 7, /^fromOccurrence must be a non-empty string/);
  });

  it('one with none left before it', async () => {
    const gone = inserted(SERIES, at('EXDATE', '20270107T090000'), at('EXDATE', '20270114T090000'));
    await refuses(record([gone]), THURSDAYS, FOURTH, /every occurrence before that one has been deleted\. To (change|delete) every occurrence left, pass series: true in place of fromOccurrence/);
    // An edited one is left, though its own start is excluded too.
    const { client } = makeServer(record([gone, EARLIER]), THURSDAYS);
    const result = await client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence: FOURTH }).catch((err: Error) => err);
    assert.ok(!(result instanceof Error), String(result));
  });

  it('a rule this server could not make, or that ends before it starts', async () => {
    await refuses(rule('FREQ=WEEKLY;BYSETPOS=1;BYDAY=TH'), THURSDAYS, FOURTH, /its repeat rule is not one create_calendar_event could make, so this server cannot work out where to cut the series/);
    await refuses(rule('FREQ=WEEKLY;UNTIL=20260101T000000Z'), THURSDAYS, FOURTH, /its repeat rule ends before its first occurrence/);
  });

  it('a number that cannot be raised', async () => {
    await refuses(record([swapped(SERIES, { 'SEQUENCE:': 'SEQUENCE:x' })]), THURSDAYS, FOURTH, /the revision number/);
    await refuses(record([swapped(SERIES, { 'SEQUENCE:': 'SEQUENCE:2147483647' })]), THURSDAYS, FOURTH, /the revision number/);
  });

  it('a series whose own block has no id, though an edited occurrence has one', async () => {
    await refuses(record([EARLIER, SERIES.filter(l => l !== `UID:${UID}`)]), THURSDAYS, FOURTH, /it is stored without an id/);
  });

  it('a deleted or edited occurrence that cannot be placed', async () => {
    await refuses(record([inserted(SERIES, 'EXDATE;TZID=Nowhere/Else:20270304T090000')]), THURSDAYS, FOURTH, /a deleted or edited occurrence of it is stored in a form that cannot be placed before or after that one/, undefined, { expands: record([SERIES]) });
  });

  it('someone else\'s series', async () => {
    const theirs = record([inserted(SERIES, 'ORGANIZER:mailto:boss@example.com', `ATTENDEE:mailto:${LOGIN}`)]);
    await refuses(theirs, THURSDAYS, FOURTH, /someone else organises it, and one occurrence and every later one of an invitation cannot be (changed|deleted): use occurrence for one or series for all/);
    const alone = await split(record([inserted(SERIES, `ORGANIZER:mailto:${LOGIN}`)]), THURSDAYS, { fromOccurrence: FOURTH, title });
    assert.ok(alone.later[0].includes(`ORGANIZER:mailto:${LOGIN}`), 'an organizer with no guests is no bar');
  });

  it('taking the rule off, and nothing to change', async () => {
    const stored = record([SERIES]);
    await refusesFields(stored, THURSDAYS, { clearFields: ['recurrenceRule'] }, /^recurrenceRule cannot be cleared with fromOccurrence\. To end the series before that occurrence, call delete_calendar_event with the same fromOccurrence\./);
    await refusesFields(stored, THURSDAYS, { notify: false }, /^Nothing to change from that occurrence on/);
    await refusesFields(stored, THURSDAYS, { start: '2027-01-29T09:00:00', moveSeriesTo: true }, /with fromOccurrence, a start on another date needs no flag/);
  });
});

describe('fromOccurrence: a change that lands in part', () => {
  const update = (options: ServerOptions, stored = EDITED) => {
    const server = makeServer(stored, THURSDAYS, options);
    return { ...server, run: () => server.client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, title }) };
  };
  type Outcome = Awaited<ReturnType<ReturnType<typeof update>['run']>> | Error;
  const outcomeOf = (server: ReturnType<typeof update>): Promise<Outcome> => server.run().catch((err: Error) => err);
  const textOf = async (server: ReturnType<typeof update>, outcome?: Outcome) => {
    const result = outcome ?? await accepted(server.run());
    if (result instanceof Error) assert.fail(result.message);
    assert.equal(result.split, undefined);
    const content = updateCalendarEventContent(result, '');
    // Every result of one that did not finish hands the record back.
    assert.equal(content.length, 2);
    assert.equal(recordIn(content[1].text), EDITED.replace(/\r\n/g, '\n'));
    return { text: content[0].text };
  };
  const OTHER = swapped(SERIES, { SUMMARY: 'SUMMARY:Other' });
  const newUrls = (server: ReturnType<typeof update>) => [...server.held.keys()].filter(url => url !== EVENT_URL);
  const originalIs = (server: ReturnType<typeof update>, data: string) => assert.equal(server.held.get(EVENT_URL)!.data, data);

  /** An undone change: an error that hands the record back, as the SeriesWriteError handler returns it. */
  const undone = (server: ReturnType<typeof update>, message: RegExp) => assert.rejects(server.run, (err: unknown) => {
    assert.ok(err instanceof SeriesWriteError, `expected SeriesWriteError, got ${err}`);
    assert.match(err.message, message);
    assert.equal(err.previousICalendar.replace(/\r?\n/g, '\n').trim(), EDITED.replace(/\r\n/g, '\n'));
    return true;
  });
  const REFUSALS = [400, 403, 404, 408, 409, 412, 423, 429];

  it('the new series is refused: an error, and nothing is touched', async () => {
    const server = update({ onCreate: answers(403) });
    await undone(server, /^Nothing was changed: the new series for the occurrence of 2027-01-28T09:00:00 and every later one of "Planning" could not be stored\. Failed to create calendar event: server returned 403\.$/);
    assert.deepEqual(server.log, ['create']);
  });

  it('the new series gets an error but reads back as sent: the change goes on', async () => {
    for (const onCreate of [lost(true), ...[500, ...REFUSALS].map(storedButAnswers)]) {
      const server = update({ onCreate });
      const result = await outcomeOf(server);
      assert.deepEqual(server.log, ['create', 'update']);
      assert.ok(!(result instanceof Error) && result.split);
    }
  });

  it('the new series cannot be shown stored: the original is left alone, and the new id is given', async () => {
    for (const [onCreate, why] of [[lost(false), /gave an error \(CalDAV request failed: "socket hang up"\), and it read as not stored just afterwards, though it may still be stored/],
      [(() => ({ status: 201 })) as OnWrite, /was sent, and it read as not stored just afterwards/]] as const) {
      const server = update({ onCreate });
      const { text } = await textOf(server);
      assert.match(text, /^Not confirmed: the new series for the occurrence of 2027-01-28T09:00:00/);
      assert.match(text, why);
      assert.match(text, /The original series was not changed\. Look for event ID "\S+@fastmail-mcp" with get_calendar_event before trying again: if it is there, those occurrences are listed twice until it is deleted with delete_calendar_event and series: true\./);
      assert.deepEqual(server.log, ['create']);
      originalIs(server, EDITED);
    }
    const unreadable = update({ onRead: () => ({ status: 500, body: '' }), onCreate: lost(true) });
    assert.match((await textOf(unreadable)).text, /the read that would show it failed\. The original series was not changed/);
    assert.deepEqual(unreadable.log, ['create'], 'nothing is removed that no read has shown');
  });

  it('the new series is refused and no read can show it absent: the new id is given', async () => {
    const server = update({ onCreate: storedButAnswers(412), onRead: () => ({ status: 500, body: '' }) });
    const outcome = await outcomeOf(server);
    assert.ok(!(outcome instanceof Error), 'the new id is lost in an error');
    const { text } = await textOf(server, outcome);
    assert.match(text, /^Not confirmed: the new series [\s\S]* gave an error \(Failed to create calendar event: server returned 412\), and the read that would show it failed\. The original series was not changed\. Look for event ID "\S+@fastmail-mcp" with get_calendar_event/);
    assert.deepEqual([server.log, newUrls(server).length], [['create'], 1]);
    const other = update({ onCreate: (land, sent) => { land(sent.replace('SUMMARY:Planning', 'SUMMARY:Other')); return { status: 412 }; } });
    await undone(other, /^Nothing was changed: the new series [\s\S]*so it was removed again/);
    assert.deepEqual([other.log, newUrls(other)], [['create', 'delete'], []]);
  });

  it('the new series could not be read at first and is then found: it is removed by what that read showed', async () => {
    let reads = 0;
    const server = update({ onCreate: lost(true), onRead: () => { reads += 1; return reads === 1 ? { status: 500, body: '' } : undefined; } });
    await undone(server, /^Nothing was changed: the new series [\s\S]*the read that would show it failed, so it was removed again/);
    assert.deepEqual([server.log, newUrls(server)], [['create', 'delete'], []]);
  });

  it('the new series is stored as something else: it is removed again, and nothing was changed', async () => {
    const onCreate: OnWrite = (land, sent) => { land(sent.replace('SUMMARY:Planning', 'SUMMARY:Other')); return { status: 201 }; };
    const server = update({ onCreate });
    await undone(server, /^Nothing was changed: the new series [\s\S]*was sent, but what the calendar server now holds is not what was asked for, so it was removed again and the original series was left as it is\.$/);
    assert.deepEqual([server.log, newUrls(server)], [['create', 'delete'], []]);
    assert.equal(server.deletes[0].headers?.['Scheduling-Enabled'], 'F');
    // One read with no etag is not deleted: the delete would take whatever is there by then.
    const bare = update({ onCreate, onRead: (_log, urls) => ({ body: multistatus(resp(new URL(urls[urls.length - 1]).pathname, dataProp(record([OTHER])))) }) });
    assert.match((await textOf(bare)).text, /^Not confirmed: /);
    assert.deepEqual(bare.log, ['create']);
    const stuck = update({ onCreate, onDelete: answers(500) });
    assert.match((await textOf(stuck)).text, /^Not confirmed: the new series [\s\S]*The original series was not changed\. Look for event ID/);
    originalIs(stuck, EDITED);
  });

  it('the original is refused and reads as it was: the new series is removed again', async () => {
    const server = update({ onUpdate: answers(412) });
    await undone(server, /^Nothing was changed: the original series could not be ended before the occurrence of 2027-01-28T09:00:00, so the new series [\s\S]* was removed again\. Failed to update calendar event: server returned 412\.$/);
    assert.deepEqual([server.log, newUrls(server)], [['create', 'update', 'delete'], []]);
    originalIs(server, EDITED);
  });

  it('the original is ended though the answer is a refusal: done, and the new series stays', async () => {
    for (const status of REFUSALS) {
      const server = update({ onUpdate: storedButAnswers(status) });
      const result = await outcomeOf(server);
      assert.deepEqual([server.log, newUrls(server).length], [['create', 'update'], 1], String(status));
      assert.ok(!(result instanceof Error) && result.split, String(status));
    }
  });

  it('the original is refused and does not read as it was: the new series stays, and both are named', async () => {
    const changed: OnWrite = (land) => { land(EDITED.replace('SUMMARY:Planning', 'SUMMARY:Other')); return { status: 412 }; };
    for (const [options, why] of [[{ onUpdate: changed }, /server returned 412\), and what the calendar server now holds is neither the series as it was nor what was asked for\./],
      [{ onUpdate: storedButAnswers(412), onRead: (log: string[]) => (log.includes('update') ? { status: 500, body: '' } : undefined) }, /server returned 412\), and the read that would show it failed\./]] as const) {
      const server = update(options);
      const outcome = await outcomeOf(server);
      assert.deepEqual([server.log, newUrls(server).length], [['create', 'update'], 1]);
      const { text } = await textOf(server, outcome);
      assert.match(text, /^Not confirmed: the new series [\s\S]* is stored, event ID "\S+@fastmail-mcp", but whether the original series now ends before it is unknown: /);
      assert.match(text, why);
    }
  });

  it('the original is refused and the removal is not shown: whether the new series is there is unknown', async () => {
    const said = /^Not as asked: the original series was not ended before the occurrence of 2027-01-28T09:00:00 \(Failed to update calendar event: server returned 412\), so the new series [\s\S]*, event ID "\S+@fastmail-mcp", was to be removed again, and whether it is still there is unknown\. Look for that ID with get_calendar_event: if it is not there, nothing was changed\. If it is, the occurrences from 2027-01-28T09:00:00 on are listed twice: to finish the change, call delete_calendar_event on the original with fromOccurrence "2027-01-28T09:00:00"; to go back, delete the new series with series: true\./;
    // The delete was done, whatever its answer, and only the read after it failed.
    for (const onDelete of [lands, storedButAnswers(412), storedButAnswers(503)]) {
      const gone = update({ onUpdate: answers(412), onDelete, onRead: log => (log.includes('delete') ? { status: 500, body: '' } : undefined) });
      const outcome = await outcomeOf(gone);
      assert.ok(!(outcome instanceof Error), 'said to be undone with no read showing it');
      assert.match((await textOf(gone, outcome)).text, said);
      assert.deepEqual(newUrls(gone), []);
      originalIs(gone, EDITED);
    }
    const refused = update({ onUpdate: answers(412), onDelete: answers(503) });
    assert.match((await textOf(refused)).text, said);
    assert.equal(newUrls(refused).length, 1);
    const shown = update({ onUpdate: answers(412), onDelete: storedButAnswers(503) });
    await undone(shown, /was removed again/);
  });

  it('the original gives no answer: the new series is never removed, whatever the read shows', async () => {
    const cases: Array<[OnWrite, RegExp]> = [
      [lost(false), /the write gave an error \(CalDAV request failed: "socket hang up"\), and the original read as unchanged just afterwards, though the write may still land/],
      [(() => ({ status: 204 })) as OnWrite, /unknown: the original read as unchanged just afterwards, though the write may still land/],
      [(land => { land(EDITED.replace('SUMMARY:Planning', 'SUMMARY:Other')); return { status: 204 }; }) as OnWrite, /unknown: what the calendar server now holds is neither the series as it was nor what was asked for/],
    ];
    for (const [onUpdate, why] of cases) {
      const server = update({ onUpdate });
      const { text } = await textOf(server);
      assert.match(text, /^Not confirmed: the new series [\s\S]* is stored, event ID "\S+", but whether the original series now ends before it is unknown: /);
      assert.match(text, why);
      assert.match(text, /Check both with list_calendar_events\. If the original does end before it, the change is done, and the new series must stay\. If both are stored in full, the occurrences from 2027-01-28T09:00:00 on are listed twice: to finish the change, /);
      assert.deepEqual([server.log, newUrls(server).length], [['create', 'update'], 1]);
    }
    const unreadable = update({ onRead: log => (log.includes('update') ? { status: 500, body: '' } : undefined) });
    assert.match((await textOf(unreadable)).text, /unknown: the read that would show it failed\./);
    assert.deepEqual(unreadable.log, ['create', 'update']);
  });

  it('the original gives an error but reads back as ended: done', async () => {
    assert.ok((await accepted(update({ onUpdate: lost(true) }).run())).split);
  });
});
