// Changing and deleting a whole repeating event (#146).

import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { SeriesWriteError, seriesWriteErrorResult } from './caldav-record-write.js';
import { deleteCalendarEventContent, updateCalendarEventContent } from './caldav-write-text.js';
import type { UpdateCalendarEventResult, UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { dataProp, etagProp, multistatus, resp } from './testing/caldav-fake-server.js';
import {
  accepted, at, change, changeAll, EDITED, EVENT_URL, FOLLOWER, GUEST, inserted, LOGIN, makeServer, OURS,
  OWN, record, refuses, refusesAll, refusesDelete, SERIES, SINGLE, swapped, SYDNEY, title, UID, vevent,
  type OnWrite,
} from './testing/caldav-whole-series-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

describe('a whole-series write judged by what the server then stores', () => {
  const lost: OnWrite = () => { throw new Error('socket hang up'); };
  const lostAfter: OnWrite = (land) => { land(); throw new Error('socket hang up'); };
  const answers = (status: number, applied: boolean): OnWrite => (land) => { if (applied) land(); return { status }; };
  const KEPT = `${EDITED}\r\n`;
  const remove = (onWrite: OnWrite) => makeServer(EDITED, undefined, onWrite).client.deleteCalendarEvent(UID, undefined, undefined, { series: true });
  const UPDATES: UpdateEventFields[] = [{ title }, { start: '2027-01-07T11:00:00', end: '2027-01-07T12:30:00' }, { reminders: [{ amount: 1, unit: 'hours' }], replaceReminders: true },
    { recurrenceRule: { frequency: 'weekly', interval: 2 } }, { clearFields: ['recurrenceRule'] }];
  const update = (fields: UpdateEventFields, onWrite: OnWrite) => makeServer(EDITED, undefined, onWrite).client.updateCalendarEvent(UID, { series: true, ...fields });
  const failsWithRecord = (pattern: RegExp) => (err: unknown) => {
    assert.ok(err instanceof SeriesWriteError, `expected SeriesWriteError, got ${err}`);
    assert.match(err.message, pattern);
    assert.equal(err.previousICalendar, KEPT);
    return true;
  };

  it('one that landed behind an error or a lost answer is the success it is', async () => {
    for (const onWrite of [answers(500, true), lostAfter]) {
      const removed = await accepted(remove(onWrite));
      assert.equal(removed.series?.failure, undefined);
      assert.equal(removed.series?.previousICalendar, KEPT);
      for (const fields of UPDATES) assert.equal((await accepted(update(fields, onWrite))).unconfirmed, undefined, JSON.stringify(fields));
    }
  });

  it('one that failed and changed nothing is the failure, with the record from before', async () => {
    for (const onWrite of [answers(500, false), lost]) {
      const failure = /(returned 500|socket hang up)[\s\S]*The series read as unchanged just afterwards, but the write may still land: check it with list_calendar_events before trying again\.$/;
      await assert.rejects(() => remove(onWrite), failsWithRecord(failure));
      for (const fields of UPDATES) await assert.rejects(() => update(fields, onWrite), failsWithRecord(failure));
    }
    await assert.rejects(() => remove(answers(412, false)), failsWithRecord(/server returned 412/));
    await assert.rejects(() => update({ title }, answers(412, false)), failsWithRecord(/server returned 412/));
  });

  it('a success answer that stored nothing is not reported as done', async () => {
    for (const status of [202, 204, 207]) {
      await assert.rejects(() => remove(answers(status, false)), failsWithRecord(/^The calendar server answered the delete as a success, but "Planning" read as unchanged just afterwards\. The write may still land: check it with list_calendar_events before trying again\.$/));
      for (const fields of UPDATES) await assert.rejects(() => update(fields, answers(status, false)), failsWithRecord(/^The calendar server answered the update as a success, [\s\S]*may still land/));
    }
  });

  it('one the read cannot settle says so, and carries the record', async () => {
    const other = EDITED.replace(/SUMMARY:Planning\r/g, 'SUMMARY:Someone else\r');
    const cases: Array<[OnWrite, RegExp]> = [
      [(land) => { land(other); return { status: 204 }; }, /was sent, and what the calendar server now holds is neither the series as it was nor what was asked for/],
      [(land) => { land(other); throw new Error('socket hang up'); }, /gave an error \(.*socket hang up.*\), and what the calendar server now holds/],
    ];
    for (const [onWrite, why] of cases) {
      // A delete is settled by it: the record is still there.
      await assert.rejects(() => remove(onWrite), failsWithRecord(/ read as still stored \(changed since it was first read\) just afterwards[.,] (but the|The) write may still land/));
      const changedTo = await accepted(update({ clearFields: ['recurrenceRule'] }, onWrite));
      assert.match(changedTo.unconfirmed!.failure, why);
      assert.match(updateCalendarEventContent(changedTo, '')[0].text, /^Not confirmed: the update of every occurrence of "Planning" (?![\s\S]*One event is left)/);
      assert.equal(changedTo.unconfirmed!.previousICalendar, KEPT);
    }
    const unread = () => {
      const { client } = makeServer(EDITED, undefined, (land) => { (client as any).client.fetchCalendarObjects = async () => { throw new Error('offline'); }; land(); return { status: 204 }; });
      return client;
    };
    const removed = await accepted(unread().deleteCalendarEvent(UID, undefined, undefined, { series: true }));
    assert.match(removed.series!.failure!, /^Not confirmed: the delete of every occurrence of "Planning" was sent, and the read that would show it failed, so whether it was done is unknown;/);
    const content = deleteCalendarEventContent(removed, '');
    assert.ok(content[0].text.startsWith('Not confirmed: ') && !content[0].text.includes('deleted, every'), content[0].text);
    assert.deepEqual(JSON.parse(content[1].text), { previousICalendar: KEPT });
    assert.match((await accepted(unread().updateCalendarEvent(UID, { series: true, title }))).unconfirmed!.failure, /was sent, and the read that would show it failed, so whether it was done is unknown; check it with list_calendar_events\.$/);
    assert.match((await accepted(update({ title }, (land) => { land(null as unknown as string); return { status: 500 }; }))).unconfirmed?.failure ?? '', /, and the calendar server no longer holds the event, so whether/);
  });

  it('a stored copy the server spelled its own way still counts as the change', async () => {
    const respell: OnWrite = (land, sent) => {
      land(sent!.replaceAll('DURATION:PT1H30M', 'DURATION:PT5400S').replace('RRULE:FREQ=WEEKLY\r', 'RRULE:WKST=MO;INTERVAL=1;FREQ=WEEKLY\r').replace(/^DTSTAMP:[^\r]*/gm, 'DTSTAMP:20270101T000000Z'));
      return { status: 204 };
    };
    assert.equal((await accepted(update({ end: '2027-01-07T10:30:00' }, respell))).unconfirmed, undefined);
    const dropsExclusion: OnWrite = (land, sent) => { land(sent!.replace(/^EXDATE.*\r\n/m, '')); return { status: 204 }; };
    assert.match((await accepted(update({ title }, dropsExclusion))).unconfirmed?.failure ?? '', /^Not confirmed/);
  });

  const readsAs = async (stored: string, fields: UpdateEventFields, alter: (sent: string) => string) => {
    const { client } = makeServer(stored, undefined, (land, sent) => { land(alter(sent!)); return { status: 204 }; });
    return (await accepted(client.updateCalendarEvent(UID, { series: true, ...fields }))).unconfirmed?.failure;
  };

  it('a stored copy with other occurrences or other people than were sent is not confirmed', async () => {
    const intoMaster = (line: string) => (sent: string) => sent.replace('RRULE:FREQ=WEEKLY\r\n', `RRULE:FREQ=WEEKLY\r\n${line}\r\n`);
    const own = record([inserted(SERIES, OURS, `ATTENDEE;CN="Owner";PARTSTAT=ACCEPTED:mailto:${LOGIN}`), OWN]);
    const cases: Array<[string, string, (sent: string) => string]> = [
      ['an extra date', EDITED, intoMaster(at('RDATE', '20270301T090000'))],
      ['an exclusion rule', EDITED, intoMaster('EXRULE:FREQ=MONTHLY')],
      ['a second rule', EDITED, intoMaster('RRULE:FREQ=DAILY')],
      ['a range', EDITED, sent => sent.replace('RECURRENCE-ID;', 'RECURRENCE-ID;RANGE=THISANDFUTURE;')],
      ['an organizer', EDITED, intoMaster('ORGANIZER:mailto:boss@example.com')],
      ['a guest', EDITED, intoMaster(GUEST)],
      ['another answer from a person', own, sent => sent.replace('PARTSTAT=ACCEPTED', 'PARTSTAT=DECLINED')],
      ['a zone with the same time that day', EDITED, sent => sent.replace(at('DTSTART', '20270107T090000'), 'DTSTART;TZID=Asia/Magadan:20270107T090000')],
    ];
    for (const [name, stored, alter] of cases) {
      assert.match(await readsAs(stored, { title }, alter) ?? 'reported as done', /^Not confirmed/, name);
      assert.equal(await readsAs(stored, { title }, sent => sent), undefined, name);
    }
    // The same person as the server may write them back.
    assert.equal(await readsAs(own, { title }, sent => sent.replace(/ATTENDEE;.*/, `ATTENDEE;PARTSTAT=ACCEPTED;SCHEDULE-STATUS=1.1;CN=Owner:MAILTO:${LOGIN}`)), undefined);
  });

  it('a start that names no instant is compared as it is written', async () => {
    const floating = record([vevent('DTSTART:20270105T090000', 'DTEND:20270105T100000', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3')], []);
    const fields = { start: '2027-01-05T11:00:00', end: '2027-01-05T12:00:00' };
    assert.match(await readsAs(floating, fields, sent => sent.replace('DTSTART:20270105T110000', 'DTSTART:20270105T030000')) ?? 'reported as done', /^Not confirmed/);
    assert.equal(await readsAs(floating, fields, sent => sent), undefined);
  });

  it('a rule\'s weekdays compare in any order, with or without a plus sign', async () => {
    const weekly = record([swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;BYDAY=TU,TH', EXDATE: undefined })]);
    assert.equal(await readsAs(weekly, { title }, sent => sent.replace('BYDAY=TU,TH', 'BYDAY=TH,TU')), undefined);
    assert.match(await readsAs(weekly, { title }, sent => sent.replace('BYDAY=TU,TH', 'BYDAY=TH,WE')) ?? 'reported as done', /^Not confirmed/);
    const monthly = record([swapped(SERIES, { RRULE: 'RRULE:FREQ=MONTHLY;BYDAY=+1TH', EXDATE: undefined })]);
    assert.equal(await readsAs(monthly, { title }, sent => sent.replace('+1TH', '1TH')), undefined);
    assert.match(await readsAs(monthly, { title }, sent => sent.replace('+1TH', '-1TH')) ?? 'reported as done', /^Not confirmed/);
  });

  it('a series in a time zone this server cannot resolve is judged as any other', async () => {
    const nowhere = record([SERIES.map(l => l.replace(SYDNEY, 'AUS Eastern Standard Time'))], []);
    assert.equal(await readsAs(nowhere, { title }, sent => sent), undefined);
    assert.match(await readsAs(nowhere, { title }, sent => sent.replace('Standard Time:20270107T09', 'Standard Time:20270107T10')) ?? 'reported as done', /^Not confirmed/);
  });

  it('a change of reminders is judged on the reminders, and nothing on the number', async () => {
    const reminders = [{ amount: 1, unit: 'hours' }];
    assert.match(await readsAs(EDITED, { reminders, replaceReminders: true, title }, sent => sent.replace('-PT1H', '-PT2H')) ?? 'reported as done', /^Not confirmed/);
    assert.equal(await readsAs(EDITED, { title }, sent => sent.replace(/SEQUENCE:4/g, 'SEQUENCE:9').replace(/DTSTAMP:\w+/g, 'DTSTAMP:20270101T000000Z')), undefined);
    const mark = 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE';
    const follows = record([SERIES.flatMap(l => (l === 'BEGIN:VALARM' ? ['X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE', l] : l === 'END:VALARM' ? [mark, l] : [l]))]);
    assert.equal(await readsAs(follows, { title }, sent => sent.replace('-PT15M', '-PT30M')), undefined, 'the default alarm is the server\'s own');
    assert.match(await readsAs(follows, { title }, sent => sent.replace('ALERTS;VALUE=BOOLEAN:TRUE', 'ALERTS;VALUE=BOOLEAN:FALSE')) ?? 'reported as done', /^Not confirmed/);
    // A write that moves neither the number nor a stamp is still told from one that stored nothing.
    await assert.rejects(() => readsAs(EDITED, { transparency: 'free' }, () => EDITED), /read as unchanged just afterwards/);
  });

  it('the read after the write is judged on the record it asked for, not on another in the answer', async () => {
    const path = new URL(EVENT_URL).pathname;
    const other = resp(path.replace('series.ics', 'b.ics'), etagProp('"b"') + dataProp(EDITED));
    let sent: string | undefined;
    const store: OnWrite = (land, data) => { land(); sent = data; return { status: 204 }; };
    const back = (body: () => string) => makeServer(EDITED, undefined, store, () => ({ body: multistatus(body()) })).client;
    const updated = await accepted(back(() => other + resp(path, etagProp('"v1"') + dataProp(sent!))).updateCalendarEvent(UID, { series: true, title }));
    assert.equal(updated.unconfirmed, undefined);
    const missing = (at: string) => `<d:response><d:href>${at}</d:href><d:status>HTTP/1.1 404 Not Found</d:status></d:response>`;
    const remove = (body: string) => accepted(back(() => body).deleteCalendarEvent(UID, undefined, undefined, { series: true }));
    assert.equal((await remove(other + missing(path))).series?.failure, undefined, 'its own not-found, beside another record');
    assert.match((await remove(other)).series?.failure ?? '', /^Not confirmed: .*the read that would show it did not return the event/);
    assert.match((await remove(missing(path.replace('series.ics', 'b.ics')))).series?.failure ?? '', /^Not confirmed/, 'the not-found of another record');
    assert.equal((await remove('')).series?.failure, undefined, 'an empty answer holds no record');
  });

  it('a read after the write that itself fails never shows a delete done', async () => {
    for (const status of [404, 410, 503]) {
      const { client } = makeServer(EDITED, undefined, () => ({ status: 204 }), () => ({ status, body: 'no', contentType: 'text/plain' }));
      const removed = await accepted(client.deleteCalendarEvent(UID, undefined, undefined, { series: true }));
      assert.match(removed.series?.failure ?? '', /^Not confirmed: .*the read that would show it failed/, String(status));
    }
  });

  it('the failure\'s result is an error holding the record as data', () => {
    assert.deepEqual(seriesWriteErrorResult('why', new SeriesWriteError('raw', KEPT)),
      { isError: true, content: [{ type: 'text', text: 'why' }, { type: 'text', text: JSON.stringify({ previousICalendar: KEPT }) }] });
  });
});

describe('what a whole-series write says and refuses', () => {
  const start = '2027-01-07T11:00:00';
  const until = (value: string) => swapped(SERIES, { RRULE: `RRULE:FREQ=WEEKLY;UNTIL=${value}` });
  const planOf = (stored: string, fields: UpdateEventFields) => accepted(makeServer(stored).client.planCalendarUpdate(UID, { series: true, ...fields }));

  it('a stored start that is not a time is called unreadable, never quoted', async () => {
    const odd = record([swapped(SERIES, { DTSTART: 'DTSTART:20270105T090000 (already cancelled by you)' })]);
    assert.equal((await planOf(odd, { title })).series?.firstStart.before, 'an unreadable start');
    assert.equal((await accepted(makeServer(odd).client.planCalendarDelete(UID, undefined, true))).series?.firstStart.before, 'an unreadable start');
  });

  it('a delete planned with both scopes is refused as the write is', async () => {
    await assert.rejects(() => makeServer(EDITED).client.planCalendarDelete(UID, undefined, true, '2027-01-28T09:00:00'), /^InvalidInputError: series and occurrence were both passed/);
  });

  it('a series whose times create refuses is not called remakeable, before the delete or after', async () => {
    const plain = { EXDATE: undefined };
    const cases: Array<[string, string[], boolean]> = [
      ['a skipped start', swapped(SERIES, { ...plain, DTSTART: at('DTSTART', '20271003T023000') }), true],
      ['a crossing', swapped(SERIES, { ...plain, DTSTART: at('DTSTART', '20271003T013000'), DURATION: at('DTEND', '20271003T043000') }), true],
      ['a crossing stored as a length', swapped(SERIES, { ...plain, DTSTART: at('DTSTART', '20271003T013000'), DURATION: 'DURATION:PT2H' }), true],
      ['an end in the second pass', swapped(SERIES, { ...plain, DTSTART: at('DTSTART', '20270404T013000'), DURATION: 'DURATION:PT2H' }), true],
      ['a skipped end', swapped(SERIES, { ...plain, DTSTART: at('DTSTART', '20271003T013000'), DURATION: at('DTEND', '20271003T023000') }), true],
      ['no end', swapped(SERIES, { ...plain, DURATION: undefined }), false],
      ['floating', swapped(SERIES, { ...plain, DTSTART: 'DTSTART:20270107T090000' }), true],
      // Read in a zone, that end would be before the start.
      ['floating, ending with its first occurrence', swapped(SERIES, { ...plain, DTSTART: 'DTSTART:20270107T090000', RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270107T090000Z' }), true],
      ['an alias of a zone', SERIES.map(l => l.replace(SYDNEY, 'NZ')), true],
      ['plain', SERIES, true],
    ];
    for (const [name, series, remakeable] of cases) {
      const { client } = makeServer(record([series]));
      assert.equal((await accepted(client.planCalendarDelete(UID, undefined, true))).series?.notRemakeable, remakeable ? undefined : true, name);
      assert.equal((await accepted(client.deleteCalendarEvent(UID, undefined, undefined, { series: true }))).series?.remakeable, remakeable, name);
    }
  });

  it('an event with an exclusion rule left on it is not made to repeat', async () => {
    await refuses(record([inserted(SINGLE, 'EXRULE:FREQ=MONTHLY')]), { recurrenceRule: { frequency: 'weekly' } }, /^"Once" cannot be made to repeat here: it excludes occurrences by a rule, which this server cannot make\. Nothing was changed\.$/);
  });

  it('an empty recurrenceRule is refused rather than written as a change', async () => {
    for (const recurrenceRule of ['', '  ']) {
      await refuses(record([SINGLE]), { recurrenceRule }, /^recurrenceRule is empty\. /);
      await refuses(record([SINGLE]), { recurrenceRule, title }, /^recurrenceRule is empty\. /);
      await refusesAll(EDITED, { recurrenceRule, title }, /^recurrenceRule is empty\. /);
    }
  });

  it('a time move is refused where the rule\'s end cannot be placed on the series\' clock', async () => {
    const cannot = /the end of its repeat rule is stored in a form that cannot be moved with the series\. Nothing was changed\.$/;
    await refusesAll(record([until('20270210T090000')]), { start }, cannot);
    await changeAll(record([until('20270210T090000')]), { title });
  });

  it('an exclusion in UTC of an occurrence daylight saving moved keeps to the series\' clock', async () => {
    // 3 October 2027: Sydney skips 02:00 to 03:00, so that day's 02:30 occurrence is at 03:30.
    const sydney = vevent(at('DTSTART', '20270926T023000'), 'DURATION:PT20M', 'RRULE:FREQ=WEEKLY', 'EXDATE:20271002T163000Z', 'SEQUENCE:3');
    const named = vevent('RECURRENCE-ID:20271002T163000Z', at('DTSTART', '20271005T100000'), 'DURATION:PT20M', 'SEQUENCE:3');
    const { blocks } = await changeAll(record([sydney, named]), { start: '2027-09-26T03:30:00' });
    assert.ok(blocks[0].includes('EXDATE:20271002T163000Z'), blocks[0].join('\n'));
    assert.ok(blocks[1].includes('RECURRENCE-ID:20271002T163000Z'), blocks[1].join('\n'));
    // Nuuk skips 23:00 to midnight on 27 March 2027, which puts that occurrence on the next date.
    const nuuk = vevent('DTSTART;TZID=America/Nuuk:20270320T233000', 'DURATION:PT20M', 'RRULE:FREQ=WEEKLY', 'EXDATE:20270328T013000Z', 'SEQUENCE:3');
    const moved = await changeAll(record([nuuk], []), { start: '2027-03-20T22:30:00', end: '2027-03-20T22:50:00', timeZone: 'America/Nuuk' });
    assert.ok(moved.blocks[0].includes('EXDATE:20270328T003000Z'), moved.blocks[0].join('\n'));
  });

  it('a changed length is stated, before and after, by the plan and the result', async () => {
    const daily = record([swapped(SERIES, { RRULE: 'RRULE:FREQ=DAILY' })]);
    const fields = { start: '2027-01-07T09:00:00', end: '2027-01-11T10:30:00' };
    const length = { before: '1 hour', after: '4 days 1 hour 30 minutes' };
    assert.deepEqual((await planOf(daily, fields)).series?.length, length);
    const { result } = await changeAll(daily, fields);
    assert.deepEqual(result.series, { length });
    assert.match(updateCalendarEventContent(result, '')[0].text, /The series' length changed from 1 hour to 4 days 1 hour 30 minutes\.(?! \d+ edited)/);
    assert.equal((await changeAll(daily, { start })).result.series, undefined, 'a move alone changes no length');
  });

  it('a changed length counts the edited occurrences that keep their own, and is the one event\'s where the repeat goes', async () => {
    const longer = swapped(OWN, { DURATION: 'DURATION:PT3H' });
    const length = { before: '1 hour', after: '2 hours' };
    const end = '2027-01-07T11:00:00';
    const allDay = vevent(at('RECURRENCE-ID', '20270218T090000'), 'DTSTART;VALUE=DATE:20270218', 'SEQUENCE:3');
    const textOf = (result: UpdateCalendarEventResult) => updateCalendarEventContent(result, '')[0].text;
    const one = record([SERIES, FOLLOWER, longer]);
    assert.deepEqual((await planOf(one, { end })).series?.length, { ...length, keepOwn: 1 });
    const kept = (await changeAll(one, { end })).result;
    assert.deepEqual(kept.series, { length: { ...length, keepOwn: 1 } });
    assert.match(textOf(kept), /The series' length changed from 1 hour to 2 hours\. 1 edited occurrence keeps its own length\./);
    assert.match(textOf((await changeAll(record([SERIES, FOLLOWER, longer, allDay]), { end })).result), / 2 edited occurrences keep their own length\./);
    const left = (await changeAll(one, { end, clearFields: ['recurrenceRule'] })).result;
    assert.deepEqual(left.series, { length });
    assert.match(textOf(left), /One event is left, [\s\S]*\. The event left runs for 2 hours; the series' occurrences ran for 1 hour\./);
    assert.doesNotMatch(textOf(left), /length changed|keeps its own/);
  });

  it('a rule end a move rewrote is stated, before and after, by the plan and the result', async () => {
    const ruleEnd = { before: '2027-01-31T09:00:00', after: '2027-01-31T23:59:59' };
    const series = record([until('20270130T220000Z')]);
    assert.deepEqual((await planOf(series, { start })).series?.ruleEnd, ruleEnd);
    const { result } = await changeAll(series, { start });
    assert.deepEqual(result.series, { ruleEnd });
    assert.match(updateCalendarEventContent(result, '')[0].text, /The end of the repeat rule moved from 2027-01-31T09:00:00 to 2027-01-31T23:59:59\./);
    assert.equal((await changeAll(record([until('20270205T125959Z')]), { start })).result.series, undefined);
  });

  it('a refusal over the date names the clock the date is on, UTC included', async () => {
    // 09:00 on 7 January in Sydney.
    const utc = record([vevent('DTSTART:20270106T220000Z', 'DTEND:20270106T230000Z', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3')], []);
    await refusesAll(utc, { start: '2027-01-07T11:30:00', end: '2027-01-07T12:30:00' }, /the start passed is on another date on the clock of the series' zone, UTC\. /);
    await refusesAll(utc, { end: '2027-01-07T11:30:00' }, /than that occurrence's own end on the clock of the series' zone, UTC\. /);
    await refusesAll(utc, { recurrenceRule: { frequency: 'weekly', byDay: ['thursday'] } }, /^recurrenceRule\.byDay must include the weekday of the start, a wednesday on the clock of "UTC"\.$/);
  });

  it('a series with an edited occurrence that applies to the later ones too is refused', async () => {
    const onwards = record([SERIES, swapped(OWN, { RECURRENCE: `RECURRENCE-ID;RANGE=THISANDFUTURE;TZID=${SYDNEY}:20270211T090000` })]);
    const reason = /an edited occurrence of it applies to every later one too, which this server cannot make\. /;
    await refusesAll(onwards, { title }, reason);
    await refusesDelete(onwards, { series: true }, /applies to every later one too, which this server cannot make\. Nothing was deleted\.$/);
  });

  it('a rule change with no scope is offered series, and a new rule fromOccurrence too', async () => {
    await refuses(EDITED, { recurrenceRule: { frequency: 'daily' } } as UpdateEventFields, /every later one\. occurrence would be refused: a repeat rule is the whole series', not one occurrence's\. Nothing was changed\./);
    await refuses(EDITED, { clearFields: ['recurrenceRule'] }, /Pass series: true for every occurrence\. occurrence would be refused: a repeat rule is the whole series', not one occurrence's\. fromOccurrence would be refused: it does not take the repeat rule off\. Nothing was changed\./);
  });

  it('an event stored in UTC is made to repeat with a new start, or a new end, alone', async () => {
    const utc = record([vevent('DTSTART:20270106T220000Z', 'DTEND:20270106T230000Z', 'SEQUENCE:3')], []);
    const recurrenceRule = { frequency: 'weekly' };
    const { blocks } = await change(utc, { recurrenceRule, start: '2027-01-07T09:30:00' });
    assert.ok(blocks[0].includes(at('DTSTART', '20270107T093000')) && blocks[0].includes('DURATION:PT1H'), blocks[0].join('\n'));
    assert.ok((await change(utc, { recurrenceRule, end: '2027-01-07T10:30:00' })).blocks[0].includes(at('DTSTART', '20270107T090000')));
  });

  it('steps the rule as often for many edited and deleted occurrences as for few', async () => {
    // Counted back from month 400, so the last one is as far along the rule however many there are.
    const day = (n: number) => new Date(Date.UTC(2027, 400 - n, 7)).toISOString().slice(0, 10).replace(/-/g, '');
    const calls = async (each: number) => {
      const edited = Array.from({ length: each }, (_, i) => vevent(at('RECURRENCE-ID', `${day(2 * i)}T090000`), at('DTSTART', `${day(2 * i)}T100000`), 'DURATION:PT1H', 'SEQUENCE:3'));
      const deleted = Array.from({ length: each }, (_, i) => at('EXDATE', `${day(2 * i + 1)}T090000`));
      // One step of a monthly rule asks the length of one month, which nothing done for an occurrence does.
      const months = mock.method(Date, 'UTC');
      try {
        await planOf(record([vevent(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', 'RRULE:FREQ=MONTHLY;COUNT=600', ...deleted, 'SEQUENCE:3'), ...edited]),
          { start: '2027-01-08T09:00:00', moveSeriesTo: true });
        return months.mock.calls.filter(({ arguments: args }) => args[2] === 0).length;
      } finally {
        months.mock.restore();
      }
    };
    const few = await calls(1);
    assert.ok(few >= 600, `the count sees the steps: ${few}`);
    assert.equal(await calls(200), few);
  });

  it('works out a zone once, however many occurrences were edited', async () => {
    const formatters = async (edited: number) => {
      const others = Array.from({ length: edited }, (_, i) => {
        const date = new Date(Date.UTC(2027, 0, 8 + i)).toISOString().slice(0, 10).replace(/-/g, '');
        return vevent(at('RECURRENCE-ID', `${date}T090000`), at('DTSTART', `${date}T090000`), 'DURATION:PT1H', 'SUMMARY:Planning', 'SEQUENCE:3');
      });
      const counted = mock.method(Intl, 'DateTimeFormat');
      try {
        await planOf(record([swapped(SERIES, { RRULE: 'RRULE:FREQ=DAILY', EXDATE: undefined }), ...others]), { start, title });
        return counted.mock.callCount();
      } finally {
        counted.mock.restore();
      }
    };
    await formatters(1);
    assert.ok(await formatters(60) < 60, 'fewer than one for each edited occurrence');
  });
});
