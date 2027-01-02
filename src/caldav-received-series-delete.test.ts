// Repeating invitations someone else organises: deleting, for one occurrence or for all of them (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { type SeriesWriteError } from './caldav-record-write.js';
import { deleteCalendarEventContent } from './caldav-write-text.js';
import { property } from './testing/caldav-expansion.js';
import {
  SYDNEY, UID, at, makeSeriesServer, record, type OnWrite, type SeriesServerOptions,
} from './testing/caldav-series-server.js';
import { FOURTH, THURSDAYS } from './testing/series-calls.js';
import {
  alarm, answerOf, asRead, FIFTH, firstStoredAs, ignores, invited, isMailing, moved, rewrites, SERIES,
  server, stampOf, STORED_STAMP, unreadable, written, type Server,
} from './testing/caldav-received-series-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));
const textOf = (content: Array<{ text: string }>) => content[0].text;
const refuses412: OnWrite = () => ({ status: 412 });
const landsThenFails: OnWrite = (land) => { land(); throw new Error('socket hang up'); };
/** Stores the write with this account's answers put back as they were. */
const dropsAnswers: OnWrite = (land, sent) => { land(sent.replace(/PARTSTAT=[A-Z-]+/g, 'PARTSTAT=NEEDS-ACTION')); return { status: 204 }; };
const answering = (block: string[], answer: string) => block.map(line => (line.startsWith('ATTENDEE') ? line.replace(/PARTSTAT=[A-Z-]+/, `PARTSTAT=${answer}`) : line));
/** The definition of Sydney's zone, giving an offset a day out: the same clock on another date. */
const CONTRADICTED = ['BEGIN:VTIMEZONE', `TZID:${SYDNEY}`, 'BEGIN:STANDARD', 'DTSTART:19700101T000000', 'TZOFFSETFROM:-1300', 'TZOFFSETTO:-1300', 'END:STANDARD', 'END:VTIMEZONE'];

describe('deleting one occurrence of a repeating invitation', () => {
  it('declines it: a block of its own with the answer, no reminder and no exclusion', async () => {
    const it = server([invited('NEEDS-ACTION', ...alarm(10))]);
    const result = await it.client.deleteCalendarEvent(UID, FOURTH);
    const [series, occurrence, ...more] = written(it);
    assert.deepEqual(more, []);
    assert.deepEqual(series, invited('NEEDS-ACTION', ...alarm(10)));
    assert.equal(property(occurrence, 'RECURRENCE-ID'), at('RECURRENCE-ID', '20270128T090000'));
    assert.equal(property(occurrence, 'DTSTART'), at('DTSTART', '20270128T090000'));
    for (const name of ['RRULE', 'EXDATE', 'BEGIN:VALARM']) assert.ok(!occurrence.some(line => line.startsWith(name)), name);
    assert.equal(property(occurrence, 'SEQUENCE'), 'SEQUENCE:3');
    assert.equal(stampOf(occurrence), STORED_STAMP);
    assert.match(property(occurrence, 'ATTENDEE')!, /;PARTSTAT=DECLINED;RSVP=FALSE;X-SEQUENCE=3;X-DTSTAMP=\d{8}T\d{6}Z:mailto:/);
    assert.deepEqual(result.occurrence!.isDeclined, true);
    const text = textOf(deleteCalendarEventContent(result, ''));
    assert.match(text, /^One occurrence of a repeating invitation declined; the other occurrences and your answer to the series are unchanged\./);
    assert.match(text, /still stored, so list_calendar_events goes on listing it; the Fastmail app hides it\. Its organizer may be mailed that you declined\. Scheduling was left on/);
  });

  it('keeps the block of one the organizer moved', async () => {
    const it = server([invited('ACCEPTED'), moved('ACCEPTED', ...alarm(5))]);
    await it.client.deleteCalendarEvent(UID, FIFTH);
    const [series, occurrence, ...more] = written(it);
    assert.deepEqual([answerOf(series), answerOf(occurrence), more.length], ['ACCEPTED', 'DECLINED', 0]);
    assert.equal(property(occurrence, 'DTSTART'), at('DTSTART', '20270204T100000'));
    assert.ok(!occurrence.includes('BEGIN:VALARM'));
  });

  it('does not follow the calendar\'s default reminders, where the series does', async () => {
    const it = server([invited('ACCEPTED', 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE')]);
    await it.client.deleteCalendarEvent(UID, FOURTH);
    assert.match(property(written(it)[1], 'X-JMAP-USEDEFAULTALERTS')!, /:FALSE$/);
  });

  it('is written with mail on by default, whatever the answer to the series, and off for one that has ended', async () => {
    for (const answer of ['NEEDS-ACTION', 'ACCEPTED', 'DECLINED']) {
      const it = server([invited(answer)]);
      await it.client.deleteCalendarEvent(UID, FOURTH);
      assert.ok(isMailing(it), answer);
    }
    const past = server([invited('ACCEPTED')], { now: Date.parse('2027-01-29T00:00:00Z') });
    const result = await past.client.deleteCalendarEvent(UID, FOURTH);
    assert.ok(!isMailing(past));
    assert.equal(result.scheduling!.reason, 'occurrence-ended');
  });

  it('stores the same with notify off, and mails no one', async () => {
    const [on, off] = [server([invited()]), server([invited()])];
    await on.client.deleteCalendarEvent(UID, FOURTH, true);
    await off.client.deleteCalendarEvent(UID, FOURTH, false);
    const bodies = [on, off].map(it => it.writes[0].body!.join('\n').replace(/X-DTSTAMP=\w+/g, ''));
    assert.equal(bodies[0], bodies[1]);
    assert.ok(isMailing(on) && !isMailing(off));
  });

  it('mails no one, even asked to, where the server sends the organizer no reply', async () => {
    for (const block of [invited().map(line => line.replace('ORGANIZER;', 'ORGANIZER;SCHEDULE-AGENT=CLIENT;')), invited().map(line => line.replace('ATTENDEE;', 'ATTENDEE;SCHEDULE-AGENT=NONE;'))]) {
      const it = server([block]);
      const result = await it.client.deleteCalendarEvent(UID, FOURTH, true);
      assert.ok(!isMailing(it));
      assert.equal(result.scheduling!.reason, 'no-reply');
    }
  });

  it('is refused, with nothing written, for one already declined or already excluded', async () => {
    const it = server([invited(), moved('DECLINED')]);
    await assert.rejects(it.client.deleteCalendarEvent(UID, FIFTH), /is already declined, which is how one occurrence of an invitation is deleted\. Nothing was deleted\./);
    await assert.rejects(it.client.deleteCalendarEvent(UID, '2027-01-21T09:00:00'), /is already deleted: the series excludes it/);
    assert.equal(it.writes.length, 0);
  });

  it('takes a record the server stored with other parameters as done', async () => {
    const it = server([invited()], { onWrite: rewrites });
    assert.equal((await it.client.deleteCalendarEvent(UID, FOURTH)).occurrence!.failure, undefined);
  });

  it('with mail on: one not stored as declined is left, and may have been mailed', async () => {
    const it = server([invited()], { onWrite: dropsAnswers });
    const { occurrence } = await it.client.deleteCalendarEvent(UID, FOURTH);
    assert.match(occurrence!.failure!, /^Not declined: after the write that declines occurrence "2027-01-28T09:00:00" of "Planning" the calendar server does not hold it as declined\. What was written was left in place, since putting the series back could mail its organizer as well; [\s\S]*The organizer may already have been mailed about it, and another try can mail them again\.$/);
    assert.equal(it.writes.length, 1);
    assert.equal(occurrence!.previousICalendar, asRead([invited()]));
  });

  it('with mail off: one not stored as declined is put back', async () => {
    const it = server([invited()], { onWrite: firstStoredAs(sent => sent.replace('PARTSTAT=DECLINED', 'PARTSTAT=ACCEPTED')) });
    await assert.rejects(it.client.deleteCalendarEvent(UID, FOURTH, false), (err: SeriesWriteError) => {
      assert.equal(err.name, 'SeriesWriteError');
      assert.match(err.message, /^Nothing was changed: occurrence .* could not be declined, because after the write the calendar server does not hold it as declined\. The series was put back as it was\.$/);
      assert.doesNotMatch(err.message, /mailed/);
      return true;
    });
    assert.deepEqual([it.writes.length, isMailing(it, 1)], [2, false]);
  });

  it('a write that gave an error is judged by what is stored', async () => {
    const landed = server([invited()], { onWrite: landsThenFails });
    assert.equal((await landed.client.deleteCalendarEvent(UID, FOURTH)).occurrence!.failure, undefined);
    const refused = server([invited()], { onWrite: refuses412 });
    await assert.rejects(refused.client.deleteCalendarEvent(UID, FOURTH), /Nothing was deleted: the series read as unchanged just afterwards\./);
  });

  it('another occurrence changed by the write is told', async () => {
    const it = server([invited()], { starts: [...THURSDAYS, '20270128T150000'], shows: (blocks, writes) => (writes === 0 ? blocks : blocks.map(b => (property(b, 'RECURRENCE-ID')?.includes('20270127T22') ? b : b.map(l => l.replace('SUMMARY:Planning', 'SUMMARY:Other'))))) });
    const { occurrence } = await it.client.deleteCalendarEvent(UID, FOURTH);
    assert.match(occurrence!.failure!, /shows another occurrence of the series changed too/);
  });
});

describe('one occurrence of a repeating invitation: the listing after the write', () => {
  it('is put back or told as not stored where the listing cannot be read and the record does not hold it', async () => {
    const storesOther = () => firstStoredAs(sent => sent.replace(/\r\n[ \t]/g, '').replace(/PARTSTAT=[A-Z-]+/g, 'PARTSTAT=NEEDS-ACTION').replace(/TRANSP:TRANSPARENT/g, 'TRANSP:OPAQUE').replace('VERSION:2.0', 'VERSION:2.0\r\nPRODID:-//Other//EN'));
    const unlisted = () => server([invited(), moved()], { onWrite: storesOther(), shows: (blocks, writes) => { if (writes === 1) throw new Error('socket hang up'); return blocks; } });
    const changed = unlisted();
    await assert.rejects(changed.client.updateCalendarEvent(UID, { occurrence: FIFTH, transparency: 'free' }),
      /^SeriesWriteError: Nothing was changed: .* because after the write the calendar server does not hold the change\. The series was put back as it was\.$/);
    assert.equal(changed.writes.length, 2);
    const { unconfirmed } = await unlisted().client.respondToCalendarEvent(UID, 'accepted', { occurrence: FIFTH });
    assert.match(unconfirmed!.failure, /^Not as asked: after the write that answers .* does not hold the answer\. /);
    const { occurrence } = await unlisted().client.deleteCalendarEvent(UID, FIFTH);
    assert.match(occurrence!.failure!, /^Not declined: after the write that declines .* does not hold it as declined\. /);
  });

  it('is judged by the record alone where a refused write left it as it was, and is not known where it did not, if the listing cannot be read', async () => {
    const calls: Array<[what: string, call: (client: Server['client']) => Promise<unknown>]> = [
      ['answered', client => client.respondToCalendarEvent(UID, 'accepted', { occurrence: FIFTH })],
      ['deleted', client => client.deleteCalendarEvent(UID, FIFTH)],
      ['changed', client => client.updateCalendarEvent(UID, { occurrence: FIFTH, transparency: 'free' })],
    ];
    const stored = [invited(), moved()];
    const shows: SeriesServerOptions['shows'] = (blocks, writes) => { if (writes > 0) throw new Error('socket hang up'); return blocks; };
    for (const [what, call] of calls) {
      const refused = async (onWrite: OnWrite) => call(server(stored, { onWrite, shows }).client).then(result => JSON.stringify(result), (err: Error) => err.message);
      assert.match(await refused(refuses412), new RegExp(`server returned 412\\. Nothing was ${what}: the series read as unchanged just afterwards\\.$`));
      const other = record(stored).replace('VERSION:2.0', 'VERSION:2.0\r\nPRODID:-//Other//EN');
      assert.match(await refused((land) => { land(other); return { status: 412 }; }), /Not confirmed: .*gave an error \(.*server returned 412\)/, what);
    }
  });

  it('is said to be unchanged where a refused write found another change in the record', async () => {
    const calls: Array<[what: string, call: (client: Server['client']) => Promise<unknown>]> = [
      ['answered', client => client.respondToCalendarEvent(UID, 'accepted', { occurrence: FIFTH })],
      ['deleted', client => client.deleteCalendarEvent(UID, FIFTH)],
      ['changed', client => client.updateCalendarEvent(UID, { occurrence: FIFTH, transparency: 'free' })],
    ];
    const stored = [invited(), moved()];
    for (const [what, call] of calls) {
      const refused = async (other: (text: string) => string) => {
        const it = server(stored, { onWrite: (land) => { land(other(record(stored))); return { status: 412 }; } });
        return call(it.client).then(result => JSON.stringify(result), (err: Error) => err.message);
      };
      assert.match(await refused(text => text.replace('VERSION:2.0', 'VERSION:2.0\r\nPRODID:-//Other//EN')),
        new RegExp(`server returned 412\\. Nothing was ${what}: the series read as unchanged just afterwards\\.$`));
      assert.match(await refused(text => text.replace(/SUMMARY:Planning/g, 'SUMMARY:Other')), /Not confirmed: .*gave an error \(.*server returned 412\)/, 'an occurrence reads otherwise');
    }
  });

  const DAILY = ['20270107T090000', '20270108T090000', '20270109T090000', '20270110T090000', '20270111T090000'];
  const daily = invited('ACCEPTED').map(line => line.replace('FREQ=WEEKLY', 'FREQ=WEEKLY;BYDAY=MO,TU,WE,TH,FR,SA,SU')).filter(line => !line.startsWith('EXDATE'));

  it('a decline the server puts on another occurrence is undone with mail off', async () => {
    let n = 0;
    const it = makeSeriesServer(record([daily], CONTRADICTED), {
      starts: DAILY,
      onWrite: (land) => { land(); return { status: 204, headers: new Headers({ etag: `"v${++n}"` }) }; },
      shows: (blocks, writes) => (writes === 1 ? blocks.map(block => answering(block, property(block, 'DTSTART')!.includes('20270108T22') ? 'ACCEPTED' : 'DECLINED')) : blocks),
    });
    await assert.rejects(it.client.deleteCalendarEvent(UID, '2027-01-09T09:00:00', false), /^SeriesWriteError: Nothing was changed: occurrence "2027-01-09T09:00:00" of "Planning" could not be declined, because after the write the calendar server does not list it as declined\. The series was put back as it was\.$/);
    assert.equal(it.writes.length, 2);
  });

  it('with mail on it is left, and told', async () => {
    const shows = (blocks: string[][], writes: number) => (writes === 0 ? blocks : blocks.map(block => answering(block, 'NEEDS-ACTION')));
    const it = server([invited()], { shows });
    assert.match((await it.client.deleteCalendarEvent(UID, FOURTH)).occurrence!.failure!, /^Not as asked: after the write that declines .* does not list it as declined\. What was written was left in place/);
    const answered = server([invited()], { shows });
    assert.match((await answered.client.respondToCalendarEvent(UID, 'accepted', { occurrence: FOURTH })).unconfirmed!.failure, /^Not as asked: after the write that answers .* does not list that answer on it\. What was written was left in place/);
    assert.deepEqual([it.writes.length, answered.writes.length], [1, 1]);
  });

  it('an answer shown on another occurrence too is told; one that had it before is not', async () => {
    const starts = [...THURSDAYS, '20270128T150000'];
    const other = (from: number) => (blocks: string[][], writes: number) => blocks.map(block => (writes >= from && property(block, 'DTSTART')!.includes('20270128T04') ? answering(block, 'DECLINED') : block));
    const told = server([invited()], { starts, shows: other(1) });
    assert.match((await told.client.deleteCalendarEvent(UID, FOURTH)).occurrence!.failure!, /^Not as asked: .* lists another occurrence as declined too\./);
    const had = server([invited()], { starts, shows: other(0) });
    assert.equal((await had.client.deleteCalendarEvent(UID, FOURTH)).occurrence!.failure, undefined);
  });

  it('is not written with mail on where the stored zone definition contradicts its name', async () => {
    const it = makeSeriesServer(record([invited()], CONTRADICTED), { starts: THURSDAYS });
    const refusal = /could take the change for another occurrence and mail its organizer about that/;
    await assert.rejects(it.client.deleteCalendarEvent(UID, FOURTH), refusal);
    await assert.rejects(it.client.respondToCalendarEvent(UID, 'accepted', { occurrence: FOURTH }), refusal);
    assert.equal(it.writes.length, 0);
  });

  it('what the listing leaves out and the call did not change is no failure', async () => {
    const it = server([invited('ACCEPTED', 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE')], { shows: blocks => blocks.map(block => block.filter(line => !line.startsWith('X-JMAP'))) });
    const result = await it.client.updateCalendarEvent(UID, { occurrence: FOURTH, transparency: 'free' } as any).catch((err: Error) => ({ unconfirmed: err.message }));
    assert.equal(result.unconfirmed, undefined);
  });

  it('one that cannot be read back may have mailed the organizer', async () => {
    const it = server([invited()], { onRead: unreadable });
    const { unconfirmed } = await it.client.respondToCalendarEvent(UID, 'accepted', { occurrence: FOURTH });
    assert.match(unconfirmed!.failure, /^Not confirmed: the write that answers .* was sent, and .* check it with get_calendar_event and occurrence\. The organizer may already have been mailed about it, and another try can mail them again\.$/);
  });
});

describe('deleting a whole repeating invitation', () => {
  const mailsBy = async (blocks: string[][], notify?: boolean, now?: number) => {
    const it = server(blocks, now === undefined ? {} : { now });
    const result = await it.client.deleteCalendarEvent(UID, undefined, notify, { series: true });
    const { method, headers } = it.writes[0];
    assert.equal(method, 'delete');
    assert.equal(headers['Schedule-Reply'] === undefined, headers['Scheduling-Enabled'] === undefined);
    return { mails: headers['Schedule-Reply'] === undefined, reason: result.scheduling!.reason, result };
  };

  it('mails by default unless the series is not answered, has ended, or gets no reply', async () => {
    for (const answer of ['ACCEPTED', 'TENTATIVE', 'DECLINED']) assert.deepEqual(await mailsBy([invited(answer)]).then(r => [r.mails, r.reason]), [true, 'answered'], answer);
    // The answer to one occurrence is not the answer to the series.
    assert.deepEqual(await mailsBy([invited(), moved('DECLINED')]).then(r => [r.mails, r.reason]), [false, 'unanswered']);
    const silent = [invited('ACCEPTED').map(line => line.replace('ORGANIZER;', 'ORGANIZER;SCHEDULE-AGENT=CLIENT;'))];
    assert.deepEqual(await mailsBy(silent, true).then(r => [r.mails, r.reason]), [false, 'no-reply']);
    const ended = [invited('ACCEPTED').map(line => line.replace('RRULE:FREQ=WEEKLY', 'RRULE:FREQ=WEEKLY;COUNT=2'))];
    assert.deepEqual(await mailsBy(ended, undefined, Date.parse('2027-03-01T00:00:00Z')).then(r => [r.mails, r.reason]), [false, 'series-ended']);
  });

  const REFUSED = [invited('ACCEPTED').map(line => line.replace('ATTENDEE;', 'ATTENDEE;SCHEDULE-AGENT=NONE;')), moved('ACCEPTED')];
  it('is mailed where any part of it can be answered', async () => {
    assert.equal((await mailsBy(REFUSED, true)).mails, true);
  });

  it('goes by the answer to the series, or to its occurrences where the series does not list this account', async () => {
    const whole = await mailsBy([invited(), moved('ACCEPTED')]);
    assert.match(textOf(deleteCalendarEventContent(whole.result, '')), /because you have not answered this invitation as a whole/);
    assert.deepEqual(await mailsBy([SERIES, moved('ACCEPTED')]).then(r => [r.mails, r.reason]), [true, 'occurrence-answered']);
    assert.deepEqual(await mailsBy([SERIES, moved()]).then(r => [r.mails, r.reason]), [false, 'no-occurrence-answered']);
  });

  it('counts no occurrence that is cancelled or has ended where the series does not list this account', async () => {
    const series = SERIES.map(line => line.replace('20270107', '20261210').replace('FREQ=WEEKLY', 'FREQ=WEEKLY;COUNT=20'));
    const on = (date: string, ...of: Parameters<typeof moved>) => moved(...of).map(line => line.replace(/20270204/g, date));
    const cancelled = on('20270107', 'ACCEPTED', 'STATUS:CANCELLED');
    const ended = on('20261224', 'ACCEPTED');
    for (const [blocks, mails] of [[[cancelled, on('20270114')], false], [[ended], false], [[cancelled], false], [[cancelled, ended, on('20270114', 'DECLINED')], true]] as Array<[string[][], boolean]>) {
      const { result, ...told } = await mailsBy([series, ...blocks], undefined, Date.parse('2026-12-26T00:00:00Z'));
      assert.deepEqual(told, { mails, reason: mails ? 'occurrence-answered' : 'no-occurrence-answered' });
      assert.match(textOf(deleteCalendarEventContent(result, '')), mails ? /because you have answered an occurrence of this invitation that is neither cancelled nor known to have ended/ : /because you have answered no occurrence of this invitation that is neither cancelled nor ended/);
    }
  });

  it('one the organizer cancelled is not mailed about by default, nor is a cancelled occurrence', async () => {
    const cancelled = invited('ACCEPTED', 'STATUS:CANCELLED');
    assert.deepEqual(await mailsBy([cancelled]).then(r => [r.mails, r.reason]), [false, 'cancelled']);
    assert.equal((await mailsBy([cancelled], true)).mails, true);
    for (const [blocks, clock] of [[[cancelled], FOURTH], [[invited('ACCEPTED'), moved('ACCEPTED', 'STATUS:CANCELLED')], FIFTH]] as Array<[string[][], string]>) {
      const it = server(blocks);
      const result = await it.client.deleteCalendarEvent(UID, clock);
      assert.deepEqual([isMailing(it), result.scheduling!.reason], [false, 'cancelled']);
      const asked = server(blocks);
      await asked.client.deleteCalendarEvent(UID, clock, true);
      assert.ok(isMailing(asked));
    }
  });

  it('an occurrence of a cancelled series is not mailed about by default, though its own block is not cancelled', async () => {
    const it = server([invited('ACCEPTED', 'STATUS:CANCELLED'), moved('ACCEPTED')]);
    assert.equal((await it.client.deleteCalendarEvent(UID, FIFTH)).scheduling!.reason, 'cancelled');
    assert.ok(!isMailing(it));
  });

  it('an occurrence whose end cannot be placed is not said to have not ended', async () => {
    const it = server([invited('ACCEPTED'), moved('ACCEPTED').map(line => line.replace('DURATION:PT1H', 'DURATION:P'))]);
    const result = await it.client.deleteCalendarEvent(UID, FIFTH);
    assert.deepEqual([isMailing(it), result.scheduling!.reason], [true, 'occurrence-end-unknown']);
  });

  it('a rule this server cannot step has ended once its end date is past, and otherwise its end cannot be told', async () => {
    const ruled = (rule: string, ...more: string[]) => [invited('ACCEPTED', ...more).map(line => line.replace('RRULE:FREQ=WEEKLY', `RRULE:${rule}`).replace('20270107', '20260930')).filter(line => !line.startsWith('EXDATE'))];
    const past = ruled('FREQ=MONTHLY;BYMONTHDAY=-1;UNTIL=20261115T000000Z');
    for (const ended of [past, ruled(' UNTIL=20261115T000000Z;FREQ=MONTHLY;BYMONTHDAY=-1'), ruled('FREQ=MONTHLY;BYMONTHDAY=-1; UNTIL=20261115T000000Z'), ruled('FREQ=MONTHLY;BYMONTHDAY=-1;UNTIL= 20261115T000000Z')]) {
      assert.deepEqual(await mailsBy(ended).then(r => [r.mails, r.reason]), [false, 'series-ended']);
    }
    await assert.rejects(server(past).client.respondToCalendarEvent(UID, 'declined', { series: true }), /has already ended/);
    for (const rule of ['FREQ=MONTHLY;BYMONTHDAY=-1;COUNT=2', 'FREQ=MONTHLY;BYMONTHDAY=-1;UNTIL=20270115T000000Z']) {
      const unknown = await mailsBy(ruled(rule));
      assert.deepEqual([unknown.mails, unknown.reason], [true, 'answered-end-unknown'], rule);
      assert.doesNotMatch(textOf(deleteCalendarEventContent(unknown.result, '')), /has not ended/);
    }
    assert.equal((await mailsBy(ruled('FREQ=MONTHLY;BYMONTHDAY=-1'))).reason, 'answered');
    // An extra date can lie past the rule's end, and here nothing tells whether one does.
    assert.equal((await mailsBy(ruled('FREQ=MONTHLY;BYMONTHDAY=-1;UNTIL=20261115T000000Z', at('RDATE', '20270301T090000')))).reason, 'answered-end-unknown');
    const toCome = moved('ACCEPTED').map(line => line.replace('RECURRENCE-ID;TZID=Australia/Sydney:20270204', 'RECURRENCE-ID;TZID=Australia/Sydney:20261031'));
    assert.equal((await mailsBy([...past, toCome])).reason, 'answered', 'an edited occurrence still to come');
  });

  it('an extra date on a floating series is not over before it is on the configured clock', async () => {
    setDefaultTimezone('America/Los_Angeles');
    try {
      const floating = invited('ACCEPTED', 'RDATE:20261214T090000').filter(line => !line.startsWith('EXDATE'))
        .map(line => line.replace(at('DTSTART', '20270107T090000'), 'DTSTART:20260930T090000').replace('FREQ=WEEKLY', 'FREQ=MONTHLY;BYMONTHDAY=-1;UNTIL=20261115T000000'));
      const reasonAt = async (now: string) => (await mailsBy([floating], undefined, Date.parse(now))).reason;
      // It ends at 18:00Z, an hour later than the same clock in September.
      assert.equal(await reasonAt('2026-12-14T17:30:00Z'), 'answered-end-unknown');
      assert.equal(await reasonAt('2026-12-16T00:00:00Z'), 'series-ended');
    } finally {
      setDefaultTimezone(SYDNEY);
    }
  });

  it('notify decides either way, and the result says what went', async () => {
    assert.equal((await mailsBy([invited()], true)).mails, true);
    const off = await mailsBy([invited('ACCEPTED')], false);
    assert.equal(off.mails, false);
    assert.doesNotMatch(textOf(deleteCalendarEventContent(off.result, '')), /may be mailed/);
    const on = await mailsBy([invited('ACCEPTED')]);
    assert.match(textOf(deleteCalendarEventContent(on.result, '')), /^Repeating event deleted, every occurrence of it\. .* It was an invitation, which only its organizer can send again\. Its organizer may be mailed that you declined\. Scheduling was left on, by default, because you have answered this invitation/);
  });

  it('a delete whose record is still there was not done, and may have mailed the organizer', async () => {
    const it = server([invited('ACCEPTED')], { onWrite: ignores });
    await assert.rejects(it.client.deleteCalendarEvent(UID, undefined, undefined, { series: true }), (err: SeriesWriteError) => {
      assert.match(err.message, /answered the delete as a success, but "Planning" read as unchanged just afterwards\..*The organizer may already have been mailed about it/);
      assert.equal(err.previousICalendar, asRead([invited('ACCEPTED')]));
      return true;
    });
  });
});
