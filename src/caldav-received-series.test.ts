// Repeating invitations someone else organises: answering, changing this account's own copy and
// deleting, for one occurrence or for all of them (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { approvalPreview } from './approval-preview.js';
import { type SeriesWriteError } from './caldav-record-write.js';
import { deleteCalendarEventContent } from './caldav-write-text.js';
import { eventBlocks, property } from './testing/caldav-expansion.js';
import { LOGIN, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent, type OnWrite, type SeriesServerOptions } from './testing/caldav-series-server.js';
import { FOURTH, THURSDAYS } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const BOSS = 'ORGANIZER;CN=Boss:mailto:boss@example.invalid';
const own = (answer: string) => `ATTENDEE;CN=Me;PARTSTAT=${answer};RSVP=TRUE:mailto:${LOGIN}`;
const alarm = (minutes: number, uid = 'a') => ['BEGIN:VALARM', `UID:${uid}`, `TRIGGER;RELATED=START:-PT${minutes}M`, 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
const SERIES = vevent(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', at('EXDATE', '20270121T090000'), 'SUMMARY:Planning', 'SEQUENCE:3', BOSS);
const invited = (answer = 'NEEDS-ACTION', ...more: string[]) => inserted(SERIES, own(answer), ...more);
/** An occurrence the organizer moved an hour later, on 4 February. */
const moved = (answer = 'NEEDS-ACTION', ...more: string[]) => vevent(at('RECURRENCE-ID', '20270204T090000'), at('DTSTART', '20270204T100000'), 'DURATION:PT1H', 'SUMMARY:Planning', 'SEQUENCE:3', BOSS, own(answer), ...more);
const FIFTH = '2027-02-04T09:00:00';

const server = (blocks: string[][], options: Partial<SeriesServerOptions> = {}) => makeSeriesServer(record(blocks), { starts: THURSDAYS, ...options });
type Server = ReturnType<typeof server>;
const written = ({ writes }: Server, n = 0) => eventBlocks(writes[n].body!.join('\r\n'));
const isMailing = ({ writes }: Server, n = 0) => writes[n].headers['Scheduling-Enabled'] === undefined;
const answerOf = (block: string[]) => /PARTSTAT=([A-Z-]+)/.exec(block.find(line => line.startsWith('ATTENDEE') && line.includes(LOGIN)) ?? '')?.[1];
const stampOf = (block: string[]) => property(block, 'DTSTAMP');
const STORED_STAMP = 'DTSTAMP:20261225T000000Z';
/** A record as a failure hands it back. */
const asRead = (blocks: string[][]) => `${record(blocks)}\r\n`;
const textOf = (content: Array<{ text: string }>) => content[0].text;

const ignores: OnWrite = () => ({ status: 204 });
const refuses412: OnWrite = () => ({ status: 412 });
const landsThenFails: OnWrite = (land) => { land(); throw new Error('socket hang up'); };
/** Stores the write with this account's answers put back as they were. */
const dropsAnswers: OnWrite = (land, sent) => { land(sent.replace(/PARTSTAT=[A-Z-]+/g, 'PARTSTAT=NEEDS-ACTION')); return { status: 204 }; };
/** Stores the first write as `as` makes it, giving its etag, and any later one as sent. */
const firstStoredAs = (as: (sent: string) => string): OnWrite => {
  let n = 0;
  return (land, sent) => { n++; land(n === 1 ? as(sent) : undefined); return { status: 204, headers: new Headers({ etag: `"v${n}"` }) }; };
};
/** Stores the write, and leaves the edited occurrence on 4 February out. */
const dropsBlock: OnWrite = (land, sent) => {
  const [head, ...blocks] = sent.replace(/\r\n[ \t]/g, '').split('BEGIN:VEVENT');
  land([head, ...blocks.filter(block => !/RECURRENCE-ID[^:]*:20270204T090000/.test(block)).map((block, i, all) => (i === all.length - 1 && !block.includes('END:VCALENDAR') ? `${block}END:VCALENDAR\r\n` : block))].join('BEGIN:VEVENT'));
  return { status: 204 };
};
const answering = (block: string[], answer: string) => block.map(line => (line.startsWith('ATTENDEE') ? line.replace(/PARTSTAT=[A-Z-]+/, `PARTSTAT=${answer}`) : line));
/** The definition of Sydney's zone, giving an offset a day out: the same clock on another date. */
const CONTRADICTED = ['BEGIN:VTIMEZONE', `TZID:${SYDNEY}`, 'BEGIN:STANDARD', 'DTSTART:19700101T000000', 'TZOFFSETFROM:-1300', 'TZOFFSETTO:-1300', 'END:STANDARD', 'END:VTIMEZONE'];
const unreadable: SeriesServerOptions['onRead'] = writes => (writes.length === 0 ? undefined : { status: 500 } as any);
/** Stores the write as another client leaves it: other parameters, and the lines in another order. */
const rewrites: OnWrite = (land, sent) => {
  land(sent.replace(/\r\n[ \t]/g, '').replace(/;RSVP=FALSE/g, '').replace(/;X-(SEQUENCE|DTSTAMP)=[^;:]+/g, '').replace(/(SUMMARY:[^\r]*)\r\n(SEQUENCE:\d+)/g, '$2\r\n$1'));
  return { status: 204 };
};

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

describe('changing this account\'s own copy of a repeating invitation', () => {
  const change = async (blocks: string[][], fields: Record<string, unknown>, options: Partial<SeriesServerOptions> = {}) => {
    const it = server(blocks, options);
    const result = await it.client.updateCalendarEvent(UID, fields as any);
    if (it.writes.length > 0) assert.ok(!isMailing(it), 'no request may mail anyone');
    return { it, result, blocks: it.writes.length > 0 ? written(it) : [] };
  };

  it('free/busy on one occurrence: a new block, with the series\' own stamp', async () => {
    const first = await change([invited('ACCEPTED')], { occurrence: FOURTH, transparency: 'free' });
    assert.equal(property(first.blocks[1], 'TRANSP'), 'TRANSP:TRANSPARENT');
    assert.deepEqual(first.blocks.map(stampOf), [STORED_STAMP, STORED_STAMP]);
    assert.deepEqual(first.blocks.map(answerOf), ['ACCEPTED', 'ACCEPTED']);
    assert.deepEqual(first.blocks.map(b => property(b, 'SEQUENCE')), ['SEQUENCE:3', 'SEQUENCE:3']);
    assert.deepEqual(first.result.scheduling, { notify: false, source: 'default', reason: 'own-copy', role: 'received' });
    const later = await change([invited('ACCEPTED'), moved()], { occurrence: FOURTH, transparency: 'free' });
    assert.deepEqual(later.blocks.map(stampOf), [STORED_STAMP, STORED_STAMP, STORED_STAMP]);
  });

  it('free/busy on every occurrence reaches the edited ones that had the series\' value', async () => {
    const { blocks } = await change([invited(), moved(), moved('NEEDS-ACTION', 'TRANSP:TRANSPARENT').map(l => l.replace(/20270204/g, '20270211'))], { series: true, transparency: 'free' });
    assert.deepEqual(blocks.map(b => property(b, 'TRANSP')), Array(3).fill('TRANSP:TRANSPARENT'));
    assert.deepEqual(blocks.map(stampOf), Array(3).fill(STORED_STAMP));
    const back = await change([invited('ACCEPTED', 'TRANSP:TRANSPARENT'), moved('ACCEPTED', 'TRANSP:OPAQUE')], { series: true, clearFields: ['transparency'] });
    assert.deepEqual(back.blocks.map(b => property(b, 'TRANSP')), [undefined, 'TRANSP:OPAQUE']);
  });

  it('a reminder on one occurrence: a new block with it, and no stamp moved', async () => {
    const { blocks, result } = await change([invited()], { occurrence: FOURTH, reminders: [{ amount: 30, unit: 'minutes', when: 'before' }] });
    assert.deepEqual(blocks.map(b => b.includes('BEGIN:VALARM')), [false, true]);
    assert.deepEqual(blocks.map(stampOf), [STORED_STAMP, STORED_STAMP]);
    assert.equal(result.reminders!.of, 'occurrence');
  });

  it('a reminder on every occurrence reaches the edited ones with none of their own, under one id', async () => {
    const it = server([invited(), moved(), moved('NEEDS-ACTION', ...alarm(5, 'theirs')).map(l => l.replace(/20270204/g, '20270211'))]);
    let sent = '';
    const { client } = it;
    const inner = (client as any).client;
    const update = inner.updateCalendarObject;
    inner.updateCalendarObject = (p: any) => { sent = p.calendarObject.data; return update(p); };
    await client.updateCalendarEvent(UID, { series: true, reminders: [{ amount: 30, unit: 'minutes', when: 'before' }] } as any);
    const ids = eventBlocks(sent.replace(/\r\n[ \t]/g, '')).map(b => b.slice(b.indexOf('BEGIN:VALARM')).find(l => l.startsWith('UID:')));
    assert.equal(ids[0], ids[1]);
    assert.equal(ids[2], 'UID:theirs');
    assert.deepEqual(written(it).map(stampOf), Array(3).fill(STORED_STAMP));
  });

  it('hands back each reminder removed, an edited occurrence\'s own copy included', async () => {
    const { result } = await change([invited('ACCEPTED', ...alarm(10, 'a')), moved('ACCEPTED', ...alarm(10, 'b'))], { series: true, reminders: [], replaceReminders: true });
    assert.deepEqual(result.reminders!.removed.map(raw => /UID:(\w+)/.exec(raw)![1]), ['a', 'b']);
  });

  it('a block the server drops is no failure only where it said what the series does', async () => {
    const same = moved().map(line => line.replace('T100000', 'T090000'));
    assert.equal((await change([invited(), same], { series: true, transparency: 'free' }, { onWrite: dropsBlock })).result.unconfirmed, undefined);
    assert.match((await change([invited(), moved()], { series: true, transparency: 'free' }, { onWrite: dropsBlock })).result.unconfirmed?.failure ?? 'taken as done', /^Not confirmed: the update of every occurrence/);
  });

  const other = `${LOGIN}=x`;
  const storedOtherwise: Record<string, [string[], (sent: string) => string]> = {
    'a line of its description moved to its location': [
      invited('ACCEPTED', 'DESCRIPTION:Agenda\\nRoom 2', 'LOCATION:Level 3'), sent => sent.replace('Agenda\\nRoom 2', 'Agenda').replace('Level 3', 'Room 2\\nLevel 3'),
    ],
    'the start of its answer moved to the end of the address': [
      inserted(SERIES, `ATTENDEE;PARTSTAT=x=accepted:mailto:${LOGIN}`), sent => sent.replace(`x=accepted:mailto:${LOGIN}`, `accepted:mailto:${other}`),
    ],
  };
  for (const [name, [block, as]] of Object.entries(storedOtherwise)) {
    it(`one stored with ${name} is not confirmed`, async () => {
      const onWrite: OnWrite = (land, sent) => { assert.notEqual(as(sent), sent); land(as(sent)); return { status: 204 }; };
      const { result } = await change([block], { series: true, transparency: 'free' }, { onWrite, addresses: [LOGIN, other] });
      assert.match(result.unconfirmed?.failure ?? 'taken as done', /^Not confirmed: the update of every occurrence/);
    });
  }

  it('writes nothing where the values are already there', async () => {
    for (const scope of [{ occurrence: FOURTH }, { series: true }]) {
      const { it, result } = await change([invited()], { ...scope, transparency: 'busy' });
      assert.equal(it.writes.length, 0);
      assert.equal(result.unchanged!.of, 'series' in scope ? 'series' : 'occurrence');
    }
  });

  it('refuses anything else, notify included, and the part the app does not offer', async () => {
    const it = server([invited()]);
    for (const scope of [{ occurrence: FOURTH }, { series: true }]) {
      for (const more of [{ title: 'x' }, { notify: false }, { start: '2027-01-28T10:00:00' }, { participants: [] }, { recurrenceRule: { frequency: 'daily' } }]) {
        await assert.rejects(it.client.updateCalendarEvent(UID, { ...scope, transparency: 'free', ...more } as any), /is organised by someone else, so only its transparency and reminders can be changed/);
      }
    }
    await assert.rejects(it.client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, transparency: 'free' } as any), /one occurrence and every later one of an invitation cannot be changed: use occurrence for one or series for all/);
    await assert.rejects(it.client.updateCalendarEvent(UID, { transparency: 'free' } as any), /Pass series: true for every occurrence; or occurrence for one: /);
    assert.equal(it.writes.length, 0);
  });

  it('one the server did not keep is put back, and a lost answer is told without a word of mail', async () => {
    const undone = server([invited()], { onWrite: firstStoredAs(sent => sent.replace('TRANSP:TRANSPARENT', 'TRANSP:OPAQUE')) });
    await assert.rejects(undone.client.updateCalendarEvent(UID, { occurrence: FOURTH, transparency: 'free' } as any), /could not be changed, because after the write the calendar server does not hold the change\. The series was put back as it was\.$/);
    const partly = server([invited()], { onWrite: (land, sent) => { land(sent.replace('SUMMARY:Planning', 'SUMMARY:Other')); return { status: 204 }; } });
    const { unconfirmed } = await partly.client.updateCalendarEvent(UID, { series: true, transparency: 'free' } as any);
    assert.match(unconfirmed!.failure, /^Not confirmed: the update of every occurrence of "Planning" was sent/);
    assert.doesNotMatch(unconfirmed!.failure, /mailed/);
  });
});

describe('answering a repeating invitation', () => {
  const answers = async (blocks: string[][], scope: { occurrence?: string; series?: boolean }, response = 'accepted', options: Partial<SeriesServerOptions> = {}) => {
    const it = server(blocks, options);
    const result = await it.client.respondToCalendarEvent(UID, response, scope);
    return { it, result, blocks: it.writes.length > 0 ? written(it) : [] };
  };

  it('one occurrence: a block of its own with the answer, every block stamped, no number raised', async () => {
    const { it, result, blocks } = await answers([invited('NEEDS-ACTION', ...alarm(10)), moved()], { occurrence: FOURTH }, 'tentative');
    assert.deepEqual(blocks.map(answerOf), ['NEEDS-ACTION', 'NEEDS-ACTION', 'TENTATIVE']);
    assert.deepEqual(blocks.map(stampOf), Array(3).fill('DTSTAMP:now'));
    assert.deepEqual(blocks.map(b => property(b, 'SEQUENCE')), Array(3).fill('SEQUENCE:3'));
    assert.ok(blocks[2].includes('BEGIN:VALARM'), 'an answer keeps the reminder');
    assert.match(property(blocks[2], 'ATTENDEE')!, /;PARTSTAT=TENTATIVE;RSVP=FALSE;X-SEQUENCE=3;X-DTSTAMP=\w+:/);
    assert.ok(isMailing(it));
    assert.deepEqual(result, { answered: [LOGIN], brokenCollections: undefined });
  });

  it('all of it: the series and each edited occurrence not answered by itself', async () => {
    const alone = moved('TENTATIVE').map(l => l.replace(/20270204/g, '20270211'));
    const { blocks, result } = await answers([invited(), moved(), alone], { series: true });
    assert.deepEqual(blocks.map(answerOf), ['ACCEPTED', 'ACCEPTED', 'TENTATIVE']);
    assert.deepEqual(blocks.map(stampOf), Array(3).fill('DTSTAMP:now'));
    assert.equal(result.keptAnswers, 1);
    // One that has the series' own earlier answer was not answered by itself.
    assert.deepEqual((await answers([invited('ACCEPTED'), moved('ACCEPTED')], { series: true }, 'declined')).blocks.map(answerOf), ['DECLINED', 'DECLINED']);
  });

  it('the answer already given writes nothing', async () => {
    for (const scope of [{ occurrence: FOURTH }, { series: true }]) {
      const { it, result } = await answers([invited('ACCEPTED')], scope);
      assert.deepEqual([it.writes.length, result.unchanged], [0, true]);
    }
  });

  it('a cancelled series is not answered; a cancelled occurrence stops only an answer to itself', async () => {
    const cancelled = moved('NEEDS-ACTION', 'STATUS:CANCELLED');
    for (const scope of [{ occurrence: FOURTH }, { series: true }]) await assert.rejects(answers([invited('NEEDS-ACTION', 'STATUS:CANCELLED')], scope), /has been cancelled by its organizer/);
    await assert.rejects(answers([invited(), cancelled], { occurrence: FIFTH }), /^InvalidInputError: occurrence "2027-02-04T09:00:00" of "Planning" has been cancelled by its organizer/);
    assert.deepEqual((await answers([invited(), cancelled], { series: true })).blocks.map(answerOf), ['ACCEPTED', 'NEEDS-ACTION']);
    assert.equal(answerOf((await answers([invited(), cancelled], { occurrence: FOURTH })).blocks[2]), 'ACCEPTED');
  });

  it('one that has ended, or lists this account nowhere it could answer, is refused', async () => {
    const now = Date.parse('2027-01-29T00:00:00Z');
    await assert.rejects(answers([invited()], { occurrence: FOURTH }, 'accepted', { now }), /has already ended/);
    assert.equal((await answers([invited()], { occurrence: FIFTH }, 'accepted', { now })).blocks.length, 2);
    await assert.rejects(answers([SERIES, moved()], { series: true }), /some of its occurrences only, so it has no answer for all of them\. Answer those with occurrence\./);
    await assert.rejects(answers([SERIES, moved()], { occurrence: FOURTH }), /does not list this account among its attendees/);
  });

  it('a scope is needed on a repeating event, and refused on any other', async () => {
    await assert.rejects(answers([invited()], {}), /so the call must say which part of it is answered\. Pass series: true for every occurrence; or occurrence for one: [^;]*\. Nothing was answered\./);
    await assert.rejects(answers([invited()], { series: true, occurrence: FOURTH }), /^InvalidInputError: series and occurrence were both passed, and a call answers one part of a repeating event\./);
    const single = invited().filter(l => !/^(RRULE|EXDATE)/.test(l));
    await assert.rejects(answers([single], { series: true }), /series was passed, but "Planning" is not a repeating event\. Nothing was answered\. To answer this event, call again without series\./);
    await assert.rejects(answers([single], { occurrence: FOURTH }), /occurrence was passed, but "Planning" is not a repeating event/);
  });

  it('the tool takes the part named and hands it to the client', () => {
    const source = readFileSync(new URL('./index.ts', import.meta.url), 'utf8');
    const handler = source.slice(source.indexOf("case 'respond_to_calendar_event'"), source.indexOf("case 'set_email_memo'"));
    assert.match(handler, /const \{ eventId, response, occurrence, series \} = args/);
    assert.match(handler, /respondToCalendarEvent\(eventId, response, \{ occurrence, series \}\)/);
  });

  it('a record of edited occurrences alone is refused, and none is read as the series', async () => {
    const second = moved().map(line => line.replace(/20270204/g, '20270211'));
    for (const blocks of [[moved()], [moved(), second]]) {
      const it = server(blocks);
      for (const scope of [{ occurrence: FIFTH }, { series: true }]) await assert.rejects(it.client.respondToCalendarEvent(UID, 'accepted', scope), /^InvalidInputError: "Planning" is a repeating event, but .* cannot be answered here[^:]*: it is not one series with a single repeat rule on one main event/);
      assert.equal(it.writes.length, 0);
    }
  });

  it('a failed one is worded as an answer, and points to the tool that shows it', async () => {
    for (const [scope, look] of [[{ occurrence: FOURTH }, 'get_calendar_event and occurrence'], [{ series: true }, 'get_calendar_event']] as Array<[object, string]>) {
      for (const options of [{ onWrite: (() => ({ status: 502 })) as OnWrite }, { onWrite: ignores }, { onRead: unreadable }]) {
        const { result } = await answers([invited()], scope, 'accepted', options).catch((err: Error) => ({ result: { unconfirmed: { failure: err.message } } }));
        const { failure } = result.unconfirmed!;
        assert.ok(failure.includes(look), failure);
        assert.doesNotMatch(failure, /list_calendar_events|the update|update calendar event|change one/);
      }
    }
  });

  it('one not shown to be stored is told with the record from before, and nothing is written back', async () => {
    for (const scope of [{ occurrence: FOURTH }, { series: true }]) {
      const { it, result } = await answers([invited()], scope, 'accepted', { onWrite: (land, sent) => { land(sent.replace(/PARTSTAT=ACCEPTED/g, 'PARTSTAT=DECLINED')); return { status: 204 }; } });
      assert.match(result.unconfirmed!.failure, /^Not (as asked|confirmed): [\s\S]*The organizer may already have been mailed about it/);
      assert.equal(result.unconfirmed!.previousICalendar, asRead([invited()]));
      assert.deepEqual([it.writes.length, result.answered], [1, undefined]);
    }
    const { result } = await answers([invited()], { series: true }, 'accepted', { onWrite: rewrites });
    assert.equal(result.unconfirmed, undefined);
  });
});

describe('a repeating invitation with extra dates', () => {
  const dated = (date: string) => invited('ACCEPTED', at('RDATE', `${date}T090000`));

  it('one the rule gives anyway is kept as stored by a write', async () => {
    const it = server([dated('20270211')]);
    await it.client.deleteCalendarEvent(UID, FOURTH);
    const [series, occurrence] = written(it);
    assert.equal(property(series, 'RDATE'), at('RDATE', '20270211T090000'));
    assert.equal(property(occurrence, 'RDATE'), undefined);
    const whole = server([dated('20270211')]);
    await whole.client.respondToCalendarEvent(UID, 'tentative', { series: true });
    assert.equal(property(written(whole)[0], 'RDATE'), at('RDATE', '20270211T090000'));
  });

  it('one the server hides behind another moved to its start is still found, and answered', async () => {
    const onto = moved('TENTATIVE').map(line => line.replace('20270204T100000', '20270211T090000'));
    const it = server([dated('20270218'), onto]);
    const result = await it.client.respondToCalendarEvent(UID, 'declined', { occurrence: '2027-02-11T09:00:00' }).catch((err: Error) => err.message);
    assert.deepEqual(result, { answered: [LOGIN], brokenCollections: undefined });
    assert.deepEqual(written(it).map(answerOf), ['ACCEPTED', 'TENTATIVE', 'DECLINED']);
  });

  it('one that adds a date is refused as before', async () => {
    const it = server([dated('20270212')]);
    for (const call of [it.client.deleteCalendarEvent(UID, FOURTH), it.client.deleteCalendarEvent(UID, undefined, undefined, { series: true }), it.client.respondToCalendarEvent(UID, 'tentative', { series: true })]) {
      await assert.rejects(call, /it lists extra occurrence dates/);
    }
    assert.equal(it.writes.length, 0);
  });
});

describe('a repeating event whose parts name different organizers', () => {
  it('is not written to', async () => {
    const it = server([invited(), moved().map(line => line.replace('boss@', 'other@'))]);
    for (const call of [it.client.deleteCalendarEvent(UID, FOURTH), it.client.updateCalendarEvent(UID, { series: true, transparency: 'free' } as any), it.client.respondToCalendarEvent(UID, 'accepted', { occurrence: FOURTH })]) {
      await assert.rejects(call, /someone else organises it, or part of it, and its parts do not all name the same organizer/);
    }
    assert.equal(it.writes.length, 0);
  });
});

describe('the approval prompt for a repeating invitation', () => {
  const prompt = async (tool: string, input: object, blocks = [invited('ACCEPTED')], now?: number) => {
    const { client, writes } = server(blocks, now === undefined ? {} : { now });
    const unused = () => { throw new Error('not used'); };
    const [{ text }] = await approvalPreview({ tool, input: JSON.stringify({ eventId: UID, ...input }) }, { mail: unused, contacts: unused, calendar: () => client } as any);
    assert.deepEqual(writes, []);
    const { permissionDecision, updatedInput } = JSON.parse(text).hookSpecificOutput;
    return { asks: permissionDecision === 'ask', shown: updatedInput as Record<string, string> };
  };
  const ORGANIZER = 'Boss <boss@example.invalid>';

  it('of a delete asks, naming the scope and that the organizer may be mailed', async () => {
    const one = await prompt('delete_calendar_event', { occurrence: FOURTH });
    assert.equal(one.asks, true);
    assert.deepEqual([one.shown['1_delete'], one.shown['2_when'], one.shown['4_may_email']], ['one occurrence of Planning', '2027-01-28T09:00:00', `${ORGANIZER}, the organizer`]);
    assert.equal(one.shown['3_deletes_by'], 'declining it: it stays stored, and list_calendar_events still lists it');
    assert.equal(one.shown['3_email'], 'yes by default: that occurrence is of an invitation you received and has not ended');
    const all = await prompt('delete_calendar_event', { series: true });
    assert.equal(all.asks, true);
    assert.deepEqual([all.shown['2_when'], all.shown['4_may_email']], ['every occurrence, the first on 2027-01-07T09:00:00', `${ORGANIZER}, the organizer`]);
    const quiet = await prompt('delete_calendar_event', { series: true }, [invited()]);
    assert.deepEqual([quiet.shown['3_email'], quiet.shown['4_may_email']], ['no by default: you have not answered this invitation as a whole', undefined]);
  });

  it('of an answer names the scope, who is mailed and the occurrences that keep their own', async () => {
    const one = await prompt('respond_to_calendar_event', { occurrence: FOURTH, response: 'declined' });
    assert.equal(one.asks, true);
    assert.deepEqual([one.shown['2_when'], one.shown['4_would_email']], ['one occurrence, on 2027-01-28T09:00:00', ORGANIZER]);
    const all = await prompt('respond_to_calendar_event', { series: true, response: 'declined' }, [invited(), moved('TENTATIVE')]);
    assert.equal(all.asks, true);
    assert.deepEqual([all.shown['2_when'], all.shown['5_keep_their_answer']], ['every occurrence, the first on 2027-01-07T09:00:00', '1 occurrence you answered separately']);
    const same = await prompt('respond_to_calendar_event', { series: true, response: 'accepted' });
    assert.equal(same.shown['3_no_change'], 'nothing will be written: that answer is already given');
    assert.equal(same.shown['4_would_email'], undefined);
  });

  it('of a change to this account\'s own copy says no one is mailed', async () => {
    for (const input of [{ occurrence: FOURTH }, { series: true }]) {
      const { shown } = await prompt('update_calendar_event', { ...input, transparency: 'free' });
      assert.equal(shown['3_email'], 'no by default: this changes only your copy of an invitation you received');
      assert.equal(shown['4_may_email'], undefined);
    }
    assert.match((await prompt('update_calendar_event', { series: true, title: 'x' })).shown['3_refused'], /only its transparency and reminders can be changed/);
  });
});

describe('a repeating invitation no part of which can be written to', () => {
  it('is refused with no word of a part to pass', async () => {
    const it = server([invited('ACCEPTED', 'EXRULE:FREQ=MONTHLY')]);
    const mixed = server([invited(), moved().map(line => line.replace('boss@', 'other@'))]);
    for (const { client } of [it, mixed]) {
      for (const call of [client.updateCalendarEvent(UID, { title: 'x' } as any), client.deleteCalendarEvent(UID), client.respondToCalendarEvent(UID, 'accepted')]) {
        const { message } = await call.then(() => assert.fail('taken'), (err: Error) => err);
        assert.match(message, /whole or in part, and no other parameter allows it/);
        assert.doesNotMatch(message, /use occurrence|only its transparency/);
      }
    }
    for (const call of [mixed.client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, transparency: 'free' } as any), mixed.client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence: FOURTH })]) {
      await assert.rejects(call, /its parts do not all name the same organizer\. Nothing was (changed|deleted)\.$/);
    }
  });
});
