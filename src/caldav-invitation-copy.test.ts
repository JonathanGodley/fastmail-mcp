// A repeating invitation someone else organises: which answer on it counts, what a delete says of
// mail, what a record read back must still hold, and this account's own copy of it (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { type UpdateEventFields } from './caldav-write-results.js';
import { deleteCalendarEventContent } from './caldav-write-text.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand, property } from './testing/caldav-expansion.js';
import { EVENT_URL, LOGIN, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent, type SeriesServerOptions } from './testing/caldav-series-server.js';
import { FOURTH, SERIES, SIXTH, THURSDAYS } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const BOSS = 'ORGANIZER:mailto:boss@example.invalid';
const ALIAS = 'owner@example.invalid';
const BOTH = { addresses: [LOGIN, ALIAS] };
const own = (answer: string, address = LOGIN) => `ATTENDEE;PARTSTAT=${answer}:mailto:${address}`;
const invited = (...more: string[]) => inserted(SERIES, BOSS, ...more);
/** The occurrence of 11 February, at the start the series gives it. */
const edited = (...more: string[]) => vevent(at('RECURRENCE-ID', '20270211T090000'), at('DTSTART', '20270211T090000'), 'DURATION:PT1H', 'SUMMARY:Planning', 'SEQUENCE:3', BOSS, ...more);
const alarm = (minutes: number, uid: string) => ['BEGIN:VALARM', `UID:${uid}`, `TRIGGER;RELATED=START:-PT${minutes}M`, 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
const without = (block: string[], name: string) => block.filter(line => !line.startsWith(name));

const server = (blocks: string[][], options: Partial<SeriesServerOptions> = {}) => makeSeriesServer(record(blocks), { starts: THURSDAYS, ...options });
type Server = ReturnType<typeof server>;
/** The blocks the server holds, as the last write left them. */
const held = (it: Server) => eventBlocks(it.held.get(EVENT_URL)!.data);
const attendee = (block: string[]) => property(block, 'ATTENDEE')!;

async function deletion(blocks: string[][], options: Partial<SeriesServerOptions> = {}, notify?: boolean) {
  return (await server(blocks, options).client.deleteCalendarEvent(UID, undefined, notify, { series: true })).scheduling!;
}
async function decline(blocks: string[][], occurrence = FOURTH, notify?: boolean) {
  const it = server(blocks);
  const result = await it.client.deleteCalendarEvent(UID, occurrence, notify);
  assert.equal(result.occurrence!.failure, undefined);
  return { it, scheduling: result.scheduling!, text: deleteCalendarEventContent(result, '')[0].text };
}

describe('the answer on a repeating invitation', () => {
  it('is the one on the first line of an address, and none where that line states none', async () => {
    assert.equal((await deletion([invited(own('ACCEPTED'), own('NEEDS-ACTION'))])).reason, 'answered');
    assert.equal((await deletion([invited(own('NEEDS-ACTION'), own('ACCEPTED'))])).reason, 'unanswered');
    assert.equal((await deletion([invited(`ATTENDEE:mailto:${LOGIN}`)])).reason, 'unanswered');
  });

  it('is given where one of this account\'s addresses has one', async () => {
    assert.equal((await deletion([invited(own('NEEDS-ACTION'), own('ACCEPTED', ALIAS))], BOTH)).reason, 'answered');
  });

  it('can be mailed where the server replies for one of this account\'s addresses', async () => {
    const silent = own('ACCEPTED').replace('ATTENDEE', 'ATTENDEE;SCHEDULE-AGENT=NONE');
    assert.equal((await deletion([invited(silent, own('ACCEPTED', ALIAS))], BOTH)).reason, 'answered');
    assert.equal((await deletion([invited(silent)], BOTH)).reason, 'no-reply');
  });
});

describe('what a delete says of mail', () => {
  it('as the caller asked, where notify is passed', async () => {
    for (const notify of [true, false]) assert.deepEqual(await deletion([invited(own('ACCEPTED'))], {}, notify), { notify, source: 'caller', role: 'received' });
  });

  it('of one occurrence that has not ended', async () => {
    const { scheduling, text } = await decline([invited(own('ACCEPTED'))]);
    assert.deepEqual(scheduling, { notify: true, source: 'default', reason: 'occurrence-received', role: 'received' });
    assert.match(text, /Scheduling was left on, by default, because that occurrence is of an invitation you received and has not ended: /);
  });

  it('of one occurrence whose end cannot be read', async () => {
    const block = (edit: (line: string) => string) => [invited(own('ACCEPTED')), edited(own('ACCEPTED'))].map(lines => lines.map(line => line.replace('RRULE:', 'RRULE:WKST=MO;')).map(edit));
    // The stand-in server cannot expand such a length, so it lists the record with a readable one.
    const it: Server = server(block(line => line).map((lines, i) => (i ? lines.map(line => line.replace('DURATION:PT1H', 'DURATION:unknown')) : lines)), {
      shows: () => expand(it.held.get(EVENT_URL)!.data.replace('DURATION:unknown', 'DURATION:PT1H'), THURSDAYS, 0, Infinity),
    });
    const result = await it.client.deleteCalendarEvent(UID, SIXTH);
    assert.equal(result.scheduling!.reason, 'occurrence-end-unknown');
    assert.match(deleteCalendarEventContent(result, '')[0].text, /, by default, because that occurrence is of an invitation you received, and whether it has ended cannot be told: /);
  });

  it('of an invitation its organizer has cancelled, however the line ends', async () => {
    for (const status of ['STATUS:CANCELLED', 'STATUS:CANCELLED ']) {
      const { scheduling, text } = await decline([invited(own('ACCEPTED'), status)]);
      assert.deepEqual([scheduling.notify, scheduling.reason], [false, 'cancelled']);
      assert.match(text, /Scheduling was suppressed, by default, because its organizer has cancelled it \(/);
    }
  });

  it('of one whose replies are left to another client', async () => {
    const { text } = await decline([invited(own('ACCEPTED')).map(line => line.replace('ORGANIZER', 'ORGANIZER;SCHEDULE-AGENT=CLIENT'))]);
    assert.match(text, /Scheduling was suppressed, as always where an invitation does not list you, or leaves your replies to another client \(/);
  });
});

describe('the plan of a write to an invitation', () => {
  const others = ['ATTENDEE:mailto:boss@example.invalid', own('ACCEPTED'), 'ATTENDEE:mailto:ann@example.com'];

  it('lists its guests without the organizer or this account', async () => {
    const plan = await server([invited(...others)]).client.planCalendarDelete(UID, undefined, true);
    assert.deepEqual(plan.guests.map(guest => guest.email), ['ann@example.com']);
  });

  it('gives an occurrence with no title none', async () => {
    const plan = await server([without(invited(own('ACCEPTED')), 'SUMMARY')]).client.planCalendarDelete(UID, undefined, undefined, FOURTH);
    assert.equal(plan.occurrence!.title, '');
  });
});

describe('an invitation with an organizer outside its parts', () => {
  // Outside every event, where it could still be read as the record's.
  const beside = (blocks: string[][]) => record(blocks).replace('VERSION:2.0', `VERSION:2.0\r\n${BOSS}`);
  const isRefused = async (blocks: string[][], refusal: RegExp) => {
    const { client, writes } = makeSeriesServer(beside(blocks), { starts: THURSDAYS });
    await assert.rejects(client.deleteCalendarEvent(UID, undefined, undefined, { series: true }), refusal);
    assert.equal(writes.length, 0);
  };

  it('is refused, saying which is wrong: that line, or a part that names none', async () => {
    const outside = /: someone else organises it, and its organizer is named outside its events as well\. Nothing was deleted\.$/;
    await isRefused([invited(own('ACCEPTED'))], outside);
    await isRefused([invited(own('ACCEPTED')), edited(own('ACCEPTED'))], outside);
    await isRefused([invited(own('ACCEPTED')), without(edited(own('ACCEPTED')), 'ORGANIZER')], /its parts do not all name the same organizer/);
  });
});

describe('the block a declined occurrence is stored as', () => {
  it('answers for the number the series has, whatever its length, and 0 where it has none that is a whole number', async () => {
    const numbers: Array<[string | undefined, string]> = [['SEQUENCE:12', '12'], ['SEQUENCE:3 ', '3'], ['SEQUENCE:+3', '3'], ['SEQUENCE:99999999999999999999999', '99999999999999999999999'], [undefined, '0'], ['SEQUENCE:none', '0'], ['SEQUENCE:x3', '0'], ['SEQUENCE:3x', '0']];
    for (const [line, number] of numbers) {
      const { it } = await decline([[...without(invited(own('ACCEPTED')), 'SEQUENCE').slice(0, -1), ...(line ? [line] : []), 'END:VEVENT']]);
      assert.match(attendee(held(it)[1]), new RegExp(`;PARTSTAT=DECLINED;RSVP=FALSE;X-SEQUENCE=${number};X-DTSTAMP=`), line);
    }
  });

  it('has none of the reminders the series has', async () => {
    const { it } = await decline([invited(own('ACCEPTED'), ...alarm(10, 'a'), ...alarm(30, 'b'))]);
    const [series, declined] = held(it);
    const plain = (block: string[]) => block.filter(line => !/^(ATTENDEE|RECURRENCE-ID)/.test(line));
    assert.deepEqual(plain(declined), plain(without(without(invited(), 'RRULE'), 'EXDATE')).map(line => line.replace('20270107T090000', '20270128T090000')));
    assert.deepEqual(series, invited(own('ACCEPTED'), ...alarm(10, 'a'), ...alarm(30, 'b')));
  });

  it('is written to a record whose lines end in a line feed alone', async () => {
    const block = invited(own('ACCEPTED'), ...alarm(10, 'a')).map(line => line.replace('RRULE:', 'RRULE:WKST=MO;'));
    // The stand-in server expands a rule that starts with its frequency and lines that end in CRLF, so this one is left to `shows`.
    const it: Server = makeSeriesServer(record([block]).replaceAll('\r\n', '\n'), {
      starts: THURSDAYS, shows: () => expand(it.held.get(EVENT_URL)!.data.replaceAll('\n', '\r\n'), THURSDAYS, 0, Infinity),
    });
    assert.equal((await it.client.deleteCalendarEvent(UID, FOURTH)).occurrence!.failure, undefined);
    const data = it.held.get(EVENT_URL)!.data;
    assert.ok(!data.includes('\r'));
    assert.deepEqual(data.match(/^(BEGIN:VEVENT|BEGIN:VALARM|RECURRENCE-ID)/gm), ['BEGIN:VEVENT', 'BEGIN:VALARM', 'BEGIN:VEVENT', 'RECURRENCE-ID']);
  });

  it('takes the place of the occurrence\'s own, and leaves a later one as it was', async () => {
    const earlier = vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T090000'), 'DURATION:PT1H', 'SUMMARY:Review', 'SEQUENCE:3', BOSS, own('ACCEPTED'));
    const { it } = await decline([invited(own('ACCEPTED')), earlier, edited(own('ACCEPTED'))]);
    assert.deepEqual(held(it).map(block => /PARTSTAT=(\w+)/.exec(attendee(block))![1]), ['ACCEPTED', 'DECLINED', 'ACCEPTED']);
  });
});

describe('an answer to a whole invitation, judged by the record read back', () => {
  /** What the answer is told to be unconfirmed for, if it is, where the server stores the record as `as` leaves it. */
  const doubt = async (blocks: string[][], as: (sent: string) => string, options: Partial<SeriesServerOptions> = {}) => {
    const it = server(blocks, { ...options, onWrite: (land, sent) => { land(as(sent.replace(/\r\n[ \t]/g, ''))); return { status: 204 }; } });
    const { unconfirmed } = await it.client.respondToCalendarEvent(UID, 'accepted', { series: true });
    return unconfirmed?.failure;
  };
  const isTold = async (...args: Parameters<typeof doubt>) => {
    const failure = await doubt(...args);
    if (failure !== undefined) assert.match(failure, /^Not confirmed: the answer to every occurrence of "[^"]*" was sent, and .*, so whether it was done is unknown; check it with get_calendar_event\./);
    return failure === undefined;
  };
  const dropping = (name: string) => (sent: string) => sent.replace(new RegExp(`^${name}[;:].*\\r\\n`, 'm'), '');
  const asked = invited(own('NEEDS-ACTION'), 'DESCRIPTION:Bring notes', 'LOCATION:Room 2');

  it('is not stored as asked where the description, the location, the rule or a deleted date is lost', async () => {
    assert.equal(await isTold([asked], sent => sent), true);
    for (const name of ['DESCRIPTION', 'LOCATION', 'EXDATE']) assert.equal(await isTold([asked], dropping(name)), false, name);
    assert.equal(await isTold([asked], sent => sent.replace('FREQ=WEEKLY', 'FREQ=WEEKLY;INTERVAL=2')), false);
  });

  it('is stored as asked with its deleted dates or this account\'s lines in another order', async () => {
    const [second, third] = ['20270114T090000', '20270121T090000'].map(clock => at('EXDATE', clock));
    const swapped = (a: string, b: string) => (sent: string) => { assert.ok(sent.includes(`${a}\r\n${b}`)); return sent.replace(`${a}\r\n${b}`, `${b}\r\n${a}`); };
    assert.equal(await isTold([without(asked, 'EXDATE').flatMap(line => (line === BOSS ? [second, third, line] : [line]))], swapped(second, third)), true);
    const lines = (sent: string) => sent.replace(/^(ATTENDEE.*)\r\n(ATTENDEE.*)$/m, '$2\r\n$1');
    assert.equal(await isTold([invited(own('NEEDS-ACTION'), own('NEEDS-ACTION', ALIAS))], lines, BOTH), true);
  });

  it('is not stored as asked where text has moved from one field to the next', async () => {
    const stored = invited(own('NEEDS-ACTION'), 'DESCRIPTION:x');
    assert.equal(await isTold([stored], sent => dropping('DESCRIPTION')(sent).replace('SUMMARY:Planning', 'SUMMARY:Planningx')), false);
  });

  it('is not stored as asked where a digit has moved from the title to the length', async () => {
    const stored = invited(own('NEEDS-ACTION')).map(line => line.replace('PT1H', 'PT6M').replace('SUMMARY:', 'SUMMARY:0'));
    assert.equal(await isTold([stored], sent => sent.replace('PT6M', 'PT1H').replace('SUMMARY:0', 'SUMMARY:')), false);
  });

  it('is not stored as asked where another answer is on another of this account\'s addresses', async () => {
    const longer = `${LOGIN}@example.com`;
    assert.equal(await isTold([invited(own('NEEDS-ACTION', longer))], sent => sent.replace(/^ATTENDEE.*$/m, own('@EXAMPLE.COMACCEPTED')), { addresses: [LOGIN, longer] }), false);
  });

  it('allows for the loss of an edited occurrence that says what the series does, and of no other', async () => {
    const keepsFirst = (sent: string) => { const [head, series] = sent.split('BEGIN:VEVENT'); return `${head}BEGIN:VEVENT${series}END:VCALENDAR\r\n`; };
    assert.equal(await isTold([invited(own('NEEDS-ACTION')), edited(own('NEEDS-ACTION'))], keepsFirst), true);
    assert.equal(await isTold([invited(own('NEEDS-ACTION')), edited(own('NEEDS-ACTION')).map(line => line.replace('Planning', 'Offsite'))], keepsFirst), false);
  });

  it('is not stored as asked where the series itself is gone', async () => {
    const other = vevent(at('RECURRENCE-ID', '20270218T090000'), at('DTSTART', '20270218T090000'), 'DURATION:PT1H', 'SUMMARY:Planning', BOSS, own('ACCEPTED'));
    assert.match((await doubt([edited(own('NEEDS-ACTION')), invited(own('NEEDS-ACTION'))], () => `${record([other])}\r\n`))!,
      /was sent, and what the calendar server now holds is neither the series as it was nor what was asked for, so whether it was done is unknown/);
  });
});

describe('this account\'s own copy of a whole invitation', () => {
  const update = async (blocks: string[][], fields: UpdateEventFields) => {
    const it = server(blocks);
    const result = await it.client.updateCalendarEvent(UID, { series: true, ...fields });
    assert.equal(result.unconfirmed, undefined);
    return { result, blocks: held(it) };
  };
  const reminders = [{ amount: 20, unit: 'minutes' }];
  const OWN = own('ACCEPTED');
  const triggers = (block: string[]) => block.filter(line => line.startsWith('TRIGGER'));
  const transparency = (block: string[]) => block.filter(line => line.startsWith('TRANSP'));

  it('gets a new reminder on the series and on an occurrence with none, under one id', async () => {
    const { result, blocks } = await update([invited(OWN, ...alarm(10, 'a')), edited(OWN)], { reminders, replaceReminders: true });
    assert.deepEqual(blocks.map(triggers), [['TRIGGER;RELATED=START:-PT20M'], ['TRIGGER;RELATED=START:-PT20M']]);
    const ids = blocks.map(block => block.slice(block.indexOf('BEGIN:VALARM')).find(line => line.startsWith('UID:'))!);
    assert.match(ids[0], /^UID:[0-9a-f]{8}-[0-9a-f-]{27}$/);
    assert.equal(ids[1], ids[0]);
    assert.equal(result.reminders!.of, 'series');
    assert.deepEqual(result.reminders!.removed, [alarm(10, 'a').join('\r\n')]);
  });

  it('gets no new reminder on an occurrence that is all-day where the series is timed', async () => {
    const day = vevent(at('RECURRENCE-ID', '20270211T090000'), 'DTSTART;VALUE=DATE:20270211', 'SUMMARY:Planning', 'SEQUENCE:3', BOSS, OWN);
    const { blocks } = await update([invited(OWN), day], { reminders });
    assert.deepEqual(blocks.map(block => triggers(block).length), [1, 0]);
  });

  it('loses the reminders of the series where an occurrence has none to lose', async () => {
    const { blocks } = await update([invited(OWN, ...alarm(10, 'a')), edited(OWN)], { reminders: [], replaceReminders: true });
    assert.deepEqual(blocks.map(block => triggers(block).length), [0, 0]);
  });

  it('hands back each reminder taken off the series, two alike included', async () => {
    const { result } = await update([invited(OWN, ...alarm(10, 'a'), ...alarm(10, 'a'))], { reminders, replaceReminders: true });
    assert.equal(result.reminders!.removed.length, 2);
  });

  it('keeps the free/busy lines as they are stored where the call leaves the series as it was', async () => {
    const stored = [invited(OWN), edited(OWN, 'TRANSP:OPAQUE')];
    for (const fields of [{ reminders }, { reminders, transparency: 'busy' }]) assert.deepEqual((await update(stored, fields)).blocks.map(transparency), [[], ['TRANSP:OPAQUE']]);
  });

  it('becomes free on an occurrence that states it is busy, in place of that line', async () => {
    const { blocks } = await update([invited(OWN), edited(OWN, 'TRANSP:OPAQUE')], { transparency: 'free' });
    assert.deepEqual(blocks.map(transparency), [['TRANSP:TRANSPARENT'], ['TRANSP:TRANSPARENT']]);
  });
});
