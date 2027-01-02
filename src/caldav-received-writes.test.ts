// Changing, declining and answering a part of a repeating invitation (#146): what a plan holds,
// what a result names, and what a write that went wrong is told as. The ordinary cases are in
// the caldav-received-series-*.test.ts files.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import type { SeriesWriteError } from './caldav-record-write.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, without } from './testing/caldav-expansion.js';
import { etagProp, multistatus, resp } from './testing/caldav-fake-server.js';
import { EVENT_URL, LOGIN, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent, type OnWrite, type SeriesServerOptions } from './testing/caldav-series-server.js';
import { FOURTH, THURSDAYS } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const BOSS = 'ORGANIZER;CN=Boss:mailto:boss@example.invalid';
const SECOND = 'second@example.com';
const own = (answer: string, address = LOGIN) => `ATTENDEE;PARTSTAT=${answer}:mailto:${address}`;
const ANN = 'ATTENDEE;CN=Ann;PARTSTAT=ACCEPTED:mailto:ann@example.invalid';
const SERIES = vevent(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3', BOSS);
const invited = (answer = 'NEEDS-ACTION', ...more: string[]) => inserted(SERIES, own(answer), ...more);
const EDITED = vevent(at('RECURRENCE-ID', '20270204T090000'), at('DTSTART', '20270204T100000'), 'DURATION:PT1H', 'SUMMARY:Planning', 'SEQUENCE:3', BOSS);
/** The occurrence of 4 February, which the organizer moved an hour later. */
const moved = (answer = 'NEEDS-ACTION', ...more: string[]) => inserted(EDITED, own(answer), ...more);
const FIFTH = '2027-02-04T09:00:00';
const ALARM = ['BEGIN:VALARM', 'UID:theirs', 'TRIGGER;RELATED=START:-PT10M', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
const HALF_HOUR = [{ amount: 30, unit: 'minutes', when: 'before' }];
const EXTRA_DATE = at('RDATE', '20270212T090000');
/** Sydney's zone defined a day out, so that the same clock is on another date. */
const CONTRADICTED = ['BEGIN:VTIMEZONE', `TZID:${SYDNEY}`, 'BEGIN:STANDARD', 'DTSTART:19700101T000000', 'TZOFFSETFROM:-1300', 'TZOFFSETTO:-1300', 'END:STANDARD', 'END:VTIMEZONE'];
const MAY_HAVE_MAILED = ' The organizer may already have been mailed about it, and another try can mail them again.';
const LOOK = 'check it with get_calendar_event and occurrence.';

const server = (blocks: string[][], options: Partial<SeriesServerOptions> = {}) => makeSeriesServer(record(blocks), { starts: THURSDAYS, ...options });
type Server = ReturnType<typeof server>;
type Client = Server['client'];
const update = (client: Client, fields: object, id = UID) => client.updateCalendarEvent(id, fields as any);
const written = ({ writes }: Server) => eventBlocks(writes[0].body!.join('\r\n'));
const messageOf = (call: Promise<unknown>) => call.then(() => assert.fail('it was done'), (err: Error) => err.message);
const answerOf = (block: string[], address = LOGIN) => /PARTSTAT=([A-Z-]+)/.exec(block.find(line => line.startsWith('ATTENDEE') && line.endsWith(`:${address}`))!)?.[1];

const drops = () => { throw new Error('socket hang up'); };
/** Every read by url after the write fails. */
const unreadable: SeriesServerOptions['onRead'] = writes => (writes.length === 0 ? undefined : { status: 500, body: '' });
const dropsAnswers: OnWrite = (land, sent) => { land(sent.replace(/PARTSTAT=[A-Z-]+/g, 'PARTSTAT=NEEDS-ACTION')); return { status: 204 }; };
/** What `edit` makes of each listed block, once something was written. */
const afterWrite = (edit: (block: string[]) => string[]): SeriesServerOptions['shows'] => (blocks, writes) => (writes === 0 ? blocks : blocks.map(edit));
/** Makes the reads of this account's addresses fail from the second on. */
function losesAddresses({ client }: Server) {
  const inner = (client as any).client;
  const { propfind } = inner;
  let reads = 0;
  inner.propfind = async (p: unknown) => { reads++; return reads > 1 ? drops() : propfind(p); };
}

describe('the plan of a change to this account\'s own copy', () => {
  it('of one occurrence names it, the reminders it changes and the other people', async () => {
    const { client, writes } = server([invited('ACCEPTED', ANN), moved('ACCEPTED', ANN)]);
    const plan = await client.planCalendarUpdate(UID, { occurrence: FIFTH, reminders: HALF_HOUR } as any);
    assert.deepEqual(plan.occurrence, { on: FIFTH, title: 'Planning', now: '2027-02-04T10:00:00' });
    assert.equal(plan.reminders!.added.length, 1);
    assert.equal('unchanged' in plan, false);
    assert.deepEqual(plan.guests.map(guest => guest.email), ['ann@example.invalid']);
    assert.equal(writes.length, 0);
  });

  it('of every occurrence names the first start and the reminders', async () => {
    const { client, writes } = server([invited('ACCEPTED', ANN)]);
    const plan = await client.planCalendarUpdate(UID, { series: true, reminders: HALF_HOUR } as any);
    assert.deepEqual(plan.series, { firstStart: { before: '2027-01-07T09:00:00', after: '2027-01-07T09:00:00' } });
    assert.equal(plan.reminders!.added.length, 1);
    assert.equal('unchanged' in plan, false);
    assert.deepEqual(plan.guests.map(guest => guest.email), ['ann@example.invalid']);
    assert.equal(writes.length, 0);
  });

  it('says where nothing would change, and for what', async () => {
    const { client } = server([invited('ACCEPTED')]);
    assert.deepEqual((await client.planCalendarUpdate(UID, { occurrence: FOURTH, transparency: 'busy' } as any)).unchanged, { of: 'occurrence' });
    assert.deepEqual((await client.planCalendarUpdate(UID, { series: true, transparency: 'busy' } as any)).unchanged, { of: 'series' });
  });
});

describe('an invitation passed by its url', () => {
  it('is named in the result by its own event id', async () => {
    const calls: Array<(client: Client) => Promise<{ eventId: string; url?: string }>> = [
      client => update(client, { occurrence: FOURTH, transparency: 'free' }, EVENT_URL),
      client => update(client, { series: true, transparency: 'free' }, EVENT_URL),
      client => client.deleteCalendarEvent(EVENT_URL, FOURTH),
    ];
    for (const call of calls) assert.equal((await call(server([invited()]).client)).eventId, UID);
    assert.equal((await server([invited()]).client.deleteCalendarEvent(UID, FOURTH)).url, EVENT_URL);
  });
});

describe('reminders on one occurrence of an invitation', () => {
  it('one already there is taken away only where replaceReminders says so', async () => {
    const kept = server([invited('ACCEPTED', ...ALARM)]);
    await assert.rejects(update(kept.client, { occurrence: FOURTH, reminders: [] }), /replaceReminders/);
    assert.equal(kept.writes.length, 0);
    const replaced = server([invited('ACCEPTED', ...ALARM)]);
    const { reminders } = await update(replaced.client, { occurrence: FOURTH, reminders: [], replaceReminders: true });
    assert.equal(reminders!.removed.length, 1);
    assert.deepEqual(written(replaced).map(block => block.includes('BEGIN:VALARM')), [true, false]);
  });
});

describe('a change to this account\'s own copy that goes wrong', () => {
  it('one the server stored without this account\'s answer is not taken as done', async () => {
    const one = server([invited('ACCEPTED')], { onWrite: dropsAnswers });
    const { unconfirmed } = await update(one.client, { occurrence: FOURTH, transparency: 'free' });
    assert.match(unconfirmed!.failure, /the calendar server does not hold the change/);
    const all = server([invited('ACCEPTED')], { onWrite: dropsAnswers });
    assert.match((await update(all.client, { series: true, transparency: 'free' })).unconfirmed!.failure, /^Not confirmed: the update of every occurrence of "Planning" was sent/);
  });

  it('one that cannot be read back reports no reminder as set, and hands the record back', async () => {
    for (const scope of [{ occurrence: FOURTH }, { series: true }]) {
      const result = await update(server([invited()], { onRead: unreadable }).client, { ...scope, reminders: HALF_HOUR });
      assert.equal('reminders' in result, false);
      assert.match(result.unconfirmed!.failure, /^Not confirmed: /);
      assert.equal(result.unconfirmed!.previousICalendar, `${record([invited()])}\r\n`);
    }
  });

  it('says what became of the write, and what the read back lacked', async () => {
    const call = async (options: Partial<SeriesServerOptions>) => (await update(server([invited()], options).client, { occurrence: FOURTH, transparency: 'free' })).unconfirmed!.failure;
    const head = 'Not confirmed: the write that changes occurrence "2027-01-28T09:00:00" of "Planning"';
    const tail = `so whether it was done is unknown; ${LOOK}`;
    assert.equal(await call({ onRead: unreadable }), `${head} was sent, and the read that would confirm it failed, ${tail}`);
    assert.equal(await call({ onRead: unreadable, onWrite: (land) => { land(); return { status: 502 }; } }),
      `${head} gave an error (Failed to change one occurrence: server returned 502), and the read that would confirm it failed, ${tail}`);
    const noData = multistatus(resp(new URL(EVENT_URL).pathname, etagProp('"v1"')));
    assert.equal(await call({ onRead: writes => (writes.length === 0 ? undefined : { body: noData }) }), `${head} was sent, and the read that would show it did not return the event, ${tail}`);
    const unexpanded = afterWrite(block => inserted(block, 'RRULE:FREQ=WEEKLY'));
    assert.equal(await call({ shows: unexpanded }), `${head} was sent, and the calendar server did not expand the series, ${tail}`);
  });

  it('a record that is gone after the write is told as not returned', async () => {
    const it = server([invited()], { onWrite: () => { it.held.delete(EVENT_URL); return { status: 204 }; } });
    const { unconfirmed } = await update(it.client, { occurrence: FOURTH, transparency: 'free' });
    assert.match(unconfirmed!.failure, / was sent, and the read that would show it did not return the event, so whether it was done is unknown;/);
  });

  it('one that is neither kept nor put back is told', async () => {
    let n = 0;
    const it = server([invited()], { onWrite: (land, sent) => { n++; if (n === 1) land(sent.replace('TRANSP:TRANSPARENT', 'TRANSP:OPAQUE')); return { status: 204 }; } });
    const { unconfirmed } = await update(it.client, { occurrence: FOURTH, transparency: 'free' });
    assert.equal(unconfirmed!.failure, 'Not as asked: after the write that changes occurrence "2027-01-28T09:00:00" of "Planning" the calendar server does not hold the change, '
      + `and the series was not shown to be put back as it was; ${LOOK}`);
  });

  it('is put back where the listing disagrees and the write\'s answer has headers that give no etag', async () => {
    const it = server([invited()], {
      onWrite: (land) => { land(); return { status: 204, headers: {} }; },
      shows: (blocks, writes) => (writes === 1 ? blocks.map(block => block.map(line => line.replace('SUMMARY:Planning', 'SUMMARY:Other'))) : blocks),
    });
    assert.match(await messageOf(update(it.client, { occurrence: FOURTH, transparency: 'free' })), /^Nothing was changed: .* The series was put back as it was\.$/);
    assert.equal(it.writes.length, 2);
  });

  it('an answer the listing leaves out is no part of the change', async () => {
    const it = server([invited('ACCEPTED')], { shows: afterWrite(block => without(block, 'ATTENDEE')) });
    assert.equal((await update(it.client, { occurrence: FOURTH, transparency: 'free' })).unconfirmed, undefined);
  });

  it('a value that names no occurrence is refused as a change', async () => {
    assert.match(await messageOf(update(server([invited()]).client, { occurrence: '2027-01-29T09:00:00', transparency: 'free' })), /is not a current occurrence of "Planning".* Nothing was changed\./);
  });
});

describe('a listing after the write that gives a start with no time zone', () => {
  const withoutZone = afterWrite(block => block.map(line => (line.startsWith('DTSTART') ? line.replace(/Z$/, '') : line)));
  const change = async (blocks: string[][]) => (await update(server(blocks, { shows: withoutZone }).client, { occurrence: FOURTH, transparency: 'free' })
    .catch((err: Error) => ({ unconfirmed: { failure: err.message } }))).unconfirmed?.failure;

  it('is the same start where the series has no time zone', async () => {
    assert.equal(await change([invited().map(line => line.replace(`;TZID=${SYDNEY}`, ''))]), undefined);
  });
  it('is not where the series has one', async () => {
    assert.match((await change([invited()]))!, /the calendar server does not show the change on it/);
  });
});

describe('declining one occurrence of an invitation: the result and its refusals', () => {
  it('holds the occurrence and the record from before, and no failure', async () => {
    const { occurrence } = await server([invited()]).client.deleteCalendarEvent(UID, FOURTH);
    assert.deepEqual(occurrence, {
      excluded: FOURTH, written: { kind: 'zoned', zone: SYDNEY }, isDeclined: true, previousICalendar: `${record([invited()])}\r\n`,
    });
  });

  it('is refused as a delete, with the way round it, where the stored zone contradicts its name', async () => {
    const { client } = makeSeriesServer(record([invited()], CONTRADICTED), { starts: THURSDAYS });
    assert.equal(await messageOf(client.deleteCalendarEvent(UID, FOURTH)), '"Planning" is a repeating event, but one occurrence of it cannot be deleted here: '
      + `the time zone definition stored on it does not agree with "${SYDNEY}", so the calendar server could take the change for another occurrence and mail its organizer about that. `
      + 'With notify: false it is made, checked, and undone if it went wrong. Nothing was deleted.');
  });
});

describe('an answer that is refused', () => {
  const respond = (it: Server, scope: object, response = 'accepted') => it.client.respondToCalendarEvent(UID, response, scope);

  it('offers both parts where the addresses that would judge them cannot be read', async () => {
    const it = server([invited()]);
    losesAddresses(it);
    assert.match(await messageOf(respond(it, {})), /Pass series: true for every occurrence; or occurrence for one: [^;]*\. Nothing was answered\./);
  });

  it('says that it could not tell which attendee is this account', async () => {
    const it = server([invited()]);
    losesAddresses(it);
    assert.equal(await messageOf(respond(it, { series: true })), 'Cannot answer: this server could not read this account\'s calendar addresses (the CalDAV calendar-user-address-set), '
      + 'so it cannot tell which attendee is you. Nothing was changed. Retry the call.');
  });

  it('gives the reason in the words of the part asked for', async () => {
    const it = server([invited('NEEDS-ACTION', EXTRA_DATE)]);
    assert.equal(await messageOf(respond(it, { series: true })),
      '"Planning" is a repeating event, but all of it cannot be answered here in one call: it lists extra occurrence dates, which this server cannot make. Nothing was answered.');
    assert.equal(await messageOf(respond(it, { occurrence: FOURTH })),
      '"Planning" is a repeating event, but one occurrence of it cannot be answered here: it lists extra occurrence dates, which this server cannot verify. Nothing was answered.');
  });

  it('names the event alone where all of it was asked for', async () => {
    assert.match(await messageOf(respond(server([SERIES, moved()]), { series: true })), /^"Planning" lists this account among the attendees of some of its occurrences only/);
  });

  it('a value that names no occurrence is refused as an answer', async () => {
    assert.match(await messageOf(respond(server([invited()]), { occurrence: '2027-01-29T09:00:00' })), /is not a current occurrence of "Planning".* Nothing was answered\./);
  });

  it('where the stored zone contradicts its name, unless the answer is already given', async () => {
    const contradicted = (answer: string) => makeSeriesServer(record([invited(answer)], CONTRADICTED), { starts: THURSDAYS });
    assert.equal(await messageOf(respond(contradicted('NEEDS-ACTION'), { occurrence: FOURTH })), '"Planning" is a repeating event, but one occurrence of it cannot be answered here: '
      + `the time zone definition stored on it does not agree with "${SYDNEY}", so the calendar server could take the change for another occurrence and mail its organizer about that. Nothing was answered.`);
    assert.equal((await respond(contradicted('ACCEPTED'), { occurrence: FOURTH })).unchanged, true);
  });

  it('by the server is told as not answered', async () => {
    const it = server([invited()], { onWrite: () => ({ status: 412 }) });
    assert.equal(await messageOf(respond(it, { occurrence: FOURTH })), 'Failed to answer one occurrence: server returned 412. Nothing was answered: the series read as unchanged just afterwards.');
  });
});

describe('the plan of an answer', () => {
  const plan = (blocks: string[][], scope: object) => server(blocks).client.planCalendarResponse(UID, 'accepted', scope);

  it('to one occurrence names it and leaves mail on, at the caller\'s word', async () => {
    const given = (await plan([invited()], { occurrence: FOURTH }))!;
    assert.deepEqual(given.occurrence, { on: FOURTH, title: 'Planning' });
    assert.equal(given.notify, true);
    assert.deepEqual(given.outcome, { notify: true, source: 'caller', role: 'received' });
    assert.equal('unchanged' in given, false);
    assert.deepEqual((await plan([invited('ACCEPTED')], { occurrence: FOURTH }))!.unchanged, { of: 'occurrence' });
  });

  it('to all of it says whether anything changes, and counts only answers that are kept', async () => {
    const changing = (await plan([invited()], { series: true }))!;
    assert.deepEqual(['unchanged', 'keptAnswers'].filter(name => name in changing), []);
    const given = (await plan([invited('ACCEPTED'), moved('TENTATIVE')], { series: true }))!;
    assert.deepEqual([given.unchanged, given.keptAnswers], [{ of: 'series' }, 1]);
  });
});

describe('an answer to all of an invitation, beside occurrences answered by themselves', () => {
  const respond = async (blocks: string[][], response = 'accepted', options: Partial<SeriesServerOptions> = {}) => {
    const it = server(blocks, options);
    return { it, result: await it.client.respondToCalendarEvent(UID, response, { series: true }) };
  };

  it('names the address it answered for', async () => {
    assert.deepEqual((await respond([invited()])).result, { answered: [LOGIN], brokenCollections: undefined });
  });

  it('one already given says how many occurrences keep another, or nothing of them', async () => {
    assert.deepEqual((await respond([invited('ACCEPTED'), moved('TENTATIVE')])).result, { unchanged: true, keptAnswers: 1, brokenCollections: undefined });
    assert.deepEqual((await respond([invited('ACCEPTED')])).result, { unchanged: true, brokenCollections: undefined });
  });

  it('an occurrence still waiting for an answer gets this one, whatever the series had', async () => {
    const { it, result } = await respond([invited('ACCEPTED'), moved()], 'declined');
    assert.deepEqual(written(it).map(block => answerOf(block)), ['DECLINED', 'DECLINED']);
    assert.equal(result.keptAnswers, undefined);
  });

  it('an occurrence that had the same answer is not counted as keeping another', async () => {
    assert.deepEqual((await respond([invited(), moved('ACCEPTED')])).result, { answered: [LOGIN], brokenCollections: undefined });
  });

  it('where this account is there under two addresses, an answer under either is kept', async () => {
    const both = (block: string[], ...[first, second]: string[]) => inserted(block, own(first), own(second, SECOND));
    const { it, result } = await respond([both(SERIES, 'NEEDS-ACTION', 'NEEDS-ACTION'), both(EDITED, 'NEEDS-ACTION', 'TENTATIVE')], 'accepted', { addresses: [LOGIN, SECOND] });
    assert.deepEqual(written(it).map(block => [answerOf(block), answerOf(block, SECOND)]), [['ACCEPTED', 'ACCEPTED'], ['NEEDS-ACTION', 'TENTATIVE']]);
    assert.equal(result.keptAnswers, 1);
    const partly = await respond([both(SERIES, 'NEEDS-ACTION', 'NEEDS-ACTION'), both(EDITED, 'ACCEPTED', 'TENTATIVE')], 'accepted', { addresses: [LOGIN, SECOND] });
    assert.equal(partly.result.keptAnswers, 1);
  });
});

describe('an answer that goes wrong', () => {
  const respond = (blocks: string[][], scope: object, options: Partial<SeriesServerOptions>) => server(blocks, options).client.respondToCalendarEvent(UID, 'accepted', scope);

  it('to one occurrence: says whether it is not stored, or listed on another too', async () => {
    const left = `What was written was left in place, since putting the series back could mail its organizer as well; ${LOOK}${MAY_HAVE_MAILED}`;
    const head = 'Not as asked: after the write that answers occurrence "2027-01-28T09:00:00" of "Planning" the calendar server';
    assert.equal((await respond([invited()], { occurrence: FOURTH }, { onWrite: dropsAnswers })).unconfirmed!.failure, `${head} does not hold the answer. ${left}`);
    const everywhere = afterWrite(block => block.map(line => line.replace('PARTSTAT=NEEDS-ACTION', 'PARTSTAT=ACCEPTED')));
    const starts = [...THURSDAYS, '20270128T150000'];
    assert.equal((await respond([invited()], { occurrence: FOURTH }, { starts, shows: everywhere })).unconfirmed!.failure, `${head} lists that answer on another occurrence too. ${left}`);
  });

  it('to one occurrence: the order the addresses are listed in does not matter', async () => {
    const reversed = afterWrite((block) => {
      const people = block.filter(line => line.startsWith('ATTENDEE')).reverse();
      return block.map(line => (line.startsWith('ATTENDEE') ? people.shift()! : line));
    });
    const result = await respond([inserted(SERIES, own('NEEDS-ACTION'), own('NEEDS-ACTION', SECOND))], { occurrence: FOURTH }, { shows: reversed, addresses: [LOGIN, SECOND] });
    assert.deepEqual(result, { answered: [LOGIN, SECOND], brokenCollections: undefined });
  });

  it('to one occurrence: an address and an answer that only read alike run together are not the ones sent', async () => {
    const [longer, shorter] = ['me@example.test.example', 'me@example.test'];
    const other = afterWrite(block => block.map(line => (line.startsWith('ATTENDEE') && line.includes('ACCEPTED') ? own('".exampleACCEPTED"', shorter) : line)));
    const result = await respond([inserted(SERIES, own('NEEDS-ACTION', longer))], { occurrence: FOURTH }, { shows: other, addresses: [longer, shorter] });
    assert.match(result.unconfirmed!.failure, /does not list that answer on it/);
  });

  it('to all of it: is told as an answer', async () => {
    await assert.rejects(respond([invited()], { series: true }, { onWrite: () => ({ status: 204 }) }), (err: SeriesWriteError) => {
      assert.equal(err.message, 'The calendar server took the answer as a success, but "Planning" read as unchanged just afterwards. '
        + `The write may still land: check it with get_calendar_event before trying again.${MAY_HAVE_MAILED}`);
      return true;
    });
    assert.equal((await respond([invited()], { series: true }, { onRead: unreadable })).unconfirmed!.failure,
      'Not confirmed: the answer to every occurrence of "Planning" was sent, and the read that would show it failed, '
      + `so whether it was done is unknown; check it with get_calendar_event.${MAY_HAVE_MAILED}`);
  });
});
