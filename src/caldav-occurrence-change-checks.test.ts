// What a change to one occurrence of a repeating event keeps as stored, what it is refused for,
// and what the reading after the write is judged by (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { type UpdateEventFields } from './caldav-write-results.js';
import { updateCalendarEventContent } from './caldav-write-text.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, property } from './testing/caldav-expansion.js';
import { multistatus } from './testing/caldav-fake-server.js';
import { EVENT_URL, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent, type OnWrite, type SeriesServerOptions } from './testing/caldav-series-server.js';
import { ANN, FOURTH, ORGANIZER, SERIES, THURSDAYS } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

type Options = Partial<SeriesServerOptions>;
const title = 'New';
const FIFTH = '2027-02-04T09:00:00';
/** `block` with the lines that start as a key does replaced. */
const swapped = (block: string[], changes: Record<string, string>) =>
  block.map(line => Object.entries(changes).find(([start]) => line.startsWith(start))?.[1] ?? line);
/** The series under a rule this server cannot step through. */
const UNSTEPPED = swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;WKST=SU' });
/** The occurrence of 9:00 on `name`'s day as edited to start at `start`. */
const edited = (name: string, start: string, ...more: string[]) =>
  vevent(at('RECURRENCE-ID', `${name}T090000`), at('DTSTART', start), 'DURATION:PT1H', ...(more.length ? more : [`SUMMARY:Edit of ${name}`]));
const nameOf = (block: string[]) => property(block, 'RECURRENCE-ID')?.replace(/.*:/, '');
const isOf = (stamp: string) => (block: string[]) => nameOf(block) === stamp;
/** The names the server's expansion gives the occurrences of 28 January and 4 February. */
const [NAME4, NAME5] = ['20270127T220000Z', '20270203T220000Z'];

const server = (stored: string, options: Options = {}) => makeSeriesServer(stored, { starts: THURSDAYS, ...options });
async function changed(stored: string, fields: UpdateEventFields, options: Options = {}) {
  const made = server(stored, options);
  const result = await made.client.updateCalendarEvent(UID, fields);
  assert.equal(result.unconfirmed, undefined);
  assert.equal(made.writes.length, 1);
  return { result, sent: made.writes[0].body!.join('\r\n'), blocks: eventBlocks(made.writes[0].body!.join('\r\n')) };
}
const messageOf = (made: ReturnType<typeof server>, fields: UpdateEventFields) =>
  made.client.updateCalendarEvent(UID, fields).then(() => assert.fail('accepted'), (err: Error) => err.message);
/** The words of a refusal, with nothing written. */
async function refusal(stored: string, fields: UpdateEventFields, options: Options = {}): Promise<string> {
  const made = server(stored, options);
  const message = await messageOf(made, fields);
  assert.deepEqual(made.writes, []);
  return message;
}
/** The words of a change that was written and then taken back. */
async function undone(stored: string, fields: UpdateEventFields, options: Options): Promise<string> {
  const made = server(stored, options);
  const message = await messageOf(made, fields);
  assert.equal(made.writes.length, 2);
  assert.match(message, /^Nothing was changed: /);
  return message;
}
const failureOf = async (stored: string, fields: UpdateEventFields, options: Options) =>
  (await server(stored, options).client.updateCalendarEvent(UID, fields)).unconfirmed?.failure;
/** After the write alone, the server lists the occurrences `edit` makes of them. */
const afterWrite = (edit: (blocks: string[][]) => string[][]): Options => ({ shows: (blocks, writes) => (writes === 1 ? edit(blocks) : blocks) });
const renamed = (stamp: string) => (blocks: string[][]) => blocks.map(block => (isOf(stamp)(block) ? swapped(block, { SUMMARY: 'SUMMARY:Garbled' }) : block));

/** An all-day series, Mondays from 1 February 2027. */
const CAMP = vevent('DTSTART;VALUE=DATE:20270201', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Camp', 'SEQUENCE:3');
const MONDAYS = { starts: ['20270201', '20270208', '20270215', '20270222'] };
const EIGHTH = '2027-02-08';
const MARK = 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE';
/** Its second occurrence, stored as a clock with no zone that is shown as a day. */
const dayAsClock = (...more: string[]) => vevent('RECURRENCE-ID;VALUE=DATE:20270208', 'DTSTART:20270208T133000', 'DURATION:P1D', MARK, 'SUMMARY;LANGUAGE=en:Stocktake', 'SEQUENCE:3', ...more);
const camp = (...blocks: string[][]) => record([CAMP, ...blocks], []);
const alarm = (trigger: string) => ['BEGIN:VALARM', 'UID:alarm-1', `TRIGGER:${trigger}`, 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];

/** A floating series, Sundays at 2:30 from 19 September 2027. */
const floating = (rule: string) => record([vevent('DTSTART:20270919T023000', 'DURATION:PT1H', `RRULE:${rule}`, 'SUMMARY:Camp', 'SEQUENCE:3')], []);
const SUNDAYS = { starts: ['20270919T023000', '20270926T023000', '20271003T023000'] };

describe('a change to one occurrence, as it is stored', () => {
  it('keeps the line of a text passed with the value it has', async () => {
    const spoken = swapped(SERIES, { SUMMARY: 'SUMMARY;LANGUAGE=en:Planning' });
    const { blocks } = await changed(record([spoken]), { occurrence: FOURTH, title: 'Planning', location: 'Room 2' });
    assert.deepEqual([property(blocks[1], 'SUMMARY'), property(blocks[1], 'LOCATION')], ['SUMMARY;LANGUAGE=en:Planning', 'LOCATION:Room 2']);
    const day = await changed(camp(dayAsClock()), { occurrence: EIGHTH, title: 'Stocktake', location: 'Room 2' }, MONDAYS);
    assert.deepEqual([property(day.blocks[1], 'SUMMARY'), property(day.blocks[1], 'LOCATION')], ['SUMMARY;LANGUAGE=en:Stocktake', 'LOCATION:Room 2']);
  });

  it('keeps a reminder of an all-day one as it is spelled when its date changes', async () => {
    const { blocks } = await changed(camp(vevent('RECURRENCE-ID;VALUE=DATE:20270208', 'DTSTART;VALUE=DATE:20270208', 'DURATION:P1D', 'SUMMARY:Stocktake', 'SEQUENCE:3', ...alarm('-PT1440M'))), { occurrence: EIGHTH, start: '2027-02-09' }, MONDAYS);
    assert.deepEqual([property(blocks[1], 'DTSTART'), property(blocks[1], 'TRIGGER')], ['DTSTART;VALUE=DATE:20270209', 'TRIGGER:-PT1440M']);
  });

  it('defines the time zone for one moved past where a definition can reach', async () => {
    const counted = swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;COUNT=8' });
    const { sent, blocks } = await changed(record([counted], []), { occurrence: FOURTH, start: '2130-01-28T09:00:00' });
    assert.equal(property(blocks[1], 'DTSTART'), at('DTSTART', '21300128T090000'));
    assert.match(sent, /^TZID:Australia\/Sydney$/m);
  });

  it('gives the time in the series\' own zone of an end in the second pass of an hour its clocks repeat', async () => {
    const zoned = (name: string, clock: string) => `${name};TZID=America/New_York:${clock}`;
    const nightly = vevent(zoned('DTSTART', '20271031T003000'), 'DURATION:PT30M', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Backup', 'SEQUENCE:3');
    const { result } = await changed(record([nightly], []), { occurrence: '2027-11-07T04:30:00Z', end: '2027-11-07T01:30:00-05:00' }, { starts: ['20271031T003000', '20271107T003000'] });
    assert.deepEqual(result.end, { kind: 'zoned', zone: 'America/New_York', time: '2027-11-07T17:30:00', native: '2027-11-07T01:30:00-05:00' });
  });
});

describe('a call that changes nothing on an occurrence', () => {
  it('names the zone it keeps where a start or an end alone is given in another', async () => {
    const calls = [{ start: '2027-01-28T07:00:00' }, { end: '2027-01-28T08:00:00' }];
    for (const times of calls) {
      const { client, writes } = server(record([SERIES]));
      const { unchanged } = await client.updateCalendarEvent(UID, { occurrence: FOURTH, ...times, timeZone: 'Asia/Tokyo' });
      assert.deepEqual([unchanged, writes], [{ of: 'occurrence', keptZone: SYDNEY }, []], JSON.stringify(times));
    }
  });
  it('names none on a floating series asked for floating times', async () => {
    const { client } = server(floating('FREQ=WEEKLY'), SUNDAYS);
    assert.deepEqual((await client.updateCalendarEvent(UID, { occurrence: '2027-09-26T02:30:00', start: '2027-09-26T02:30:00', timeZone: 'floating' })).unchanged, { of: 'occurrence' });
  });
});

describe('a change to one occurrence that is refused', () => {
  it('says so of one moved onto another, by the occurrence, the event and the new start', async () => {
    const taken = 'another occurrence of the series starts then, the calendar server would show only one of them, and the repeat rule is not one this server can work the other out from. Nothing was changed.';
    assert.equal(await refusal(record([UNSTEPPED]), { occurrence: FOURTH, start: FIFTH }), `Occurrence "${FOURTH}" of "Planning" cannot be moved to start at "${FIFTH}": ${taken}`);
    // The clock of a series with no time zone, not that clock read as UTC.
    assert.equal(await refusal(floating('FREQ=WEEKLY;WKST=SU'), { occurrence: '2027-09-26T02:30:00', start: '2027-10-03T02:30:00' }, SUNDAYS),
      `Occurrence "2027-09-26T02:30:00" of "Camp" cannot be moved to start at "2027-10-03T02:30:00": ${taken}`);
  });

  it('is refused for taking another\'s start in exchange, though two more have done so already', async () => {
    const stored = record([swapped(SERIES, { EXDATE: 'X-NOTE:none deleted' }), edited('20270128', '20270204T090000'), edited('20270204', '20270128T090000'), edited('20270211', '20270218T090000')]);
    assert.match(await refusal(stored, { occurrence: '2027-02-18T09:00:00', start: '2027-02-11T09:00:00' }), /^Occurrence .* it and another edited occurrence would then have taken each other's starts/);
  });

  it('but not a new title where two others are stored in an order that hides one', async () => {
    const stored = record([SERIES, edited('20270128', '20270204T090000'), edited('20270204', '20270202T150000')]);
    const { blocks } = await changed(stored, { occurrence: '2027-02-11T09:00:00', title });
    assert.deepEqual(blocks.map(block => property(block, 'SUMMARY')), ['SUMMARY:Planning', 'SUMMARY:Edit of 20270128', 'SUMMARY:Edit of 20270204', 'SUMMARY:New']);
  });

  it('is refused where the reminders passed would drop one, until the call allows it', async () => {
    const stored = record([inserted(SERIES, ...alarm('-PT15M'))]);
    const fields = { occurrence: FOURTH, reminders: [{ amount: 1, unit: 'hours' }] };
    assert.match(await refusal(stored, fields), /replaceReminders/);
    assert.equal(property((await changed(stored, { ...fields, replaceReminders: true })).blocks[1], 'TRIGGER')?.endsWith('-PT1H'), true);
  });

  it('is not refused for the form of the series\' own times where it was edited to times of its own', async () => {
    const mixed = vevent('DTSTART;VALUE=DATE:20270201', at('DTEND', '20270201T100000'), 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Camp', 'SEQUENCE:3');
    const own = vevent('RECURRENCE-ID;VALUE=DATE:20270208', 'DTSTART;VALUE=DATE:20270208', 'DURATION:P1D', 'SUMMARY:Stocktake', 'SEQUENCE:3');
    assert.match(await refusal(record([mixed]), { occurrence: EIGHTH, title }, MONDAYS), /^This event starts on a date and ends on a time/);
    assert.equal(property((await changed(record([mixed, own]), { occurrence: EIGHTH, title }, MONDAYS)).blocks[1], 'SUMMARY'), 'SUMMARY:New');
  });

  it('takes a time zone with new times for one of an all-day series stored as a clock with none', async () => {
    const { blocks } = await changed(camp(dayAsClock()), { occurrence: EIGHTH, start: '2027-02-08T15:00:00', end: '2027-02-08T16:00:00', timeZone: 'Asia/Tokyo' }, MONDAYS);
    assert.equal(property(blocks[1], 'DTSTART'), 'DTSTART;TZID=Asia/Tokyo:20270208T150000');
  });
});

describe('an occurrence the server does not list, or lists twice', () => {
  it('is said to be edited and not listed, where nothing else starts when it does', async () => {
    const stored = record([SERIES, edited('20270128', '20270128T150000')]);
    assert.equal(await refusal(stored, { occurrence: FOURTH, title }, { shows: blocks => blocks.filter(block => !isOf(NAME4)(block)) }),
      '"Planning" is a repeating event, but one occurrence of it cannot be changed here: that occurrence has been edited, and the calendar server does not list it. Nothing was changed.');
  });

  it('is said to be behind another one at the start it was moved to', async () => {
    // One whose start cannot be read stops this server working out which of the others are hidden.
    const unreadable = swapped(edited('20270211', '20270211T150000'), { DTSTART: `DTSTART;TZID=${SYDNEY};X NOTE=1:20270211T150000` });
    const stored = record([SERIES, edited('20270128', '20270202T150000'), edited('20270204', '20270202T150000'), unreadable]);
    assert.match(await refusal(stored, { occurrence: FOURTH, title }), /another occurrence of the series is stored at the same start, and the calendar server shows only one of them/);
  });

  it('refuses a change where another one near it is listed twice', async () => {
    const stored = record([SERIES, edited('20270204', '20270128T150000')]);
    const shows = (blocks: string[][]) => [...blocks, ...blocks.filter(isOf(NAME5))];
    assert.match(await refusal(stored, { occurrence: FOURTH, title }, { shows }), /cannot be used: the answer holds one occurrence more than once\./);
  });

  it('refuses a change where one long enough to be on at both its old and its new start is listed as two different ones', async () => {
    const made = server(record([SERIES, edited('20270128', '20270211T150000')]));
    const dav = (made.client as any).client;
    const { fetchCalendarObjects } = dav;
    let windows = 0;
    dav.fetchCalendarObjects = async (p: any) => {
      const answer = await fetchCalendarObjects(p);
      if (!p.expand) return answer;
      const long = ['BEGIN:VEVENT', 'DTSTART:20270113T220000Z', 'DTEND:20270301T220000Z', 'RECURRENCE-ID:20270113T220000Z', `SUMMARY:Reading ${++windows}`, 'END:VEVENT'];
      return [{ url: EVENT_URL, etag: '"v0"', data: ['BEGIN:VCALENDAR', ...eventBlocks(answer[0]?.data ?? '').flat(), ...long, 'END:VCALENDAR'].join('\r\n') }];
    };
    assert.match(await messageOf(made, { occurrence: FOURTH, title }), /cannot be used: the answer holds one occurrence more than once\./);
    assert.deepEqual([windows, made.writes], [2, []]);
  });
});

describe('the reading after a change to one occurrence', () => {
  it('goes by the end the server showed before, where the change gives no times', async () => {
    const later = (blocks: string[][]) => blocks.map(block => (isOf(NAME4)(block) ? swapped(block, { DTEND: 'DTEND:20270128T000000Z' }) : block));
    await changed(record([SERIES]), { occurrence: FOURTH, title }, { shows: later });
  });

  it('goes by the reminders the server showed before, where the change gives none', async () => {
    const silent = (blocks: string[][]) => blocks.map(block => block.filter((_, i) => i < block.indexOf('BEGIN:VALARM') || block[i] === 'END:VEVENT'));
    await changed(record([inserted(SERIES, ...alarm('-PT15M'))]), { occurrence: FOURTH, title }, { shows: silent });
  });

  it('is of a time for one of an all-day series stored in UTC, whatever its mark says', async () => {
    const inUtc = swapped(dayAsClock(), { DTSTART: 'DTSTART:20270208T030000Z', DURATION: 'DURATION:PT1H' });
    await changed(camp(inUtc), { occurrence: EIGHTH, start: '2027-02-08T15:00:00', end: '2027-02-08T16:00:00' }, MONDAYS);
  });

  it('is of a day for one stored as a clock with no zone, whatever else the server puts on its start', async () => {
    const shows = (blocks: string[][]) => blocks.map(block => block.map(line => line.replace(/^DTSTART:(?=.*Z$)/, 'DTSTART;X-PLACE=Zone:')));
    await changed(camp(dayAsClock()), { occurrence: EIGHTH, reminders: [{ daysBefore: 1, at: '09:00' }] }, { ...MONDAYS, shows });
  });

  it('undoes a change after which another occurrence is not as it was', async () => {
    const other = /the calendar server shows another occurrence of the series changed too\./;
    // One whose own start the changed one was moved to, where the rule's own could have shown up.
    const crossed = record([UNSTEPPED, edited('20270204', '20270204T150000'), edited('20270128', '20270204T090000')]);
    assert.match(await undone(crossed, { occurrence: FOURTH, title }, afterWrite(renamed(NAME5))), other);
    // Beside a change of the zone alone, which the listing cannot show.
    const near = record([SERIES, edited('20270204', '20270128T150000')]);
    assert.match(await undone(near, { occurrence: FOURTH, start: '2027-01-28T07:00:00', end: '2027-01-28T08:00:00', timeZone: 'Asia/Tokyo' }, afterWrite(renamed(NAME5))), other);
  });

  it('finds the occurrence a change hides stored otherwise than it was', async () => {
    const own = record([SERIES, edited('20270128', '20270128T090000', 'SUMMARY:Own')]);
    const garbles: OnWrite = (land, sent) => { land(sent.replace('SUMMARY:Own', 'SUMMARY:Garbled')); return { status: 204 }; };
    assert.match(await failureOf(own, { occurrence: FIFTH, start: FOURTH }, { onWrite: garbles }) ?? '', /^Not as asked: .* the calendar server shows another occurrence of the series changed too/);
  });

  it('undoes new dates after which the occurrence is gone, or follows the calendar\'s default reminders no more', async () => {
    const follows = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN';
    const isEighth = isOf('20270208');
    const stored = camp(dayAsClock(`${follows}:TRUE`));
    const fields = { occurrence: EIGHTH, start: '2027-02-10' };
    assert.match(await undone(stored, fields, { ...MONDAYS, ...afterWrite(blocks => blocks.filter(block => !isEighth(block))) }), /the calendar server no longer lists that occurrence\./);
    assert.match(await undone(stored, fields, { ...MONDAYS, ...afterWrite(blocks => blocks.map(block => (isEighth(block) ? swapped(block, { [follows]: `${follows}:FALSE` }) : block))) }), /the calendar server does not show the change on it\./);
  });

  it('does not take an error for no change where the server now lists one more', async () => {
    const extra = ['BEGIN:VEVENT', 'DTSTART:20270128T040000Z', 'DTEND:20270128T050000Z', 'RECURRENCE-ID:20270128T040000Z', 'SUMMARY:Planning', 'END:VEVENT'];
    const failure = await failureOf(record([SERIES]), { occurrence: FOURTH, title }, { onWrite: () => ({ status: 500 }), ...afterWrite(blocks => [...blocks, extra]) });
    assert.match(failure ?? '', /^Not confirmed: the write that changes occurrence .* gave an error/);
  });

  describe('is not confirmed where the record is gone when it is read again', () => {
    const gone: Options = {
      onRead: (writes, [url]) => (writes.length === 0 ? undefined
        : { body: multistatus(`<d:response><d:href>${new URL(url).pathname}</d:href><d:status>HTTP/1.1 404 Not Found</d:status></d:response>`) }),
    };
    it('to see each occurrence at a start two share', async () => {
      assert.match(await failureOf(record([SERIES, edited('20270204', '20270128T090000')]), { occurrence: FOURTH, title }, gone) ?? '',
        /^Not confirmed: the change to occurrence .* was written, but the read that would show every occurrence at a shared start did not return the event, so whether/);
    });
    it('to see a zone the listing cannot show', async () => {
      assert.match(await failureOf(record([SERIES]), { occurrence: FOURTH, start: '2027-01-28T07:00:00', end: '2027-01-28T08:00:00', timeZone: 'Asia/Tokyo' }, gone) ?? '',
        /^Not confirmed: .* what the calendar server now holds is neither the series as it was nor what was asked for/);
    });
  });
});

describe('a change to one occurrence with guests', () => {
  it('that is left as written, though not as asked, does not say what times were written', async () => {
    const stored = record([inserted(SERIES, ORGANIZER, ANN)]);
    const { client, writes } = server(stored, afterWrite(renamed(NAME4)));
    const [said, data, ...more] = updateCalendarEventContent(await client.updateCalendarEvent(UID, { occurrence: FOURTH, start: '2027-01-28T11:00:00' }), '');
    assert.equal(writes.length, 1);
    assert.equal(said.text, `Not as asked: occurrence "${FOURTH}" of "Planning" was written, but after the write the calendar server does not show the change on it. `
      + 'What was written was left in place, since putting the series back could mail its guests as well; check it with list_calendar_events. '
      + `The guests may already have been mailed about it, and another try can mail them again. Event ID: "${UID}". `
      + 'Scheduling was left on, by default, because the event has a guest the server mails and has not ended: the calendar server decides what to mail.');
    assert.deepEqual([JSON.parse(data.text), more], [{ previousICalendar: `${stored}\r\n` }, []]);
  });

  it('cancels one who was on it alone', async () => {
    const own = [...edited('20270128', '20270128T150000').slice(0, -1), ORGANIZER, ANN, 'ATTENDEE:mailto:bob@example.com', 'END:VEVENT'];
    const plan = await server(record([inserted(SERIES, ORGANIZER, ANN), own])).client.planCalendarUpdate(UID, { occurrence: FOURTH, participants: [{ email: 'ann@example.com' }] });
    assert.deepEqual(plan.guests.map(({ email, change, fate }) => [email, change, fate]), [['ann@example.com', 'kept', 'told'], ['bob@example.com', 'removed', 'cancelled']]);
  });
});
