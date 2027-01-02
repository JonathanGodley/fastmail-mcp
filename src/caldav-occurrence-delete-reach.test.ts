// Deleting an event, or one occurrence, a later part or the whole of a repeating one (#146): how the
// other occurrence a delete of one needs is looked for, how the server's listing and the read after a
// write are taken, and what a plan, a refusal or a failure says. Also a change from one occurrence on
// whose new series is read back without its event. What a delete of one occurrence stores is tested in
// caldav-occurrence-delete-stored.test.ts.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { CALENDAR_MAX_OCCURRENCES_PER_SERIES } from './caldav-window.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { property, stamp } from './testing/caldav-expansion.js';
import { etagProp, multistatus, resp } from './testing/caldav-fake-server.js';
import { EVENT_URL, LOGIN, SYDNEY, UID, at, inserted, lands, makeSeriesServer, record, vevent, type OnWrite, type SeriesServerOptions } from './testing/caldav-series-server.js';
import { ANN, FOURTH, ORGANIZER, SERIES, SINGLE, THURSDAYS } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const server = (blocks: string[][], options: Partial<SeriesServerOptions> = {}) => makeSeriesServer(record(blocks), { starts: THURSDAYS, ...options });
type Server = ReturnType<typeof server>;
const messageOf = (call: Promise<unknown>) => call.then(() => assert.fail('it was done'), (err: Error) => err.message);
const listings = ({ requests }: Server) => requests.filter(request => typeof request === 'string' && request.startsWith('list '));
const without = (block: string[], name: string) => block.filter(line => !line.startsWith(name));

const DAY = 24 * 60 * 60 * 1000;
const EVERY_DAY = 'RRULE:FREQ=WEEKLY;BYDAY=MO,TU,WE,TH,FR,SA,SU';

describe('looking for another occurrence', () => {
  // As far as it looks to either side: eight years of 366 days.
  const REACH = 8 * 366 * DAY;
  const FIRST = Date.parse('2027-01-07T09:00:00Z');
  const daily = (rule: string, ...more: string[]) => vevent(`DTSTART:${stamp(FIRST)}`, 'DURATION:PT1H', `${EVERY_DAY}${rule}`, 'SUMMARY:Planning', 'SEQUENCE:3', ...more);
  const refusal = (block: string[], targetMs: number) => messageOf(server([block], { starts: [stamp(targetMs)] }).client.deleteCalendarEvent(UID, new Date(targetMs).toISOString().replace('.000', '')));

  it('a series that starts, or ends, exactly as far away as it looks has been looked through whole', async () => {
    const last = `;UNTIL=${stamp(FIRST + REACH)}`;
    for (const [block, target] of [[daily(last, `EXDATE:${stamp(FIRST)}`), FIRST + REACH], [daily(last), FIRST]] as const) {
      assert.match(await refusal(block, target), / is the only occurrence left of "Planning", and this server does not leave a series empty\. Nothing was deleted\./);
    }
  });

  it('says only how far ahead it looked where the series starts exactly as far back as it looks', async () => {
    assert.match(await refusal(daily('', `EXDATE:${stamp(FIRST)}`), FIRST + REACH), /no other occurrence was found before 2043-01-19, where this server stops looking/);
  });

  it('asks the server for nothing more once the whole series has been listed', async () => {
    const it = server([[...SERIES].map(line => line.replace('FREQ=WEEKLY', 'FREQ=WEEKLY;COUNT=2').replace('20270121', '20270107'))], { starts: THURSDAYS.slice(0, 2) });
    assert.match(await messageOf(it.client.deleteCalendarEvent(UID, '2027-01-14T09:00:00')), /is the only occurrence left/);
    // One around the occurrence itself, and one of the whole series.
    assert.equal(listings(it).length, 2);
  });

  it('judges the write by the nearest one, not by a change elsewhere meanwhile', async () => {
    const [far, near, target, later] = ['20270122', '20270126', '20270128', '20270131'].map(day => `${day}T090000`);
    const block = without(SERIES, 'EXDATE').map(line => line.replace('RRULE:FREQ=WEEKLY', EVERY_DAY));
    const renamed = (day: string) => (blocks: string[][], writes: number) => blocks.map(b => (writes > 0 && property(b, 'RECURRENCE-ID')?.includes(day) ? b.map(line => line.replace('SUMMARY:Planning', 'SUMMARY:Other')) : b));
    const failure = async (day: string) => {
      const it = server([block], { starts: [far, near, target, later], shows: renamed(day) });
      return (await it.client.deleteCalendarEvent(UID, FOURTH).catch((err: Error) => ({ occurrence: { failure: err.message } }))).occurrence!.failure;
    };
    // The clocks are eleven hours ahead of UTC, so each is listed on the date before.
    for (const day of ['20270121', '20270130']) assert.equal(await failure(day), undefined, day);
    assert.match((await failure('20270125'))!, /shows another occurrence of the series changed too/);
  });

  it('finds one listed with no time zone, in a series that has none', async () => {
    const block = SERIES.map(line => line.replace(`;TZID=${SYDNEY}`, ''));
    const shows = (blocks: string[][]) => blocks.map(b => (property(b, 'RECURRENCE-ID')?.includes('20270128') ? b : b.map(line => (line.startsWith('DTSTART') ? line.replace(/Z$/, '') : line))));
    assert.equal((await server([block], { shows }).client.planCalendarDelete(UID, undefined, undefined, FOURTH)).occurrence!.on, FOURTH);
  });

  it('finds one where the start of an edited occurrence cannot be read', async () => {
    const unread = vevent(at('RECURRENCE-ID', '20270218T090000'), 'DTSTART;VALUE=DATE:20270218T100000', 'DURATION:PT1H', 'SUMMARY:Planning', 'SEQUENCE:3');
    assert.equal((await server([SERIES, unread]).client.planCalendarDelete(UID, undefined, undefined, FOURTH)).occurrence!.on, FOURTH);
  });
});

describe('the server\'s listing of a series', () => {
  it('is read up to the most occurrences this server takes for one series', async () => {
    const listed = (count: number) => (blocks: string[][]) => {
      const others = Array.from({ length: count - 1 }, (_, i) => stamp(Date.parse('2027-01-28T00:00:00Z') + i * 1000));
      return [...blocks.slice(0, 1), ...others.map(start => ['BEGIN:VEVENT', `UID:${UID}`, `DTSTART:${start}`, `RECURRENCE-ID:${start}`, 'END:VEVENT'])];
    };
    const read = (count: number) => server([SERIES], { shows: listed(count) }).client.getCalendarEventById(UID, FOURTH);
    assert.equal((await read(CALENDAR_MAX_OCCURRENCES_PER_SERIES)).event.title, 'Planning');
    assert.match(await messageOf(read(CALENDAR_MAX_OCCURRENCES_PER_SERIES + 1)), /it expanded to 5001 occurrences, more than the 5000 /);
  });

  it('is not used where any part of it still has a repeat rule', async () => {
    const shows = (blocks: string[][]) => blocks.map((block, i) => (i === 0 ? inserted(block, 'RRULE:FREQ=WEEKLY') : block));
    const it = server([SERIES], { starts: [...THURSDAYS, '20270128T150000'], shows });
    assert.match(await messageOf(it.client.deleteCalendarEvent(UID, FOURTH)), /cannot be used: the calendar server did not expand the series\. Nothing was deleted\./);
  });
});

describe('the plan of deleting one occurrence', () => {
  const plan = (block: string[], occurrence: string, now?: string) =>
    server([block], now === undefined ? {} : { now: Date.parse(now) }).client.planCalendarDelete(UID, undefined, undefined, occurrence);
  const guests = (block: string[]) => inserted(block, ORGANIZER, ANN);

  it('counts it as ended once its end is past, and not at that moment', async () => {
    const ended = async (now: string) => (await plan(guests(SERIES), FOURTH, now)).ended;
    assert.deepEqual([await ended('2027-01-27T23:00:00Z'), await ended('2027-01-27T23:00:01Z')], [false, true]);
  });

  it('knows the end of one in a series kept in UTC', async () => {
    const utc = guests(vevent('DTSTART:20270107T090000Z', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3'));
    const given = await plan(utc, '2027-01-28T09:00:00Z', '2027-02-01T00:00:00Z');
    assert.deepEqual([given.ended, given.endKnown], [true, true]);
  });

  it('has an empty title for an event with none', async () => {
    assert.equal((await plan(without(SERIES, 'SUMMARY'), FOURTH)).occurrence!.title, '');
  });
});

describe('deleting an event: what is named and what is refused', () => {
  it('a series passed by its url is named by its own event id', async () => {
    const { eventId, url } = await server([SERIES]).client.deleteCalendarEvent(EVENT_URL, FOURTH);
    assert.deepEqual([eventId, url], [UID, EVENT_URL]);
  });

  it('occurrence on an event that does not repeat is refused by its name', async () => {
    const it = server([SINGLE]);
    assert.equal(await messageOf(it.client.deleteCalendarEvent(UID, FOURTH)), 'occurrence was passed, but "Once" is not a repeating event, so it has no occurrences to delete. '
      + 'Nothing was deleted. To delete this event, call again without occurrence.');
    assert.equal(it.writes.length, 0);
  });

  it('a series whose number cannot be raised can still be deleted whole, and only so', async () => {
    const it = server([SERIES.map(line => line.replace('SEQUENCE:3', 'SEQUENCE:2147483647'))]);
    const message = await messageOf(it.client.deleteCalendarEvent(UID));
    assert.match(message, /Pass series: true for every occurrence\. occurrence would be refused: the revision number/);
    assert.doesNotMatch(message, /series would be refused/);
    await it.client.deleteCalendarEvent(UID, undefined, undefined, { series: true });
    assert.equal(it.writes[0].method, 'delete');
  });

  it('what the series is comes before who is on it', async () => {
    const people = (boss: string) => [`ORGANIZER:mailto:${boss}@example.invalid`, `ATTENDEE:mailto:${LOGIN}`];
    const edited = vevent(at('RECURRENCE-ID', '20270211T090000'), at('DTSTART', '20270211T093000'), 'DURATION:PT1H', 'SUMMARY:Planning', 'SEQUENCE:3', ...people('other'));
    const it = server([inserted(SERIES, 'EXRULE:FREQ=MONTHLY', ...people('boss')), edited]);
    assert.match(await messageOf(it.client.deleteCalendarEvent(UID, FOURTH)), /cannot be deleted here: it excludes occurrences by a rule, which this server cannot verify\. Nothing was deleted\.$/);
  });
});

describe('a delete that goes wrong', () => {
  it('of an invitation with other guests speaks of its organizer alone', async () => {
    const received = inserted(SINGLE, 'ORGANIZER:mailto:boss@example.invalid', `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${LOGIN}`, ANN);
    const it = server([received], { onWrite: () => { throw new Error('socket hang up'); } });
    const message = await messageOf(it.client.deleteCalendarEvent(UID));
    assert.match(message, / Its organizer may already have been mailed a decline: /);
    assert.doesNotMatch(message, /guests/);
  });

  it('of one occurrence and every later one is told as a delete, though it is sent as an update', async () => {
    const remove = (options: Parameters<typeof server>[1]) => server([SERIES], options).client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence: FOURTH });
    assert.equal(await messageOf(remove({ onWrite: () => ({ status: 412 }) })), 'Failed to delete calendar event: server returned 412');
    const { from } = await remove({ onWrite: () => ({ status: 500 }), onRead: writes => (writes.length === 0 ? undefined : { status: 500 }) });
    assert.equal(from!.failure, `Not confirmed: the delete of the occurrence of ${FOURTH} and every later one of "Planning" gave an error (Failed to delete calendar event: server returned 500), `
      + 'and the read that would show it failed, so whether it was done is unknown; check it with list_calendar_events.');
  });

  it('of one occurrence: a record that is not returned afterwards is told as that', async () => {
    // Moved onto the fifth, which the server then leaves out of its listing.
    const onto = vevent(at('RECURRENCE-ID', '20270211T090000'), at('DTSTART', '20270204T090000'), 'DURATION:PT1H', 'SUMMARY:Planning', 'SEQUENCE:3');
    const it = server([SERIES, onto], { onWrite: () => { it.held.delete(EVENT_URL); return { status: 204 }; } });
    assert.match((await it.client.deleteCalendarEvent(UID, FOURTH)).occurrence!.failure!,
      /, but the read that would show every occurrence at a shared start did not return the event, so whether occurrence "2027-01-28T09:00:00" is gone is unknown;/);
  });
});

describe('the read after a delete of a whole series', () => {
  const [path, other] = [new URL(EVENT_URL).pathname, '/dav/calendars/user/probe/personal/other.ics'];
  const status = (href: string, line: string) => `<d:response><d:href>${href}</d:href><d:status>HTTP/1.1 ${line}</d:status></d:response>`;
  const deleted = async (...responses: string[]) => {
    const it = server([SERIES], { onRead: writes => (writes.length === 0 ? undefined : { body: multistatus(responses.join('')) }) });
    return (await it.client.deleteCalendarEvent(UID, undefined, undefined, { series: true })).series!.failure;
  };
  const NOT_SHOWN = /^Not confirmed: the delete of every occurrence of "Planning" was sent, and the read that would show it failed/;

  it('takes "gone" for the record as "not found" is', async () => {
    assert.equal(await deleted(status(path, '404 Not Found')), undefined);
    assert.equal(await deleted(status(path, '410 Gone')), undefined);
  });
  it('does not take another record\'s absence for this one\'s', async () => {
    assert.match((await deleted(status(other, '404 Not Found'), status(path, '500 Internal Server Error')))!, NOT_SHOWN);
  });
  it('takes nothing from an answer that failed for another reason', async () => {
    assert.match((await deleted(status(other, '500 Internal Server Error'), status(path, '404 Not Found')))!, NOT_SHOWN);
  });
});

describe('a change from one occurrence on, whose new series is read back without its event', () => {
  it('takes the new series away again, and leaves the original as it is', async () => {
    let reads = 0;
    const onWrite: OnWrite = (land, sent, write) => { lands(land, sent, write); return { status: write.method === 'create' ? 201 : 204 }; };
    const it = server([SERIES], {
      onWrite,
      onRead: (writes, urls) => {
        if (writes.length === 0) return undefined;
        reads++;
        return reads === 1 ? { body: multistatus(resp(new URL(urls.at(-1)!).pathname, etagProp('"v1"'))) } : undefined;
      },
    });
    assert.match(await messageOf(it.client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, title: 'New' } as any)),
      /^Nothing was changed: the new series .* was sent, but the read that would show it did not return the event, so it was removed again and the original series was left as it is\.$/);
    assert.deepEqual(it.writes.map(write => write.method), ['create', 'delete']);
    assert.deepEqual([...it.held.keys()], [EVENT_URL]);
  });
});
