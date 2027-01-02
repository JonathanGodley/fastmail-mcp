// An occurrence that starts in the first pass of an hour daylight saving repeats and can end in the
// second, which the calendar server lists as an end in the first (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { type UpdateEventFields } from './caldav-write-results.js';
import { deleteCalendarEventContent, updateCalendarEventContent } from './caldav-write-text.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, property } from './testing/caldav-expansion.js';
import { multistatus, dataProp, resp } from './testing/caldav-fake-server.js';
import { EVENT_URL, LOGIN, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent, type SeriesServerOptions } from './testing/caldav-series-server.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

// Sydney goes from 3:00 back to 2:00 on Sunday 4 April 2027.
const COUNTED = at('DTSTART', '20270403T263000');
const PLAIN = at('DTSTART', '20270404T023000');
const SECOND_PASS = '2027-04-04T02:30:00+10:00';
const APRIL = '2027-04-01T09:00:00';
const THURSDAYS = ['0318', '0325', '0401', '0408', '0415', '0422', '0429'].map(day => `2027${day}T090000`);
const SERIES = vevent(at('DTSTART', '20270318T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3');
const own = (start: string, length = 'PT1H') => vevent(at('RECURRENCE-ID', '20270401T090000'), start, `DURATION:${length}`, 'SUMMARY:Offsite', 'SEQUENCE:3');
const GUEST = [`ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE;PARTSTAT=ACCEPTED:mailto:ann@example.com'];
const INVITED = ['ORGANIZER:mailto:boss@example.com', `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${LOGIN}`];

const serve = (edited: string[], people: string[] = [], options: Partial<SeriesServerOptions> = {}) =>
  makeSeriesServer(record([SERIES, edited].map(block => inserted(block, ...people))), { starts: THURSDAYS, ...options });
type Call = (client: ReturnType<typeof serve>['client']) => Promise<string>;
const update = (fields: UpdateEventFields): Call => async client => updateCalendarEventContent(await client.updateCalendarEvent(UID, fields), '')[0].text;
const change = (fields: UpdateEventFields) => update({ occurrence: APRIL, ...fields });
const remove: Call = async client => deleteCalendarEventContent(await client.deleteCalendarEvent(UID, APRIL), '')[0].text;
const answer: Call = async client => JSON.stringify(await client.respondToCalendarEvent(UID, 'accepted', { occurrence: APRIL }));
/** The text of the result, and the start and length the one write gives the edited occurrence. */
async function done(edited: string[], call: Call, people?: string[]) {
  const { client, writes } = serve(edited, people);
  const text = await call(client);
  assert.equal(writes.length, 1);
  assert.doesNotMatch(text, /Not (confirmed|as asked|removed)|unconfirmed/);
  const block = eventBlocks(writes[0].body!.join('\r\n')).find(b => property(b, 'RECURRENCE-ID'));
  return { text, times: block && [property(block, 'DTSTART'), property(block, 'DURATION')] };
}

/** Two ways to list one that ends at a clock before its start's: with no length, or as measured, with one that runs back. */
const LISTED = ['DURATION:PT0S', 'DURATION:-PT30M'];
const FIRST_PASS = /^DTSTART:20270403T(143|144|15)/;
const listedAs = (length: string): SeriesServerOptions['shows'] => blocks => blocks.map(block => (
  !block.some(line => FIRST_PASS.test(line)) ? block : block.map(line => (/^DTEND:20270403T(15|16)/.test(line) ? length : line))));
/** A write is kept with the edited occurrence's length replaced, or its line dropped. */
const storesLength = (length?: string): SeriesServerOptions['onWrite'] => (land, sent, write) => {
  const at = sent.indexOf('RECURRENCE-ID');
  land(sent.slice(0, at) + sent.slice(at).replace(/\r\nDURATION:[^\r]*/, length === undefined ? '' : `\r\n${length}`));
  return { status: 204 };
};

describe('an edited occurrence that starts in the first pass of a repeated hour', () => {
  it('is read with its stored length', async () => {
    for (const [start, shown] of [[COUNTED, '2027-04-03T26:30:00'], [PLAIN, '2027-04-04T02:30:00']]) {
      const { event } = await serve(own(start)).client.getCalendarEventById(UID, APRIL);
      assert.deepEqual([event.start, event.end], [shown, SECOND_PASS]);
    }
  });

  it('is changed, answered and deleted, and stays as it is stored beside a change of the series', async () => {
    const AFTERNOON = [at('DTSTART', '20270405T140000'), 'DURATION:PT1H'];
    const cases: Array<[name: string, call: Call, times: string[] | undefined, people?: string[]]> = [
      ['title', change({ title: 'New' }), [COUNTED, 'DURATION:PT1H']],
      ['title, with guests', change({ title: 'New', notify: true }), [COUNTED, 'DURATION:PT1H'], GUEST],
      ['start and end', change({ start: '2027-04-05T14:00:00', end: '2027-04-05T15:00:00' }), AFTERNOON],
      ['start', change({ start: '2027-04-05T14:00:00' }), AFTERNOON],
      ['end', change({ end: '2027-04-04T04:00:00' }), [COUNTED, 'DURATION:PT2H30M']],
      ['answer', answer, [COUNTED, 'DURATION:PT1H'], INVITED],
      ['delete', remove, undefined],
      ['series, start', update({ series: true, start: '2027-03-18T10:30:00' }), [COUNTED, 'DURATION:PT1H']],
      ['series, length', update({ series: true, start: '2027-03-18T09:00:00', end: '2027-03-18T12:00:00' }), [COUNTED, 'DURATION:PT3H']],
      ['series, rule', update({ series: true, recurrenceRule: { frequency: 'weekly', interval: 2 } }), [COUNTED, 'DURATION:PT1H']],
    ];
    for (const [name, call, times, people] of cases) assert.deepEqual((await done(own(COUNTED), call, people)).times, times, name);
  });

  it('is given an end in the second pass, and the change stands', async () => {
    for (const [edited, fields, times] of [
      [own(COUNTED, 'PT2H'), { end: SECOND_PASS }, [COUNTED, 'DURATION:PT1H']],
      [own(COUNTED, 'PT0S'), { end: SECOND_PASS }, [COUNTED, 'DURATION:PT1H']],
      [own(COUNTED, 'PT2H'), { start: '2027-04-04T02:30:00', end: SECOND_PASS }, [PLAIN, 'DURATION:PT1H']],
      [own(at('DTSTART', '20270401T100000')), { start: '2027-04-04T02:30:00' }, [PLAIN, 'DURATION:PT1H']],
    ] as Array<[string[], UpdateEventFields, string[]]>) {
      for (const people of [[], GUEST]) {
        assert.deepEqual((await done(edited, change({ ...fields, ...(people.length > 0 ? { notify: true } : {}) }), people)).times, times);
      }
    }
  });

  it('is not reported as given that end where the server kept what it had', async () => {
    const drops: SeriesServerOptions['onWrite'] = () => ({ status: 204 });
    for (const length of ['PT2H', 'PT0S']) {
      const { client } = serve(own(COUNTED, length), [], { onWrite: drops });
      await assert.rejects(change({ end: SECOND_PASS })(client), { message: 'Nothing was changed: occurrence "2027-04-01T09:00:00" of "Planning" could not be changed as asked, because after the write the calendar server does not show the change on it. The series is stored as it was.' }, length);
    }
  });

  it('is reported as not given an end the server stored another length for', async () => {
    const quarterPast = own(at('DTSTART', '20270404T021500'), 'PT90M');
    const both = { start: '2027-04-04T02:15:00+11:00', end: '2027-04-04T02:15:00+10:00' };
    for (const [edited, fields, stored] of [
      [own(COUNTED, 'PT2H'), { end: SECOND_PASS }, 'DURATION:PT0S'],
      [own(COUNTED, 'PT2H'), { end: SECOND_PASS }, undefined],
      [own(COUNTED, 'PT2H'), { end: SECOND_PASS, title: 'New' }, 'DURATION:PT0S'],
      [own(COUNTED, 'PT2H'), { end: SECOND_PASS, title: 'New' }, undefined],
      [quarterPast, both, 'DURATION:PT0M'],
      [quarterPast, { ...both, title: 'New', location: 'Room 2' }, 'DURATION:PT0M'],
    ] as Array<[string[], UpdateEventFields, string | undefined]>) {
      for (const [people, then] of [[[], ', and the series was not shown to be put back as it was;'], [GUEST, '. What was written was left in place,']] as const) {
        const { client, writes } = serve(edited, [...people], { onWrite: storesLength(stored) });
        const text = await change({ ...fields, ...(people.length > 0 ? { notify: true } : {}) })(client);
        assert.ok(text.startsWith(`Not as asked: occurrence "${APRIL}" of "Planning" was written, but after the write the calendar server does not show the change on it${then}`), text);
        assert.equal(writes.length, 1);
      }
    }
  });

  it('is so reported where the change moved it there from a zone that repeats no hour', async () => {
    const tokyo = own('DTSTART;TZID=Asia/Tokyo:20270401T100000');
    const there = { start: '2027-04-04T02:30:00', end: '2027-04-04T04:30:00', timeZone: SYDNEY, notify: true };
    for (const [stored, says] of [['DURATION:PT1H', /^Not as asked: /], ['DURATION:PT3H', /^Calendar event updated\./]] as const) {
      assert.match(await change(there)(serve(tokyo, GUEST, { onWrite: storesLength(stored) }).client), says);
    }
  });

  it('is so reported beside another occurrence at the same start', async () => {
    const other = vevent(at('RECURRENCE-ID', '20270408T090000'), at('DTSTART', '20270404T021500'), 'DURATION:PT1H', 'SUMMARY:Other', 'SEQUENCE:3');
    const fields = { start: '2027-04-04T02:15:00+11:00', end: '2027-04-04T02:15:00+10:00', notify: true };
    for (const [stored, says] of [['DURATION:PT0M', /^Not as asked: /], ['DURATION:PT1H', /^Calendar event updated\./]] as const) {
      const { client } = makeSeriesServer(record([SERIES, own(at('DTSTART', '20270404T021500'), 'PT90M'), other].map(block => inserted(block, ...GUEST))),
        { starts: THURSDAYS, onWrite: storesLength(stored) });
      assert.match(await change(fields)(client), says);
    }
  });

  it('is given an end whose clock is before the start\'s, however the server lists it', async () => {
    const abroad = own('DTSTART;TZID=Australia/Lord_Howe:20270404T014000', 'PT1H');
    for (const length of LISTED) {
      for (const [edited, end, people, stored] of [
        [own(at('DTSTART', '20270404T024500')), '2027-04-04T02:15:00+10:00', [], 'DURATION:PT30M'],
        [abroad, '2027-04-04T01:30:00+10:30', GUEST, 'DURATION:PT20M'],
      ] as Array<[string[], string, string[], string]>) {
        const { client, writes, held } = serve(edited, people, { shows: listedAs(length) });
        assert.match(await change({ end, ...(people.length > 0 ? { notify: true } : {}) })(client), /^Calendar event updated\./);
        assert.equal(writes.length, 1);
        assert.ok(held.get(EVENT_URL)!.data.includes(stored));
      }
    }
  });

  it('is not reported as unchanged where a write that gave an error was stored', async () => {
    for (const [stored, says] of [['DURATION:PT1H', /^Calendar event updated\./], ['DURATION:PT0M', /^Not confirmed: /]] as const) {
      const { client } = serve(own(COUNTED, 'PT0S'), [], { onWrite: (land, sent, write) => { storesLength(stored)!(land, sent, write); return { status: 504 }; } });
      assert.match(await change({ end: SECOND_PASS })(client), says);
    }
  });

  it('is reported as unchanged where a refused write found another change in the record', async () => {
    const others = [(sent: string) => sent.replace('VERSION:2.0', 'VERSION:2.0\r\nPRODID:-//Other//EN'), (sent: string) => sent.replace('SUMMARY:Planning', 'SUMMARY:Planning\r\nX-OTHER:1')];
    for (const other of others) {
      const edited = own(at('DTSTART', '20270404T021500'), 'PT30M');
      const { client } = serve(edited, [], { onWrite: (land) => { land(other(record([SERIES, edited]))); return { status: 412 }; } });
      await assert.rejects(change({ end: '2027-04-04T02:15:00+10:00' })(client), { message: 'Failed to change one occurrence: server returned 412. Nothing was changed: the series read as unchanged just afterwards.' });
    }
  });

  it('is not confirmed where the record read back no longer holds it as an edited one', async () => {
    const edited = own(at('DTSTART', '20270404T001500'), 'PT2H');
    // One with no answer to reset, which the listing could not show.
    const asked = [GUEST[0], 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:ann@example.com'];
    const { client, writes } = serve(edited, asked, {
      onWrite: storesLength('DURATION:PT0S'),
      onRead: (sent, urls) => (sent.length === 0 ? undefined : { body: multistatus(resp(new URL(urls[0]).pathname, dataProp(record([inserted(SERIES, ...asked)])))) }),
    });
    const text = await change({ start: '2027-04-04T02:15:00+11:00', end: SECOND_PASS.replace('30', '15'), title: 'N', notify: true })(client);
    assert.match(text, /^Not confirmed: the change to occurrence "2027-04-01T09:00:00" of "Planning" was written, but the record read back does not hold that occurrence as an edited one, /);
    assert.equal(writes.length, 1);
  });

  it('is reported as unchanged after a refused write where the server lists its end the other way', async () => {
    const shows: SeriesServerOptions['shows'] = (blocks, writes) => blocks.map(block => block.map(line => (line === LISTED[0] ? LISTED[writes === 0 ? 0 : 1] : line)));
    const { client } = serve(own(COUNTED), [], { onWrite: () => ({ status: 412 }), shows });
    await assert.rejects(change({ title: 'New' })(client), { message: 'Failed to change one occurrence: server returned 412. Nothing was changed: the series read as unchanged just afterwards.' });
  });

  it('is confirmed by one read of the record beside another occurrence at the same start', async () => {
    const other = vevent(at('RECURRENCE-ID', '20270408T090000'), PLAIN, 'DURATION:PT1H', 'SUMMARY:Other', 'SEQUENCE:3');
    let reads = 0;
    const { client } = makeSeriesServer(record([SERIES, own(PLAIN), other]), {
      starts: THURSDAYS, onRead: writes => (writes.length > 0 && ++reads > 1 ? { status: 500, body: '' } : undefined),
    });
    assert.match(await change({ title: 'New' })(client), /^Calendar event updated\./);
    assert.equal(reads, 1);
  });

  it('is not reported as unchanged either where the listing reads the same after it', async () => {
    // The second occurrence to be edited raises no number, so all that differs is the length.
    const sundays = vevent(at('DTSTART', '20270321T023000'), 'DURATION:PT0S', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3');
    const edited = vevent(at('RECURRENCE-ID', '20270418T023000'), at('DTSTART', '20270418T100000'), 'DURATION:PT1H', 'SUMMARY:Offsite', 'SEQUENCE:3');
    const alike: SeriesServerOptions['shows'] = blocks => blocks.map(block => (
      !block.includes('DTSTART:20270403T153000Z') ? block : block.map(line => (line.startsWith('DTEND') ? 'DURATION:PT0S' : line))));
    const { client, held } = makeSeriesServer(record([sundays, edited]), {
      starts: ['0321', '0328', '0404', '0411', '0418'].map(day => `2027${day}T023000`), shows: alike,
      onWrite: (land) => { land(); return { status: 504 }; },
    });
    assert.match(await update({ occurrence: '2027-04-04T02:30:00', end: SECOND_PASS })(client), /^Calendar event updated\./);
    assert.match(held.get(EVENT_URL)!.data, /DURATION:PT1H\r\n(?:(?!END:VEVENT)[^\r]*\r\n)*?END:VEVENT\r\nEND:VCALENDAR/);
  });

  it('is reported as not given an end the server stored another length for, where the call left the end alone or put it in the first pass', async () => {
    const quarterPast = own(at('DTSTART', '20270404T021500'));
    for (const [edited, fields, stored] of [
      [quarterPast, { title: 'New' }, 'DURATION:PT0M'],
      [quarterPast, { title: 'New', start: '2027-04-04T02:15:00+11:00', end: '2027-04-04T02:15:00+10:00' }, 'DURATION:PT0M'],
      [own(COUNTED), { end: '2027-04-04T02:45:00' }, 'DURATION:PT1H15M'],
    ] as Array<[string[], UpdateEventFields, string]>) {
      const { client } = serve(edited, GUEST, { onWrite: storesLength(stored) });
      assert.match(await change({ ...fields, notify: true })(client), /^Not as asked: .* the calendar server does not show the change on it\. What was written was left in place,/);
    }
  });

  it('is not confirmed where the record cannot be read back, and only where it ends in such an hour', async () => {
    const ends = async (times: UpdateEventFields) => change(times)(serve(own(COUNTED, 'PT2H'), [], { onRead: writes => (writes.length > 0 ? { status: 500, body: '' } : undefined) }).client);
    assert.match(await ends({ end: SECOND_PASS }), /^Not confirmed: /);
    assert.match(await ends({ start: '2027-04-04T01:00:00', end: '2027-04-04T01:30:00' }), /^Calendar event updated\./);
    const gone = serve(own(COUNTED, 'PT2H'), [], { onRead: writes => (writes.length > 0 ? { body: multistatus('') } : undefined) });
    assert.match(await change({ end: SECOND_PASS })(gone.client), /^Not confirmed: .* was written, but the read that would show the end as it is stored did not return the event, /);
  });
});

describe('a neighbour that ends in the second pass of a repeated hour', () => {
  const neighbour = vevent(at('RECURRENCE-ID', '20270408T090000'), COUNTED, 'DURATION:PT1H', 'SUMMARY:Other', 'SEQUENCE:3');
  const quarter = own(PLAIN, 'PT15M');
  const settled = async (blocks: string[][], call: (notify: object) => Call, says: RegExp) => {
    for (const people of [[], GUEST]) {
      const { client, writes } = makeSeriesServer(record([SERIES, ...blocks].map(block => inserted(block, ...people))), { starts: THURSDAYS });
      assert.match(await call(people.length > 0 ? { notify: true } : {})(client), says);
      assert.equal(writes.length, 1);
    }
  };

  it('does not stop another being moved to its start', async () => {
    await settled([neighbour], notify => change({ start: '2027-04-04T02:30:00', end: '2027-04-04T02:45:00', ...notify }), /^Calendar event updated\..* Another occurrence of the series starts at that time too\./);
  });

  it('does not stop one that shares its start being moved away or deleted, whichever is listed', async () => {
    for (const blocks of [[neighbour, quarter], [quarter, neighbour]]) {
      await settled(blocks, notify => change({ start: '2027-04-02T10:00:00', end: '2027-04-02T11:00:00', ...notify }), /^Calendar event updated\./);
      await settled(blocks, notify => async client => deleteCalendarEventContent(await client.deleteCalendarEvent(UID, APRIL, 'notify' in notify ? true : undefined), '')[0].text, /^One occurrence deleted/);
    }
  });
});

describe('an unedited occurrence that starts in the first pass of a repeated hour', () => {
  const SUNDAY = '2027-04-04T02:30:00';
  const SUNDAYS = ['0321', '0328', '0404', '0411', '0418'].map(day => `2027${day}T023000`);
  const weekly = (length: string) => vevent(at('DTSTART', '20270321T023000'), length, 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3');
  const BOTH = [weekly('DURATION:PT1H'), weekly(at('DTEND', '20270321T033000'))];
  const seriesOf = (series: string[], people: string[]) => makeSeriesServer(record([inserted(series, ...people)]), { starts: SUNDAYS, now: Date.parse('2027-01-01T00:00:00Z') });
  const read = async (client: ReturnType<typeof serve>['client']) => {
    const { event } = await client.getCalendarEventById(UID, SUNDAY);
    return [event.title, event.start, event.end];
  };

  it('is read an hour long, whether the series is stored with a length or an end', async () => {
    for (const series of BOTH) assert.deepEqual(await read(seriesOf(series, []).client), ['Planning', SUNDAY, SECOND_PASS]);
  });

  it('keeps its length where the change is not of its end, and takes a new end', async () => {
    const accepts: Call = async client => JSON.stringify(await client.respondToCalendarEvent(UID, 'accepted', { occurrence: SUNDAY }));
    const deletes: Call = async client => deleteCalendarEventContent(await client.deleteCalendarEvent(UID, SUNDAY), '')[0].text;
    const one = (fields: UpdateEventFields) => update({ occurrence: SUNDAY, ...fields });
    for (const series of BOTH) {
      for (const [call, says, after, people = []] of [
        [one({ title: 'New' }), /^Calendar event updated\./, ['New', SUNDAY, SECOND_PASS]],
        [one({ title: 'New', notify: true }), /^Calendar event updated\./, ['New', SUNDAY, SECOND_PASS], GUEST],
        [one({ start: '2027-04-04T05:00:00' }), /^Calendar event updated\./, ['Planning', '2027-04-04T05:00:00', '2027-04-04T06:00:00']],
        [one({ end: '2027-04-04T04:30:00' }), /^Calendar event updated\./, ['Planning', SUNDAY, '2027-04-04T04:30:00']],
        [one({ end: '2027-04-04T02:45:00' }), /^Calendar event updated\./, ['Planning', SUNDAY, '2027-04-04T02:45:00']],
        [one({ end: '2027-04-04T02:45:00+10:00' }), /^Calendar event updated\./, ['Planning', SUNDAY, '2027-04-04T02:45:00+10:00']],
        [accepts, /^\{"answered":/, ['Planning', SUNDAY, SECOND_PASS], INVITED],
        [deletes, /^One occurrence of a repeating invitation declined/, ['Planning', SUNDAY, SECOND_PASS], INVITED],
      ] as Array<[Call, RegExp, string[], string[]?]>) {
        const { client, writes } = seriesOf(series, people);
        assert.match(await call(client), says);
        assert.equal(writes.length, 1);
        assert.deepEqual(await read(client), after);
      }
    }
  });

  it('may be gone from the record as an edited one where it is changed back to what the series gives, and only then', async () => {
    const edited = (length: string, title: string, start = PLAIN) => vevent(at('RECURRENCE-ID', '20270404T023000'), start, `DURATION:${length}`, `SUMMARY:${title}`, 'SEQUENCE:3', ...GUEST);
    const back = { title: 'Planning' };
    for (const series of BOTH) {
      const withGuests = inserted(series, ...GUEST);
      for (const [stored, fields, says] of [
        [edited('PT1H', 'Offsite'), back, /^Calendar event updated\./],
        [edited('PT1H', 'Offsite'), { title: 'New' }, /^Not confirmed: /],
        [edited('PT1H', 'Offsite'), { ...back, transparency: 'free' }, /^Not confirmed: /],
        [inserted(edited('PT1H', 'Offsite'), 'ATTENDEE;PARTSTAT=ACCEPTED:mailto:bob@example.com'), back, /^Not confirmed: /],
        ...['DESCRIPTION:Bring lunch', 'LOCATION:Room 2'].map(line => [inserted(edited('PT1H', 'Offsite'), line), back, /^Not confirmed: /]),
        // The two texts together read as the series' title alone.
        [inserted(edited('PT1H', 'Offsite'), 'DESCRIPTION:ning'), { title: 'Plan' }, /^Not confirmed: /],
        [edited('PT45M', 'Offsite'), back, /^Not as asked: /],
        [edited('PT1H', 'Offsite', at('DTSTART', '20270404T021500')), back, /^Not confirmed: /],
      ] as Array<[string[], UpdateEventFields, RegExp]>) {
        const { client, writes } = makeSeriesServer(record([withGuests, stored]), {
          starts: SUNDAYS,
          onRead: (sent, urls) => (sent.length === 0 ? undefined : { body: multistatus(resp(new URL(urls[0]).pathname, dataProp(record([withGuests])))) }),
        });
        assert.match(await update({ occurrence: SUNDAY, notify: true, ...fields })(client), says, JSON.stringify([property(stored, 'DTSTART'), property(stored, 'DURATION'), fields]));
        assert.equal(writes.length, 1);
      }
    }
  });

  it('is not confirmed where the record read back holds only another edited one, without the series', async () => {
    const own = vevent(at('RECURRENCE-ID', '20270404T023000'), PLAIN, 'DURATION:PT15M', 'SUMMARY:Offsite', 'SEQUENCE:3');
    const other = vevent(at('RECURRENCE-ID', '20270411T023000'), at('DTSTART', '20270411T100000'), 'DURATION:PT1H', 'SUMMARY:Other', 'SEQUENCE:3');
    const { client } = makeSeriesServer(record([BOTH[0], own]), {
      starts: SUNDAYS,
      onRead: (sent, urls) => (sent.length === 0 ? undefined : { body: multistatus(resp(new URL(urls[0]).pathname, dataProp(record([other])))) }),
    });
    assert.match(await update({ occurrence: SUNDAY, title: 'New' })(client), /^Not confirmed: .* was written, but the record read back does not hold that occurrence as an edited one, /);
  });

  it('is reported as unchanged where a move of it to a zone that repeats no hour was refused, or gave an error', async () => {
    const toTokyo = { start: '2027-04-05T10:00:00', end: '2027-04-05T11:00:00', timeZone: 'Asia/Tokyo' };
    const tokyo = (name: string, clock: string) => `${name};TZID=Asia/Tokyo:${clock}`;
    const abroad = [
      vevent(tokyo('DTSTART', '20270321T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3'),
      vevent(tokyo('RECURRENCE-ID', '20270404T090000'), PLAIN, 'DURATION:PT1H', 'SUMMARY:Offsite', 'SEQUENCE:3'),
    ];
    const occurrence = '2027-04-04T10:00:00';
    const NINES = ['0321', '0328', '0404', '0411', '0418'].map(day => `2027${day}T090000`);
    const deletes: Call = async client => deleteCalendarEventContent(await client.deleteCalendarEvent(UID, occurrence), '')[0].text;
    for (const [blocks, starts, call] of [
      ...BOTH.map(series => [[series], SUNDAYS, update({ occurrence: SUNDAY, ...toTokyo })]),
      [abroad, NINES, update({ occurrence, ...toTokyo })], [abroad, NINES, deletes],
    ] as Array<[string[][], string[], Call]>) {
      for (const [status, says] of [
        [412, /server returned 412\. Nothing was (changed|deleted): the series read as unchanged just afterwards\.$/],
        [503, /server returned 503\. The series read as unchanged just afterwards, but the write may still land: /],
      ] as const) {
        const { client, writes } = makeSeriesServer(record(blocks), { starts, onWrite: () => ({ status }) });
        await assert.rejects(call(client), says);
        assert.equal(writes.length, 1);
      }
    }
  });

  it('is deleted, and already has the end a read shows', async () => {
    for (const series of BOTH) {
      const deleted = seriesOf(series, []);
      assert.match(deleteCalendarEventContent(await deleted.client.deleteCalendarEvent(UID, SUNDAY), '')[0].text, /^One occurrence deleted/);
      assert.ok(deleted.held.get(EVENT_URL)!.data.includes(at('EXDATE', '20270404T023000')));
      const { client, writes } = seriesOf(series, []);
      assert.match(await update({ occurrence: SUNDAY, start: SUNDAY, end: SECOND_PASS })(client), /^Nothing was written/);
      assert.equal(writes.length, 0);
    }
  });
});
