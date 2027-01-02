// One occurrence stored on floating time in a series that is not, as the Fastmail web app stores it (#337).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { type UpdateEventFields } from './caldav-write-results.js';
import { updateCalendarEventContent } from './caldav-write-text.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { expand, property } from './testing/caldav-expansion.js';
import { multistatus } from './testing/caldav-fake-server.js';
import {
  EVENT_URL, LOGIN, SYDNEY, UID, at, inserted, record, vevent,
} from './testing/caldav-series-server.js';
import {
  accepted, change, clocks, DAILY, DAYS, edited, FIFTH, FIRST, FOURTH, HOUR, linesOf, listed, messageOf,
  NAME, OTHER, SAME, sentBlocks, SERIES, serve, type Options, type Server,
} from './testing/caldav-floating-occurrence-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

describe('a write to a hidden occurrence on floating time', () => {
  const GUESTS = [`ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE;PARTSTAT=ACCEPTED:mailto:ann@example.com'];
  const INVITED = ['ORGANIZER:mailto:boss@example.com', `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${LOGIN}`];
  const fifth = (start: string) => edited(at('RECURRENCE-ID', '20270204T130000'), start, 'Moved');
  const moved = fifth(at('DTSTART', '20270129T000000'));
  const ZONED = { occurrence: FOURTH, start: FOURTH, end: '2027-01-28T14:00:00', timeZone: SYDNEY };

  for (const [who, people] of [['without guests', []], ['with guests', GUESTS]] as Array<[string, string[]]>) {
    for (const [what, blocks] of [
      ['at the clock the series gave it', [SAME, moved]],
      ['at another clock', [OTHER, fifth(at('DTSTART', '20270129T020000'))]],
      ['behind a second one on floating time', [SAME, fifth('DTSTART:20270128T130000')]],
    ] as Array<[string, string[][]]>) {
      it(`gives it its zone again, ${what}, ${who}`, async () => {
        const { sent } = await change([SERIES, ...blocks].map(block => inserted(block, ...people)), ZONED);
        assert.ok(sent.some(block => property(block, 'DTSTART') === at('DTSTART', '20270128T130000')));
      });
    }
  }

  it('deletes it, and sees where the server goes on listing it', async () => {
    const own = vevent('RECURRENCE-ID:20270128T020000Z', 'DTSTART:20270128T020000Z', 'DTEND:20270128T030000Z', 'SUMMARY:Planning');
    for (const blocks of [[SERIES, SAME], [SERIES, SAME, moved]]) {
      const server = serve(blocks, { shows: (all, writes) => (writes === 1 ? [...all, own] : all) });
      assert.match(await messageOf(server.client.deleteCalendarEvent(UID, FOURTH)), /^Nothing was deleted: .* still lists that occurrence/);
      assert.equal(server.writes.length, 2);
    }
  });

  it('reads as unchanged where one that gave an error was not stored', async () => {
    const refuses: Options = { onWrite: () => ({ status: 412 }) };
    for (const call of [
      (it: Server) => it.client.updateCalendarEvent(UID, ZONED),
      (it: Server) => it.client.updateCalendarEvent(UID, { occurrence: FOURTH, title: 'New' }),
      (it: Server) => it.client.deleteCalendarEvent(UID, FOURTH),
    ]) assert.match(await messageOf(call(serve([SERIES, SAME, moved], refuses))), /the series read as unchanged just afterwards/);
  });

  for (const [where, zone, clock] of [['Sydney', SYDNEY, 'T020000'], ['London', 'Europe/London', 'T130000']]) {
    for (const [who, people] of [['without guests', []], ['with guests', GUESTS]] as Array<[string, string[]]>) {
      it(`reads as unchanged one at its original moment in UTC, in ${where}, ${who}, where a move of it was not stored`, async () => {
        const blocks = [SERIES, edited(NAME, `DTSTART:20270128${clock}`)].map(block => inserted(block, ...people).map(line => line.replace(SYDNEY, zone)));
        setDefaultTimezone(zone);
        try {
          for (const start of ['2027-01-28T17:00:00', '2027-02-02T17:00:00']) for (const status of [412, 500, 204]) {
            const { client } = serve(blocks, { onWrite: () => ({ status }) });
            const told = await client.updateCalendarEvent(UID, { occurrence: FOURTH, start }).then(({ unconfirmed }) => unconfirmed?.failure ?? 'done', (err: Error) => err.message);
            assert.match(told, status === 204 ? /the calendar server does not show the change on it/ : /the series read as unchanged just afterwards/i, `${status} ${start}`);
            // A refusal stored nothing, so it mailed nobody.
            assert.equal(told.includes('The guests may already have been mailed'), people.length > 0 && status !== 412, `${status} ${start}`);
          }
        } finally { setDefaultTimezone(SYDNEY); }
      });
    }
  }

  const unread = edited(at('RECURRENCE-ID', '20270211T130000'), 'DTSTART:20270230T130000');

  it('is no obstacle to a change to the other where it cannot be worked out from the record', async () => {
    const { sent } = await change([SERIES, SAME, moved, unread], { occurrence: FIFTH, title: 'New' });
    assert.deepEqual(sent.map(block => property(block, 'SUMMARY')), ['SUMMARY:Offsite', 'SUMMARY:New', 'SUMMARY:Offsite']);
  });

  for (const [what, people, call] of [
    ['a new title', [], c => c.updateCalendarEvent(UID, { occurrence: FOURTH, title: 'New' })],
    ['a new title, with guests', GUESTS, c => c.updateCalendarEvent(UID, { occurrence: FOURTH, title: 'New' })],
    ['an answer', INVITED, c => c.respondToCalendarEvent(UID, 'accepted', { occurrence: FOURTH })],
    ['a decline', INVITED, c => c.deleteCalendarEvent(UID, FOURTH)],
    ['a free or busy change on an own copy', INVITED, c => c.updateCalendarEvent(UID, { occurrence: FOURTH, transparency: 'free' })],
    ['a delete', [], c => c.deleteCalendarEvent(UID, FOURTH)],
    ['a read', [], c => c.getCalendarEventById(UID, FOURTH)],
  ] as Array<[string, string[], (client: Server['client']) => Promise<unknown>]>) {
    it(`is refused before ${what} where the occurrence cannot be worked out from the record`, async () => {
      const atOneClock = /another occurrence of the series is stored at the same start, and the calendar server shows only one of them/;
      const atOneMoment = /the calendar server puts it and another occurrence of the series at one moment, though they start at different times, and shows only one of them/;
      for (const [over, says] of [[moved, atOneMoment], [fifth('DTSTART:20270128T130000'), atOneClock]] as const) {
        const server = serve([SERIES, SAME, over, unread].map(block => inserted(block, ...people)));
        assert.match(await messageOf(call(server.client)), says);
        assert.equal(server.writes.length, 0);
      }
    });
  }
});

describe('a series with one on floating time and one whose start cannot be read', () => {
  const GUESTS = [`ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE;PARTSTAT=ACCEPTED:mailto:ann@example.com'];
  const PEOPLE: Array<[string, string[]]> = [['without guests', []], ['with guests', GUESTS]];
  const unread = edited(at('RECURRENCE-ID', '20270216T130000'), 'DTSTART:20270230T130000');
  const options = { starts: DAYS };
  const told = (call: Promise<{ unconfirmed?: { failure: string }; occurrence?: { failure?: string } }>) =>
    call.then(({ unconfirmed, occurrence }) => unconfirmed?.failure ?? occurrence?.failure ?? 'done', (err: Error) => err.message);

  const over = edited(at('RECURRENCE-ID', '20270129T130000'), at('DTSTART', '20270129T000000'), 'Moved');
  const TWENTY_NINTH = '2027-01-29T13:00:00';
  for (const title of ['Offsite', 'Planning']) for (const [what, call] of [
    ['a new title', c => c.updateCalendarEvent(UID, { occurrence: TWENTY_NINTH, title: 'New' })],
    ['a move', c => c.updateCalendarEvent(UID, { occurrence: TWENTY_NINTH, start: '2027-01-29T18:00:00' })],
    ['a delete', c => c.deleteCalendarEvent(UID, TWENTY_NINTH)],
  ] as Array<[string, (client: Server['client']) => Promise<any>]>) {
    it(`shows a zone the server gave it with ${what} of the one that hides it, titled ${title}`, async () => {
      const float = edited(NAME, 'DTSTART:20270128T130000', title);
      const blocks = [DAILY, float, over, unread];
      // Without an etag for what it stored, the series is put back only if it reads as what was sent, which this does not.
      for (const headers of [new Headers({ etag: '"v1"' }), new Headers()]) {
        let writes = 0;
        const server = serve(blocks, { ...options, onWrite: (land, sent) => {
          land(writes++ === 0 ? sent.replace('DTSTART:20270128T130000', at('DTSTART', '20270128T130000')) : sent);
          return { status: 204, headers };
        } });
        const failure = await told(call(server.client));
        assert.match(failure, /the calendar server shows another occurrence of the series changed too/);
        if (!headers.has('etag')) continue;
        assert.match(failure, /^Nothing was (changed|deleted): .* The series was put back as it was\.$/);
        assert.equal(server.held.get(EVENT_URL)!.data, record(blocks));
      }
    });
  }

  it('is not confirmed where the record that would tell does not come back', async () => {
    const { client } = serve([DAILY, SAME], { ...options, onRead: writes => (writes.length > 0 ? { body: multistatus('') } : undefined) });
    assert.match(await told(client.updateCalendarEvent(UID, { occurrence: FOURTH, title: 'New' })),
      /^Not confirmed: .* was written, but the read that would show which occurrences have been edited did not return the event, /);
  });

  // 2:00 in UTC is 13:00 in Sydney, where the 11th's is.
  const TWELFTH = '2027-01-12T13:00:00';
  const hiding = edited(at('RECURRENCE-ID', '20270112T130000'), 'DTSTART:20270111T020000');
  type Leave = (client: Server['client'], occurrence?: string, start?: string) => Promise<any>;
  const LEAVES: Array<[what: string, done: string, call: Leave]> = [
    ['a move', 'changed', (c, occurrence = TWELFTH, start = '2027-01-12T18:00:00') => c.updateCalendarEvent(UID, { occurrence, start })],
    ['a delete', 'deleted', (c, occurrence = TWELFTH) => c.deleteCalendarEvent(UID, occurrence)],
  ];
  const refusal = (done: string, when = '2027-02-16T13:00:00') => `"Planning" is a repeating event, but one occurrence of it cannot be ${done} here: whether that occurrence hides another one of the series `
    + `cannot be worked out, because the edited occurrence of ${when} has a start that cannot be read. Give that one a start in Fastmail first. Nothing was ${done}.`;
  const on = (day: string, start: string) => edited(at('RECURRENCE-ID', `202701${day}`), start);
  const UNSTEPPABLE = DAILY.map(line => line.replace('FREQ=DAILY', 'FREQ=DAILY;WKST=SU'));
  const SEVENTH = '2027-01-07T13:00:00';
  const MISSED_A = [DAILY, on('10T130000', at('DTSTART', '20270112T130000')), on('12T130000', 'DTSTART:20270112T170000')];
  const MISSED_B = [DAILY, on('11T130000', 'DTSTART:20270112T020000'), on('07T130000', 'DTSTART:20270112T130000'), on('12T130000', at('DTSTART', '20270108T174500'))];
  for (const [which, blocks, occurrence, start] of [
    ['that hides the series\' own', [DAILY, hiding]],
    ['that hides an edited one', [DAILY, on('13T130000', at('DTSTART', '20270111T130000')), hiding]],
    ['that hides none', [DAILY, on('12T130000', 'DTSTART:20270111T030000')]],
    ['that hides one the rule cannot be stepped to', [UNSTEPPABLE, hiding]],
    ['with another stored first at its original moment', MISSED_A, TWELFTH, '2027-01-14T18:00:00'],
    ['at the original moment of one that hides a third', MISSED_B, SEVENTH, '2027-01-07T17:30:00'],
  ] as Array<[string, string[][], string?, string?]>) for (const [who, people] of PEOPLE) for (const [what, done, call] of LEAVES) {
    it(`is refused before ${what} of one ${which}, ${who}`, async () => {
      const stored = blocks.map(block => inserted(block, ...people));
      const server = serve([...stored, inserted(unread, ...people)], options);
      assert.equal(await told(call(server.client, occurrence, start)), refusal(done));
      assert.equal(server.writes.length, 0);
      assert.equal(await told(call(serve(stored, options).client, occurrence, start)), 'done');
    });
  }

  for (const [order, days] of [['first', ['28', '29']], ['last', ['29', '28']]] as const) for (const [what, done, call] of LEAVES) {
    it(`is refused before ${what} of one stored ${order} of two that are both listed`, async () => {
      // 22:00 in UTC on the 28th is 9:00 in Sydney on the 29th.
      const nine = DAILY.map(line => line.replace('T130000', 'T090000'));
      const two = { 28: on('28T090000', 'DTSTART:20270128T220000'), 29: on('29T090000', 'DTSTART:20270129T090000') };
      const blocks = [nine, ...days.map(day => two[day])];
      const bad = edited(at('RECURRENCE-ID', '20270211T090000'), 'DTSTART:20270230T090000');
      const starts = clocks(FIRST, 60, 1, 'T090000');
      const server = serve([...blocks, bad], { starts });
      assert.deepEqual((await listed(server, '2027-01-28', '2027-01-29')).map(row => row[1]), ['2027-01-28T22:00:00', '2027-01-29T09:00:00']);
      const leave = (it: Server) => told(call(it.client, '2027-01-28T09:00:00', '2027-01-28T17:00:00'));
      assert.equal(await leave(server), refusal(done, '2027-02-11T09:00:00'));
      assert.equal(server.writes.length, 0);
      assert.equal(await leave(serve(blocks, { starts })), 'done');
    });
  }

  it('is refused in a preview, and in London', async () => {
    const { client } = serve([DAILY, hiding, unread], options);
    assert.equal(await messageOf(client.planCalendarUpdate(UID, { occurrence: TWELFTH, start: '2027-01-12T18:00:00' })), refusal('changed'));
    assert.equal(await messageOf(client.planCalendarDelete(UID, undefined, undefined, TWELFTH)), refusal('deleted'));
    const london = [DAILY, on('12T130000', 'DTSTART:20270202T130000'), unread].map(block => block.map(line => line.replace(SYDNEY, 'Europe/London')));
    for (const [, done, call] of LEAVES) assert.equal(await told(call(serve(london, options).client, '2027-01-12T13:00:00Z')), refusal(done, '2027-02-17T00:00:00'));
  });

  for (const [what, blocks, fields] of [
    ['an end', MISSED_A, { occurrence: TWELFTH, end: '2027-01-12T19:00:00' }],
    ['an end and a title', MISSED_A, { occurrence: TWELFTH, end: '2027-01-12T19:00:00', title: 'New' }],
    ['a zone at its moment', MISSED_A, { occurrence: TWELFTH, start: '2027-01-13T04:00:00', end: '2027-01-13T05:00:00', timeZone: SYDNEY }],
    ['a zone at its moment, where it hides one', [DAILY, hiding], { occurrence: TWELFTH, start: '2027-01-11T13:00:00', end: '2027-01-11T14:00:00', timeZone: SYDNEY }],
    ['an end, where one it hides hides a third', MISSED_B, { occurrence: SEVENTH, end: '2027-01-12T15:00:00' }],
  ] as Array<[string, string[][], UpdateEventFields]>) for (const [who, people] of PEOPLE) {
    it(`is refused before it is given ${what}, ${who}, and in a preview`, async () => {
      const stored = blocks.map(block => inserted(block, ...people));
      const server = serve([...stored, inserted(unread, ...people)], options);
      assert.equal(await told(server.client.updateCalendarEvent(UID, fields)), refusal('changed'));
      assert.equal(server.writes.length, 0);
      assert.equal(await messageOf(server.client.planCalendarUpdate(UID, fields)), refusal('changed'));
      assert.equal(await told(serve(stored, options).client.updateCalendarEvent(UID, fields)), 'done');
    });
  }

  it('is changed where no time is given', async () => {
    const free: UpdateEventFields[] = [{ title: 'New' }, { location: 'Room 2' }, { transparency: 'free' }, { reminders: [{ amount: 10, unit: 'minutes' }] }];
    for (const [blocks, occurrence] of [[MISSED_A, TWELFTH], [MISSED_B, SEVENTH], [[DAILY, hiding], TWELFTH]] as const) for (const fields of free) {
      await change([...blocks, unread], { occurrence, ...fields }, options);
    }
  });

  it('is listed and read there', async () => {
    const server = serve([DAILY, hiding, unread], options);
    assert.deepEqual(await listed(server, '2027-01-11', '2027-01-12'), [[TWELFTH, '2027-01-11T02:00:00', 'Offsite', true]]);
    assert.equal((await server.client.getCalendarEventById(UID, TWELFTH)).event.start, '2027-01-11T02:00:00');
  });

  it('leaves one in a zone, and one of a series on floating time, to the check after the write', async () => {
    const zoned = edited(at('RECURRENCE-ID', '20270112T130000'), at('DTSTART', '20270111T130000'));
    const floating = [DAILY, zoned, unread].map(block => block.map(line => line.replace(`;TZID=${SYDNEY}`, '')));
    for (const blocks of [[DAILY, zoned, unread], floating]) for (const [, , call] of LEAVES) {
      assert.match(await told(call(serve(blocks, options).client)), /The series was put back as it was\.$/);
    }
  });

  it('has the marked one refused as at another time', async () => {
    const CAMP = vevent('DTSTART;VALUE=DATE:20270107', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp', 'SEQUENCE:3');
    const date = (day: string, ...lines: string[]) => edited(`RECURRENCE-ID;VALUE=DATE:${day}`, 'DTSTART:20270128T133000', 'Offsite', ...lines);
    const [marked, plain] = [date('20270128', 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE'), date('20270204')];
    const bad = edited('RECURRENCE-ID;VALUE=DATE:20270211', 'DTSTART:20270230T130000');
    for (const [blocks, name] of [[[marked, plain], '2027-01-28'], [[plain, marked], '2027-02-04']] as const) {
      assert.match(await messageOf(serve([CAMP, ...blocks, bad], { starts: clocks(FIRST, 8, 7, '') }).client.getCalendarEventById(UID, name)), /at one moment, though they start at different times/, name);
    }
  });
});

describe('an unedited occurrence hidden by one on floating time', () => {
  it('is refused as at another time where the clocks differ, and as at the same start where one other has its clock', async () => {
    // 9:00 in Sydney on the 29th is 22:00 in UTC on the 28th, and the rule is not one the occurrence can be worked out from.
    const nine = SERIES.map(line => line.replace('T130000', 'T090000').replace('FREQ=WEEKLY', 'FREQ=DAILY;WKST=SU'));
    const over = edited(at('RECURRENCE-ID', '20270128T090000'), 'DTSTART:20270128T220000');
    const zoned = edited(at('RECURRENCE-ID', '20270130T090000'), at('DTSTART', '20270129T090000'));
    const told = (...blocks: string[][]) => messageOf(serve([nine, ...blocks], { starts: clocks(FIRST, 60, 1, 'T090000') }).client.getCalendarEventById(UID, '2027-01-29T09:00:00'));
    assert.match(await told(over), /puts it and another occurrence of the series at one moment, though they start at different times/);
    assert.match(await told(over, zoned), /another occurrence of the series is stored at the same start/);
    // A date counts as midnight in UTC, 11:00 in Sydney, and neither is on floating time.
    const eleven = nine.map(line => line.replace('T090000', 'T110000'));
    const allDay = edited(at('RECURRENCE-ID', '20270130T110000'), 'DTSTART;VALUE=DATE:20270129').map(line => line.replace('PT1H', 'P1D'));
    assert.match(await messageOf(serve([eleven, allDay], { starts: clocks(FIRST, 60, 1, 'T110000') }).client.getCalendarEventById(UID, '2027-01-29T11:00:00')), /another occurrence of the series is stored at the same start/);
    // 9:00 in UTC is 20:00 in Sydney, and the series is on floating time.
    const floating = nine.map(line => line.replace(at('DTSTART', '20270107T090000'), 'DTSTART:20270107T090000'));
    const utc = edited('RECURRENCE-ID:20270130T090000', 'DTSTART:20270129T090000Z');
    assert.match(await messageOf(serve([floating, utc], { starts: clocks(FIRST, 60, 1, 'T090000') }).client.getCalendarEventById(UID, '2027-01-29T09:00:00')), /puts it and another occurrence of the series at one moment/);
  });
});

describe('an occurrence on floating time whose moment a later one was moved from', () => {
  // Twice a day in Sydney. 9:00 in UTC on the 10th is 20:00 there, which the block stored later leaves empty.
  const TWICE = SERIES.map(line => line.replace('T130000', 'T090000').replace('FREQ=WEEKLY', 'FREQ=DAILY;BYHOUR=9,20'));
  const starts = [...clocks(FIRST, 30, 1, 'T090000'), ...clocks(FIRST, 30, 1, 'T200000')];
  const float = edited(at('RECURRENCE-ID', '20270110T090000'), 'DTSTART:20270110T090000');
  const away = edited(at('RECURRENCE-ID', '20270110T200000'), at('DTSTART', '20270110T213000'), 'Moved');
  const TENTH = '2027-01-10T09:00:00';

  it('is listed, retitled and deleted', async () => {
    const rows = [[TENTH, TENTH, 'Offsite', true], ['2027-01-10T20:00:00', '2027-01-10T21:30:00', 'Moved', undefined]];
    assert.deepEqual(await listed(serve([TWICE, float, away], { starts }), '2027-01-10'), rows);
    const { sent } = await change([TWICE, float, away], { occurrence: TENTH, title: 'New' }, { starts });
    assert.equal(property(sent[0], 'SUMMARY'), 'SUMMARY:New');
    const server = serve([TWICE, float, away], { starts });
    assert.equal((await accepted(server.client.deleteCalendarEvent(UID, TENTH))).occurrence!.failure, undefined);
    assert.deepEqual(await listed(server, '2027-01-10'), rows.slice(1));
  });
});

describe('an occurrence on floating time moved to where another is', () => {
  // Daily at 9:00 in Sydney, which is 22:00 in UTC the day before.
  const NINE = DAILY.map(line => line.replace('T130000', 'T090000'));
  const starts = clocks(FIRST, 60, 1, 'T090000');
  const TARGET = '2027-01-28T09:00:00';
  const float = (clock = '20270128T090000', day = '20270128') => edited(at('RECURRENCE-ID', `${day}T090000`), `DTSTART:${clock}`);
  const SAYS = / Another occurrence of the series starts at that time too\./;

  it('shares no start with one the server alone puts at the same moment', async () => {
    const { result, server } = await change([NINE, float()], { occurrence: TARGET, start: '2027-01-28T22:00:00' }, { starts });
    assert.equal(result.sharesStart, undefined);
    assert.doesNotMatch(updateCalendarEventContent(result, '')[0].text, SAYS);
    assert.deepEqual((await listed(server, '2027-01-28', '2027-01-29')).map(row => row[1]), ['2027-01-28T22:00:00', '2027-01-29T09:00:00']);
    assert.equal((await serve([NINE, float()], { starts }).client.planCalendarUpdate(UID, { occurrence: TARGET, start: '2027-01-28T22:00:00' })).occurrence!.sharesStart, undefined);
  });

  it('shares one with another at the same clock, whichever of the two has no zone', async () => {
    const next = await change([NINE, float()], { occurrence: TARGET, start: '2027-01-29T09:00:00' }, { starts });
    assert.equal(next.result.sharesStart, true);
    assert.match(updateCalendarEventContent(next.result, '')[0].text, SAYS);
    const onto = await change([NINE, float('20270128T150000')], { occurrence: '2027-01-29T09:00:00', start: '2027-01-28T15:00:00' }, { starts });
    assert.equal(onto.result.sharesStart, true);
    const both = await change([NINE, float('20270128T150000'), float('20270129T090000', '20270129')], { occurrence: '2027-01-29T09:00:00', start: '2027-01-28T15:00:00' }, { starts });
    assert.equal(both.result.sharesStart, true);
    const allDay = edited(at('RECURRENCE-ID', '20270129T090000'), 'DTSTART;VALUE=DATE:20270130').map(line => line.replace('PT1H', 'P1D'));
    assert.equal((await change([NINE, float(), allDay], { occurrence: TARGET, start: '2027-01-30T00:00:00' }, { starts })).result.sharesStart, true);
  });

  it('shares one with another in the second pass of an hour that comes twice', async () => {
    // 16:30 in UTC on the 3rd is the second 2:30 in Sydney on the 4th.
    const second = edited(at('RECURRENCE-ID', '20270405T090000'), 'DTSTART:20270403T163000Z', 'Second');
    const { result } = await change([NINE, float('20270404T090000', '20270404'), second], { occurrence: '2027-04-04T09:00:00', start: '2027-04-04T02:30:00' }, { starts: clocks(FIRST, 120, 1, 'T090000') });
    assert.equal(result.sharesStart, true);
  });

  it('shares none with one the server lists at no time that can be read', async () => {
    // The server gives every time in UTC, where 6:00 on the 28th is 17:00 in Sydney.
    for (const start of ['20270230T060000Z', '20270128T060000']) {
      const odd = vevent('RECURRENCE-ID:20270129T220000Z', `DTSTART:${start}`, 'SUMMARY:Odd');
      const { result } = await change([NINE, float()], { occurrence: TARGET, start: '2027-01-28T17:00:00' }, { starts, shows: all => [...all, odd] });
      assert.equal(result.sharesStart, undefined);
    }
  });

  it('is refused where the rule cannot be stepped to the other, with what the two share', async () => {
    const odd = NINE.map(line => line.replace('FREQ=DAILY', 'FREQ=DAILY;WKST=SU'));
    const refused = (start: string, block = float()) => messageOf(serve([odd, block], { starts }).client.updateCalendarEvent(UID, { occurrence: TARGET, start }));
    assert.equal(await refused('2027-01-28T22:00:00'), 'Occurrence "2027-01-28T09:00:00" of "Planning" cannot be moved to start at "2027-01-28T22:00:00": '
      + 'the calendar server would put it and another occurrence of the series at one moment, though they start at different times, and would show only one of them, and the repeat rule is not one this server can work the other out from. Nothing was changed.');
    assert.match(await refused('2027-01-29T09:00:00', edited(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T150000'))),
      /: another occurrence of the series starts then, the calendar server would show only one of them, and the repeat rule/);
  });

  it('is not what one whose stored clock does not exist is taken for', async () => {
    const odd = NINE.map(line => line.replace('FREQ=DAILY', 'FREQ=DAILY;WKST=SU'));
    const unreadable = edited(at('RECURRENCE-ID', '20270129T090000'), 'DTSTART:20270230T090000');
    // The server is taken to list the series' own for it, on the day it was made from.
    const shows = () => expand(record([odd]), starts, Date.UTC(2027, 0, 27), Date.UTC(2027, 0, 30));
    assert.match(await messageOf(serve([odd, unreadable], { starts, shows }).client.updateCalendarEvent(UID, { occurrence: TARGET, start: '2027-01-29T09:00:00' })),
      /: another occurrence of the series starts then, the calendar server would show only one of them, and the other cannot be worked out beside the edited occurrence of 2027-01-29T09:00:00, whose start cannot be read\./);
  });

  it('is refused at its own clock where two edited ones would take each other\'s starts', async () => {
    // 22:00 on the 28th with no zone is the moment the 29th's was made from, and the 29th's goes to that of the 28th's.
    const swapped = edited(at('RECURRENCE-ID', '20270129T090000'), at('DTSTART', '20270128T090000'), 'Swapped');
    assert.match(await messageOf(serve([NINE, float('20270128T100000'), swapped], { starts }).client.updateCalendarEvent(UID, { occurrence: TARGET, start: '2027-01-28T22:00:00' })),
      /cannot be moved to start at "2027-01-28T22:00:00": it and another edited occurrence would then have taken each other's starts/);
  });
});

describe('an occurrence of an all-day series edited to a floating clock', () => {
  const CAMP = vevent('DTSTART;VALUE=DATE:20270107', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp', 'SEQUENCE:3');
  const DATE = 'RECURRENCE-ID;VALUE=DATE:20270128';
  const block = edited(DATE, 'DTSTART:20270128T133000');
  const starts = clocks(FIRST, 8, 7, '');

  it('is read, retitled, moved and deleted', async () => {
    const { event } = await serve([CAMP, block], { starts }).client.getCalendarEventById(UID, '2027-01-28');
    assert.deepEqual([event.title, event.start, event.end, event.floating], ['Offsite', '2027-01-28T13:30:00', '2027-01-28T14:30:00', true]);
    assert.deepEqual((await change([CAMP, block], { occurrence: '2027-01-28', title: 'New' }, { starts })).sent.map(linesOf), [[DATE, 'DTSTART:20270128T133000', HOUR, 'SUMMARY:New']]);
    assert.deepEqual((await change([CAMP, block], { occurrence: '2027-01-28', start: '2027-01-28T15:00:00' }, { starts })).sent.map(linesOf), [[DATE, 'DTSTART:20270128T150000', HOUR, 'SUMMARY:Offsite']]);
    const server = serve([CAMP, block], { starts });
    assert.equal((await server.client.planCalendarDelete(UID, undefined, undefined, '2027-01-28')).occurrence!.now, '2027-01-28T13:30:00');
    assert.equal((await server.client.deleteCalendarEvent(UID, '2027-01-28')).occurrence!.failure, undefined);
    assert.equal(sentBlocks(server).length, 1);
  });
});
