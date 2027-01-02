// One occurrence stored on floating time in a series that is not, as the Fastmail web app stores it (#337).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { property } from './testing/caldav-expansion.js';
import { LOGIN, SYDNEY, UID, at, inserted, vevent } from './testing/caldav-series-server.js';
import {
  accepted, change, clocks, DAILY, DAYS, edited, FIFTH, FIRST, FOURTH, HOUR, linesOf, listed, messageOf,
  NAME, OTHER, SAME, sentBlocks, SERIES, serve, type Options, type Server,
} from './testing/caldav-floating-occurrence-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));
const FORMS: Array<[block: string[], start: string]> = [[SAME, FOURTH], [OTHER, '2027-01-28T15:00:00']];

describe('a listing of a series with one occurrence on floating time', () => {
  it('has one row for that date, at the clock it is stored at', async () => {
    for (const [block, start] of FORMS) {
      assert.deepEqual(await listed(serve([SERIES, block]), '2027-01-28'), [[FOURTH, start, 'Offsite', true]], start);
    }
    assert.equal((await listed(serve([SERIES, SAME]), '2027-01-01', '2027-02-10')).length, 5);
  });

  it('has no row at the original moment, where the window holds that and not the edited one', async () => {
    // 13:00 in Sydney is 02:00 in UTC, and the server puts the edited one at 13:00 in UTC.
    assert.deepEqual(await listed(serve([SERIES, SAME]), '2027-01-28T01:00:00', '2027-01-28T03:00:00'), []);
  });

  it('has one row for the first occurrence, which the server lists beside it with no name', async () => {
    const first = edited(at('RECURRENCE-ID', '20270107T130000'), 'DTSTART:20270107T130000');
    assert.deepEqual(await listed(serve([SERIES, first]), '2027-01-07'), [['2027-01-07T13:00:00', '2027-01-07T13:00:00', 'Offsite', true]]);
  });

  it('keeps both of two stored copies, one of them at the original moment', async () => {
    const zoned = edited(NAME, at('DTSTART', '20270128T130000'), 'Second');
    const rows = await listed(serve([SERIES, SAME, zoned]), '2027-01-28');
    assert.equal(rows.length, 2, JSON.stringify(rows));
  });

  it('loses no row of two stored copies on floating time at one clock', async () => {
    const copies = [SAME, edited(NAME, 'DTSTART:20270128T130000', 'Second')];
    assert.deepEqual(await listed(serve([SERIES, ...copies]), '2027-01-28'), [[FOURTH, FOURTH, 'Second', true]]);
    // With both hidden, the server lists only the series' own.
    const over = edited(at('RECURRENCE-ID', '20270204T130000'), at('DTSTART', '20270129T000000'), 'Moved');
    assert.deepEqual(await listed(serve([SERIES, ...copies, over]), '2027-01-28'), [[FOURTH, FOURTH, 'Planning', undefined]]);
  });

  it('keeps the series\' own where one of two hidden copies is before the window and the other is not', async () => {
    const copies = [SAME, edited(NAME, 'DTSTART:20270105T130000', 'Second')];
    const over = edited(at('RECURRENCE-ID', '20270204T130000'), at('DTSTART', '20270129T000000'), 'Moved');
    const own = vevent('RECURRENCE-ID:20270128T020000Z', 'DTSTART:20270128T020000Z', 'DTEND:20270128T030000Z', 'SUMMARY:Planning');
    assert.deepEqual(await listed(serve([SERIES, ...copies, over], { shows: all => [...all, own] }), '2027-01-28'), [[FOURTH, FOURTH, 'Planning', undefined]]);
  });

  it('has one row for the first of two copies, where the other has no zone that can be read', async () => {
    const fault = edited(NAME, 'DTSTART;TZID ="Australia/Sydney":20270128T130000', 'Second');
    assert.deepEqual((await listed(serve([SERIES, fault, SAME]), '2027-01-28')).map(([, , title]) => title), ['Offsite']);
  });

  it('has one row for each of two of them', async () => {
    const next = edited(at('RECURRENCE-ID', '20270129T130000'), 'DTSTART:20270129T130000', 'Next');
    assert.deepEqual(await listed(serve([DAILY, SAME, next], { starts: DAYS }), '2027-01-28', '2027-01-29'),
      [[FOURTH, FOURTH, 'Offsite', true], ['2027-01-29T13:00:00', '2027-01-29T13:00:00', 'Next', true]]);
  });

  it('keeps what the server lists of an occurrence that is not on floating time, and one with no start', async () => {
    const zoned = edited(at('RECURRENCE-ID', '20270204T130000'), at('DTSTART', '20270204T150000'), 'Zoned');
    const extra = [vevent('RECURRENCE-ID:20270204T020000Z', 'DTSTART:20270204T020000Z', 'DTEND:20270204T030000Z', 'SUMMARY:Planning'), vevent('RECURRENCE-ID:20270211T020000Z', 'SUMMARY:Bare')];
    const rows = await listed(serve([SERIES, SAME, zoned], { shows: all => [...all, ...extra] }), '2027-02-04');
    assert.deepEqual(rows.map(([, , title]) => title).sort(), ['Bare', 'Planning', 'Zoned']);
  });

  it('has the series\' row where the server gives the record as it is stored', async () => {
    const first = edited(at('RECURRENCE-ID', '20270107T130000'), 'DTSTART:20270107T130000');
    for (const carries of ['RRULE:FREQ=WEEKLY', at('RDATE', '20270128T130000')]) {
      const series = SERIES.map(line => (line.startsWith('RRULE') ? carries : line));
      const rows = await listed(serve([series, first], { shows: () => [series, first] }), '2027-01-07');
      assert.deepEqual(rows.map(([, , title]) => title).sort(), ['Offsite', 'Planning'], carries);
    }
  });

  it('has no row for a long original whose edited one is over before the window', async () => {
    // 13:00 in New York is 18:00 in UTC, and the server puts the edited one at 13:00 in UTC. It is asked from 14 hours before the window.
    const newYork = (block: string[]) => block.map(line => line.replace(SYDNEY, 'America/New_York'));
    const series = newYork(SERIES).map(line => line.replace('PT1H', 'PT12H'));
    const [same, over] = [SAME, edited(at('RECURRENCE-ID', '20270204T130000'), 'DTSTART:20270128T130000Z', 'Moved')].map(newYork);
    const titles = async (blocks: string[][], from: string) => (await listed(serve(blocks), from, '2027-01-29T08:00:00Z')).map(([, , title]) => title);
    assert.deepEqual(await titles([series, same], '2027-01-29T04:30:00Z'), []);
    const extra = inserted(series, ...newYork([at('RDATE', '20270303T130000')]));
    assert.deepEqual(await titles([extra, same, over], '2027-01-29T03:00:00Z'), ['Planning']);
  });

  it('is not of one whose zone has a fault, which has no zone and is not read', async () => {
    const fault = edited(NAME, 'DTSTART;TZID ="Australia/Sydney":20270128T130000');
    const server = serve([SERIES, fault]);
    assert.equal((await listed(server, '2027-01-28')).length, 2);
    assert.match(await messageOf(server.client.getCalendarEventById(UID, FOURTH)), /its own start cannot be read/);
  });

  it('takes an empty zone for none', async () => {
    const empty = edited(NAME, 'DTSTART;TZID=:20270128T130000');
    assert.deepEqual(await listed(serve([SERIES, empty]), '2027-01-28'), [[FOURTH, FOURTH, 'Offsite', true]]);
    const { event } = await accepted(serve([SERIES, empty]).client.getCalendarEventById(UID, FOURTH));
    assert.deepEqual([event.start, event.floating], [FOURTH, true]);
    const { sent } = await change([SERIES, empty], { occurrence: FOURTH, title: 'New' });
    assert.deepEqual(sent.map(linesOf), [[NAME, 'DTSTART;TZID=:20270128T130000', HOUR, 'SUMMARY:New']]);
  });

  it('keeps the one row of an occurrence whose clock is its original moment in UTC', async () => {
    const utc = SERIES.map(line => line.replace(at('DTSTART', '20270107T130000'), 'DTSTART:20270107T020000Z'));
    const block = edited('RECURRENCE-ID:20270128T020000Z', 'DTSTART:20270128T020000');
    assert.deepEqual(await listed(serve([utc, block], { starts: clocks(FIRST, 8, 7, 'T020000Z') }), '2027-01-28'), [[FOURTH, '2027-01-28T02:00:00', 'Offsite', true]]);
  });

  it('keeps what the server lists where the series is on floating time itself', async () => {
    const floating = SERIES.map(line => line.replace(at('DTSTART', '20270107T130000'), 'DTSTART:20270107T130000'));
    const away = edited('RECURRENCE-ID:20270128T130000', 'DTSTART:20270103T130000');
    const original = vevent('RECURRENCE-ID:20270128T130000Z', 'DTSTART:20270128T130000Z', 'DTEND:20270128T140000Z', 'SUMMARY:Planning');
    assert.deepEqual(await listed(serve([floating, away], { shows: () => [original] }), '2027-01-28'), [[FOURTH, FOURTH, 'Planning', true]]);
  });
});

describe('an occurrence on floating time', () => {
  it('is read at its own clock', async () => {
    for (const [block, start] of FORMS) {
      const { event } = await accepted(serve([SERIES, block]).client.getCalendarEventById(UID, FOURTH));
      assert.deepEqual([event.title, event.start, event.end, event.floating], ['Offsite', start, start.replace(/T1(\d)/, (_, h) => `T1${+h + 1}`), true]);
    }
  });

  it('is given a title, another clock, or a zone again', async () => {
    for (const [block] of FORMS) {
      const start = property(block, 'DTSTART');
      assert.deepEqual((await change([SERIES, block], { occurrence: FOURTH, title: 'New' })).sent.map(linesOf), [[NAME, start, HOUR, 'SUMMARY:New']]);
      assert.deepEqual((await change([SERIES, block], { occurrence: FOURTH, start: '2027-01-28T17:00:00', end: '2027-01-28T18:30:00' })).sent.map(linesOf),
        [[NAME, 'DTSTART:20270128T170000', 'DURATION:PT1H30M', 'SUMMARY:Offsite']]);
      const zoned = await change([SERIES, block], { occurrence: FOURTH, start: FOURTH, end: '2027-01-28T14:00:00', timeZone: SYDNEY });
      assert.deepEqual(zoned.sent.map(linesOf), [[NAME, at('DTSTART', '20270128T130000'), HOUR, 'SUMMARY:Offsite']]);
      assert.deepEqual(await listed(zoned.server, '2027-01-28'), [[FOURTH, FOURTH, 'Offsite', undefined]]);
    }
  });

  it('is deleted', async () => {
    for (const [block] of FORMS) {
      const server = serve([SERIES, block]);
      const { occurrence } = await server.client.deleteCalendarEvent(UID, FOURTH);
      assert.deepEqual([occurrence!.excluded, occurrence!.wasEdited, occurrence!.failure], [FOURTH, true, undefined]);
      const [series, ...rest] = sentBlocks(server);
      assert.deepEqual([property(series, 'EXDATE'), rest], [at('EXDATE', '20270128T130000'), []]);
      assert.deepEqual(await listed(server, '2027-01-28'), []);
    }
  });

  it('is where a series is changed or deleted from', async () => {
    for (const [block] of FORMS) {
      const server = serve([SERIES, block]);
      const { unconfirmed } = await server.client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, location: 'Room 2' });
      assert.equal(unconfirmed, undefined);
      assert.deepEqual(server.writes.map(({ method }) => method), ['create', 'update']);
      const [later, ...rest] = sentBlocks(server);
      assert.equal(property(later, 'DTSTART'), at('DTSTART', '20270128T130000'));
      assert.deepEqual(rest.map(linesOf), [linesOf(block)]);
      assert.equal(sentBlocks(server, 1).length, 1);

      const cut = serve([SERIES, block]);
      const { from } = await cut.client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence: FOURTH });
      assert.deepEqual([from!.at, from!.failure], [FOURTH, undefined]);
      assert.equal(sentBlocks(cut).length, 1);
      assert.match(property(sentBlocks(cut)[0], 'RRULE')!, /UNTIL=202701/);
    }
  });

  it('is answered, declined and given an own copy\'s change, on an invitation', async () => {
    const INVITED = ['ORGANIZER:mailto:boss@example.com', `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${LOGIN}`];
    for (const [block, start] of FORMS) {
      const blocks = [SERIES, block].map(b => inserted(b, ...INVITED));
      const partstat = (server: Server) => sentBlocks(server).map(b => /PARTSTAT=([A-Z-]+)/.exec(property(b, 'ATTENDEE')!)![1]);
      const answered = serve(blocks);
      assert.deepEqual((await answered.client.respondToCalendarEvent(UID, 'accepted', { occurrence: FOURTH })).answered, [LOGIN]);
      assert.deepEqual(partstat(answered), ['NEEDS-ACTION', 'ACCEPTED'], start);
      assert.equal(property(sentBlocks(answered)[1], 'DTSTART'), property(block, 'DTSTART'));
      const declined = serve(blocks);
      assert.equal((await declined.client.deleteCalendarEvent(UID, FOURTH)).occurrence!.failure, undefined);
      assert.deepEqual(partstat(declined), ['NEEDS-ACTION', 'DECLINED']);
      const free = serve(blocks);
      assert.equal((await free.client.updateCalendarEvent(UID, { occurrence: FOURTH, transparency: 'free' })).unconfirmed, undefined);
      assert.equal(property(sentBlocks(free)[1], 'TRANSP'), 'TRANSP:TRANSPARENT');
    }
  });

  it('reads as unchanged where a write that gave an error was not stored', async () => {
    const refuses: Options = { onWrite: () => ({ status: 412 }) };
    const zoned = { occurrence: FOURTH, start: FOURTH, end: '2027-01-28T14:00:00', timeZone: SYDNEY };
    for (const call of [
      (it: Server) => it.client.updateCalendarEvent(UID, zoned),
      (it: Server) => it.client.updateCalendarEvent(UID, { occurrence: FOURTH, title: 'New' }),
      (it: Server) => it.client.deleteCalendarEvent(UID, FOURTH),
    ]) assert.match(await messageOf(call(serve([SERIES, SAME], refuses))), /the series read as unchanged just afterwards/);
  });

  it('is planned for at its own clock, which is where it was unless it was moved', async () => {
    const plans = (block: string[]) => {
      const { client } = serve([SERIES, block]);
      const invited = serve([SERIES, block].map(b => inserted(b, 'ORGANIZER:mailto:boss@example.com', `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${LOGIN}`))).client;
      return Promise.all([
        client.planCalendarDelete(UID, undefined, undefined, FOURTH).then(p => p.occurrence!),
        client.planCalendarUpdate(UID, { occurrence: FOURTH, title: 'New' }).then(p => p.occurrence!),
        client.planCalendarUpdate(UID, { fromOccurrence: FOURTH, title: 'New' }).then(p => p.series!.from!),
        client.planCalendarDelete(UID, undefined, undefined, undefined, FOURTH).then(p => p.series!.from!),
        invited.planCalendarResponse(UID, 'accepted', { occurrence: FOURTH }).then(p => p!.occurrence!),
        invited.planCalendarDelete(UID, undefined, undefined, FOURTH).then(p => p.occurrence!),
      ]).then(all => all.map(({ now }) => now));
    };
    assert.deepEqual(await plans(SAME), Array(6).fill(undefined));
    assert.deepEqual(await plans(edited(NAME, 'DTSTART:20270128T220000')), Array(6).fill('2027-01-28T22:00:00'));
  });
});

describe('another occurrence of a series with one on floating time', () => {
  const TWENTY_NINTH = '2027-01-29T13:00:00';
  const five = edited(at('RECURRENCE-ID', '20270129T130000'), at('DTSTART', '20270128T170000'), 'Moved');

  it('is moved to its day, retitled there, and deleted', async () => {
    const options = { starts: DAYS };
    const moved = await change([DAILY, SAME], { occurrence: TWENTY_NINTH, start: '2027-01-28T17:00:00' }, options);
    assert.deepEqual(moved.sent.map(b => property(b, 'DTSTART')), ['DTSTART:20270128T130000', at('DTSTART', '20270128T170000')]);
    const retitled = await change([DAILY, SAME, five], { occurrence: TWENTY_NINTH, title: 'New' }, options);
    assert.deepEqual(retitled.sent.map(b => property(b, 'SUMMARY')), ['SUMMARY:Offsite', 'SUMMARY:New']);
    const { occurrence } = await serve([DAILY, SAME, five], options).client.deleteCalendarEvent(UID, TWENTY_NINTH);
    assert.equal(occurrence!.failure, undefined);
  });

  it('is put at the moment the floating one was made from', async () => {
    const { server, result } = await change([DAILY, five, SAME], { occurrence: TWENTY_NINTH, start: '2027-01-28T13:00:00' }, { starts: DAYS });
    assert.equal(result.sharesStart, true);
    assert.deepEqual((await listed(server, '2027-01-28')).map(([, start, title]) => [start, title]).sort(), [[FOURTH, 'Moved'], [FOURTH, 'Offsite']]);
  });
});

describe('an occurrence on floating time with another edited one at its clock in UTC', () => {
  // Midnight in Sydney on the 29th is 13:00 in UTC on the 28th. The server lists the block stored later alone there.
  const moved = edited(at('RECURRENCE-ID', '20270204T130000'), at('DTSTART', '20270129T000000'), 'Moved');
  const both = [[FOURTH, FOURTH, 'Offsite', true], [FIFTH, '2027-01-29T00:00:00', 'Moved', undefined]];

  it('is listed once at its own clock, and so is the other', async () => {
    for (const blocks of [[SERIES, SAME, moved], [SERIES, moved, SAME]]) {
      assert.deepEqual(await listed(serve(blocks), '2027-01-28', '2027-01-29'), both);
    }
  });

  it('is read, retitled and deleted', async () => {
    const { event } = await accepted(serve([SERIES, SAME, moved]).client.getCalendarEventById(UID, FOURTH));
    assert.deepEqual([event.title, event.start, event.floating], ['Offsite', FOURTH, true]);
    const { sent } = await change([SERIES, SAME, moved], { occurrence: FOURTH, title: 'New' });
    assert.deepEqual(sent.map(block => property(block, 'SUMMARY')), ['SUMMARY:New', 'SUMMARY:Moved']);
    const { occurrence } = await accepted(serve([SERIES, SAME, moved]).client.deleteCalendarEvent(UID, FOURTH));
    assert.equal(occurrence!.failure, undefined);
  });

  const later = '20270211T130000';
  for (const [what, blocks] of [
    ['with extra dates', [inserted(SERIES, at('RDATE', '20270303T130000'))]],
    ['with an exclusion rule', [inserted(SERIES, 'EXRULE:FREQ=YEARLY')]],
    ['with an occurrence edited together with every later one', [SERIES, edited(at('RECURRENCE-ID;RANGE=THISANDFUTURE', later), at('DTSTART', '20270211T150000'))]],
    ['with an occurrence whose start cannot be read', [SERIES, edited(at('RECURRENCE-ID', later), 'DTSTART:20270230T130000')]],
  ] as Array<[string, string[][]]>) {
    it(`keeps the row the server lists for its date in a series ${what}`, async () => {
      assert.deepEqual(await listed(serve([...blocks, SAME, moved]), '2027-01-28', '2027-01-29'), [[FOURTH, FOURTH, 'Planning', undefined], both[1]]);
    });
  }

  for (const [who, people] of [['without guests', []], ['with guests', [`ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE;PARTSTAT=ACCEPTED:mailto:ann@example.com']]] as Array<[string, string[]]>) {
    it(`is no obstacle to the move that puts the other there, ${who}`, async () => {
      const { result, server } = await change([SERIES, SAME].map(block => inserted(block, ...people)), { occurrence: FIFTH, start: '2027-01-29T00:00:00' });
      assert.equal(result.sharesStart, undefined);
      assert.deepEqual((await listed(server, '2027-01-28', '2027-01-29')).map(([name, start]) => [name, start]), [[FOURTH, FOURTH], [FIFTH, '2027-01-29T00:00:00']]);
    });
  }
});
