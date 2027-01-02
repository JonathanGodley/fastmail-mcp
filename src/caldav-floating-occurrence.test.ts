// One occurrence stored on floating time in a series that is not, as the Fastmail web app stores it (#337).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { type UpdateEventFields } from './caldav-write-results.js';
import { updateCalendarEventContent } from './caldav-write-text.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand, property } from './testing/caldav-expansion.js';
import { multistatus } from './testing/caldav-fake-server.js';
import { EVENT_URL, LOGIN, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent, type SeriesServerOptions } from './testing/caldav-series-server.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const clocks = (first: number, count: number, step: number, clock: string) =>
  Array.from({ length: count }, (_, i) => `${new Date(first + i * step * 86_400_000).toISOString().slice(0, 10).replace(/-/g, '')}${clock}`);
const FIRST = Date.UTC(2027, 0, 7);
const THURSDAYS = clocks(FIRST, 8, 7, 'T130000');
const HOUR = 'DURATION:PT1H';
const SERIES = vevent(at('DTSTART', '20270107T130000'), HOUR, 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3');
const NAME = at('RECURRENCE-ID', '20270128T130000');
const FOURTH = '2027-01-28T13:00:00';
const FIFTH = '2027-02-04T13:00:00';
const edited = (name: string, start: string, title = 'Offsite', ...lines: string[]) => vevent(name, start, HOUR, `SUMMARY:${title}`, 'SEQUENCE:3', ...lines);
/** The fourth, at the same clock with no zone, which the server lists beside the series' own; and at another, which it lists alone. */
const SAME = edited(NAME, 'DTSTART:20270128T130000');
const OTHER = edited(NAME, 'DTSTART:20270128T150000');
const FORMS: Array<[block: string[], start: string]> = [[SAME, FOURTH], [OTHER, '2027-01-28T15:00:00']];

const DAILY = SERIES.map(line => line.replace('FREQ=WEEKLY', 'FREQ=DAILY'));
const DAYS = clocks(FIRST, 60, 1, 'T130000');

type Options = Partial<SeriesServerOptions>;
/** A server that lists any rule's occurrences, given as `starts`, and hands a listing the stored record. */
function serve(blocks: string[][], { starts = THURSDAYS, shows = all => all, ...options }: Options = {}) {
  const made = makeSeriesServer(record(blocks), { starts, now: Date.parse('2026-12-01T00:00:00Z'), ...options });
  const dav = (made.client as any).client;
  const read = dav.fetchCalendarObjects;
  dav.fetchCalendarObjects = async (p: any) => {
    if (!p.expand || p.objectUrls) return read(p);
    const shown = shows(expand(made.held.get(EVENT_URL)!.data, starts, Date.parse(p.timeRange.start), Date.parse(p.timeRange.end)), made.writes.length);
    return shown.length === 0 ? [] : [{ data: ['BEGIN:VCALENDAR', ...shown.flat(), 'END:VCALENDAR'].join('\r\n'), url: EVENT_URL, etag: '"v0"' }];
  };
  dav.calendarMultiGet = async (p: { objectUrls: string[] }) =>
    p.objectUrls.map(href => ({ href, props: { getetag: '"v0"', calendarData: { _cdata: made.held.get(EVENT_URL)!.data } } }));
  return made;
}
type Server = ReturnType<typeof serve>;

async function listed({ client }: Server, from: string, to = from) {
  const { events } = await client.getCalendarEvents(undefined, 50, from, to);
  return events.map(e => [e.recurrenceId, e.start, e.title, e.floating]);
}
const messageOf = (call: Promise<unknown>) => call.then(() => assert.fail('the call was not refused'), (err: Error) => err.message);
const accepted = <T>(call: Promise<T>): Promise<T> => call.catch((err: Error) => assert.fail(`refused: ${err.message}`));
const sentBlocks = ({ writes }: Server, at = 0) => eventBlocks(writes[at].body!.join('\r\n'));
const linesOf = (block: string[]) => ['RECURRENCE-ID', 'DTSTART', 'DURATION', 'SUMMARY'].map(name => property(block, name));

async function change(blocks: string[][], fields: UpdateEventFields, options?: Options) {
  const server = serve(blocks, options);
  const result = await accepted(server.client.updateCalendarEvent(UID, fields));
  assert.equal(result.unconfirmed, undefined);
  assert.equal(server.writes.length, 1);
  return { result, server, sent: sentBlocks(server).slice(1) };
}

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
