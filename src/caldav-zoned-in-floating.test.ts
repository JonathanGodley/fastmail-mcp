// One occurrence stored in a time zone in a series on floating time, as the Fastmail web app stores it
// (#343). The opposite shape is in the caldav-floating-occurrence-*.test.ts files.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { CALENDAR_MAX_OCCURRENCES_PER_SERIES } from './caldav-window.js';
import { type UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand, property } from './testing/caldav-expansion.js';
import { multistatus } from './testing/caldav-fake-server.js';
import { EVENT_URL, LOGIN, SYDNEY, UID, inserted, makeSeriesServer, record, vevent, type SeriesServerOptions } from './testing/caldav-series-server.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const FIRST = Date.UTC(2027, 0, 7);
const clocks = (count: number, clock: string) =>
  Array.from({ length: count }, (_, i) => `${new Date(FIRST + i * 86_400_000).toISOString().slice(0, 10).replace(/-/g, '')}T${clock}`);
const NEW_YORK = 'America/New_York';
const HOUR = 'DURATION:PT1H';
const DAILY = vevent('DTSTART:20270107T090000', HOUR, 'RRULE:FREQ=DAILY', 'SUMMARY:Planning', 'SEQUENCE:3');
const DAYS = clocks(60, '090000');
/** The occurrence of a January day at 9:00, edited to `start`. */
const on = (day: number, start: string, title = 'Offsite') =>
  vevent(`RECURRENCE-ID:202701${String(day).padStart(2, '0')}T090000`, start, HOUR, `SUMMARY:${title}`, 'SEQUENCE:3');
const zoned = (zone: string, clock = '20270128T090000') => `DTSTART;TZID=${zone}:${clock}`;
const NAME = 'RECURRENCE-ID:20270128T090000';
const TARGET = '2027-01-28T09:00:00';
/** The 28th at the series' own clock in a zone, which the server lists beside the series' own: at 22:00 UTC the day before, and at 14:00 UTC. */
const EAST = on(28, zoned(SYDNEY));
const WEST = on(28, zoned(NEW_YORK));
const FORMS: Array<[block: string[], start: string, end: string]> = [
  [EAST, TARGET, '2027-01-28T10:00:00'], [WEST, '2027-01-29T01:00:00', '2027-01-29T02:00:00'],
];

type Options = Partial<SeriesServerOptions> & { /** What it lists, whatever it holds. */ answer?: string[][] };
/** A server that lists the occurrences given as `starts`, whatever the rule, and hands a listing the stored record. */
function serve(blocks: string[][], { starts = DAYS, shows = all => all, answer, ...options }: Options = {}) {
  const made = makeSeriesServer(record(blocks), { starts, now: Date.parse('2026-12-01T00:00:00Z'), ...options });
  const dav = (made.client as any).client;
  const read = dav.fetchCalendarObjects;
  dav.fetchCalendarObjects = async (p: any) => {
    if (!p.expand || p.objectUrls) return read(p);
    const shown = answer ?? shows(expand(made.held.get(EVENT_URL)!.data, starts, Date.parse(p.timeRange.start), Date.parse(p.timeRange.end)), made.writes.length);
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
/** What a write ended as: `done`, or what the caller is told. */
const told = (call: Promise<{ unconfirmed?: { failure: string }; occurrence?: { failure?: string } }>) =>
  call.then(({ unconfirmed, occurrence }) => unconfirmed?.failure ?? occurrence?.failure ?? 'done', (err: Error) => err.message);

async function change(blocks: string[][], fields: UpdateEventFields, options?: Options) {
  const server = serve(blocks, options);
  assert.equal(await told(server.client.updateCalendarEvent(UID, fields)), 'done');
  assert.equal(server.writes.length, 1);
  return { server, sent: sentBlocks(server).slice(1) };
}

describe('a listing of a series on floating time with one occurrence in a time zone', () => {
  it('has one row for that date, at its real moment', async () => {
    for (const [block, start] of FORMS) {
      const rows = await listed(serve([DAILY, block]), '2027-01-27', '2027-01-29');
      assert.deepEqual(rows.sort(), [['2027-01-27T09:00:00', '2027-01-27T09:00:00', 'Planning', true], [TARGET, start, 'Offsite', undefined],
        ['2027-01-29T09:00:00', '2027-01-29T09:00:00', 'Planning', true]].sort());
    }
  });

  it('has no row where the window holds the series\' clock, and the range the server is asked for ends before the occurrence', async () => {
    assert.deepEqual(await listed(serve([DAILY, WEST]), TARGET, '2027-01-28T10:00:00'), []);
  });

  it('has no row for a long original, still on in a window that begins after the edited one is over', async () => {
    // The edited one ends at 23:00 UTC on the 27th, 14 hours before the window, and the series' own at 21:00 UTC on the 28th.
    const long = DAILY.map(line => line.replace('PT1H', 'PT12H'));
    assert.deepEqual(await listed(serve([long, EAST]), '2027-01-28T13:00:00Z', '2027-01-28T14:00:00Z'), []);
  });

  it('has one row for the first occurrence, whose series\' own block has no name', async () => {
    const first = on(7, zoned(SYDNEY, '20270107T090000'));
    assert.deepEqual(await listed(serve([DAILY, first]), '2027-01-07'), [['2027-01-07T09:00:00', '2027-01-07T09:00:00', 'Offsite', undefined]]);
  });

  it('has one row where the clock is another than the series\', in a zone or in UTC', async () => {
    for (const [line, start] of [[zoned('Asia/Tokyo', '20270128T070000'), TARGET], ['DTSTART:20270128T090000Z', '2027-01-28T20:00:00'], [zoned('Etc/UTC'), '2027-01-28T20:00:00']]) {
      assert.deepEqual(await listed(serve([DAILY, on(28, line)]), '2027-01-28'), [[TARGET, start, 'Offsite', undefined]], line);
    }
  });

  it('keeps the series\' own where one edited copy of it cannot be placed and the other is outside the range', async () => {
    const copies = [WEST, on(28, zoned('Mars/Base'), 'Second')];
    const own = expand(record([DAILY]), DAYS, Date.UTC(2027, 0, 28), Date.UTC(2027, 0, 29));
    assert.deepEqual(await listed(serve([DAILY, ...copies], { answer: own }), TARGET, '2027-01-28T10:00:00'), [[TARGET, TARGET, 'Planning', true]]);
  });

  it('has one row for one in a zone that cannot be resolved, wherever the server puts it', async () => {
    const mars = on(28, zoned('Mars/Base'));
    const block = (start: string, title: string) => vevent('RECURRENCE-ID:20270128T090000Z', `DTSTART:${start}`, 'DTEND:20270128T100000Z', `SUMMARY:${title}`);
    const shownAs = async (...blocks: string[][]) => (await serve([DAILY, mars], { answer: blocks }).client.getCalendarEvents(undefined, 50, '2027-01-28', '2027-01-28'))
      .events.map(({ title, floating, native }) => [title, floating, native?.timeZone]);
    assert.deepEqual(await shownAs(block('20270128T030000Z', 'Offsite'), block('20270128T090000Z', 'Planning')), [['Offsite', undefined, 'Mars/Base']]);
    assert.deepEqual(await shownAs(block('20270128T090000Z', 'Offsite')), [['Offsite', undefined, 'Mars/Base']]);
  });

  it('leaves nothing out beside one whose start line has a fault', async () => {
    const fault = on(28, `DTSTART;X-NOTE="a"b;TZID=${NEW_YORK}:20270128T090000`);
    const both = expand(record([DAILY, WEST]), DAYS, Date.UTC(2027, 0, 28), Date.UTC(2027, 0, 29));
    assert.equal((await listed(serve([DAILY, fault], { answer: both }), '2027-01-28', '2027-01-29')).length, 2);
  });

  it('lists many of them, and does not count the series\' own against the most it takes', async () => {
    const all = clocks(CALENDAR_MAX_OCCURRENCES_PER_SERIES, '090000');
    const edited = all.slice(0, 500).map(clock => vevent(`RECURRENCE-ID:${clock}`, zoned(SYDNEY, clock), HOUR, 'SUMMARY:Offsite', 'SEQUENCE:3'));
    const end = new Date(FIRST + all.length * 86_400_000).toISOString().slice(0, 10);
    const { events, total } = await accepted(serve([DAILY, ...edited], { starts: all }).client.getCalendarEvents(undefined, all.length, '2027-01-01', end));
    assert.deepEqual([total, events.filter(({ title }) => title === 'Offsite').length], [all.length, edited.length]);
  });
});

describe('an occurrence in a time zone, in a series on floating time', () => {
  it('is read at its real moment', async () => {
    for (const [block, start, end] of FORMS) {
      const { event } = await accepted(serve([DAILY, block]).client.getCalendarEventById(UID, TARGET));
      assert.deepEqual([event.title, event.start, event.end, event.floating], ['Offsite', start, end, undefined]);
    }
    const first = on(7, zoned(SYDNEY, '20270107T090000'));
    assert.equal((await accepted(serve([DAILY, first]).client.getCalendarEventById(UID, '2027-01-07T09:00:00'))).event.title, 'Offsite');
  });

  it('is given a title, a location and another time, which stays in its zone', async () => {
    for (const [block, , end] of FORMS) {
      const [name, start, length, title] = linesOf(block);
      assert.deepEqual((await change([DAILY, block], { occurrence: TARGET, title: 'New' })).sent.map(linesOf), [[name, start, length, 'SUMMARY:New']]);
      assert.equal(property((await change([DAILY, block], { occurrence: TARGET, location: 'Room 2' })).sent[0], 'LOCATION'), 'LOCATION:Room 2');
      const longer = await change([DAILY, block], { occurrence: TARGET, end: end.replace(':00:00', ':30:00') });
      assert.deepEqual(longer.sent.map(linesOf), [[name, start, 'DURATION:PT1H30M', title]]);
    }
    const moved = await change([DAILY, WEST], { occurrence: TARGET, start: '2027-01-29T03:00:00' });
    assert.deepEqual(moved.sent.map(linesOf), [[NAME, zoned(NEW_YORK, '20270128T110000'), HOUR, 'SUMMARY:Offsite']]);
    assert.deepEqual(await listed(moved.server, '2027-01-29'),
      [[TARGET, '2027-01-29T03:00:00', 'Offsite', undefined], ['2027-01-29T09:00:00', '2027-01-29T09:00:00', 'Planning', true]]);
  });

  it('is moved to the series\' own clock from another', async () => {
    const one = DAILY.map(line => line.replace('T090000', 'T130000'));
    const tokyo = vevent('RECURRENCE-ID:20270128T130000', zoned('Asia/Tokyo', '20270128T110000'), HOUR, 'SUMMARY:Offsite', 'SEQUENCE:3');
    const options = { starts: clocks(60, '130000') };
    const { sent, server } = await change([one, tokyo], { occurrence: '2027-01-28T13:00:00', start: '2027-01-28T15:00:00' }, options);
    assert.deepEqual(sent.map(block => property(block, 'DTSTART')), [zoned('Asia/Tokyo', '20270128T130000')]);
    assert.deepEqual(await listed(server, '2027-01-28'), [['2027-01-28T13:00:00', '2027-01-28T15:00:00', 'Offsite', undefined]]);
  });

  it('is deleted', async () => {
    for (const [block, start] of FORMS) {
      const server = serve([DAILY, block]);
      const { occurrence } = await accepted(server.client.deleteCalendarEvent(UID, TARGET));
      assert.deepEqual([occurrence!.excluded, occurrence!.wasEdited, occurrence!.failure], [TARGET, true, undefined]);
      const [series, ...rest] = sentBlocks(server);
      assert.deepEqual([property(series, 'EXDATE'), rest], ['EXDATE:20270128T090000', []]);
      assert.deepEqual((await listed(server, '2027-01-28', '2027-01-29')).filter(row => row[1] === start || row[0] === TARGET), []);
    }
  });

  it('is where a series is changed or deleted from', async () => {
    for (const [block] of FORMS) {
      const server = serve([DAILY, block]);
      assert.equal(await told(server.client.updateCalendarEvent(UID, { fromOccurrence: TARGET, location: 'Room 2' })), 'done');
      assert.deepEqual(server.writes.map(({ method }) => method), ['create', 'update']);
      const [later, ...rest] = sentBlocks(server);
      assert.equal(property(later, 'DTSTART'), 'DTSTART:20270128T090000');
      assert.deepEqual(rest.map(linesOf), [linesOf(block)]);
      const cut = serve([DAILY, block]);
      const { from } = await accepted(cut.client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence: TARGET }));
      assert.deepEqual([from!.at, from!.failure, sentBlocks(cut).length], [TARGET, undefined, 1]);
    }
  });

  it('is answered and declined on an invitation', async () => {
    for (const [block] of FORMS) {
      const blocks = [DAILY, block].map(b => inserted(b, 'ORGANIZER:mailto:boss@example.com', `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${LOGIN}`));
      const partstat = (server: Server) => sentBlocks(server).map(b => /PARTSTAT=([A-Z-]+)/.exec(property(b, 'ATTENDEE')!)![1]);
      const answered = serve(blocks);
      await accepted(answered.client.respondToCalendarEvent(UID, 'accepted', { occurrence: TARGET }));
      assert.deepEqual(partstat(answered), ['NEEDS-ACTION', 'ACCEPTED']);
      const declined = serve(blocks);
      assert.equal(await told(declined.client.deleteCalendarEvent(UID, TARGET)), 'done');
      assert.deepEqual(partstat(declined), ['NEEDS-ACTION', 'DECLINED']);
    }
  });

  const CALLS: Array<[string, (client: Server['client'], occurrence?: string) => Promise<any>]> = [
    ['a new title', (c, occurrence = TARGET) => c.updateCalendarEvent(UID, { occurrence, title: 'New' })],
    ['a move', (c, occurrence = TARGET) => c.updateCalendarEvent(UID, { occurrence, start: '2027-01-28T17:30:00' })],
    ['a delete', (c, occurrence = TARGET) => c.deleteCalendarEvent(UID, occurrence)],
  ];

  it('reads as unchanged where a write that gave an error was not stored', async () => {
    for (const [block] of FORMS) for (const [what, call] of CALLS) {
      const { client } = serve([DAILY, block], { onWrite: () => ({ status: 412 }) });
      assert.match(await told(call(client)), /the series read as unchanged just afterwards/, what);
    }
  });

  it('is not confirmed where the record that would tell does not come back', async () => {
    const { client } = serve([DAILY, EAST], { onRead: writes => (writes.length > 0 ? { body: multistatus('') } : undefined) });
    assert.match(await told(client.updateCalendarEvent(UID, { occurrence: TARGET, title: 'New' })),
      /^Not confirmed: .* was written, but the read that would show which occurrences have been edited did not return the event, /);
  });

  it('is deleted and put back where the server goes on listing the series\' own', async () => {
    const own = vevent('RECURRENCE-ID:20270128T090000Z', 'DTSTART:20270128T090000Z', 'DTEND:20270128T100000Z', 'SUMMARY:Planning');
    const server = serve([DAILY, EAST], { shows: (all, writes) => (writes === 1 ? [...all, own] : all) });
    assert.match(await told(server.client.deleteCalendarEvent(UID, TARGET)), /^Nothing was deleted: .* still lists that occurrence/);
    assert.equal(server.writes.length, 2);
  });

  describe('with another edited occurrence at its real moment', () => {
    // 9:00 in Sydney on the 28th is 22:00 in UTC on the 27th, where the 30th's is on floating time.
    const over = on(30, 'DTSTART:20270127T220000', 'Moved');

    it('is listed, read, retitled and deleted, and so is the other', async () => {
      for (const blocks of [[DAILY, EAST, over], [DAILY, over, EAST]]) {
        assert.deepEqual((await listed(serve(blocks), '2027-01-27', '2027-01-28')).sort(), [['2027-01-27T09:00:00', '2027-01-27T09:00:00', 'Planning', true],
          [TARGET, TARGET, 'Offsite', undefined], ['2027-01-30T09:00:00', '2027-01-27T22:00:00', 'Moved', true]].sort());
        for (const [occurrence, title] of [[TARGET, 'Offsite'], ['2027-01-30T09:00:00', 'Moved']]) {
          assert.equal((await accepted(serve(blocks).client.getCalendarEventById(UID, occurrence))).event.title, title);
          const { sent } = await change(blocks, { occurrence, title: 'New' });
          assert.equal(sent.filter(block => property(block, 'SUMMARY') === 'SUMMARY:New').length, 1);
          assert.equal(await told(serve(blocks).client.deleteCalendarEvent(UID, occurrence)), 'done');
        }
      }
    });

    it('is refused as at another time, but for a read, where it cannot be worked out from the record', async () => {
      const unread = on(31, 'DTSTART:20270230T090000');
      const from: typeof CALLS = [
        ['a change from it on', c => c.updateCalendarEvent(UID, { fromOccurrence: TARGET, title: 'New' })],
        ['a delete from it on', c => c.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence: TARGET })],
      ];
      for (const [what, call] of [...CALLS, ...from]) {
        const server = serve([DAILY, EAST, over, unread]);
        assert.match(await told(call(server.client)), /the calendar server puts it and another occurrence of the series at one moment, though they start at different times, and shows only one of them/, what);
        assert.equal(server.writes.length, 0);
      }
      // The one row for its date is then the series' own.
      assert.deepEqual((await listed(serve([DAILY, EAST, over, unread]), '2027-01-28')).filter(([name]) => name === TARGET), [[TARGET, TARGET, 'Planning', true]]);
    });
  });

  describe('beside an edited one whose start cannot be read', () => {
    const unread = vevent('RECURRENCE-ID:20270216T090000', 'DTSTART:20270230T090000', HOUR, 'SUMMARY:Offsite', 'SEQUENCE:3');
    const refusal = (done: string) => `"Planning" is a repeating event, but one occurrence of it cannot be ${done} here: whether that occurrence hides another one of the series `
      + `cannot be worked out, because the edited occurrence of 2027-02-16T09:00:00 has a start that cannot be read. Give that one a start in Fastmail first. Nothing was ${done}.`;

    it('is refused before it is given a time, or deleted, and in a preview', async () => {
      for (const [block, , end] of FORMS) {
        const server = serve([DAILY, block, unread]);
        const { client } = server;
        const times: UpdateEventFields[] = [
          { start: '2027-01-28T17:30:00' }, { end: end.replace(':00:00', ':30:00') }, { start: '2027-01-28T17:00:00', end: '2027-01-28T18:00:00', timeZone: SYDNEY },
        ];
        for (const fields of times) {
          assert.equal(await told(client.updateCalendarEvent(UID, { occurrence: TARGET, ...fields })), refusal('changed'));
          assert.equal(await messageOf(client.planCalendarUpdate(UID, { occurrence: TARGET, ...fields })), refusal('changed'));
        }
        assert.equal(await told(client.deleteCalendarEvent(UID, TARGET)), refusal('deleted'));
        assert.equal(await messageOf(client.planCalendarDelete(UID, undefined, undefined, TARGET)), refusal('deleted'));
        assert.equal(server.writes.length, 0);
      }
    });

    it('is listed, read and changed where no time is given', async () => {
      for (const [block, start] of FORMS) {
        assert.deepEqual((await listed(serve([DAILY, block, unread]), '2027-01-28', '2027-01-29')).filter(([name]) => name === TARGET), [[TARGET, start, 'Offsite', undefined]]);
        assert.equal((await accepted(serve([DAILY, block, unread]).client.getCalendarEventById(UID, TARGET))).event.start, start);
        for (const fields of [{ title: 'New' }, { location: 'Room 2' }, { transparency: 'free' }] as UpdateEventFields[]) await change([DAILY, block, unread], { occurrence: TARGET, ...fields });
      }
    });

    for (const [what, blocks, move] of [
      ['at another clock', [on(28, zoned('Asia/Tokyo', '20270128T070000'))]],
      ['in a zone at UTC that day', [on(28, zoned('Europe/London'))]],
      ['in a zone that is UTC', [on(28, zoned('Etc/UTC'))]],
      ['in UTC', [on(28, 'DTSTART:20270128T090000Z')]],
      ['at another floating clock', [on(28, 'DTSTART:20270128T100000')]],
      ['that is all-day', [vevent(NAME, 'DTSTART;VALUE=DATE:20270128', 'DURATION:P1D', 'SUMMARY:Offsite', 'SEQUENCE:3')], { start: '2027-01-27', end: '2027-01-28' }],
      ['with another one moved to the series\' clock that day', [EAST, on(30, 'DTSTART:20270128T090000', 'Moved')]],
    ] as Array<[string, string[][], UpdateEventFields?]>) {
      it(`leaves one ${what} to be moved and deleted`, async () => {
        await change([DAILY, ...blocks, unread], { occurrence: TARGET, start: '2027-01-28T17:30:00', ...move });
        assert.equal(await told(serve([DAILY, ...blocks, unread]).client.deleteCalendarEvent(UID, TARGET)), 'done');
      });
    }

    it('leaves one to be deleted whose neighbour the server lists the series\' own for', async () => {
      // At 20:00 UTC on the 28th, near enough to the 29th's two blocks for both to be in the answer read.
      const late = on(28, zoned('Asia/Tokyo', '20270129T050000'));
      const next = on(29, zoned(SYDNEY, '20270129T090000'), 'Next');
      const server = serve([DAILY, late, next, unread]);
      assert.equal(await told(server.client.deleteCalendarEvent(UID, TARGET)), 'done');
      assert.equal(server.writes.length, 1);
    });
  });
});

describe('whether an occurrence of a series on floating time is moved to where another starts', () => {
  const FLOATING = '2027-01-27T09:00:00';
  /** Whether the move says that another occurrence starts then, checked against a listing of the day it goes to. */
  async function shares(blocks: string[][], occurrence: string, start: string) {
    const server = serve(blocks);
    const result = await accepted(server.client.updateCalendarEvent(UID, { occurrence, start }));
    assert.equal(result.unconfirmed, undefined);
    const rows = await listed(server, start.slice(0, 10));
    assert.equal(rows.filter(([, shown]) => shown === start).length, result.sharesStart ? 2 : 1, `${start}: ${JSON.stringify(rows)}`);
    return result.sharesStart;
  }

  it('is told by the clocks shown, for one in a time zone and one that is not edited', async () => {
    // 20:00 in Sydney is 9:00 in UTC, where the calendar server puts the 29th's own.
    assert.equal(await shares([DAILY, EAST], TARGET, '2027-01-29T20:00:00'), undefined);
    assert.equal(await shares([DAILY, EAST], TARGET, '2027-01-29T09:00:00'), true);
  });

  it('is told by the clocks shown, for one on floating time and an edited one in a time zone', async () => {
    // 9:00 in Sydney is 22:00 in UTC the day before.
    assert.equal(await shares([DAILY, EAST], FLOATING, '2027-01-27T22:00:00'), undefined);
    assert.equal(await shares([DAILY, on(28, zoned(SYDNEY, '20270128T150000'))], FLOATING, '2027-01-28T15:00:00'), true);
  });

  it('is told for two on floating time, and for two that are not', async () => {
    assert.equal(await shares([DAILY], FLOATING, TARGET), true);
    assert.equal(await shares([DAILY, on(28, 'DTSTART:20270128T150000')], FLOATING, '2027-01-28T15:00:00'), true);
    assert.equal(await shares([DAILY, EAST, on(30, zoned(NEW_YORK, '20270130T120000'))], TARGET, '2027-01-31T04:00:00'), true);
  });
});
