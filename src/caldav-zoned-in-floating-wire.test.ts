// An occurrence in a time zone in a series on floating time, read and written through the calendar
// library's own reads (#343, #346). The answers Fastmail was measured to give are in
// caldav-wire-listing.test.ts.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { type UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand, property } from './testing/caldav-expansion.js';
import { dataProp, etagProp, makeFakeCalDAVServer, makeFakeServerDAVClient, multistatus, resp } from './testing/caldav-fake-server.js';
import { scheduleAddressStubs } from './testing/caldav-mock.js';
import { CAL_URL, EVENT_URL, LOGIN, SYDNEY, UID, inserted, record, vevent } from './testing/caldav-series-server.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const HOUR = 'DURATION:PT1H';
const DAYS = Array.from({ length: 60 }, (_, i) => `${new Date(Date.UTC(2027, 0, 7 + i)).toISOString().slice(0, 10).replace(/-/g, '')}T090000`);
const daily = (start: string) => vevent(start, HOUR, 'RRULE:FREQ=DAILY', 'SUMMARY:Planning', 'SEQUENCE:3');
const DAILY = daily('DTSTART:20270107T090000');
/** The occurrence of a January day at 9:00, edited to `start`; `zone` is the series'. */
const on = (day: number, start: string, title = 'Offsite', zone = '') =>
  vevent(`RECURRENCE-ID${zone}:202701${day}T090000`, start, HOUR, `SUMMARY:${title}`, 'SEQUENCE:3');
const TARGET = '2027-01-28T09:00:00';

/** A server over one record, which writes land in, that lists what `expands` gives of it. */
function serve(blocks: string[][], expands = (data: string, from: number, to: number) => expand(data, DAYS, from, to)) {
  const held = { href: EVENT_URL, data: record(blocks), etag: '"v0"' };
  const server = makeFakeCalDAVServer({ [CAL_URL]: [held] }, ({ expand: isExpanded, range }) => {
    if (!isExpanded) return undefined;
    const shown = expands(held.data, ...range!);
    const data = ['BEGIN:VCALENDAR', 'VERSION:2.0', ...shown.flat(), 'END:VCALENDAR'].join('\r\n');
    return { body: multistatus(shown.length === 0 ? '' : resp(new URL(EVENT_URL).pathname, etagProp(held.etag) + dataProp(data))) };
  });
  const writes: string[] = [];
  const client = new CalDAVCalendarClient({ username: LOGIN, password: 'x', now: () => Date.UTC(2026, 11, 1) });
  (client as any).client = makeFakeServerDAVClient([{ displayName: 'Personal', url: CAL_URL }], server, {
    ...scheduleAddressStubs([`mailto:${LOGIN}`]),
    updateCalendarObject: async ({ calendarObject: { data } }: { calendarObject: { data: string } }) => {
      writes.push(data);
      Object.assign(held, { data, etag: `"v${writes.length}"` });
      return { ok: true, status: 204, headers: new Headers({ etag: held.etag }) };
    },
  });
  return { client, writes };
}
type Server = ReturnType<typeof serve>;
/** What a write ended as: `done`, or what the caller is told. */
const told = (call: Promise<{ unconfirmed?: { failure: string }; occurrence?: { failure?: string } }>) =>
  call.then(({ unconfirmed, occurrence }) => unconfirmed?.failure ?? occurrence?.failure ?? 'done', (err: Error) => err.message);
async function listed({ client }: Server, day: string) {
  const { events } = await client.getCalendarEvents(undefined, 50, day, day);
  return events.map(e => [e.recurrenceId, e.start, e.title, e.floating]);
}

describe('one block alone for an occurrence, in an answer whose range holds the moment it is stored at', () => {
  const NEW_YORK = on(28, 'DTSTART;TZID=America/New_York:20270128T090000');
  const alone = (title: string) => (data: string, from: number, to: number) => {
    const blocks = eventBlocks(data);
    const rest = expand(record([blocks[0]]), DAYS, from, to);
    if (!blocks.some(block => property(block, 'RECURRENCE-ID'))) return rest;
    const stored = property(blocks[1], 'SUMMARY')!;
    return rest.map(block => (property(block, 'DTSTART') === 'DTSTART:20270128T090000Z' && title === 'Offsite' ? block.map(line => (line.startsWith('SUMMARY') ? stored : line)) : block));
  };

  it('is the edited one, where the server reads its zone as UTC: read, retitled and deleted', async () => {
    const calls: Array<[string, (client: Server['client']) => Promise<any>]> = [
      ['a new title', c => c.updateCalendarEvent(UID, { occurrence: TARGET, title: 'New' })],
      ['a delete', c => c.deleteCalendarEvent(UID, TARGET)],
    ];
    for (const [what, call] of calls) {
      const { client, writes } = serve([DAILY, NEW_YORK], alone('Offsite'));
      assert.equal(await told(call(client)), 'done', what);
      assert.equal(writes.length, 1, what);
    }
    const { event } = await serve([DAILY, NEW_YORK], alone('Offsite')).client.getCalendarEventById(UID, TARGET);
    assert.equal(event.title, 'Offsite');
  });

  it('is the edited one where either of two edited copies is stored at a moment the range holds', async () => {
    const elsewhere = on(28, 'DTSTART;TZID=America/New_York:20270120T090000', 'Copy');
    const { client, writes } = serve([DAILY, NEW_YORK, elsewhere], data => alone('Offsite')(record(eventBlocks(data).slice(0, 2)), Date.UTC(2027, 0, 28, 5), Date.UTC(2027, 0, 28, 23)));
    assert.deepEqual((await listed({ client, writes }, '2027-01-28')).filter(([name]) => name === TARGET), [[TARGET, '2027-01-28T20:00:00', 'Offsite', undefined]]);
  });

  it('has one row, at the time the server gives', async () => {
    for (const title of ['Offsite', 'Planning']) {
      assert.deepEqual(await listed(serve([DAILY, NEW_YORK], alone(title)), '2027-01-28'), [[TARGET, '2027-01-28T20:00:00', title, undefined]]);
    }
  });
});

describe('an occurrence in a time zone beside an edited one stored with no start', () => {
  it('is listed at its real moment', async () => {
    const none = on(29, 'LOCATION:Hall', 'None');
    const server = serve([DAILY, none, on(28, `DTSTART;TZID=${SYDNEY}:20270128T090000`)], (data, from, to) => {
      const [series, , zoned] = eventBlocks(data);
      return expand(record([series, zoned]), DAYS, from, to);
    });
    assert.deepEqual((await listed(server, '2027-01-28')).filter(([name]) => name === TARGET), [[TARGET, TARGET, 'Offsite', undefined]]);
  });
});

describe('an occurrence in a time zone stored for, and at, a day that does not exist', () => {
  it('is what a change of the rule is refused for, and is not said to be in two copies', async () => {
    const line = `;TZID=${SYDNEY}:20270230T090000`;
    const { client, writes } = serve([DAILY, vevent(`RECURRENCE-ID${line}`, `DTSTART${line}`, HOUR, 'SUMMARY:Offsite', 'SEQUENCE:3')]);
    assert.match(await told(client.updateCalendarEvent(UID, { series: true, recurrenceRule: { frequency: 'daily', count: 90 } })), /cannot be placed among the series' occurrences, so whether the new rule would leave it and another occurrence on one start cannot be checked\./);
    assert.equal(writes.length, 0);
  });
});

describe('an occurrence in a time zone at a moment that one stored after it was moved away from', () => {
  // The server empties the moment the second was moved from, 22:00 UTC on the 27th, where the zoned one was put.
  const series = vevent('DTSTART:20270107T090000', HOUR, 'RRULE:FREQ=DAILY;BYHOUR=9,22', 'SUMMARY:Planning', 'SEQUENCE:3');
  const moved = vevent('RECURRENCE-ID:20270127T220000', 'DTSTART:20270127T230000', HOUR, 'SUMMARY:Moved', 'SEQUENCE:3');
  const starts = DAYS.flatMap(day => [day, day.replace('T09', 'T22')]);
  const make = (...others: string[][]) => serve([series, on(28, `DTSTART;TZID=${SYDNEY}:20270128T090000`), ...others], (data, from, to) => expand(data, starts, from, to));

  it('is listed, read and retitled as it is stored', async () => {
    assert.deepEqual((await listed(make(moved), '2027-01-28')).filter(([name]) => name === TARGET), [[TARGET, TARGET, 'Offsite', undefined]]);
    assert.equal((await make(moved).client.getCalendarEventById(UID, TARGET)).event.title, 'Offsite');
    const { client, writes } = make(moved);
    assert.equal(await told(client.updateCalendarEvent(UID, { occurrence: TARGET, title: 'New' })), 'done');
    assert.equal(writes.length, 1);
  });

  it('is not brought into view by the order a move is stored in, beside a start that cannot be read', async () => {
    for (const start of [TARGET, '2027-01-28T12:00:00']) {
      const { client, writes } = make(moved, on(31, 'DTSTART:20270230T090000'));
      assert.match(await told(client.updateCalendarEvent(UID, { occurrence: '2027-01-30T09:00:00', start })), /cannot be worked out, because the edited occurrence of 2027-01-31T09:00:00 has a start that cannot be read/, start);
      assert.equal(writes.length, 0);
    }
  });

  it('stops no move that is not near it, edited or not, beside a start that cannot be read', async () => {
    const calls: Array<[string, string[][]]> = [['2027-01-29T09:00:00', []], ['2027-01-30T09:00:00', [on(30, 'DTSTART:20270130T100000', 'Later')]]];
    for (const [occurrence, blocks] of calls) {
      const { client, writes } = make(moved, ...blocks, on(31, 'DTSTART:20270230T090000'));
      assert.equal(await told(client.updateCalendarEvent(UID, { occurrence, start: occurrence.replace('T09', 'T12') })), 'done', occurrence);
      assert.equal(writes.length, 1);
    }
  });

  it('stays hidden behind one still at its own start, so that a third put there can be moved again beside a start that cannot be read', async () => {
    const still = vevent('RECURRENCE-ID:20270127T220000', 'DTSTART:20270127T220000', HOUR, 'SUMMARY:Still', 'SEQUENCE:3');
    const { client, writes } = make(still, on(30, 'DTSTART:20270127T220000', 'Over'), on(31, 'DTSTART:20270230T090000'));
    assert.equal(await told(client.updateCalendarEvent(UID, { occurrence: '2027-01-30T09:00:00', start: '2027-01-28T12:00:00' })), 'done');
    assert.equal(writes.length, 1);
  });
});

describe('a change of times beside a start that cannot be read, in a series on floating time', () => {
  const GUESTS = [`ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE;PARTSTAT=ACCEPTED:mailto:ann@example.com'];
  const UNREAD = on(31, 'DTSTART:20270230T090000', 'Unread');
  const pair = on(28, 'DTSTART;TZID=America/New_York:20270128T090000');

  const REFUSED = '"Planning" is a repeating event, but one occurrence of it cannot be changed here: whether that occurrence hides another one of the series cannot be worked out, '
    + 'because the edited occurrence of 2027-01-31T09:00:00 has a start that cannot be read. Give that one a start in Fastmail first. Nothing was changed.';

  for (const [who, people] of [['without guests', []], ['with guests', GUESTS]] as Array<[string, string[]]>) {
    it(`is refused before it is written to an occurrence listed beside one the server gives twice, ${who}`, async () => {
      const blocks = [DAILY, pair, on(30, 'DTSTART:20270128T150000', 'Over'), on(29, 'DTSTART:20270128T150000', 'Moved'), UNREAD];
      const { client, writes } = serve(blocks.map(block => inserted(block, ...people)));
      const times: UpdateEventFields[] = [{ start: '2027-01-29T12:00:00' }, { end: '2027-01-28T17:00:00' }];
      for (const fields of times) {
        assert.equal(await told(client.updateCalendarEvent(UID, { occurrence: '2027-01-29T09:00:00', ...fields })), REFUSED);
      }
      assert.equal(writes.length, 0);
    });
  }

  it('is refused before it is written where it moves an occurrence from elsewhere to beside one given twice', async () => {
    const { client, writes } = serve([DAILY, pair, on(23, 'DTSTART:20270121T150000', 'Over'), on(22, 'DTSTART:20270121T150000', 'Moved'), UNREAD]);
    assert.equal(await told(client.updateCalendarEvent(UID, { occurrence: '2027-01-22T09:00:00', start: '2027-01-28T12:00:00' })), REFUSED);
    assert.equal(writes.length, 0);
  });

  for (const [zone, over] of [['America/New_York', '20270128T140000'], [SYDNEY, '20270127T220000']]) {
    const hiding = [DAILY, on(28, `DTSTART;TZID=${zone}:20270128T090000`), on(30, `DTSTART:${over}`, 'Over'), UNREAD];
    const occurrence = '2027-01-30T09:00:00';

    it(`is refused before it is written, and in a preview, where it moves the one that hides an occurrence in ${zone}`, async () => {
      for (const people of [[], GUESTS]) {
        for (const start of [TARGET, '2027-01-28T12:00:00', '2027-02-05T09:00:00']) {
          for (const dryRun of [true, false]) {
            const { client, writes } = serve(hiding.map(block => inserted(block, ...people)));
            assert.equal(await told(client.updateCalendarEvent(UID, { occurrence, start }, { dryRun })), REFUSED, `${start} ${dryRun}`);
            assert.equal(writes.length, 0);
          }
        }
      }
    });

    it(`is made where it leaves the one that hides an occurrence in ${zone} at its start, or is to another`, async () => {
      const calls: Array<[string, UpdateEventFields]> = [
        [occurrence, { end: `2027-01-${over.slice(6, 8)}T23:30:00` }],
        ['2027-01-29T09:00:00', { start: '2027-01-29T12:00:00' }],
      ];
      for (const [named, fields] of calls) {
        const { client, writes } = serve([...hiding, on(29, 'DTSTART:20270129T100000', 'Other')]);
        assert.equal(await told(client.updateCalendarEvent(UID, { occurrence: named, ...fields })), 'done', named);
        assert.equal(writes.length, 1);
      }
    });
  }

  it('is made where it moves one that hides an occurrence whose clock is UTC, which has no other block', async () => {
    const { client, writes } = serve([vevent('DTSTART:20270107T090000', HOUR, 'RRULE:FREQ=DAILY;WKST=SU', 'SUMMARY:Planning', 'SEQUENCE:3'),
      on(28, 'DTSTART;TZID=Europe/London:20270128T090000'), on(30, 'DTSTART:20270128T090000', 'Over'), UNREAD]);
    assert.equal(await told(client.updateCalendarEvent(UID, { occurrence: '2027-01-30T09:00:00', start: '2027-01-28T12:00:00' })), 'done');
    assert.equal(writes.length, 1);
  });

  it('is refused where the hidden one has a second edited copy in a zone that cannot be resolved', async () => {
    const copy = on(28, 'DTSTART;TZID=Mars/Olympus:20270128T090000', 'Copy');
    const blocks = [DAILY, pair, copy, on(30, 'DTSTART:20270128T140000', 'Over')];
    const { client, writes } = serve(blocks, (data, from, to) => expand(record(eventBlocks(data).filter(block => !block.includes('SUMMARY:Copy'))), DAYS, from, to));
    assert.equal(await told(client.updateCalendarEvent(UID, { occurrence: '2027-01-30T09:00:00', start: '2027-01-28T12:00:00' })), REFUSED.replace('2027-01-31', '2027-01-28'));
    assert.equal(writes.length, 0);
  });

  it('is written and put back where the one it hides is at another clock than the series gave it (#341)', async () => {
    const { client, writes } = serve([DAILY, on(28, 'DTSTART;TZID=Asia/Tokyo:20270128T070000'), on(30, 'DTSTART:20270127T220000', 'Over'), UNREAD]);
    assert.match(await told(client.updateCalendarEvent(UID, { occurrence: '2027-01-30T09:00:00', start: '2027-01-28T12:00:00' })), /shows another occurrence of the series changed too\. The series was put back as it was\.$/);
    assert.equal(writes.length, 2);
  });

  it('leaves another occurrence to be deleted, and one with no edit to be moved', async () => {
    const blocks = [DAILY, pair, on(29, 'DTSTART:20270128T170000', 'Moved'), UNREAD];
    const calls: Array<[string, (client: Server['client']) => Promise<any>]> = [
      ['a delete', c => c.deleteCalendarEvent(UID, '2027-01-29T09:00:00')],
      ['a move', c => c.updateCalendarEvent(UID, { occurrence: '2027-01-27T09:00:00', start: '2027-01-27T12:00:00' })],
    ];
    for (const [what, call] of calls) {
      const { client, writes } = serve(blocks);
      assert.equal(await told(call(client)), 'done', what);
      assert.equal(writes.length, 1, what);
    }
  });

  it('is made where the answer around it holds only the series\' own of the zoned one', async () => {
    // It reaches 11:00 UTC on the 28th: past the series' own at 09:00, short of the edited one at 14:00.
    const { client, writes } = serve([DAILY, pair, on(27, 'DTSTART:20270127T210000', 'Moved'), UNREAD]);
    assert.equal(await told(client.updateCalendarEvent(UID, { occurrence: '2027-01-27T09:00:00', start: '2027-01-27T20:00:00' })), 'done');
    assert.equal(writes.length, 1);
  });

  it('leaves a zoned occurrence that another hides to be read, as it is stored', async () => {
    const sydney = on(28, `DTSTART;TZID=${SYDNEY}:20270128T090000`);
    for (const over of ['DTSTART:20270127T220000', 'DTSTART:20270127T220000Z']) {
      const blocks = [DAILY, sydney, on(30, over, 'Over'), UNREAD];
      const { event } = await serve(blocks).client.getCalendarEventById(UID, TARGET).catch((err: Error) => assert.fail(`refused: ${err.message}`));
      assert.deepEqual([event.title, event.start, event.end], ['Offsite', TARGET, '2027-01-28T10:00:00'], over);
    }
  });
});

describe('a move to the start the series gave a zoned occurrence, where the series\' own is listed, beside a start that cannot be read', () => {
  const GUESTS = [`ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE;PARTSTAT=ACCEPTED:mailto:ann@example.com'];
  const named = (name: string, start: string, title: string) => vevent(`RECURRENCE-ID:${name}`, start, HOUR, `SUMMARY:${title}`, 'SEQUENCE:3');
  const UNREAD = named('20270216T090000', 'DTSTART:20270230T090000', 'Unread');
  const twiceADay = vevent('DTSTART:20270107T090000', HOUR, 'RRULE:FREQ=DAILY;BYHOUR=9,22', 'SUMMARY:Planning', 'SEQUENCE:3');
  const [newYork, sydney] = ['America/New_York', SYDNEY].map(zone => on(28, `DTSTART;TZID=${zone}:20270128T090000`));
  const startsThen = 'another occurrence of the series starts then, the calendar server would show only one of them, and the other';
  const startsApart = 'the calendar server would put it and another occurrence of the series at one moment, though they start at different times, and would show only one of them, and the other';
  const refusal = (occurrence: string, why: string) => `Occurrence "${occurrence}" of "Planning" cannot be moved to start at "${TARGET}": ${why} cannot be worked out beside the edited occurrence of `
    + '2027-02-16T09:00:00, whose start cannot be read. Nothing was changed.';
  const cases: Array<[string, string, string[][], string?]> = [
    ['one that alone hides it', '2027-01-30T09:00:00', [DAILY, newYork, on(30, 'DTSTART:20270128T140000', 'Mover'), UNREAD]],
    ['one that hides it with another in UTC', '2027-01-27T09:00:00', [DAILY, sydney, on(29, 'DTSTART:20270127T220000Z', 'Third'), on(27, 'DTSTART:20270127T220000', 'Mover'), UNREAD], startsThen],
    ['one that hides it with another', '2027-01-30T09:00:00', [DAILY, newYork, named('20270203T090000', 'DTSTART:20270128T140000', 'Third'), on(30, 'DTSTART:20270128T140000', 'Mover'), UNREAD], startsThen],
    ['one with no edit', '2027-01-26T09:00:00', [twiceADay, UNREAD, sydney, named('20270203T090000', 'DTSTART:20270127T220000', 'Third'), named('20270127T220000', 'DTSTART:20270127T190000', 'Moved')], startsThen],
    ['one with no edit, where the zoned one is listed at the same clock', '2027-01-26T09:00:00', [DAILY, sydney, UNREAD], startsThen],
    ['one with no edit, where the zoned one is listed at another clock', '2027-01-26T09:00:00', [DAILY, newYork, UNREAD], startsApart],
  ];
  for (const [what, occurrence, blocks, why] of cases) {
    it(`is refused before it is written, for ${what}`, async () => {
      const starts = blocks[0] === twiceADay ? DAYS.flatMap(day => [day, day.replace('T09', 'T22')]) : DAYS;
      for (const [people, dryRun] of [[[], false], [GUESTS, false], [[], true]] as Array<[string[], boolean]>) {
        const { client, writes } = serve(blocks.map(block => inserted(block, ...people)), (data, from, to) => expand(data, starts, from, to));
        const message = await told(client.updateCalendarEvent(UID, { occurrence, start: TARGET }, { dryRun }));
        if (why === undefined) assert.match(message, /whether that occurrence hides another one of the series cannot be worked out/);
        else assert.equal(message, refusal(occurrence, why), `${people.length} ${dryRun}`);
        assert.equal(writes.length, 0);
      }
    });
  }

  it('says that another starts then where the server lists two at that moment and one is shown at the new start', async () => {
    // Fastmail lists one at any moment; this answer holds both.
    const [same, other] = [on(30, 'DTSTART:20270128T150000', 'Same'), on(29, `DTSTART;TZID=${SYDNEY}:20270129T020000`, 'Other')];
    const { client, writes } = serve([DAILY, same, other, UNREAD], (data, from, to) => {
      const [series, one, two] = eventBlocks(data);
      return [...expand(record([series, one]), DAYS, from, to), ...expand(record([series, two]), DAYS, from, to).filter(block => block.includes('SUMMARY:Other'))]
        .filter(block => property(block, 'RECURRENCE-ID') !== 'RECURRENCE-ID:20270129T090000Z' || block.includes('SUMMARY:Other'));
    });
    const start = '2027-01-28T15:00:00';
    assert.equal(await told(client.updateCalendarEvent(UID, { occurrence: '2027-01-26T09:00:00', start })), refusal('2027-01-26T09:00:00', startsThen).replace(TARGET, start));
    assert.equal(writes.length, 0);
  });

  it('is made where every start can be read, and in a series that is not on floating time', async () => {
    const zone = `;TZID=${SYDNEY}`;
    const zoned = [daily(`DTSTART${zone}:20270107T090000`), on(28, 'DTSTART:20270128T090000', 'Offsite', zone), on(31, 'DTSTART:20270230T090000', 'Unread', zone)];
    for (const [what, blocks] of [['read', [DAILY, newYork]], ['zoned', zoned]] as Array<[string, string[][]]>) {
      const { client, writes } = serve(blocks);
      assert.equal(await told(client.updateCalendarEvent(UID, { occurrence: '2027-01-26T09:00:00', start: TARGET })), 'done', what);
      assert.equal(writes.length, 1);
    }
  });
});

describe('a move to the clock of an occurrence whose moment is 14 hours later (#346)', () => {
  const EAST = 'Pacific/Kiritimati';
  for (const [what, blocks, occurrence, start] of [
    ['in a series on floating time', [DAILY, on(28, 'DTSTART;TZID=Asia/Tokyo:20270128T070000')], TARGET, '2027-01-29T09:00:00'],
    ['in a series in a time zone', [daily(`DTSTART;TZID=${EAST}:20270107T090000`), on(30, 'DTSTART:20270131T150000', 'Offsite', `;TZID=${EAST}`)], TARGET, '2027-01-31T15:00:00'],
  ] as Array<[string, string[][], string, string]>) {
    it(`says that the two share a start, ${what}`, async () => {
      setDefaultTimezone(EAST);
      try {
        const server = serve(blocks);
        const { sharesStart, unconfirmed } = await server.client.updateCalendarEvent(UID, { occurrence, start }).catch((err: Error) => assert.fail(err.message));
        assert.equal(unconfirmed, undefined);
        assert.equal((await listed(server, start.slice(0, 10))).filter(row => row[1] === start).length, 2);
        assert.equal(sharesStart, true);
      } finally { setDefaultTimezone(SYDNEY); }
    });
  }

  it('says so for one the server leaves out behind another there', async () => {
    setDefaultTimezone(EAST);
    try {
      const server = serve([DAILY, on(28, 'DTSTART;TZID=Asia/Tokyo:20270128T070000'), on(30, 'DTSTART:20270129T090000Z', 'Over')]);
      const start = '2027-01-29T09:00:00';
      const { sharesStart, unconfirmed } = await server.client.updateCalendarEvent(UID, { occurrence: TARGET, start });
      assert.equal(unconfirmed, undefined);
      assert.equal((await listed(server, '2027-01-29')).filter(row => row[1] === start).length, 2);
      assert.equal(sharesStart, true);
    } finally { setDefaultTimezone(SYDNEY); }
  });

  it('is refused where the answer at that clock, or the one around the new start, cannot be used', async () => {
    const nameless = [vevent('DTSTART:20270129T093000Z', HOUR, 'SUMMARY:Planning')];
    const twice = [vevent('DTSTART:20270128T060000Z', 'RECURRENCE-ID:20270128T090000Z', HOUR), vevent('DTSTART:20270128T070000Z', 'RECURRENCE-ID:20270128T090000Z', HOUR)];
    setDefaultTimezone(EAST);
    try {
      for (const [isAroundUsable, why] of [[true, /does not say which occurrence one of its entries is/], [false, /holds one occurrence more than once/]] as Array<[boolean, RegExp]>) {
        const { client, writes } = serve([DAILY, on(28, 'DTSTART;TZID=Asia/Tokyo:20270128T070000')], (data, from, to) => {
          if (to - from === 1000) return nameless;
          return !isAroundUsable && from === Date.UTC(2027, 0, 28, 5) ? twice : expand(data, DAYS, from, to);
        });
        assert.match(await told(client.updateCalendarEvent(UID, { occurrence: TARGET, start: '2027-01-29T09:00:00' })), why);
        assert.equal(writes.length, 0);
      }
    } finally { setDefaultTimezone(SYDNEY); }
  });

  it('is not refused for what the server has at that clock alone', async () => {
    setDefaultTimezone(EAST);
    try {
      const { client, writes } = serve([DAILY, on(28, 'DTSTART;TZID=Europe/London:20270128T090000'), on(29, `DTSTART;TZID=${SYDNEY}:20270129T090000`), on(31, 'DTSTART:20270230T090000')]);
      assert.equal(await told(client.updateCalendarEvent(UID, { occurrence: TARGET, start: '2027-01-29T09:00:00' })), 'done');
      assert.equal(writes.length, 1);
    } finally { setDefaultTimezone(SYDNEY); }
  });
});
