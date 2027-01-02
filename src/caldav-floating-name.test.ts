// An edited occurrence whose name has no time zone, in a series that has one, as another calendar program stores it (#343).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { type UpdateEventFields } from './caldav-write-results.js';
import { updateCalendarEventContent } from './caldav-write-text.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand, property } from './testing/caldav-expansion.js';
import { dataProp, etagProp, makeFakeCalDAVServer, makeFakeServerDAVClient, multistatus, resp } from './testing/caldav-fake-server.js';
import { scheduleAddressStubs } from './testing/caldav-mock.js';
import { CAL_URL, EVENT_URL, LOGIN, SYDNEY, UID, at, inserted, record, settledBody, vevent } from './testing/caldav-series-server.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const DAYS = Array.from({ length: 10 }, (_, i) => `201302${String(4 + i).padStart(2, '0')}T130000`);
const SERIES = vevent(at('DTSTART', '20130204T130000'), at('DTEND', '20130204T140000'), 'RRULE:FREQ=DAILY;COUNT=10', 'SUMMARY:Planning', 'SEQUENCE:0');
const EDITED = vevent('RECURRENCE-ID:20130206T130000', at('DTSTART', '20130206T150000'), at('DTEND', '20130206T160000'), 'SUMMARY:Offsite', 'SEQUENCE:0');
const NAMED = '2013-02-06T13:00:00';

/** What the server lists of `data` from one moment to another. */
type Shows = (data: string, from: number, to: number) => string[][];
const on = (days: string[]): Shows => (data, from, to) => expand(data, days, from, to);
/** A server over one record, read through the calendar library; a write lands in it as `stores` gives it. */
function serve(blocks: string[][] = [SERIES, EDITED], status = 204, stores = (data: string) => data, shows = on(DAYS), beside: string[][] = [], as = (data: string) => data) {
  const held = { href: EVENT_URL, data: as(record(blocks)), etag: '"v0"' };
  const others = beside.map((block, i) => ({ href: `${CAL_URL}other${i}.ics`, data: record([block]), etag: '"o0"' }));
  const objects = [held, ...others];
  const server = makeFakeCalDAVServer({ [CAL_URL]: objects }, ({ expand: isExpanded, range }) => {
    if (!isExpanded) return undefined;
    const shown = objects.length === 0 ? [] : shows(held.data, ...range!);
    const data = ['BEGIN:VCALENDAR', 'VERSION:2.0', ...shown.flat(), 'END:VCALENDAR'].join('\r\n');
    return { body: multistatus((shown.length === 0 ? '' : resp(new URL(EVENT_URL).pathname, etagProp(held.etag) + dataProp(data)))
      + others.map(o => resp(new URL(o.href).pathname, etagProp(o.etag) + dataProp(o.data))).join('')) };
  });
  const writes: string[] = [];
  const client = new CalDAVCalendarClient({ username: LOGIN, password: 'x', now: () => Date.UTC(2013, 0, 1) });
  (client as any).client = makeFakeServerDAVClient([{ displayName: 'Personal', url: CAL_URL }], server, {
    ...scheduleAddressStubs([`mailto:${LOGIN}`]),
    updateCalendarObject: async ({ calendarObject: { data } }: { calendarObject: { data: string } }) => {
      writes.push(data);
      if (status !== 204) return { ok: false, status, statusText: 'No', headers: new Headers() };
      Object.assign(held, { data: stores(data), etag: `"v${writes.length}"` });
      return { ok: true, status, headers: new Headers({ etag: held.etag }) };
    },
    deleteCalendarObject: async () => { writes.push('deleted'); objects.length = 0; return { ok: true, status: 204, headers: new Headers() }; },
    createCalendarObject: async ({ filename, iCalString }: { filename: string; iCalString: string }) => {
      writes.push(iCalString);
      objects.push({ href: `${CAL_URL}${filename}`, data: stores(iCalString), etag: '"n0"' });
      return { ok: true, status: 201, headers: new Headers() };
    },
  });
  return { client, writes };
}
type Server = ReturnType<typeof serve>;

async function listed({ client }: Server, from: string, to = from) {
  const { events } = await client.getCalendarEvents(undefined, 50, from, to);
  return events.map(e => [e.recurrenceId, e.start, e.title, e.floating]);
}

describe('an edited occurrence named with no time zone, in a series that has one', () => {
  it('is what the server lists beside the series\' own', () => {
    const shown = expand(record([SERIES, EDITED]), DAYS, Date.UTC(2013, 1, 5, 13), Date.UTC(2013, 1, 6, 13));
    assert.deepEqual(shown.map(block => [property(block, 'DTSTART'), property(block, 'RECURRENCE-ID')]), [
      ['DTSTART:20130206T020000Z', 'RECURRENCE-ID:20130206T020000Z'],
      ['DTSTART:20130206T040000Z', 'RECURRENCE-ID:20130206T130000Z'],
    ]);
  });

  it('has one row, at its stored start', async () => {
    assert.deepEqual(await listed(serve(), '2013-02-06'), [[NAMED, '2013-02-06T15:00:00', 'Offsite', undefined]]);
  });

  it('is read, and so is every other', async () => {
    for (const day of DAYS) {
      const name = `${day.slice(0, 4)}-${day.slice(4, 6)}-${day.slice(6, 8)}T13:00:00`;
      const { event } = await serve().client.getCalendarEventById(UID, name);
      assert.deepEqual([event.title, event.start], name === NAMED ? ['Offsite', '2013-02-06T15:00:00'] : ['Planning', name]);
    }
  });
});

const TWIN = EDITED.map(line => line.replace('RECURRENCE-ID:', `RECURRENCE-ID;TZID=${SYDNEY}:`));
const NEXT = '2013-02-07T13:00:00';
const HOUR_LATER = { start: '2013-02-06T17:00:00', end: '2013-02-06T18:00:00' };
const withoutNameZones = (data: string) => data.replace(/^RECURRENCE-ID;TZID=[^:]+:/gm, 'RECURRENCE-ID:');
type Call = (client: Server['client']) => Promise<object>;
const update = (fields: UpdateEventFields, dryRun = false): Call => client => client.updateCalendarEvent(UID, fields, { dryRun });
const CALLS: Array<[string, Call]> = [
  ['a new title', update({ occurrence: NAMED, title: 'New' })],
  ['another time', update({ occurrence: NAMED, ...HOUR_LATER })],
  ['floating time', update({ occurrence: NAMED, start: NAMED, end: '2013-02-06T14:00:00', timeZone: 'floating' })],
  ['a delete', client => client.deleteCalendarEvent(UID, NAMED)],
  ['a preview', update({ occurrence: NAMED, ...HOUR_LATER }, true)],
  ['a new title for the one after it', update({ occurrence: NEXT, title: 'New' })],
  ['a move of the one after it to its start', update({ occurrence: NEXT, start: '2013-02-06T15:00:00' })],
  ['a delete of the one after it', client => client.deleteCalendarEvent(UID, NEXT)],
  ['a new title for all', update({ series: true, title: 'New' })],
  ['a later time for all', update({ series: true, start: '2013-02-04T14:00:00', end: '2013-02-04T15:00:00' })],
  ['floating time for all', update({ series: true, start: '2013-02-04T13:00:00', end: '2013-02-04T14:00:00', timeZone: 'floating' })],
  ['no repeat', update({ series: true, clearFields: ['recurrenceRule'] })],
  ['a delete of all', client => client.deleteCalendarEvent(UID, undefined, undefined, { series: true })],
  ['a new title from it on', update({ fromOccurrence: NAMED, title: 'New' })],
  ['a new title from the one after it on', update({ fromOccurrence: NEXT, title: 'New' })],
  ['a delete from it on', client => client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence: NAMED })],
  ['a delete from the one after it on', client => client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence: NEXT })],
];

/** `settledBody`, with the stamp a reply writes on its attendee line settled too: two calls can fall either side of a second (#369). */
const settled = (body: string) => settledBody(body).map(line => line.replace(/;X-DTSTAMP=\d{8}T\d{6}Z/g, ';X-DTSTAMP=now'));

it('two bodies whose reply stamps are a second apart compare equal', () => {
  const [sent, secondLater] = ['20261231T170706Z', '20261231T170707Z'].map(stamp =>
    settled(record([inserted(SERIES, `ATTENDEE;PARTSTAT=DECLINED;X-DTSTAMP=${stamp}:mailto:${LOGIN}`)])));
  assert.deepEqual(sent, secondLater);
});

describe('a call on a series with an occurrence named with no time zone', () => {
  const GUESTS = [`ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE;PARTSTAT=ACCEPTED:mailto:ann@example.com'];
  const INVITED = ['ORGANIZER:mailto:boss@example.com', `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${LOGIN}`];
  const outcome = async (call: Call, blocks: string[][], stores?: (data: string) => string) => {
    const server = serve(blocks, 204, stores);
    const result = await call(server.client).catch((err: Error) => ({ error: err.message }));
    const before = record(blocks);
    // The record handed back is the one the server held.
    const told = JSON.stringify(result, (key, value) => (key === 'previousICalendar' ? value.trimEnd() === before || value : value)).replace(/\d{10,}-[a-z0-9]+@fastmail-mcp/g, 'NEW');
    return { told, written: server.writes.map(settled), listed: await listed(server, '2013-02-01', '2013-02-20') };
  };

  for (const [who, people] of [['with no guests', []], ['with guests', GUESTS], ['someone else organises', INVITED]] as Array<[string, string[]]>) {
    for (const [what, call] of CALLS) {
      it(`does for ${what} what it does where that one is named in the series' zone, ${who}`, async () => {
        const [stored, twin] = await Promise.all([EDITED, TWIN].map(block => outcome(call, [SERIES, block].map(b => inserted(b, ...people)))));
        assert.deepEqual(stored, twin);
      });

      // Neither can be read after such a write: an occurrence not edited before, and a name beside a start on floating time.
      const isNotDone = who !== 'someone else organises' && ['a new title for the one after it', 'floating time'].includes(what);
      it(`${isNotDone ? 'does not call done' : 'tells the same of'} ${what} where the server stores each name with no time zone, ${who}`, async () => {
        const blocks = [SERIES, EDITED].map(b => inserted(b, ...people));
        const [asSent, unzoned] = await Promise.all([undefined, withoutNameZones].map(stores => outcome(call, blocks, stores)));
        if (isNotDone) assert.match(unzoned.told, who === 'with guests' ? /Not as asked: .* was written, but after the write/ : /Nothing was changed: .*The series was put back as it was/);
        else assert.deepEqual(unzoned, asSent);
      });
    }
  }

  it('does what it does for the zoned name where an invitation has an extra date that only repeats the rule\'s', async () => {
    const repeated = inserted(SERIES, at('RDATE', '20130207T130000'), ...INVITED);
    for (const [what, call] of [['a read', client => client.getCalendarEventById(UID, NAMED)], ...CALLS] as typeof CALLS) {
      const [stored, twin] = await Promise.all([EDITED, TWIN].map(block => outcome(call, [repeated, inserted(block, ...INVITED)])));
      assert.deepEqual(stored, twin, what);
    }
    const { event } = await serve([repeated, inserted(EDITED, ...INVITED)]).client.getCalendarEventById(UID, NAMED);
    assert.equal(event.title, 'Offsite');
  });

  it('confirms an answer to all of an invitation, which keeps the name as it is stored', async () => {
    const { client, writes } = serve([SERIES, EDITED].map(b => inserted(b, ...INVITED)));
    const result = await client.respondToCalendarEvent(UID, 'declined', { series: true });
    assert.deepEqual([property(eventBlocks(writes[0])[1], 'RECURRENCE-ID'), result.unconfirmed], ['RECURRENCE-ID:20130206T130000', undefined]);
  });

  it('is not read where an extra date is one the rule does not give', async () => {
    const extra = inserted(SERIES, at('RDATE', '20130207T170000'), ...INVITED);
    assert.equal((await listed(serve([extra, inserted(EDITED, ...INVITED)]), '2013-02-06')).length, 2);
  });

  it('writes the name in the series\' zone, and then lists one row for each day', async () => {
    const server = serve();
    const result = await server.client.updateCalendarEvent(UID, { occurrence: NAMED, ...HOUR_LATER });
    assert.equal(result.unconfirmed, undefined);
    assert.doesNotMatch((updateCalendarEventContent(result, '')[0] as { text: string }).text, /Not (?:as asked|confirmed)/);
    const [series, edited] = eventBlocks(server.writes[0]);
    assert.deepEqual(['RECURRENCE-ID', 'DTSTART', 'SEQUENCE'].map(name => property(edited, name)), [at('RECURRENCE-ID', '20130206T130000'), at('DTSTART', '20130206T170000'), 'SEQUENCE:1']);
    assert.equal(property(series, 'SEQUENCE'), 'SEQUENCE:1');
    const rows = await listed(server, '2013-02-01', '2013-02-20');
    assert.deepEqual([rows.length, rows[2]], [10, [NAMED, '2013-02-06T17:00:00', 'Offsite', undefined]]);
  });

  it('deletes it, and leaves nothing on its day', async () => {
    const server = serve();
    const { occurrence } = await server.client.deleteCalendarEvent(UID, NAMED);
    assert.deepEqual([occurrence!.failure, occurrence!.wasEdited, occurrence!.previousICalendar.trimEnd()], [undefined, true, record([SERIES, EDITED])]);
    const [series, ...rest] = eventBlocks(server.writes[0]);
    assert.deepEqual([property(series, 'EXDATE'), rest], [at('EXDATE', '20130206T130000'), []]);
    assert.deepEqual(await listed(server, '2013-02-06'), []);
  });

  // Measured: docs/fastmail-action-availability.md, "An occurrence named with no time zone".
  const [first, before] = ['20130204T130000', '20130205T130000'];
  const named = at('RECURRENCE-ID', '20130206T130000');
  const asWebApp: Array<[string, UpdateEventFields, string[], Array<Array<[string | undefined, string, string, number]>>]> = [
    ['all', { series: true }, [], [[[undefined, first, 'New', 1], [named, '20130206T150000', 'New', 1]]]],
    ['the day before and all after it', { fromOccurrence: '2013-02-05T13:00:00' }, [],
      [[[undefined, before, 'New', 0], [named, '20130206T150000', 'New', 0]], [[undefined, first, 'Planning', 1]]]],
    ['the day before alone, with a guest', { occurrence: '2013-02-05T13:00:00' }, GUESTS,
      [[[undefined, first, 'Planning', 0], [named, '20130206T150000', 'Planning', 0], [at('RECURRENCE-ID', before), before, 'New', 0]]]],
  ];
  for (const [what, reach, people, expected] of asWebApp) {
    it(`stores a new title for ${what} in the blocks and under the names the web app does`, async () => {
      const edited = EDITED.map(line => line.replace('Offsite', 'Planning'));
      const { client, writes } = serve([SERIES, edited].map(block => inserted(block, ...people)));
      await client.updateCalendarEvent(UID, { ...reach, title: 'New' });
      assert.deepEqual(
        writes.map(data => eventBlocks(data).map(block => ['RECURRENCE-ID', 'DTSTART', 'SUMMARY', 'SEQUENCE'].map(name => property(block, name)))),
        expected.map(blocks => blocks.map(([name, start, title, sequence]) => [name, at('DTSTART', start), `SUMMARY:${title}`, `SEQUENCE:${sequence}`])),
      );
    });
  }

  it('reads as unchanged where a write that gave an error was not stored', async () => {
    for (const call of [update({ occurrence: NAMED, title: 'New' }), update({ occurrence: NAMED, ...HOUR_LATER }), (client => client.deleteCalendarEvent(UID, NAMED)) as Call]) {
      await assert.rejects(call(serve(undefined, 412).client), (err: Error & { previousICalendar?: string }) => {
        assert.match(err.message, /the series read as unchanged just afterwards/);
        assert.equal(err.previousICalendar!.trimEnd(), record([SERIES, EDITED]));
        return true;
      });
    }
    // Listed on the day of the one changed, far from the series' own.
    const away = EDITED.map(line => line.replace(/^(DT\w+;.*:)20130206/, '$120130212'));
    await assert.rejects(update({ occurrence: '2013-02-12T13:00:00', title: 'New' })(serve([SERIES, away], 412).client), /the series read as unchanged just afterwards/);
  });
});

describe('an occurrence named with no time zone beside another edited one at either moment its name can be read as', () => {
  // Midnight in Sydney on the 7th is 13:00 in UTC on the 6th.
  const other = (name: string, start: string) => vevent(at('RECURRENCE-ID', name), at('DTSTART', start), 'DURATION:PT1H', 'SUMMARY:Other', 'SEQUENCE:0');

  it('is not read, since the two cannot be told apart', async () => {
    for (const [name, start] of [['20130206T130000', '20130206T180000'], ['20130207T000000', '20130207T090000'], ['20130208T130000', '20130207T000000']]) {
      const { client, writes } = serve([SERIES, EDITED, other(name, start)]);
      for (const call of [client.getCalendarEventById(UID, NAMED), client.updateCalendarEvent(UID, { occurrence: NAMED, title: 'New' }), client.deleteCalendarEvent(UID, NAMED)]) {
        await assert.rejects(call, /which occurrence an edited occurrence "20130206T130000" replaces cannot be read/, `${name} ${start}`);
      }
      assert.equal(writes.length, 0);
    }
  });

  it('is not read where another starts at the moment it names, since the name written in the zone would hide that one', async () => {
    const early = other('20130209T130000', '20130206T130000');
    for (const blocks of [[SERIES, early, EDITED], [SERIES, EDITED, early]]) {
      const { client, writes } = serve(blocks);
      await assert.rejects(client.updateCalendarEvent(UID, { occurrence: '2013-02-11T13:00:00', title: 'New' }), /which occurrence an edited occurrence "20130206T130000" replaces cannot be read/);
      assert.equal(writes.length, 0);
    }
  });
});

describe('a change of an occurrence that starts at midnight', () => {
  const days = Array.from({ length: 6 }, (_, i) => `201310${24 + i}T000000`);
  const nightly = vevent(at('DTSTART', days[0]), 'DURATION:PT1H', 'RRULE:FREQ=DAILY;COUNT=6', 'SUMMARY:Planning', 'SEQUENCE:0');
  const edited = vevent(`RECURRENCE-ID:${days[1]}`, at('DTSTART', days[1]), 'DURATION:PT1H', 'SUMMARY:Offsite', 'SEQUENCE:0');

  it('is confirmed where the server stores its name with no time zone', async () => {
    const { client, writes } = serve([nightly, edited], 204, withoutNameZones, on(days));
    const result = await client.updateCalendarEvent(UID, { occurrence: '2013-10-25T00:00:00', title: 'New' });
    assert.deepEqual([writes.length, result.unconfirmed], [1, undefined]);
  });
});

describe('the row of an occurrence named with no time zone', () => {
  const rows = async (blocks: string[][], from: string, to = from) => (await serve(blocks).client.getCalendarEvents(undefined, 50, from, to)).events;
  const moved = (start: string, end: string, of = EDITED) => of.map(line => (line.startsWith('DTSTART') ? at('DTSTART', start) : line.startsWith('DTEND') ? at('DTEND', end) : line));

  it('is the one it has where it is named in the series\' zone', async () => {
    const places: Array<[string, string]> = [['20130206T150000', '20130206T160000'], ['20130206T130000', '20130206T143000'], ['20130207T000000', '20130207T010000'], ['20130216T090000', '20130216T100000']];
    for (const [start, end] of places) {
      const [stored, twin] = [EDITED, TWIN].map(of => [SERIES, moved(start, end, of)]);
      for (const [from, to] of [['2013-02-01', '2013-02-20'], ['2013-02-06', '2013-02-06'], ['2013-02-06T12:00:00', '2013-02-06T14:00:00']]) {
        assert.deepEqual(await rows(stored, from, to), await rows(twin, from, to), `${start} ${from}`);
      }
      assert.deepEqual((await serve(stored).client.getCalendarEventById(UID, NAMED)).event, (await serve(twin).client.getCalendarEventById(UID, NAMED)).event, start);
    }
  });
});

describe('an occurrence named with no time zone, in a record with a name or a start stored wrongly', () => {
  const alarm = ['BEGIN:VALARM', 'ACTION:DISPLAY', 'TRIGGER:-PT5M', 'RECURRENCE-ID:20130209T130000', 'END:VALARM'];
  const inAlarm = vevent(at('DTSTART', '20130209T150000'), 'DURATION:PT1H', 'SUMMARY:Alarmed', 'SEQUENCE:0', ...alarm);

  it('is read, and a block whose only name is in its alarm is left as it was', async () => {
    const server = serve([SERIES, inAlarm, EDITED]);
    const rows = await listed(server, '2013-02-06').catch(String);
    assert.deepEqual(rows, [[NAMED, '2013-02-06T15:00:00', 'Offsite', undefined]]);
    await server.client.updateCalendarEvent(UID, { series: true, title: 'New' });
    const [, other, edited] = eventBlocks(server.writes[0]);
    assert.deepEqual([property(edited, 'RECURRENCE-ID'), other.filter(line => line.startsWith('RECURRENCE-ID'))], [at('RECURRENCE-ID', '20130206T130000'), ['RECURRENCE-ID:20130209T130000']]);
  });

  it('is left as it was where it has two names', async () => {
    const twice = EDITED.flatMap(line => (line.startsWith('RECURRENCE-ID') ? [line, 'RECURRENCE-ID:20130207T130000'] : line));
    assert.equal((await listed(serve([SERIES, twice]), '2013-02-06')).length, 2);
  });

  it('fails no listing where the start of the series has a parameter that cannot be read', async () => {
    const fault = SERIES.map(line => line.replace(/^DTSTART;/, 'DTSTART;X-NOTE=a"b";'));
    await assert.doesNotReject(listed(serve([fault, EDITED]), '2013-02-06'));
  });
});

describe('a name that is not one with no time zone at the series\' clock', () => {
  const named = (line: string) => EDITED.map(own => (own.startsWith('RECURRENCE-ID') ? line : own));
  const retitle = update({ occurrence: '2013-02-11T13:00:00', title: 'New' });

  it('is not read by its digits where it has another zone', async () => {
    assert.equal((await listed(serve([SERIES, named('RECURRENCE-ID;TZID=Asia/Tokyo:20130206T130000')]), '2013-02-06')).length, 2);
  });

  it('is refused with a parameter that cannot be read, which could hide a zone', async () => {
    const { client, writes } = serve([SERIES, named('RECURRENCE-ID;X-NOTE=a"b":20130206T130000')]);
    await assert.rejects(retitle(client), /which occurrence an edited occurrence.* replaces cannot be read/);
    assert.equal(writes.length, 0);
  });

  it('is refused where it is for every later occurrence too', async () => {
    const { client, writes } = serve([SERIES, named('RECURRENCE-ID;RANGE=THISANDFUTURE:20130206T130000')]);
    await assert.rejects(retitle(client), /an edited occurrence applies to a range of occurrences/);
    assert.equal(writes.length, 0);
  });
});

it('an occurrence the server lists at another start than the record has is not taken for the one so named', async () => {
  const anHourOn: Shows = (...asked) => on(DAYS)(...asked).map(block => block.map(line => line.replace(/^(DTSTART|DTEND):20130206T0([45])/, (_, name, hour) => `${name}:20130206T0${Number(hour) + 1}`)));
  const server = () => serve([SERIES, EDITED], 204, undefined, anHourOn);
  assert.deepEqual((await listed(server(), '2013-02-06')).map(([, start]) => start), [NAMED, '2013-02-06T16:00:00']);
  await assert.rejects(server().client.getCalendarEventById(UID, NAMED), /the calendar server does not list it/);
});

describe('an occurrence named with no time zone, where the series\' clock is that of UTC', () => {
  const inZone = (zone: string, ...blocks: string[][]) => blocks.map(block => block.map(line => line.replace(`TZID=${SYDNEY}`, `TZID=${zone}`)));
  const under = async <T>(zone: string, call: () => Promise<T>) => {
    setDefaultTimezone(zone);
    try { return await call(); } finally { setDefaultTimezone(SYDNEY); }
  };

  it('is not read in a series stored in UTC', async () => {
    await under('UTC', async () => {
      const { client, writes } = serve(inZone('UTC', SERIES, EDITED));
      await assert.rejects(client.getCalendarEventById(UID, NAMED), /which occurrence an edited occurrence "20130206T130000" replaces cannot be read/);
      assert.equal(writes.length, 0);
    });
  });

  it('is read in London in winter, also where another starts at the moment it names', async () => {
    const early = vevent(at('RECURRENCE-ID', '20130209T130000'), at('DTSTART', '20130206T130000'), 'DURATION:PT1H', 'SUMMARY:Other', 'SEQUENCE:0');
    await under('Europe/London', async () => {
      const [stored, twin] = await Promise.all([EDITED, TWIN].map(async (block) => {
        const server = serve(inZone('Europe/London', SERIES, block, early));
        const { event } = await server.client.getCalendarEventById(UID, NAMED);
        return [event.title, event.start, await listed(server, '2013-02-01', '2013-02-20')];
      }));
      assert.equal(stored[0], 'Offsite');
      assert.deepEqual(stored, twin);
    });
  });

  it('has the rows of one named in the zone, also where the series\' own is listed beside it', async () => {
    const own = vevent('RECURRENCE-ID:20130206T130000Z', 'DTSTART:20130206T130000Z', 'DTEND:20130206T140000Z', 'SUMMARY:Planning');
    const both: Shows = (...asked) => [own, ...on(DAYS)(...asked)];
    await under('Europe/London', async () => {
      const [stored, twin] = await Promise.all([EDITED, TWIN].map(block => listed(serve(inZone('Europe/London', SERIES, block), 204, undefined, both), '2013-02-06')));
      assert.equal(stored.length, 2);
      assert.deepEqual(stored, twin);
    });
  });
});

it('a record with no such name is listed where an event in it has no dates', async () => {
  const undated = vevent('SUMMARY:Undated');
  assert.deepEqual(await listed(serve([undated], 204, undefined, () => [undated]), '2013-02-06'), [[undefined, undefined, 'Undated', undefined]]);
});

/** A series with an extra date its rule gives, and an END line folded into another name. */
const MISFOLDED = inserted(SERIES, at('RDATE', '20130207T130000'), 'END:VALARM', ' folded');

it('a series stored in a malformed form, with an extra date and no such name, is refused as malformed', async () => {
  const { client, writes } = serve([MISFOLDED]);
  await assert.rejects(client.deleteCalendarEvent(UID, undefined, undefined, { series: true }), { message: '"Planning" is stored in a malformed form, so this server will not delete it.' });
  assert.equal(writes.length, 0);
});

/** A reminder with its END line folded, which a write refuses. */
const FOLDED_END = ['BEGIN:VALARM', 'ACTION:DISPLAY', 'TRIGGER:-PT5M', 'END:VAL', ' ARM'];

describe('a record that cannot be edited, in a listing (#364)', () => {
  const DATE = at('RDATE', '20130207T130000');
  const rowsOf = async (server: Server) => (await server.client.getCalendarEvents(undefined, 50, '2013-02-01', '2013-02-20')).events;

  for (const [what, lines, isMalformed] of [
    ['an END line folded into another name', ['END:VALARM', ' folded'], true],
    ['a reminder that is never closed', ['BEGIN:VALARM', 'ACTION:DISPLAY'], true],
    ['the END line of a reminder folded', FOLDED_END, undefined],
  ] as Array<[string, string[], true | undefined]>) {
    it(`has the rows with an extra date that it has without one: ${what}`, async () => {
      const [dated, plain] = await Promise.all([[DATE], []].map(extra => rowsOf(serve([inserted(SERIES, ...extra, ...lines)])).catch(String)));
      assert.deepEqual(dated, plain);
      assert.deepEqual([plain.length, (plain as Awaited<ReturnType<typeof rowsOf>>)[0].malformedStructure], [10, isMalformed]);
    });
  }

  it('has the rows it has with no line folded, one the server leaves out included', async () => {
    // Moved onto the start of the occurrence on the 8th.
    const onto = TWIN.map(line => line.replace(/^(DT\w+;.*:)20130206T1[56]/, (_, name: string) => `${name}20130208T${name.startsWith('DTSTART') ? 13 : 14}`));
    const reminder = ['BEGIN:VALARM', 'ACTION:DISPLAY', 'TRIGGER:-PT5M', 'END:VALARM'];
    const [folded, plain] = await Promise.all([FOLDED_END, reminder].map(lines => listed(serve([inserted(SERIES, ...lines), onto]), '2013-02-01', '2013-02-20').catch(String)));
    assert.deepEqual(folded, plain);
    assert.equal(plain.length, 10);
  });

  it('does not fail the listing of the event beside it', async () => {
    const other = vevent('DTSTART:20130209T000000Z', 'DTEND:20130209T010000Z', 'SUMMARY:Dentist').map(line => line.replace(UID, 'dentist@example.com'));
    const rows = await rowsOf(serve([MISFOLDED], 204, undefined, undefined, [other])).catch(String);
    assert.equal(rows.length, 11);
    assert.deepEqual((rows as Awaited<ReturnType<typeof rowsOf>>).filter(row => row.title === 'Dentist').map(row => row.malformedStructure), [undefined]);
  });
});

it('an occurrence named with no time zone fails no listing where its reminder\'s END line is folded', async () => {
  const rows = async (...blocks: string[][]) => listed(serve(blocks), '2013-02-06').catch(String);
  const own = [NAMED, '2013-02-06T15:00:00', 'Offsite', undefined];
  assert.deepEqual(await rows(SERIES, inserted(EDITED, ...FOLDED_END)), [[NAMED, NAMED, 'Planning', undefined], own]);
  assert.deepEqual(await rows(inserted(SERIES, ...FOLDED_END), EDITED), [own]);
});

describe('an occurrence named with no time zone fails no listing where a reminder\'s END line is folded', () => {
  const own = [NAMED, '2013-02-06T15:00:00', 'Offsite', undefined];
  const both = [[NAMED, NAMED, 'Planning', undefined], own];
  const dated = inserted(SERIES, at('RDATE', '20130207T130000'));
  const withLineFeeds = (data: string) => data.replaceAll('\r\n', '\n');
  const fromLineFeeds: Shows = (data, ...range) => on(DAYS)(data.replaceAll('\n', '\r\n'), ...range);
  const rows = (server: Server) => listed(server, '2013-02-06').catch(String);

  it('in a record with bare line feeds', async () => {
    assert.deepEqual(await rows(serve([SERIES, inserted(EDITED, ...FOLDED_END)], 204, undefined, fromLineFeeds, [], withLineFeeds)), both);
  });

  it('in one event of a record with an extra date the rule gives, also with bare line feeds', async () => {
    for (const blocks of [[dated, inserted(EDITED, ...FOLDED_END)], [inserted(dated, ...FOLDED_END), EDITED]]) {
      assert.deepEqual(await rows(serve(blocks)), both);
      assert.deepEqual(await rows(serve(blocks, 204, undefined, fromLineFeeds, [], withLineFeeds)), both);
    }
  });
});

it('an occurrence named with no time zone is read beside an extra date the rule gives where the time zone definition has a folded END line', async () => {
  const [plain, folded] = [(data: string) => data, (data: string) => data.replace('END:VTIMEZONE', 'END:VTIMEZ\r\n ONE')].map(async (as) => {
    const server = serve([inserted(SERIES, at('RDATE', '20130207T130000')), EDITED], 204, undefined, undefined, [], as);
    return listed(server, '2013-02-06');
  });
  assert.deepEqual(await folded, [[NAMED, '2013-02-06T15:00:00', 'Offsite', undefined]]);
  assert.deepEqual(await folded, await plain);
});

it('a delete from one occurrence on that is confirmed says nothing of a failure', async () => {
  const { from } = await serve().client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence: NAMED });
  assert.deepEqual([from !== undefined, 'failure' in from!], [true, false]);
});
