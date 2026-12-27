// How the occurrence argument is read and refused, and one occurrence of a series whose stored
// lines, or whose listing by the calendar server, are unusual (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import type { UpdateEventFields } from './caldav-client.js';
import { InvalidInputError } from './coerce.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand, property } from './testing/caldav-expansion.js';
import { LOGIN, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent, type SeriesServerOptions } from './testing/caldav-series-server.js';
import { FOURTH, SERIES, THURSDAYS } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

/** `expands` gives the record the server lists from, where the stored one holds a line the stand-in cannot place. */
type Options = Partial<SeriesServerOptions> & { expands?: (stored: string) => string };
function serve(blocks: string[][], { expands, starts = THURSDAYS, ...options }: Options = {}) {
  const made = makeSeriesServer(record(blocks), { starts, ...options });
  if (expands) {
    const dav = (made.client as any).client;
    const plain = dav.fetchCalendarObjects;
    dav.fetchCalendarObjects = async (p: any) => {
      if (!p.expand) return plain(p);
      const [{ data, url, etag }] = await plain({});
      const listed = expand(expands(data), starts, Date.parse(p.timeRange.start), Date.parse(p.timeRange.end));
      return listed.length === 0 ? [] : [{ data: record(listed, []), url, etag }];
    };
  }
  return made;
}
type Server = ReturnType<typeof serve>;

/** The call is refused with this whole message, and nothing is written. */
async function refused(server: Server, call: (client: Server['client']) => Promise<unknown>, message: string | RegExp) {
  await assert.rejects(() => call(server.client), (err: unknown) => {
    assert.ok(err instanceof InvalidInputError, `expected InvalidInputError, got ${err}`);
    if (typeof message === 'string') assert.equal(err.message, message);
    else assert.match(err.message, message);
    return true;
  });
  assert.equal(server.writes.length, 0);
}
const messageOf = (call: Promise<unknown>) => call.then(() => assert.fail('the call was not refused'), (err: Error) => err.message);
const read = async (blocks: string[][], occurrence: string, options?: Options) => (await serve(blocks, options).client.getCalendarEventById(UID, occurrence)).event;
/** Change one occurrence, and give the result with the blocks sent. */
async function change(blocks: string[][], fields: UpdateEventFields, options?: Options) {
  const server = serve(blocks, options);
  const result = await server.client.updateCalendarEvent(UID, fields).catch((err: Error) => assert.fail(`refused: ${err.message}`));
  return { ...server, result, sent: eventBlocks(server.writes[0].body!.join('\r\n')) };
}
const swapped = (block: string[], from: string, to: string) => {
  assert.ok(block.some(line => line.startsWith(from)), `the fixture has a line starting ${from}`);
  return block.map(line => (line.startsWith(from) ? to : line));
};
const edited = (name: string, start: string, ...lines: string[]) => vevent(name, start, 'DURATION:PT1H', 'SUMMARY:Offsite', 'SEQUENCE:3', ...lines);
const ROW_HINT = 'Pass the recurrenceId of the occurrence\'s list_calendar_events row, or its start for the first occurrence, whose row has no recurrenceId.';

describe('an occurrence argument that is refused', () => {
  it('says what is wrong, that nothing was changed, and which row names one', async () => {
    await refused(serve([SERIES]), c => c.updateCalendarEvent(UID, { occurrence: '2027-01-28', title: 'New' }),
      'occurrence "2027-01-28" does not name an occurrence of "Planning": the series has a time of day, so a date alone does not say which occurrence; '
      + `pass the row's recurrenceId or start. Nothing was changed. ${ROW_HINT}`);
  });

  it('for a read, says nothing of a change', async () => {
    await refused(serve([SERIES]), c => c.getCalendarEventById(UID, '2027-01-28'),
      'occurrence "2027-01-28" does not name an occurrence of "Planning": the series has a time of day, so a date alone does not say which occurrence; '
      + `pass the row's recurrenceId or start. ${ROW_HINT}`);
  });

  it('for fromOccurrence, does not offer the first occurrence\'s start', async () => {
    await refused(serve([SERIES]), c => c.updateCalendarEvent(UID, { fromOccurrence: '2027-01-28', title: 'New' }),
      'fromOccurrence "2027-01-28" does not name an occurrence of "Planning": the series has a time of day, so a date alone does not say which occurrence; '
      + 'pass the row\'s recurrenceId or start. Nothing was changed. Pass the recurrenceId of the occurrence\'s list_calendar_events row.');
  });

  it('for an answer at another time of day, says which ones are answered', async () => {
    const invited = inserted(SERIES, 'ORGANIZER:mailto:boss@example.com', `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${LOGIN}`);
    await refused(serve([invited]), c => c.respondToCalendarEvent(UID, 'accepted', { occurrence: '2027-01-28T10:00:00' }),
      'occurrence "2027-01-28T10:00:00" of "Planning" is not at the series\' own start time of day, and this server only answers occurrences at that time. Nothing was answered.');
  });

  it('in the second pass of a repeated hour, says what cannot name it', async () => {
    const night = vevent(at('DTSTART', '20270328T023000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Night');
    const second = '2027-04-04T02:30:00+10:00';
    const message = (what: string, done: string) => `occurrence "${second}" of "Night" falls in the second pass through an hour the clocks repeat, which ${what} in the series' zone cannot name. Nothing was ${done}.`;
    await refused(serve([night]), c => c.updateCalendarEvent(UID, { occurrence: second, title: 'New' }), message('a clock', 'changed'));
    await refused(serve([night]), c => c.deleteCalendarEvent(UID, second), message('an exclusion', 'deleted'));
  });
});

describe('which occurrence an edited one stands for', () => {
  const unread = (value: string) => `"Planning" is a repeating event, but one occurrence of it cannot be read here: which occurrence an edited occurrence "${value}" replaces cannot be read.`;

  it('is not guessed from a clock with no zone in a series that has one', async () => {
    await refused(serve([SERIES, edited('RECURRENCE-ID:20270211T090000', at('DTSTART', '20270211T093000'))]), c => c.getCalendarEventById(UID, FOURTH), unread('20270211T090000'));
  });

  it('is not guessed from a malformed name in a series with no zone', async () => {
    const camp = swapped(swapped(SERIES, 'DTSTART', 'DTSTART:20270107T090000'), 'EXDATE', 'EXDATE:20270121T090000');
    for (const name of ['RECURRENCE-ID;X-NOTE=a"b":20270211T090000', 'RECURRENCE-ID:120270211T090000', 'RECURRENCE-ID:20270211T0900001']) {
      await refused(serve([camp, edited(name, 'DTSTART:20270211T093000')], { expands: () => record([camp]) }), c => c.getCalendarEventById(UID, FOURTH), unread(name.slice(name.lastIndexOf(':') + 1)));
    }
  });

  it('is found by its instant where it is in the second pass of a repeated hour', async () => {
    const own = edited('RECURRENCE-ID:20270403T163000Z', 'DTSTART:20270403T163000Z');
    assert.equal((await read([SERIES, own], '2027-04-04T02:30:00+10:00')).title, 'Offsite');
  });
});

/** A weekly all-day series, and an occurrence of one stored as a clock with a mark that it is all-day. */
const CAMP = vevent('DTSTART;VALUE=DATE:20270107', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp');
const day = (name: string, start: string) => vevent(`RECURRENCE-ID;VALUE=DATE:${name}`, start, 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE', 'DURATION:P1D', `SUMMARY:From ${name}`);
const DAYS = THURSDAYS.map(start => start.slice(0, 8));

it('a read of an all-day occurrence fails where the calendar server lists it with a reminder that is never closed', async () => {
  const { client } = serve([CAMP, day('20270128', 'DTSTART:20270130T090000')], { starts: DAYS, shows: blocks => blocks.map(block => inserted(block, 'BEGIN:VALARM')) });
  await assert.rejects(() => client.getCalendarEventById(UID, '2027-01-28'), { message: 'The calendar data of "From 20270128" cannot be read: an event in it, or a part of one such as a reminder, is never closed.' });
});

describe('an occurrence the calendar server does not list', () => {
  it('keeps the start its record has in a plan, one past the year 9999 in UTC included', async () => {
    const start = 'DTSTART;TZID=America/New_York:99991231T230000';
    const blocks = [SERIES, edited(at('RECURRENCE-ID', '20270211T090000'), start)];
    const { client } = serve(blocks, { expands: stored => stored.replace(start, at('DTSTART', '20270211T100000')) });
    assert.equal((await client.planCalendarUpdate(UID, { occurrence: '2027-02-11T09:00:00', title: 'New' })).occurrence?.now, '10000-01-01T04:00:00Z');
  });

  it('is read from the record where another all-day one shares its start, a space before the stored one aside', async () => {
    const blocks = [CAMP, day('20270128', 'DTSTART: 20270130T090000'), day('20270211', 'DTSTART:20270130T090000')];
    const expands = (stored: string) => stored.replace('DTSTART: ', 'DTSTART:');
    for (const name of ['2027-01-28', '2027-02-11']) assert.equal((await read(blocks, name, { expands, starts: DAYS })).title, `From ${name.replace(/-/g, '')}`);
  });

  it('is not said to share a start with an all-day one on its day, unless it is stored at midnight', async () => {
    const onDate = day('20270211', 'DTSTART;VALUE=DATE:20270130').filter(line => !line.startsWith('SHOW-WITHOUT-TIME'));
    const reason = (clock: string) => {
      const stored = [CAMP, onDate, day('20270128', `DTSTART:20270130T${clock}`)];
      return messageOf(serve(stored, { starts: DAYS, shows: blocks => blocks.filter(block => !block.includes('SUMMARY:From 20270128')) }).client.getCalendarEventById(UID, '2027-01-28'));
    };
    for (const clock of ['000030', '000001', '000100']) assert.match(await reason(clock), /that occurrence has been edited, and the calendar server does not list it/);
    assert.match(await reason('000000'), /another occurrence of the series is stored at the same start/);
  });

  it('is said not to be one, where an edited occurrence of the series has a start that cannot be placed', async () => {
    const unplaced = edited(at('RECURRENCE-ID', '20270211T090000'), 'DTSTART:20270211T093000');
    await refused(serve([SERIES, unplaced]), c => c.getCalendarEventById(UID, '2027-01-29T09:00:00'), /^occurrence "2027-01-29T09:00:00" is not a current occurrence of "Planning"/);
  });

  it('is not judged from a listing with an entry that has no date', async () => {
    await refused(serve([SERIES], { shows: blocks => [...blocks, ['BEGIN:VEVENT', `UID:${UID}`, 'SUMMARY:Planning', 'END:VEVENT']] }), c => c.getCalendarEventById(UID, FOURTH),
      `The calendar server's expansion of "Planning" around occurrence "${FOURTH}" cannot be used: the answer holds an occurrence whose date cannot be read.`);
  });
});

describe('the part of the calendar read around an edited occurrence', () => {
  const listed = async (blocks: string[][], occurrence: string, starts?: string[]) => {
    const { client, requests } = serve(blocks, starts && { starts });
    await client.getCalendarEventById(UID, occurrence);
    return requests.filter(request => typeof request === 'string' && request.startsWith('list '));
  };

  it('is one window where the window around its own start begins as the other ends', async () => {
    // 28 hours on: each window reaches 14 hours to both sides of its start.
    assert.deepEqual(await listed([SERIES, edited(at('RECURRENCE-ID', '20270211T090000'), at('DTSTART', '20270212T130000'))], '2027-02-11T09:00:00'),
      ['list 2027-02-10T08:00:00Z to 2027-02-12T16:00:00Z']);
  });

  it('keeps the whole of the day it stands for, where it starts at a time on that day', async () => {
    const camp = vevent('DTSTART;VALUE=DATE:20270117', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp');
    assert.deepEqual(await listed([camp, edited('RECURRENCE-ID;VALUE=DATE:20270124', at('DTSTART', '20270124T120000'))], '2027-01-24', ['20270117', '20270124', '20270131']),
      ['list 2027-01-23T10:00:00Z to 2027-01-25T14:00:00Z']);
  });
});

describe('the end written for an occurrence that had no block of its own', () => {
  const ended = (start: string, end: string) => vevent(start, end, 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp');
  const endOf = (block: string[]) => property(block, 'DTEND') ?? property(block, 'DURATION');

  it('is a length where the stored end has no zone, or one that cannot be resolved, beside a start that has one', async () => {
    for (const end of ['DTEND:20270107T100000', 'DTEND;TZID=Nowhere/Invented:20270107T100000']) {
      const { sent } = await change([ended(at('DTSTART', '20270107T090000'), end)], { occurrence: FOURTH, title: 'New' }, { expands: data => data.replace(end, at('DTEND', '20270107T100000')) });
      assert.equal(endOf(sent[1]), 'DURATION:PT1H');
    }
  });

  it('keeps the zone of an end stored with one beside a start that has none', async () => {
    const { sent } = await change([ended('DTSTART:20270107T090000', at('DTEND', '20270107T210000'))], { occurrence: FOURTH, title: 'New' });
    assert.equal(endOf(sent[1]), at('DTEND', '20270128T210000'));
  });

  describe('on an all-day series', () => {
    const camp = vevent('DTSTART;VALUE=DATE:20270117', 'DTEND;VALUE=DATE:20270119', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp');
    const starts = ['20270117', '20270124', '20270131'];
    const fields = { occurrence: '2027-01-24', title: 'New' };
    const showing = (end: string): Options => ({ starts, shows: blocks => blocks.map(block => swapped(block, 'DTEND', end)) });

    it('is read with a space before its date', async () => {
      const { sent } = await change([camp], fields, showing('DTEND;VALUE=DATE: 20270126'));
      assert.equal(endOf(sent[1]), 'DTEND;VALUE=DATE:20270126');
    });

    it('refuses the change where the calendar server gives none that is a date', async () => {
      for (const end of ['X-NONE:1', 'DTEND;VALUE=DATE:120270126', 'DTEND;VALUE=DATE:202701261', 'DTEND;VALUE=DATE:soon']) {
        await refused(serve([camp], showing(end)), c => c.updateCalendarEvent(UID, fields), 'The end of that occurrence cannot be read. Nothing was changed.');
      }
    });
  });
});

describe('the listing read after one occurrence is changed', () => {
  const NOT_SHOWN = `Nothing was changed: occurrence "${FOURTH}" of "Planning" could not be changed as asked, because after the write the calendar server does not show the change on it. The series was put back as it was.`;
  /** Every listing after the first write, with one line of each entry replaced. */
  const listing = (from: RegExp, to: string): Options => ({ shows: (blocks, writes) => (writes === 0 ? blocks : blocks.map(block => block.map(line => line.replace(from, to)))) });
  const undone = async (fields: UpdateEventFields, options: Options) => assert.rejects(() => serve([SERIES], options).client.updateCalendarEvent(UID, { occurrence: FOURTH, ...fields }), (err: Error) => {
    assert.equal(err.message, NOT_SHOWN);
    return true;
  });

  it('must show the new start, description and location', async () => {
    await undone({ start: '2027-01-28T09:30:00', end: '2027-01-28T10:00:00' }, listing(/^DTSTART:20270127T223000Z$/, 'DTSTART:20270127T220000Z'));
    await undone({ description: 'Bring notes' }, listing(/^DESCRIPTION:.*/, 'DESCRIPTION:Other'));
    await undone({ location: 'Room 2' }, listing(/^LOCATION:.*/, 'LOCATION:Room 3'));
  });

  it('is enough where it shows the whole change, with no read of the record', async () => {
    const block = vevent(at('DTSTART', '20270107T090000'), at('DTEND', '20270107T100000'), 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning');
    const { result } = await change([block], { occurrence: FOURTH, start: '2027-01-28T11:00:00' }, { onRead: () => ({ status: 500 }) });
    assert.equal(result.unconfirmed, undefined);
  });

  it('may give an empty text where the event has none', async () => {
    const { result } = await change([SERIES], { occurrence: FOURTH, title: 'New' }, { shows: (blocks, writes) => (writes === 0 ? blocks : blocks.map(block => inserted(block, 'LOCATION:'))) });
    assert.equal(result.unconfirmed, undefined);
  });

  it('may give an end with no zone, which is on the configured clock', async () => {
    const { result } = await change([SERIES], { occurrence: FOURTH, title: 'New' }, listing(/^DTEND:20270127T230000Z$/, 'DTEND:20270128T100000'));
    assert.equal(result.unconfirmed, undefined);
  });

  it('may hold another occurrence whose start has no zone', async () => {
    const other = ['BEGIN:VEVENT', `UID:${UID}`, 'RECURRENCE-ID:20270128T040000Z', 'DTSTART:20270128T150000', 'SUMMARY:Planning', 'END:VEVENT'];
    const { result } = await change([SERIES], { occurrence: FOURTH, title: 'New' }, { shows: blocks => [...blocks, other] });
    assert.equal(result.unconfirmed, undefined);
  });

  it('is not enough where it cannot show a part of the change that was not stored', async () => {
    /** The write is stored but for one part of it. */
    const but = (from: string, to: string): Options => ({ onWrite: (land, sent) => {
      assert.ok(sent.includes(from), `the write holds ${from}`);
      const at = sent.lastIndexOf(from);
      land(`${sent.slice(0, at)}${to}${sent.slice(at + from.length)}`);
      return { status: 204 };
    } });
    const flight = vevent(at('DTSTART', '20270107T090000'), 'DTEND;TZID=Asia/Tokyo:20270107T170000', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning');
    const cases: Array<[string[], UpdateEventFields, Options]> = [
      [flight, { title: 'New', start: FOURTH, end: '2027-01-28T19:00:00', timeZone: SYDNEY }, but('DURATION:PT10H', 'DTEND;TZID=Asia/Tokyo:20270128T170000')],
      [swapped(SERIES, 'SUMMARY', 'SUMMARY:Planning '), { title: 'Planning', description: 'Bring notes' }, but('SUMMARY:Planning\r\n', 'SUMMARY:Planning \r\n')],
      [inserted(SERIES, 'LOCATION:Room 2 '), { location: 'Room 2', description: 'Bring notes' }, but('LOCATION:Room 2\r\n', 'LOCATION:Room 2 \r\n')],
      // The control character is left out, and the space before it stays.
      [inserted(SERIES, 'LOCATION:Room 2'), { location: 'Room 2 \x07', description: 'Bring notes' }, but('LOCATION:Room 2 \r\n', 'LOCATION:Room 2\r\n')],
    ];
    for (const [stored, fields, options] of cases) {
      const { result } = await change([stored], { occurrence: FOURTH, ...fields }, options);
      assert.equal(result.unconfirmed?.failure, `Not confirmed: the change to occurrence "${FOURTH}" of "Planning" was written, but what the calendar server now holds is neither the series as it was nor what was asked for, `
        + 'so whether the series now reads as asked is unknown; check it with list_calendar_events.');
    }
  });
});

it('new times go on one day of an all-day series whose end cannot be read, though the calendar server lists it with no end', async () => {
  const blocks = [swapped(CAMP, 'DURATION', 'DTEND;VALUE=DATE:20270108T100000')];
  const { sent } = await change(blocks, { occurrence: '2027-01-28', start: '2027-01-29', end: '2027-01-31' }, {
    starts: DAYS,
    shows: list => list.map(block => (property(block, 'DTSTART')!.endsWith(':20270129') ? block : block.filter(line => !line.startsWith('DTEND')))),
  });
  assert.deepEqual([property(sent[1], 'DTSTART'), property(sent[1], 'DURATION')], ['DTSTART;VALUE=DATE:20270129', 'DURATION:P2D']);
});

describe('an edited occurrence whose own start cannot be read', () => {
  const NAME = at('RECURRENCE-ID', '20270128T090000');
  /** What is stored, and where the calendar server lists it; undefined where it does not. */
  const STARTS: Array<[stored: string, listed?: string]> = [
    [at('DTSTART', '20270128T106000'), at('DTSTART', '20270128T110000')],
    [at('DTSTART', '20270128T250000'), at('DTSTART', '20270129T010000')],
    [at('DTSTART', '20270230T090000'), at('DTSTART', '20270302T090000')],
    ['DTSTART:20270230T090000Z', 'DTSTART:20270302T090000Z'],
    [at('DTSTART', '20271307T090000')],
    [at('DTSTART', 'SOON')],
    [at('DTSTART', 'NOON'), at('DTSTART', '20270128T120000')],
    ['DTSTART:'],
  ];
  const FAR = at('DTSTART', '20350101T090000');
  const listing = ([stored, listed]: [string, string?]): Options => ({ expands: data => data.replace(`\r\n${stored}\r\n`, `\r\n${listed ?? FAR}\r\n`) });
  /** One this server can step through, and one it cannot. */
  const RULES = ['RRULE:FREQ=WEEKLY', 'RRULE:FREQ=WEEKLY;BYSETPOS=1'];
  const WAY_OUT = 'Delete that occurrence, or give it another start in Fastmail';

  it('is deleted, whether or not the calendar server lists it', async () => {
    for (const start of STARTS) {
      for (const rule of RULES) {
        const { client, writes } = serve([swapped(SERIES, 'RRULE', rule), edited(NAME, start[0])], listing(start));
        const { occurrence } = await client.deleteCalendarEvent(UID, FOURTH);
        assert.deepEqual([occurrence!.excluded, occurrence!.wasEdited, occurrence!.failure], [FOURTH, true, undefined], start[0]);
        const blocks = eventBlocks(writes[0].body!.join('\r\n'));
        assert.equal(writes.length, 1);
        assert.equal(blocks.length, 1, start[0]);
        assert.ok(blocks[0].includes(at('EXDATE', '20270128T090000')), start[0]);
      }
    }
    const none = edited(NAME, '').filter(line => line !== '');
    const { client } = serve([SERIES, none], { expands: data => data.replace(`${NAME}\r\n`, `${NAME}\r\n${FAR}\r\n`) });
    assert.equal((await client.deleteCalendarEvent(UID, FOURTH)).occurrence!.failure, undefined, 'one with no start at all');
  });

  it('is deleted beside others that share a start, and beside another whose start cannot be read', async () => {
    const at15 = [['20270204', 'Second'], ['20270211', 'Third']].map(([day, title]) => vevent(at('RECURRENCE-ID', `${day}T090000`), at('DTSTART', '20270201T150000'), 'DURATION:PT1H', `SUMMARY:${title}`, 'SEQUENCE:3'));
    const unread = edited(at('RECURRENCE-ID', '20270218T090000'), at('DTSTART', '20270218T106000'));
    for (const others of [at15, [unread]]) {
      for (const start of STARTS) {
        const expands = (data: string) => listing(start).expands!(data).replace('20270218T106000', '20270218T110000');
        const { client, writes } = serve([SERIES, edited(NAME, start[0]), ...others], { expands });
        const { occurrence } = await client.deleteCalendarEvent(UID, FOURTH);
        assert.equal(occurrence!.failure, undefined, start[0]);
        assert.equal(writes.length, 1);
      }
    }
  });

  it('is not said to be deleted where the calendar server does not list it and the record still holds it', async () => {
    const start = STARTS[5];
    const made = serve([SERIES, edited(NAME, start[0])], { ...listing(start), onWrite: () => ({ status: 204 }) });
    assert.match(await messageOf(made.client.deleteCalendarEvent(UID, FOURTH).then(({ occurrence }) => { throw new Error(occurrence!.failure); })), /does not hold it as deleted/);
  });

  it('of an invitation is declined only where the calendar server lists it', async () => {
    const people = ['ORGANIZER:mailto:boss@example.com', `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${LOGIN}`];
    const declines = (start: [string, string?]) => serve([inserted(SERIES, ...people), edited(NAME, start[0], ...people)], listing(start));
    const listed = declines(STARTS[0]);
    assert.equal((await listed.client.deleteCalendarEvent(UID, FOURTH)).occurrence!.isDeclined, true);
    await refused(declines([at('DTSTART', 'SOON')]), c => c.deleteCalendarEvent(UID, FOURTH), /that occurrence has been edited, and the calendar server does not list it\. Nothing was deleted\.$/);
  });

  it('is planned for a delete as one with a start that cannot be read', async () => {
    const { client } = serve([SERIES, edited(NAME, STARTS[0][0])], listing(STARTS[0]));
    assert.equal((await client.planCalendarDelete(UID, undefined, undefined, FOURTH)).occurrence!.now, 'an unreadable start');
  });

  it('takes a new start and end together, where the calendar server lists it', async () => {
    const times = { start: '2027-01-28T14:00:00', end: '2027-01-28T15:00:00' };
    for (const start of STARTS.filter(([, listed]) => listed)) {
      for (const rule of RULES) {
        const { sent, result, writes } = await change([swapped(SERIES, 'RRULE', rule), edited(NAME, start[0])], { occurrence: FOURTH, ...times }, listing(start));
        assert.equal(writes.length, 1, start[0]);
        assert.equal(result.unconfirmed?.failure, undefined, start[0]);
        assert.deepEqual([property(sent[1], 'DTSTART'), property(sent[1], 'DURATION')], [at('DTSTART', '20270128T140000'), 'DURATION:PT1H'], start[0]);
      }
    }
    const day30 = vevent('RECURRENCE-ID;VALUE=DATE:20270128', 'DTSTART;VALUE=DATE:20270230', 'DURATION:P1D', 'SUMMARY:Camp');
    const { sent } = await change([CAMP, day30], { occurrence: '2027-01-28', start: '2027-01-29', end: '2027-01-30' }, { starts: DAYS, expands: data => data.replace('20270230', '20270302') });
    assert.equal(property(sent[1], 'DTSTART'), 'DTSTART;VALUE=DATE:20270129');
  });

  it('that is in no time zone, or in one that cannot be resolved, takes new times where the call gives one too', async () => {
    const times = { occurrence: FOURTH, start: '2027-01-28T14:00:00', end: '2027-01-28T15:00:00' };
    for (const [start, why] of [
      ['DTSTART:20270128T093000', /: that occurrence is stored with no time zone, which the series has, so the times passed would have none either\. Pass both start and end with timeZone, or both as date-only values\. Nothing was changed\.$/],
      ['DTSTART;TZID=Nowhere/Land:20270128T093000', /^The stored start is in time zone "Nowhere\/Land", which this server cannot resolve, .* Pass both start and end with no Z or offset and with timeZone, /],
    ] as Array<[string, RegExp]>) {
      const at0930: [string, string] = [start, at('DTSTART', '20270128T093000')];
      await refused(serve([SERIES, edited(NAME, start)], listing(at0930)), c => c.updateCalendarEvent(UID, times), why);
      const { sent } = await change([SERIES, edited(NAME, start)], { ...times, timeZone: SYDNEY }, listing(at0930));
      assert.equal(property(sent[1], 'DTSTART'), at('DTSTART', '20270128T140000'));
      const { client } = serve([SERIES, edited(NAME, start)], listing(at0930));
      assert.equal((await client.deleteCalendarEvent(UID, FOURTH)).occurrence!.failure, undefined);
    }
  });

  it('is refused for a read or another change, saying what to do', async () => {
    for (const start of STARTS) {
      const stored = () => serve([SERIES, edited(NAME, start[0])], listing(start));
      await refused(stored(), c => c.getCalendarEventById(UID, FOURTH),
        `"Planning" is a repeating event, but one occurrence of it cannot be read here: that occurrence has been edited, and its own start cannot be read. ${WAY_OUT}.`);
      for (const fields of [{ title: 'New' }, { start: '2027-01-28T14:00:00' }, { end: '2027-01-28T15:00:00' }]) {
        await refused(stored(), c => c.updateCalendarEvent(UID, { occurrence: FOURTH, ...fields }),
          `"Planning" is a repeating event, but one occurrence of it cannot be changed here: that occurrence has been edited, and its own start cannot be read. ${WAY_OUT}, or pass both start and end, with timeZone unless they are dates. Nothing was changed.`);
      }
    }
  });

  it('is refused for an answer, saying what to do', async () => {
    const people = ['ORGANIZER:mailto:boss@example.com', `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${LOGIN}`];
    for (const start of STARTS) {
      await refused(serve([inserted(SERIES, ...people), edited(NAME, start[0], ...people)], listing(start)), c => c.respondToCalendarEvent(UID, 'accepted', { occurrence: FOURTH }),
        `"Planning" is a repeating event, but one occurrence of it cannot be answered here: that occurrence has been edited, and its own start cannot be read. ${WAY_OUT}. Nothing was answered.`);
    }
  });

  it('is not what a series made all-day is refused for, where it is the end that is in a zone that cannot be resolved', async () => {
    const abroad = vevent(NAME, at('DTSTART', '20270128T090000'), 'DTEND;TZID=Nowhere/Land:20270128T100000', 'SUMMARY:Offsite', 'SEQUENCE:3');
    await refused(serve([SERIES, abroad]), c => c.updateCalendarEvent(UID, { series: true, start: '2027-01-07', end: '2027-01-08' }),
      /: the stored end of the edited occurrence of 2027-01-28T09:00:00 cannot be read\. Change that occurrence first, passing both start and end\. Nothing was changed\.$/);
  });

  it('refuses a move or a new rule of the whole series, naming it and what to do', async () => {
    const refusal = new RegExp(`: the start of the edited occurrence of 2027-01-28T09:00:00 cannot be read, so whether the (move|new rule) would leave it and another occurrence on one start cannot be checked\\. ${WAY_OUT}, first\\. Nothing was changed\\.$`);
    for (const start of STARTS) {
      for (const rule of RULES) {
        for (const fields of [{ start: '2027-01-07T10:00:00' }, { start: '2027-01-07T09:00:00', timeZone: 'Asia/Tokyo' }, { recurrenceRule: { frequency: 'daily' } }]) {
          await refused(serve([swapped(SERIES, 'RRULE', rule), edited(NAME, start[0])], listing(start)), c => c.updateCalendarEvent(UID, { series: true, ...fields }), refusal);
        }
      }
      for (const fields of [{ start: '2027-01-07', end: '2027-01-08' }, { start: '2027-01-07T09:00:00', end: '2027-01-07T11:00:00' }]) await refused(serve([SERIES, edited(NAME, start[0])], listing(start)), c => c.updateCalendarEvent(UID, { series: true, ...fields }),
        new RegExp(`: the start of the edited occurrence of 2027-01-28T09:00:00 cannot be read\\. ${WAY_OUT}, first\\. Nothing was changed\\.$`));
    }
  });

  it('is one of an all-day series stored as a clock at no time or on no day too', async () => {
    for (const clock of ['20271316T090000', '20271330T000000', '20270128T240000']) {
      const blocks = [CAMP, day('20270128', `DTSTART:${clock}`)];
      const options: Options = { starts: DAYS, expands: data => data.replace(clock, '20270128T000000') };
      await refused(serve(blocks, options), c => c.updateCalendarEvent(UID, { series: true, recurrenceRule: { frequency: 'daily' } }), /: the start of the edited occurrence of 2027-01-28 cannot be read, /);
      await refused(serve(blocks, options), c => c.getCalendarEventById(UID, '2027-01-28'), /its own start cannot be read/);
      const { client, writes } = serve(blocks, options);
      const { occurrence } = await client.deleteCalendarEvent(UID, '2027-01-28');
      assert.deepEqual([occurrence!.failure, writes.length], [undefined, 1], clock);
    }
  });
});
