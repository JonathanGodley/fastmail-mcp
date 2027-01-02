// Changing and deleting one occurrence of a repeating event and every later one (#146).

import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { fetchCalendarObjects, type DAVClient } from 'tsdav';
import { CalDAVCalendarClient } from './caldav-client.js';
import { SeriesWriteError } from './caldav-record-write.js';
import { deleteCalendarEventContent, updateCalendarEventContent } from './caldav-write-text.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { InvalidInputError } from './coerce.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks as blocksOf, expand } from './testing/caldav-expansion.js';
import { dataProp, makeFakeCalDAVServer, multistatus, resp, type FakeOverride } from './testing/caldav-fake-server.js';
import { makeMockDAVClient, scheduleAddressStubs } from './testing/caldav-mock.js';

type FetchParams = Parameters<DAVClient['fetchCalendarObjects']>[0];
type PutParams = Parameters<DAVClient['updateCalendarObject']>[0];
type CreateParams = Parameters<DAVClient['createCalendarObject']>[0];
type DeleteParams = Parameters<DAVClient['deleteCalendarObject']>[0];

const LOGIN = 'owner@example.com';
const UID = 'series-146@example.com';
const CAL_URL = 'https://caldav.example.invalid/dav/calendars/user/probe/personal/';
const EVENT_URL = `${CAL_URL}series.ics`;
const SYDNEY = 'Australia/Sydney';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const vevent = (...lines: string[]) => ['BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20261225T000000Z', ...lines, 'END:VEVENT'];
const DEFINITION = [
  'BEGIN:VTIMEZONE', `TZID:${SYDNEY}`,
  'BEGIN:STANDARD', 'DTSTART:19700405T030000', 'RRULE:FREQ=YEARLY;BYMONTH=4;BYDAY=1SU', 'TZOFFSETFROM:+1100', 'TZOFFSETTO:+1000', 'END:STANDARD',
  'BEGIN:DAYLIGHT', 'DTSTART:19701004T020000', 'RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=1SU', 'TZOFFSETFROM:+1000', 'TZOFFSETTO:+1100', 'END:DAYLIGHT',
  'END:VTIMEZONE',
];
const record = (blocks: string[][], definition: string[] = DEFINITION) =>
  ['BEGIN:VCALENDAR', 'VERSION:2.0', ...definition, ...blocks.flat(), 'END:VCALENDAR'].join('\r\n');
const at = (name: string, clock: string) => `${name};TZID=${SYDNEY}:${clock}`;
const inserted = (block: string[], ...lines: string[]) => [...block.slice(0, -1), ...lines, 'END:VEVENT'];
/** `block` with each line starting as a key does replaced by that key's value; undefined takes it out. */
const swapped = (block: string[], changes: Record<string, string | undefined>) => block.flatMap((line) => {
  const key = Object.keys(changes).find(k => line.startsWith(k));
  return key === undefined ? [line] : changes[key] === undefined ? [] : [changes[key]!];
});

const ALARM = ['BEGIN:VALARM', 'UID:alarm-1', 'TRIGGER;RELATED=START:-PT15M', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
// Weekly on Thursdays from 7 January 2027; the third and the sixth are deleted.
const SERIES = vevent(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', at('EXDATE', '20270121T090000'), at('EXDATE', '20270211T090000'),
  'SUMMARY:Planning', 'TRANSP:OPAQUE', 'CREATED:20261201T000000Z', 'SEQUENCE:3', ...ALARM);
const clocks = (...days: string[]) => days.map(d => `${d}T090000`);
const THURSDAYS = clocks('20270107', '20270114', '20270121', '20270128', '20270204', '20270211', '20270218', '20270225');
/** The second one, renamed. */
const EARLIER = vevent(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '20270114T090000'), 'DURATION:PT1H', 'SUMMARY:Kick-off', 'SEQUENCE:3');
/** The seventh, renamed and moved half an hour on. */
const LATER = vevent(at('RECURRENCE-ID', '20270218T090000'), at('DTSTART', '20270218T093000'), 'DURATION:PT2H', 'SUMMARY:Offsite', 'SEQUENCE:3');
const EDITED = record([SERIES, EARLIER, LATER]);
const FOURTH = '2027-01-28T09:00:00';
const title = 'Planning, long';

/** How the server answers one write: `land` stores it, and what is returned (or thrown) is the answer. */
type OnWrite = (land: (as?: string) => void, sent: string) => unknown;
const lands: OnWrite = (land) => { land(); return { status: 204 }; };
const answers = (status: number): OnWrite => () => ({ status });
/** Stores it, then answers as a server does to the same request sent again. */
const storedButAnswers = (status: number): OnWrite => (land) => { land(); return { status }; };
const lost = (isStored: boolean): OnWrite => (land) => { if (isStored) land(); throw new Error('socket hang up'); };

interface ServerOptions {
  onCreate?: OnWrite;
  onUpdate?: OnWrite;
  onDelete?: OnWrite;
  /** Replaces the answer to a read by url; `log` is what was written before it. */
  onRead?: (log: string[], urls: string[]) => FakeOverride | undefined;
  addresses?: string[];
  /** The record the server lists occurrences from, where the stored one holds a line the stub cannot place. */
  expands?: string;
}

function makeServer(stored: string, starts: string[], { onCreate = lands, onUpdate = lands, onDelete = lands, onRead, addresses = [`mailto:${LOGIN}`], expands }: ServerOptions = {}) {
  const held = new Map<string, { data: string; etag: string }>([[EVENT_URL, { data: stored, etag: '"v0"' }]]);
  let version = 0;
  const log: string[] = [];
  const creates: CreateParams[] = [];
  const puts: PutParams[] = [];
  const deletes: DeleteParams[] = [];
  const store = (url: string, data: string) => { version += 1; held.set(url, { data, etag: `"v${version}"` }); };
  const client = new CalDAVCalendarClient({ username: LOGIN, password: 'x' });
  (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: CAL_URL }], {
    ...scheduleAddressStubs(addresses),
    // A read of one record by its url goes through the library's own code.
    fetchOverride: ((...request) => makeFakeCalDAVServer(
      { [CAL_URL]: [...held].map(([href, { data, etag }]) => ({ href, data, etag })) }, onRead && (() => onRead(log, [...held.keys()])),
    ).fetch(...request)) as typeof globalThis.fetch,
    fetchCalendarObjects: mock.fn(async (p: FetchParams) => {
      if (p.objectUrls) return fetchCalendarObjects(p as Parameters<typeof fetchCalendarObjects>[0]);
      const { data, etag } = held.get(EVENT_URL)!;
      if (!p.expand) return [{ data, url: EVENT_URL, etag }];
      const blocks = expand(expands ?? data, starts, Date.parse(p.timeRange!.start), Date.parse(p.timeRange!.end));
      return blocks.length === 0 ? [] : [{ data: ['BEGIN:VCALENDAR', ...blocks.flat(), 'END:VCALENDAR'].join('\r\n'), url: EVENT_URL, etag }];
    }),
    createCalendarObject: mock.fn(async (p: CreateParams) => {
      log.push('create'); creates.push(p);
      return onCreate((as = p.iCalString) => store(`${CAL_URL}${p.filename}`, as), p.iCalString);
    }),
    updateCalendarObject: mock.fn(async (p: PutParams) => {
      log.push('update'); puts.push(p);
      const sent = p.calendarObject.data as string;
      return onUpdate((as = sent) => store(p.calendarObject.url, as), sent);
    }),
    deleteCalendarObject: mock.fn(async (p: DeleteParams) => {
      log.push('delete'); deletes.push(p);
      if (held.get(p.calendarObject.url)?.etag !== p.calendarObject.etag) return { status: 412 };
      return onDelete(() => { held.delete(p.calendarObject.url); }, '');
    }),
  });
  return { client, held, log, creates, puts, deletes };
}

/** The result of a call that must be accepted; a refusal fails here, with its own words. */
const accepted = <T>(call: Promise<T>): Promise<T> => call.catch((err: Error) => assert.fail(`refused: ${err.message}`));

/** A record's event blocks, with the write's own timestamps and the new event id replaced. */
const eventBlocks = (data: string, newId?: string) => blocksOf((newId === undefined ? data : data.replace(/\r\n[ \t]/g, '').replaceAll(newId, 'NEW'))
  .replace(/^(DTSTAMP|LAST-MODIFIED):(?!20261225T000000Z)\d{8}T\d{6}Z/gm, '$1:now'));
/** Blocks with their lines in one order, since where a new line lands says nothing about the event. */
const sorted = (blocks: string[][]) => blocks.map(b => [...b].sort());
/** `block` as the original keeps it: numbered, stamped and linked to the new series. */
const kept = (block: string[], changes: Record<string, string | undefined> = {}) =>
  inserted(swapped(block, { 'DTSTAMP': 'DTSTAMP:now', 'SEQUENCE:': 'SEQUENCE:4', ...changes }), 'LAST-MODIFIED:now', 'RELATED-TO;RELTYPE=NEXT:NEW');
/** `block` as the new series has it: at the number the original had. */
const moved = (block: string[], changes: Record<string, string | undefined> = {}) =>
  inserted(swapped(block, { 'DTSTAMP': 'DTSTAMP:now', [`UID:${UID}`]: 'UID:NEW', ...changes }), 'LAST-MODIFIED:now', `RELATED-TO;RELTYPE=FIRST:${UID}`);

/** Make the change and give both records as sent. */
async function split(stored: string, starts: string[], fields: UpdateEventFields, options: ServerOptions = {}) {
  const server = makeServer(stored, starts, options);
  const result = await accepted(server.client.updateCalendarEvent(UID, fields));
  assert.deepEqual(server.log, ['create', 'update'], JSON.stringify(result));
  const newId = result.split!.newEventId;
  const [original, created] = [server.puts[0].calendarObject.data as string, server.creates[0].iCalString];
  return { ...server, result, newId, original, created, earlier: eventBlocks(original, newId), later: eventBlocks(created, newId), text: updateCalendarEventContent(result, '')[0].text };
}
/** Delete from an occurrence on, and give the record as sent, its generated link id replaced. */
async function cut(stored: string, starts: string[], fromOccurrence: string, options: ServerOptions = {}) {
  const server = makeServer(stored, starts, options);
  const result = await accepted(server.client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence }));
  assert.deepEqual(server.log, ['update']);
  const data = server.puts[0].calendarObject.data as string;
  const id = /RELTYPE=NEXT:(\S+)/.exec(data.replace(/\r\n[ \t]/g, ''))![1];
  return { ...server, result, data, blocks: eventBlocks(data, id), content: deleteCalendarEventContent(result, '') };
}
const recordIn = (text: string) => (JSON.parse(text).previousICalendar as string).replace(/\r?\n/g, '\n').trim();
const ruleOf = (block: string[]) => block.find(l => l.startsWith('RRULE:'))!.slice(6);

/** Both calls refuse, or the one `only` names, with nothing written. */
async function refuses(stored: string, starts: string[], fromOccurrence: unknown, pattern: RegExp, only?: 'update' | 'delete', options: ServerOptions = {}) {
  for (const action of only ? [only] : ['update', 'delete'] as const) {
    const { client, log } = makeServer(stored, starts, options);
    await assert.rejects(() => (action === 'update' ? client.updateCalendarEvent(UID, { fromOccurrence, title }) : client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence })), (err: unknown) => {
      assert.ok(err instanceof InvalidInputError, `expected InvalidInputError, got ${err}`);
      assert.match(err.message, pattern);
      assert.match(err.message, action === 'update' ? /Nothing was changed/ : /Nothing was deleted/);
      return true;
    });
    assert.deepEqual(log, []);
  }
}
async function refusesFields(stored: string, starts: string[], fields: UpdateEventFields, pattern: RegExp) {
  const { client, log } = makeServer(stored, starts);
  await assert.rejects(() => client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, ...fields }), (err: unknown) => {
    assert.ok(err instanceof InvalidInputError, `expected InvalidInputError, got ${err}`);
    assert.match(err.message, pattern);
    return true;
  });
  assert.deepEqual(log, []);
}

describe('fromOccurrence: the two records a change leaves', () => {
  it('ends the original before the occurrence, and starts a new series there with the change', async () => {
    const { earlier, later, creates, puts, newId, result, original, created } = await split(EDITED, THURSDAYS, { fromOccurrence: FOURTH, title });
    assert.deepEqual(sorted(earlier), sorted([
      kept(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270126T220000Z', [at('EXDATE', '20270211')]: undefined }),
      kept(EARLIER),
    ]));
    assert.deepEqual(sorted(later), sorted([
      moved(SERIES, { DTSTART: at('DTSTART', '20270128T090000'), [at('EXDATE', '20270121')]: undefined, SUMMARY: 'SUMMARY:Planning\\, long' }),
      moved(LATER),
    ]));
    assert.equal(creates[0].filename, `${newId}.ics`);
    assert.equal(puts[0].calendarObject.etag, '"v0"');
    for (const { headers } of [creates[0], puts[0]]) {
      assert.equal(headers?.['Scheduling-Enabled'], 'F');
      assert.equal(headers?.['X-Cyrus-rewrite-usedefaultalerts'], 'F');
    }
    assert.deepEqual(result.split, { at: FOURTH, ends: { until: '2027-01-27T09:00:00' }, parts: { exclusions: 1, edited: 1 }, newEventId: newId });
    assert.equal(result.eventId, UID);
    // The original now has an end, so its definition gets one; the new series has none, and keeps the one it had.
    assert.match(original, /TZUNTIL:2027/);
    assert.ok(created.startsWith(record([SERIES]).split('BEGIN:VEVENT')[0]));
  });

  it('an earlier occurrence moved past the cut stays with the original, and a later one moved before it goes', async () => {
    const past = vevent(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '20270302T090000'), 'DURATION:PT1H', 'SUMMARY:Planning', 'SEQUENCE:3');
    const before = vevent(at('RECURRENCE-ID', '20270218T090000'), at('DTSTART', '20270112T090000'), 'DURATION:PT1H', 'SUMMARY:Planning', 'SEQUENCE:3');
    const { earlier, later } = await split(record([SERIES, past, before]), THURSDAYS, { fromOccurrence: FOURTH, title });
    assert.deepEqual(sorted(earlier.slice(1)), sorted([kept(past)]));
    assert.ok(later.some(b => b.includes(at('RECURRENCE-ID', '20270218T090000')) && b.includes(at('DTSTART', '20270112T090000'))));
    assert.equal(later.length, 2);
  });

  it('an exclusion line with several dates is shared out', async () => {
    const joined = swapped(SERIES, { [at('EXDATE', '20270121')]: at('EXDATE', '20270121T090000,20270211T090000'), [at('EXDATE', '20270211')]: undefined });
    const { earlier, later, result } = await split(record([joined]), THURSDAYS, { fromOccurrence: FOURTH, title });
    const exclusions = (blocks: string[][]) => blocks[0].filter(l => l.startsWith('EXDATE'));
    assert.deepEqual([exclusions(earlier), exclusions(later)], [[at('EXDATE', '20270121T090000')], [at('EXDATE', '20270211T090000')]]);
    assert.deepEqual(result.split?.parts, { exclusions: 1, edited: 0 });
  });

  it('an exclusion stored twice is counted once', async () => {
    const twice = inserted(SERIES, at('EXDATE', '20270211T090000'));
    assert.deepEqual((await split(record([twice]), THURSDAYS, { fromOccurrence: FOURTH, title })).result.split?.parts, { exclusions: 1, edited: 0 });
  });

  it('the new series is stamped as of the write, also by a change that raises no number', async () => {
    const { later } = await split(EDITED, THURSDAYS, { fromOccurrence: FOURTH, transparency: 'free' });
    for (const block of later) assert.deepEqual(block.filter(l => /^(DTSTAMP|LAST-MODIFIED)/.test(l)).sort(), ['DTSTAMP:now', 'LAST-MODIFIED:now']);
  });

  it('the edited occurrences of the new series are in an order the server lists all of them in', async () => {
    // The first moves to the start the second has left, which the server lists only after the second.
    const taker = vevent(at('RECURRENCE-ID', '20270204T090000'), at('DTSTART', '20270218T090000'), 'DURATION:PT1H', 'SUMMARY:Taker', 'SEQUENCE:3');
    const leaver = vevent(at('RECURRENCE-ID', '20270218T090000'), at('DTSTART', '20270219T090000'), 'DURATION:PT1H', 'SUMMARY:Leaver', 'SEQUENCE:3');
    const { later } = await split(record([SERIES, taker, leaver]), THURSDAYS, { fromOccurrence: FOURTH, title });
    assert.deepEqual(later.slice(1).map(b => b.find(l => l.startsWith('SUMMARY'))), ['SUMMARY:Leaver', 'SUMMARY:Taker']);
  });

  it('the occurrence named may itself be edited, and stays so in the new series', async () => {
    const chosen = vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270130T140000'), 'DURATION:PT1H', 'SUMMARY:Planning', 'LOCATION:Room 2', 'SEQUENCE:3');
    const { later, result } = await split(record([SERIES, chosen]), THURSDAYS, { fromOccurrence: FOURTH, title });
    assert.deepEqual(sorted(later), sorted([
      moved(SERIES, { DTSTART: at('DTSTART', '20270128T090000'), [at('EXDATE', '20270121')]: undefined, SUMMARY: 'SUMMARY:Planning\\, long' }),
      moved(chosen, { SUMMARY: 'SUMMARY:Planning\\, long' }),
    ]));
    assert.deepEqual(result.split?.parts, { exclusions: 1, edited: 1 });
    const plan = await makeServer(record([SERIES, chosen]), THURSDAYS).client.planCalendarUpdate(UID, { fromOccurrence: FOURTH, title });
    assert.equal(plan.series?.from?.now, '2027-01-30T14:00:00');
  });

  it('a chain keeps the link to its first series, and any other link', async () => {
    const linked = inserted(SERIES, 'RELATED-TO;RELTYPE=FIRST:the-first@example.com', 'RELATED-TO;RELTYPE=NEXT:stale@example.com', 'RELATED-TO;RELTYPE=PARENT:p@example.com', 'RELATED-TO:plain@example.com');
    const { earlier, later } = await split(record([linked]), THURSDAYS, { fromOccurrence: FOURTH, title });
    const links = (block: string[]) => block.filter(l => l.startsWith('RELATED-TO')).sort();
    const others = ['RELATED-TO:plain@example.com', 'RELATED-TO;RELTYPE=PARENT:p@example.com'];
    assert.deepEqual(links(earlier[0]), [...others, 'RELATED-TO;RELTYPE=FIRST:the-first@example.com', 'RELATED-TO;RELTYPE=NEXT:NEW'].sort());
    assert.deepEqual(links(later[0]), [...others, 'RELATED-TO;RELTYPE=FIRST:the-first@example.com', 'RELATED-TO;RELTYPE=NEXT:stale@example.com'].sort());
  });

  it('a series on the calendar\'s default reminders stays on them, sent without the ones the server supplied', async () => {
    const own = ['BEGIN:VALARM', 'UID:own-1', 'TRIGGER;RELATED=START:-PT1H', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
    const supplied = ['BEGIN:VALARM', 'UID:default-1', 'TRIGGER;RELATED=START:-PT10M', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE', 'END:VALARM'];
    const follows = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE';
    const master = inserted(SERIES.filter(l => !ALARM.includes(l) || l === 'END:VEVENT'), follows, ...supplied);
    const other = inserted(LATER, ...own);
    const { later, earlier } = await split(record([master, other]), THURSDAYS, { fromOccurrence: FOURTH, title });
    assert.ok(later[0].includes(follows));
    assert.ok(!later[0].includes('BEGIN:VALARM'), 'the new series is sent without them');
    assert.ok(earlier[0].includes('UID:default-1'), 'the original keeps its own as stored');
    assert.ok(own.every(l => later[1].includes(l)));
  });
});

describe('fromOccurrence: where the original series ends', () => {
  const rule = (block: string[], value: string) => swapped(block, { 'RRULE:': `RRULE:${value}` });
  const PLAIN = SERIES.filter(l => !l.startsWith('EXDATE'));
  const cutAt = async (block: string[], starts: string[], from: string, definition?: string[]) => {
    const { blocks, result } = await cut(record([block], definition), starts, from);
    return [ruleOf(blocks[0]), result.from!.ends, result.from!.remaining];
  };
  const day = vevent('DTSTART;VALUE=DATE:20270107', 'DTEND;VALUE=DATE:20270108', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp', 'SEQUENCE:0');
  const days = THURSDAYS.map(d => d.slice(0, 8));
  const floating = vevent('DTSTART:20270107T090000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Medicine', 'SEQUENCE:0');

  it('with no end: the day before at that clock time, in UTC, or that date for an all-day series', async () => {
    assert.deepEqual(await cutAt(PLAIN, THURSDAYS, FOURTH), ['FREQ=WEEKLY;UNTIL=20270126T220000Z', { until: '2027-01-27T09:00:00' }, undefined]);
    assert.deepEqual(await cutAt(day, days, '2027-01-28', []), ['FREQ=WEEKLY;UNTIL=20270127T000000Z', { until: '2027-01-27' }, undefined]);
  });

  it('the day before is on the series\' own clock across a daylight-saving change', async () => {
    // The clock goes back early on 4 April, so 24 hours before that occurrence is 10:00 the day before.
    const daily = rule(swapped(PLAIN, { DTSTART: at('DTSTART', '20270401T090000') }), 'FREQ=DAILY');
    const starts = ['20270401', '20270402', '20270403', '20270404', '20270405'].map(d => `${d}T090000`);
    assert.equal((await cutAt(daily, starts, '2027-04-04T09:00:00'))[0], 'FREQ=DAILY;UNTIL=20270402T220000Z');
  });

  it('with a count: the occurrences before it, deleted ones counted', async () => {
    const counted = rule(SERIES, 'FREQ=WEEKLY;COUNT=8');
    assert.deepEqual(await cutAt(counted, THURSDAYS, FOURTH), ['FREQ=WEEKLY;COUNT=3', { count: 3 }, 5]);
    const { later, result, text } = await split(record([counted]), THURSDAYS, { fromOccurrence: FOURTH, title });
    assert.equal(ruleOf(later[0]), 'FREQ=WEEKLY;COUNT=5');
    assert.equal(result.split?.remaining, 5);
    assert.match(text, /now ends after 3 occurrences, deleted ones counted\. The new series has the 5 occurrences that were left, deleted ones counted\./);
  });

  it('with an end date: the previous occurrence\'s own start while it stands, and otherwise as with no end', async () => {
    const until = rule(SERIES, 'FREQ=WEEKLY;UNTIL=20270225T125959Z');
    // The third is deleted, the fourth is not.
    assert.deepEqual(await cutAt(until, THURSDAYS, FOURTH), ['FREQ=WEEKLY;UNTIL=20270126T220000Z', { until: '2027-01-27T09:00:00' }, undefined]);
    assert.deepEqual(await cutAt(until, THURSDAYS, '2027-02-04T09:00:00'), ['FREQ=WEEKLY;UNTIL=20270127T220000Z', { until: FOURTH }, undefined]);
    const allDay = rule(day, 'FREQ=WEEKLY;UNTIL=20270225');
    assert.deepEqual((await cutAt(allDay, days, '2027-01-28', [])).slice(0, 2), ['FREQ=WEEKLY;UNTIL=20270121T000000Z', { until: '2027-01-21' }]);
    const { later } = await split(record([until]), THURSDAYS, { fromOccurrence: FOURTH, title });
    assert.equal(ruleOf(later[0]), 'FREQ=WEEKLY;UNTIL=20270225T125959Z', 'the new series keeps the old end');
  });

  it('an edited previous occurrence stands, and the end takes its original start', async () => {
    const until = rule(PLAIN, 'FREQ=WEEKLY;UNTIL=20270225T125959Z');
    const third = vevent(at('RECURRENCE-ID', '20270121T090000'), at('DTSTART', '20270122T150000'), 'DURATION:PT1H', 'SUMMARY:Moved', 'SEQUENCE:3');
    const { blocks } = await cut(record([until, third]), THURSDAYS, FOURTH);
    assert.equal(ruleOf(blocks[0]), 'FREQ=WEEKLY;UNTIL=20270120T220000Z');
  });

  it('an exclusion that is only a date does not count a timed previous occurrence as deleted', async () => {
    const dated = inserted(rule(PLAIN, 'FREQ=WEEKLY;UNTIL=20270225T125959Z'), 'EXDATE;VALUE=DATE:20270121');
    assert.equal((await cutAt(dated, THURSDAYS, FOURTH))[0], 'FREQ=WEEKLY;UNTIL=20270120T220000Z');
  });

  it('a previous occurrence that daylight saving skips is still in the series', async () => {
    const nightly = rule(swapped(PLAIN, { DTSTART: at('DTSTART', '20270919T023000') }), 'FREQ=WEEKLY;UNTIL=20271107T125959Z');
    const starts = ['20270919', '20270926', '20271003', '20271010'].map(d => `${d}T023000`);
    // It falls at 03:30 at +11, which is the instant the end names.
    assert.equal((await cutAt(nightly, starts, '2027-10-10T02:30:00'))[0], 'FREQ=WEEKLY;UNTIL=20271002T163000Z');
  });

  it('a delete does not ask for a length that only a new series would need', async () => {
    const mixed = record([swapped(PLAIN, { 'DURATION:': 'DTEND;VALUE=DATE:20270108' })]);
    assert.equal(ruleOf((await cut(mixed, THURSDAYS, FOURTH, { expands: record([PLAIN]) })).blocks[0]), 'FREQ=WEEKLY;UNTIL=20270126T220000Z');
    await refuses(mixed, THURSDAYS, FOURTH, /has no length for a repeating event to keep\. Change the series first/, 'update', { expands: record([PLAIN]) });
  });

  it('a floating series ends at the same clock time as one in a zone, on its own clock', async () => {
    assert.deepEqual((await cutAt(floating, THURSDAYS, FOURTH, [])).slice(0, 2), ['FREQ=WEEKLY;UNTIL=20270127T090000Z', { until: '2027-01-27T09:00:00' }]);
    assert.equal((await cutAt(rule(floating, 'FREQ=WEEKLY;UNTIL=20270225T235959Z'), THURSDAYS, FOURTH, []))[0], 'FREQ=WEEKLY;UNTIL=20270121T090000Z');
    assert.equal((await cutAt(rule(floating, 'FREQ=WEEKLY;COUNT=8'), THURSDAYS, FOURTH, []))[0], 'FREQ=WEEKLY;COUNT=3');
  });

  it('a series stored in UTC is cut on the UTC clock', async () => {
    const utc = vevent('DTSTART:20270106T220000Z', 'DTEND:20270106T230000Z', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Call', 'SEQUENCE:0');
    const starts = ['20270106', '20270113', '20270120', '20270127'].map(d => `${d}T220000Z`);
    assert.equal((await cutAt(utc, starts, FOURTH, []))[0], 'FREQ=WEEKLY;UNTIL=20270126T220000Z');
    const { later } = await split(record([utc], []), starts, { fromOccurrence: FOURTH, title });
    assert.deepEqual(later[0].filter(l => l.startsWith('DT') && !l.startsWith('DTSTAMP')), ['DTSTART:20270127T220000Z', 'DTEND:20270127T230000Z']);
  });

  it('an occurrence at a time daylight saving skips keeps the series\' clock time, not the one it falls at', async () => {
    const nightly = vevent(at('DTSTART', '20270919T023000'), at('DTEND', '20270919T033000'), 'RRULE:FREQ=WEEKLY', 'SUMMARY:Backup', 'SEQUENCE:3');
    const starts = ['20270919', '20270926', '20271003', '20271010'].map(d => `${d}T023000`);
    const { earlier, later } = await split(record([nightly]), starts, { fromOccurrence: '2027-10-03T03:30:00', title });
    assert.equal(ruleOf(earlier[0]), 'FREQ=WEEKLY;UNTIL=20271001T163000Z');
    assert.ok(later[0].includes(at('DTSTART', '20271003T023000')), later[0].join('|'));
  });

  it('where the first one meets a clock change, the length is stored, as a whole series given that start has it', async () => {
    const times = (block: string[]) => block.filter(l => /^(DTSTART|DTEND|DURATION)/.test(l));
    const third = vevent(at('DTSTART', '20270915T023000'), at('DTEND', '20270915T033000'), 'RRULE:FREQ=DAILY;INTERVAL=3', 'SUMMARY:Backup', 'SEQUENCE:3');
    const starts = ['0915', '0918', '0921', '0924', '0927', '0930', '1003', '1006'].map(d => `2027${d}T023000`);
    const wanted = [at('DTSTART', '20271003T023000'), 'DURATION:PT1H'];
    const { later } = await split(record([third]), starts, { fromOccurrence: '2027-10-03T03:30:00', title });
    assert.deepEqual(times(later[0]), wanted);
    const whole = makeServer(record([third]), starts);
    await accepted(whole.client.updateCalendarEvent(UID, { series: true, start: '2027-10-03T02:30:00', moveSeriesTo: true }));
    assert.deepEqual(times(eventBlocks(whole.puts[0].calendarObject.data as string)[0]), wanted);
  });

  it('one with no length has that stored too where daylight saving skips the first start', async () => {
    const times = (block: string[]) => block.filter(l => /^(DTSTART|DTEND|DURATION)/.test(l));
    const empty = vevent(at('DTSTART', '20270915T023000'), at('DTEND', '20270915T023000'), 'RRULE:FREQ=DAILY;INTERVAL=3', 'SUMMARY:Backup', 'SEQUENCE:3');
    const starts = ['0915', '0918', '0921', '0924', '0927', '0930', '1003', '1006'].map(d => `2027${d}T023000`);
    const { later } = await split(record([empty]), starts, { fromOccurrence: '2027-10-03T03:30:00', title });
    assert.deepEqual(times(later[0]), [at('DTSTART', '20271003T023000'), 'DURATION:PT0S']);
  });

  it('an end in another zone than the start stays an end where daylight saving skips the first start', async () => {
    const abroad = vevent(at('DTSTART', '20270915T023000'), 'DTEND;TZID=Asia/Tokyo:20270915T023000', 'RRULE:FREQ=DAILY;INTERVAL=3', 'SUMMARY:Backup', 'SEQUENCE:3');
    const starts = ['0915', '0918', '0921', '0924', '0927', '0930', '1003', '1006'].map(d => `2027${d}T023000`);
    const { later } = await split(record([abroad]), starts, { fromOccurrence: '2027-10-03T03:30:00', title });
    assert.deepEqual(later[0].filter(l => /^(DTSTART|DTEND|DURATION)/.test(l)), [at('DTSTART', '20271003T023000'), 'DTEND;TZID=Asia/Tokyo:20271003T023000']);
  });

  it('an end stored as an end moves with the start, in the form it had', async () => {
    const times = async (block: string[], starts: string[], from: string, definition?: string[]) =>
      (await split(record([block], definition), starts, { fromOccurrence: from, title })).later[0].filter(l => /^(DTSTART|DTEND|DURATION)/.test(l));
    const ended = swapped(PLAIN, { 'DURATION:': at('DTEND', '20270107T103000') });
    assert.deepEqual(await times(ended, THURSDAYS, FOURTH), [at('DTSTART', '20270128T090000'), at('DTEND', '20270128T103000')]);
    assert.deepEqual(await times(day, days, '2027-01-28', []), ['DTSTART;VALUE=DATE:20270128', 'DTEND;VALUE=DATE:20270129']);
    assert.deepEqual(await times(swapped(floating, { 'DURATION:': 'DTEND:20270107T100000' }), THURSDAYS, FOURTH, []), ['DTSTART:20270128T090000', 'DTEND:20270128T100000']);
  });
});

describe('fromOccurrence: the change on the new series', () => {
  const timesOf = (block: string[]) => block.filter(l => /^(DTSTART|DTEND|DURATION|EXDATE|RECURRENCE-ID)/.test(l));

  it('another date moves the later part, its deleted and edited occurrences with it, with no moveSeriesTo', async () => {
    const { later, earlier, text, result } = await split(EDITED, THURSDAYS, { fromOccurrence: FOURTH, start: '2027-01-29T11:00:00' });
    assert.deepEqual(timesOf(later[0]), [at('DTSTART', '20270129T110000'), 'DURATION:PT1H', at('EXDATE', '20270212T110000')]);
    // One with a start of its own keeps it.
    assert.deepEqual(timesOf(later[1]), [at('RECURRENCE-ID', '20270219T110000'), at('DTSTART', '20270218T093000'), 'DURATION:PT2H']);
    assert.deepEqual(timesOf(earlier[0]), [at('DTSTART', '20270107T090000'), 'DURATION:PT1H', at('EXDATE', '20270121T090000')]);
    assert.equal(result.start?.time, '2027-01-29T11:00:00');
    assert.match(text, /^Calendar event updated\. Event ID: "series-146@example\.com"\. The occurrence of 2027-01-28T09:00:00 and every later one are now a series of their own, event ID "\S+@fastmail-mcp", which has the change\. The original series keeps the earlier ones and now ends on 2027-01-27T09:00:00\. Moved to the new series: 1 edited occurrence and 1 exclusion for deleted occurrences\. In the new series: The first start was /);
  });

  it('a new rule counts from the new series\' start, and the stored one passed back keeps what was left', async () => {
    const counted = record([swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;COUNT=8' })]);
    const ruleFor = async (recurrenceRule: UpdateEventFields['recurrenceRule']) => ruleOf((await split(counted, THURSDAYS, { fromOccurrence: FOURTH, title, recurrenceRule })).later[0]);
    assert.equal(await ruleFor({ frequency: 'weekly', count: 8 }), 'FREQ=WEEKLY;COUNT=5');
    assert.equal(await ruleFor({ frequency: 'weekly', count: 3 }), 'FREQ=WEEKLY;COUNT=3');
    assert.equal(await ruleFor({ frequency: 'daily' }), 'FREQ=DAILY');
    const { result, text } = await split(counted, THURSDAYS, { fromOccurrence: FOURTH, title, recurrenceRule: { frequency: 'weekly', count: 3 } });
    assert.equal(result.split?.remaining, undefined, 'the ones left of the old rule are not what the new one gives');
    assert.doesNotMatch(text, /that were left/);
  });

  it('a counted series takes its own rule passed back beside another date', async () => {
    const counted = record([swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;COUNT=8' })]);
    const { later } = await split(counted, THURSDAYS, { fromOccurrence: FOURTH, start: '2027-01-29T09:00:00', recurrenceRule: { frequency: 'weekly', count: 8 } });
    assert.equal(ruleOf(later[0]), 'FREQ=WEEKLY;COUNT=5');
  });

  it('another time zone, and a switch to all-day, reach the new series alone', async () => {
    const zoned = await split(EDITED, THURSDAYS, { fromOccurrence: FOURTH, start: '2027-01-28T09:00:00', end: '2027-01-28T10:00:00', timeZone: 'Asia/Tokyo' });
    assert.ok(zoned.later[0].includes('DTSTART;TZID=Asia/Tokyo:20270128T090000'));
    assert.ok(zoned.earlier[0].includes(at('DTSTART', '20270107T090000')));
    assert.ok(zoned.created.includes('TZID:Asia/Tokyo') && !zoned.original.includes('Tokyo'));
    const { later, earlier } = await split(record([SERIES]), THURSDAYS, { fromOccurrence: FOURTH, start: '2027-01-28' });
    assert.ok(later[0].includes('DTSTART;VALUE=DATE:20270128'), later[0].join('|'));
    assert.ok(earlier[0].includes(at('DTSTART', '20270107T090000')));
    const floating = record([swapped(SERIES, { DTSTART: 'DTSTART:20270107T090000', EXDATE: undefined })], []);
    const floated = await split(floating, THURSDAYS, { fromOccurrence: FOURTH, start: '2027-01-28' });
    assert.ok(floated.later[0].includes('DTSTART;VALUE=DATE:20270128'), floated.later[0].join('|'));
    assert.ok(floated.earlier[0].includes('DTSTART:20270107T090000'));
  });

  it('reminders and cleared fields reach the new series alone', async () => {
    const stored = record([inserted(SERIES, 'LOCATION:Room 1')]);
    const { later, earlier } = await split(stored, THURSDAYS, { fromOccurrence: FOURTH, clearFields: ['location'], reminders: [], replaceReminders: true });
    assert.ok(!later[0].some(l => l.startsWith('LOCATION') || l === 'BEGIN:VALARM'));
    assert.ok(earlier[0].includes('LOCATION:Room 1') && earlier[0].includes('UID:alarm-1'));
  });

  it('a switch to all-day takes a reminder this server cannot write off the new series alone, and returns it', async () => {
    const odd = ['BEGIN:VALARM', 'UID:odd-1', 'TRIGGER;RELATED=START:-PT90S', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
    for (const [reminders, left] of [[undefined, []], [[{ daysBefore: 1, at: '18:00' }], ['TRIGGER;RELATED=START:-PT6H']]] as const) {
      const { later, earlier, result } = await split(record([inserted(SERIES, ...odd)]), THURSDAYS, { fromOccurrence: FOURTH, start: '2027-01-28', ...(reminders && { reminders: [...reminders] }) });
      assert.deepEqual(later[0].filter(l => l.startsWith('TRIGGER')), left);
      assert.ok(earlier[0].includes('UID:odd-1'), 'the original keeps it');
      assert.deepEqual(JSON.parse(updateCalendarEventContent(result, '')[1].text).removedReminders, [ALARM, odd].map(a => a.join('\r\n')));
    }
  });
});

describe('fromOccurrence: values the event already has', () => {
  const COUNTED = record([swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;COUNT=8' })]);
  async function unchanged(stored: string, fields: UpdateEventFields, of: 'series' | 'occurrence') {
    const { client, log } = makeServer(stored, THURSDAYS);
    const result = await accepted(client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, ...fields }));
    assert.deepEqual(log, []);
    assert.deepEqual([result.unchanged, result.split], [{ of }, undefined]);
    assert.deepEqual((await client.planCalendarUpdate(UID, { fromOccurrence: FOURTH, ...fields })).unchanged, { of });
  }

  it('what a read of an ordinary occurrence shows, passed back, writes nothing', async () => {
    const shown = { title: 'Planning', start: FOURTH, end: '2027-01-28T10:00:00', transparency: 'busy', reminders: [{ amount: 15, unit: 'minutes' }] } as UpdateEventFields;
    await unchanged(record([SERIES]), shown, 'series');
    await unchanged(COUNTED, { ...shown, recurrenceRule: { frequency: 'weekly', count: 8 } }, 'series');
  });

  it('a text stored with a space or a line break at its end, passed back as a read gives it, writes nothing', async () => {
    const stored = (end: string) => record([inserted(swapped(SERIES, { SUMMARY: `SUMMARY:Planning${end}` }), `DESCRIPTION:Bring notes${end}`, `LOCATION:Level 3${end}`)]);
    for (const [end, shown] of [[' ', ' '], ['\\n', '\n']]) {
      for (const fields of [{ title: `Planning${shown}` }, { description: `Bring notes${shown}` }, { location: `Level 3${shown}` }]) await unchanged(stored(end), fields, 'series');
    }
  });

  it('a line moved from the end of the description to the start of the location is a change', async () => {
    const stored = inserted(SERIES, 'DESCRIPTION:Agenda\\nRoom 2', 'LOCATION:Level 3');
    const { client, log, creates } = makeServer(record([stored]), THURSDAYS);
    const { unchanged: same } = await accepted(client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, description: 'Agenda', location: 'Room 2\nLevel 3' }));
    assert.deepEqual([same, log], [undefined, ['create', 'update']]);
    const [later] = eventBlocks(creates[0].iCalString);
    assert.ok(later.includes('DESCRIPTION:Agenda') && later.includes('LOCATION:Room 2\\nLevel 3'));
  });

  it('goes by the series, and not by an edited occurrence', async () => {
    const own = vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T140000'), 'DURATION:PT1H', 'SUMMARY:own', 'SEQUENCE:3');
    const stored = record([SERIES, own]);
    // The series' title is no change, though that occurrence has another.
    await unchanged(stored, { title: 'Planning', start: FOURTH }, 'series');
    // That occurrence's title is one, and the later ones take it.
    const { client, log } = makeServer(stored, THURSDAYS);
    const result = await client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, title: 'own' });
    assert.deepEqual([result.unchanged, log], [undefined, ['create', 'update']]);
    const { later, result: named } = await split(stored, THURSDAYS, { fromOccurrence: FOURTH, title: 'own', recurrenceRule: { frequency: 'daily' } });
    assert.deepEqual([later[0].includes('SUMMARY:own'), ruleOf(later[0])], [true, 'FREQ=DAILY']);
    assert.equal(named.split?.keeps, undefined, 'the title passed is the one it has');
  });
});

describe('fromOccurrence: an occurrence edited on its own, as in the web app', () => {
  // The series and the edit the app was measured on.
  const x = vevent(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SUMMARY:x', 'SEQUENCE:1');
  const own = vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T140000'), 'DURATION:PT1H', 'SUMMARY:own', 'SEQUENCE:1');
  const stored = record([x, own]);
  const short = (block: string[]) => block.filter(l => /^(RECURRENCE-ID|DTSTART|DURATION|SUMMARY)/.test(l));

  it('a new title is the later ones\', and that one keeps its own', async () => {
    const { earlier, later, text, result, newId } = await split(stored, THURSDAYS, { fromOccurrence: FOURTH, title: 'NEW' });
    assert.equal(earlier.length, 1);
    assert.deepEqual(later.map(short), [[at('DTSTART', '20270128T090000'), 'DURATION:PT1H', 'SUMMARY:NEW'],
      [at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T140000'), 'DURATION:PT1H', 'SUMMARY:own']]);
    assert.deepEqual(result.split?.keeps, { what: ['title'], under: FOURTH });
    assert.ok(text.includes(`event ID "${newId}". The later ones have the change. The one of ${FOURTH} was edited on its own and keeps its own title. To change it, pass that event ID with occurrence "${FOURTH}". The original series`), text);
    assert.doesNotMatch(text, /which has the change/);
  });

  it('a new time is the later ones\', and that one stays, stored under the new start', async () => {
    const fields = { fromOccurrence: FOURTH, start: '2027-01-28T11:00:00', end: '2027-01-28T12:00:00' };
    const { later, text, result } = await split(stored, THURSDAYS, fields);
    assert.deepEqual(later.map(short), [[at('DTSTART', '20270128T110000'), 'DURATION:PT1H', 'SUMMARY:x'],
      [at('RECURRENCE-ID', '20270128T110000'), at('DTSTART', '20270128T140000'), 'DURATION:PT1H', 'SUMMARY:own']]);
    assert.deepEqual(result.split?.keeps, { what: ['start'], under: '2027-01-28T11:00:00' });
    assert.match(text, /keeps its own start\. To change it, pass that event ID with occurrence "2027-01-28T11:00:00"\./);
    const plan = await makeServer(stored, THURSDAYS).client.planCalendarUpdate(UID, fields);
    assert.deepEqual([plan.series?.firstStart, plan.series?.from?.now, plan.series?.from?.keeps?.what],
      [{ before: FOURTH, after: '2027-01-28T11:00:00' }, '2027-01-28T14:00:00', ['start']]);
  });

  // A daily series whose 8 January was edited to an afternoon of its own.
  const EIGHTH = '2027-01-08T09:00:00';
  const days = Array.from({ length: 12 }, (_, i) => `202701${String(5 + i).padStart(2, '0')}T090000`);
  const daily = vevent(at('DTSTART', '20270105T090000'), 'DURATION:PT1H', 'RRULE:FREQ=DAILY;COUNT=12', 'SUMMARY:x', 'SEQUENCE:1');
  const editedOn = (date: string, clock: string) => vevent(at('RECURRENCE-ID', `202701${date}T090000`), at('DTSTART', clock), 'DURATION:PT1H', 'SUMMARY:own', 'SEQUENCE:1');
  const both = async (fields: UpdateEventFields, ...blocks: string[][]) => {
    const stored = record([daily, ...blocks]);
    const { text, result } = await split(stored, days, { fromOccurrence: EIGHTH, ...fields });
    return { text, result, plan: await makeServer(stored, days).client.planCalendarUpdate(UID, { fromOccurrence: EIGHTH, ...fields }) };
  };

  it('a start of its own that a new time zone moves is told once, as what it becomes', async () => {
    const fields = { start: EIGHTH, end: '2027-01-08T09:30:00', timeZone: 'Asia/Tokyo' };
    const { text, result, plan } = await both(fields, editedOn('08', '20270108T140000'));
    // 14:00 in Tokyo is 16:00 in Sydney, and 09:00 there is 11:00.
    const own = { what: [], now: { start: '2027-01-08T16:00:00' }, under: '2027-01-08T11:00:00' };
    assert.deepEqual(result.split?.keeps, own);
    assert.ok(text.includes(` The later ones have the change. The one of ${EIGHTH} was edited on its own and now starts at 2027-01-08T16:00:00. To change it, pass that event ID with occurrence "2027-01-08T11:00:00".`), text);
    assert.equal(text.split('2027-01-08T16:00:00').length, 2, text);
    assert.deepEqual([plan.series?.from?.keeps, plan.series?.zone?.retimed], [own, undefined]);
    // Another one is told among the edited ones still.
    const two = await both(fields, editedOn('08', '20270108T140000'), editedOn('10', '20270110T150000'));
    assert.deepEqual(two.result.series?.zone?.retimed, [{ of: '2027-01-10T09:00:00', start: '2027-01-10T17:00:00' }]);
  });

  it('a start of its own that a switch to all-day or timed changes is told once, as what it becomes', async () => {
    const { text, result, plan } = await both({ start: '2027-01-06' }, editedOn('08', '20270108T140000'));
    const own = { what: [], now: { start: '2027-01-08' }, under: '2027-01-06' };
    assert.deepEqual(result.split?.keeps, own);
    assert.match(text, / was edited on its own and now starts at 2027-01-08\. To change it, pass that event ID with occurrence "2027-01-06"\./);
    assert.deepEqual([plan.series?.from?.keeps, plan.series?.switched?.edited], [own, undefined]);
    // One stored in Los Angeles goes by its date there, a day before the one a listing showed.
    const abroad = await both({ start: '2027-01-07' }, swapped(editedOn('08', ''), { DTSTART: 'DTSTART;TZID=America/Los_Angeles:20270108T140000' }));
    assert.deepEqual(abroad.result.split?.keeps?.now, { start: '2027-01-08' });
    assert.equal(abroad.result.series?.switched?.redated, undefined, 'not told again among those now on another date');
    const allDay = [vevent('DTSTART;VALUE=DATE:20270105', 'DURATION:P1D', 'RRULE:FREQ=DAILY;COUNT=12', 'SUMMARY:x', 'SEQUENCE:1'),
      vevent('RECURRENCE-ID;VALUE=DATE:20270108', 'DTSTART;VALUE=DATE:20270109', 'DURATION:P1D', 'SUMMARY:own', 'SEQUENCE:1')];
    const timed = (await split(record(allDay, []), days.map(d => d.slice(0, 8)), { fromOccurrence: '2027-01-08', start: EIGHTH })).result;
    assert.deepEqual(timed.split?.keeps?.now, { start: '2027-01-09T00:00:00' });
    assert.equal(timed.series?.switched?.midnight, undefined, 'nor among those now at midnight');
    const away = await both({ start: '2027-01-08', title: 'NEW' }, editedOn('08', '20270109T140000'));
    assert.deepEqual(away.result.split?.keeps, { what: ['title'], now: { start: '2027-01-09' }, under: '2027-01-08' });
    assert.match(away.text, / keeps its own title, and now starts at 2027-01-09\. /);
    // On the date the series has there, it has nothing of its own left.
    assert.equal((await both({ start: '2027-01-08' }, editedOn('08', '20270108T140000'))).result.split?.keeps, undefined);
  });

  it('a length of its own in hours, which an all-day series does not show, is not one it keeps', async () => {
    const long = swapped(editedOn('08', '20270108T090000'), { 'DURATION:': 'DURATION:PT30H' });
    const { text, result, plan } = await both({ start: '2027-01-08', end: '2027-01-10' }, long);
    assert.deepEqual(result.split?.keeps, { what: [], now: { length: '1 day' }, under: '2027-01-08' });
    assert.match(text, / was edited on its own and now lasts 1 day\. /);
    assert.deepEqual([result.series?.length, plan.series?.length], Array(2).fill({ before: '1 hour', after: '2 days' }), 'nor counted among those that do');
    // With a day for each, it has the series' length.
    const day = await both({ start: '2027-01-08' }, long);
    assert.deepEqual([day.result.split?.keeps, day.result.series?.length], [undefined, { before: '1 hour', after: '1 day' }]);
    // Whole days are shown as before.
    const days = await both({ start: '2027-01-08' }, swapped(long, { 'DURATION:': 'DURATION:P2D' }));
    assert.deepEqual([days.result.split?.keeps?.what, days.result.series?.length?.keepOwn], [['length'], 1]);
  });

  it('one that had no length of its own takes none from the count of those that keep theirs', async () => {
    const renamed = swapped(own, { DTSTART: at('DTSTART', '20270128T090000') });
    const long = vevent(at('RECURRENCE-ID', '20270204T090000'), at('DTSTART', '20270204T090000'), 'DURATION:P2D', 'SUMMARY:x', 'SEQUENCE:1');
    const { text } = await split(record([x, renamed, long]), THURSDAYS, { fromOccurrence: FOURTH, start: '2027-01-28' });
    assert.match(text, / 1 edited occurrence keeps its own length\./);
  });

  it('names each value passed that it keeps, and none that it takes', async () => {
    const keeps = async (edited: string[], fields: UpdateEventFields, series = x) =>
      (await split(record([series, edited]), THURSDAYS, { fromOccurrence: FOURTH, ...fields })).result.split?.keeps?.what;
    const placed = inserted(x, 'LOCATION:Room 1', 'DESCRIPTION:Agenda');
    const all = inserted(swapped(own, { 'DURATION:': 'DURATION:PT2H' }), 'LOCATION:Hall', 'DESCRIPTION:Mine', 'TRANSP:TRANSPARENT', ...ALARM);
    assert.deepEqual(await keeps(all, { title: 'NEW', description: 'd', clearFields: ['location'], transparency: 'busy', start: '2027-01-28T11:00:00', end: '2027-01-28T12:30:00', reminders: [{ amount: 1, unit: 'hours' }] } as UpdateEventFields, placed),
      ['title', 'description', 'location', 'free/busy', 'start', 'length', 'reminders']);
    // Edited in its location alone, it follows a new title and a new time.
    const elsewhere = vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T090000'), 'DURATION:PT1H', 'SUMMARY:x', 'LOCATION:Hall', 'SEQUENCE:1');
    assert.equal(await keeps(elsewhere, { title: 'NEW', start: '2027-01-28T11:00:00' }), undefined);
    // Another edited occurrence is not the one named.
    assert.equal(await keeps(LATER, { title: 'NEW' }), undefined);
  });
});

describe('fromOccurrence: a move back onto dates the original still has, as in the web app', () => {
  const DAYS = ['05', '06', '07', '08', '09', '10', '11', '12'].map(d => `202701${d}T090000`);
  const daily = vevent(at('DTSTART', '20270105T090000'), 'DURATION:PT1H', 'RRULE:FREQ=DAILY;COUNT=8', 'SUMMARY:x', 'SEQUENCE:0');
  const day = (n: string) => `2027-01-${n}T09:00:00`;
  const move = (block: string[][], start: string) => split(record(block), DAYS, { fromOccurrence: day('08'), start });

  it('is taken, the original is cut by the occurrence named, and the dates both have are told', async () => {
    for (const [to, both] of [['07', ['2027-01-07']], ['06', ['2027-01-06', '2027-01-07']]] as const) {
      const { earlier, later, result, text } = await move([daily], day(to));
      assert.deepEqual([ruleOf(earlier[0]), ruleOf(later[0])], ['FREQ=DAILY;COUNT=3', 'FREQ=DAILY;COUNT=5']);
      assert.ok(later[0].includes(at('DTSTART', `202701${to}T090000`)));
      assert.deepEqual(result.split?.bothOn, { count: both.length, first: [...both] });
      assert.ok(text.includes(` Both series now have an occurrence on ${both.join(', ')}.`), text);
      const plan = await makeServer(record([daily]), DAYS).client.planCalendarUpdate(UID, { fromOccurrence: day('08'), start: day(to) });
      assert.deepEqual(plan.series?.from?.bothOn, result.split?.bothOn);
    }
  });

  it('goes by what each series lists: deleted ones, moved ones, and no more than twenty by name', async () => {
    const both = async (block: string[][], to: string) => (await move(block, day(to))).result.split?.bothOn?.first;
    assert.deepEqual(await both([inserted(daily, at('EXDATE', '20270106T090000'))], '06'), ['2027-01-07']);
    const away = vevent(at('RECURRENCE-ID', '20270106T090000'), at('DTSTART', '20270109T150000'), 'DURATION:PT1H', 'SUMMARY:x', 'SEQUENCE:0');
    assert.deepEqual(await both([daily, away], '06'), ['2027-01-07', '2027-01-09']);
    assert.equal(await both([daily], '09'), undefined, 'a move on shares none');
    const long = swapped(daily, { 'RRULE:': 'RRULE:FREQ=DAILY;COUNT=60' });
    const starts = Array.from({ length: 60 }, (_, i) => new Date(Date.UTC(2027, 0, 5 + i, 9)).toISOString().replace(/[-:]|\.\d{3}Z/g, ''));
    const { text, result } = await split(record([long]), starts, { fromOccurrence: '2027-02-04T09:00:00', start: day('05') });
    assert.deepEqual([result.split?.bothOn?.count, result.split?.bothOn?.first.length], [30, 20]);
    assert.match(text, /, 2027-01-24, …and 10 more\./);
  });

  it('names every date they share, one an edited occurrence of the new series is on before its start included', async () => {
    const twelve = swapped(daily, { 'RRULE:': 'RRULE:FREQ=DAILY;COUNT=12' });
    const starts = Array.from({ length: 12 }, (_, i) => `202701${String(5 + i).padStart(2, '0')}T090000`);
    const early = vevent(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '20270106T093000'), 'DURATION:PT1H', 'SUMMARY:x', 'SEQUENCE:0');
    const moved = await split(record([twelve, early]), starts, { fromOccurrence: day('12'), start: day('11') });
    assert.deepEqual(moved.result.split?.bothOn, { count: 2, first: ['2027-01-06', '2027-01-11'] });
  });

  it('names a date they share after a change that moves nothing', async () => {
    const early = vevent(at('RECURRENCE-ID', '20270111T090000'), at('DTSTART', '20270106T093000'), 'DURATION:PT1H', 'SUMMARY:x', 'SEQUENCE:0');
    const { text } = await split(record([daily, early]), DAYS, { fromOccurrence: day('08'), title });
    assert.match(text, / Both series now have an occurrence on 2027-01-06\.$/m);
  });

  it('goes by the dates a listing shows', async () => {
    // 09:00 in Los Angeles is the next day in Sydney.
    const abroad = vevent('DTSTART;TZID=America/Los_Angeles:20270105T090000', 'DURATION:PT1H', 'RRULE:FREQ=DAILY;COUNT=8', 'SUMMARY:x', 'SEQUENCE:0');
    const { result } = await split(record([abroad], []), DAYS, { fromOccurrence: '2027-01-09T04:00:00', start: '2027-01-08T04:00:00' });
    assert.deepEqual(result.split?.bothOn?.first, ['2027-01-08']);
    const allDay = vevent('DTSTART;VALUE=DATE:20270105', 'RRULE:FREQ=DAILY;COUNT=8', 'SUMMARY:x', 'SEQUENCE:0');
    const days = await split(record([allDay], []), DAYS.map(d => d.slice(0, 8)), { fromOccurrence: '2027-01-08', start: '2027-01-07' });
    assert.deepEqual(days.result.split?.bothOn?.first, ['2027-01-07']);
  });

  it('is refused, as a move on is, where a deleted occurrence is past the last year its date can be written in', async () => {
    const far = record([inserted(daily, 'EXDATE:99991231T235959Z')]);
    for (const start of [day('10'), day('06')]) {
      const { client, log } = makeServer(far, DAYS);
      const outcome = await client.updateCalendarEvent(UID, { fromOccurrence: day('08'), start }).then(() => 'accepted', (err: Error) => err.message);
      assert.match(outcome, /a deleted or edited occurrence of it is stored in a form that cannot be moved with the series\. Nothing was changed\.$/, start);
      assert.deepEqual(log, []);
    }
  });
});

describe('fromOccurrence: what is refused', () => {
  const rule = (value: string, block = SERIES) => record([swapped(block, { 'RRULE:': `RRULE:${value}` })]);

  it('is one of three choices, and null is none', async () => {
    const { client, log } = makeServer(record([SERIES]), THURSDAYS);
    await assert.rejects(() => client.updateCalendarEvent(UID, { title, fromOccurrence: null }), /so the call must say which part[\s\S]*; or fromOccurrence, with that recurrenceId, for one other than the first and every later one\. Nothing was changed\./);
    await assert.rejects(() => client.updateCalendarEvent(UID, { title, fromOccurrence: FOURTH, occurrence: FOURTH }), /^InvalidInputError: occurrence and fromOccurrence were both passed/);
    await assert.rejects(() => client.updateCalendarEvent(UID, { title, fromOccurrence: FOURTH, occurrence: FOURTH, series: true }), /^InvalidInputError: series and occurrence and fromOccurrence were all passed/);
    await assert.rejects(() => client.deleteCalendarEvent(UID, undefined, undefined, { series: true, fromOccurrence: FOURTH }), /^InvalidInputError: series and fromOccurrence were both passed/);
    assert.deepEqual(log, []);
  });

  it('on an event that does not repeat', async () => {
    const single = record([vevent(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', 'SUMMARY:Once')]);
    await refuses(single, THURSDAYS, FOURTH, /^fromOccurrence was passed, but "Once" is not a repeating event[\s\S]*call again without fromOccurrence\.$/);
  });

  it('the first occurrence, the last, and one that is not an occurrence', async () => {
    const counted = rule('FREQ=WEEKLY;COUNT=8');
    await refuses(counted, THURSDAYS, '2027-01-07T09:00:00', /^"Planning" is a repeating event, but one occurrence of it and every later one cannot be (changed|deleted) here: that is its first occurrence\. To (change|delete) every occurrence, pass series: true in place of fromOccurrence/);
    await refuses(counted, THURSDAYS, '2027-02-25T09:00:00', /that is its last occurrence\. Pass occurrence in place of fromOccurrence/);
    const four = vevent(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Planning', 'SEQUENCE:3');
    const lastEdited = record([four, vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T110000'), 'DURATION:PT1H', 'SUMMARY:Own', 'SEQUENCE:3')]);
    const loose = record([swapped(four, { DTSTART: 'DTSTART:20270107T090000' })], []);
    for (const stored of [lastEdited, loose]) {
      await refuses(stored, THURSDAYS.slice(0, 4), FOURTH, /that is its last occurrence\. Pass occurrence in place of fromOccurrence/);
    }
    await refuses(rule('FREQ=WEEKLY;UNTIL=20270225T125959Z'), THURSDAYS, '2027-02-25T09:00:00', /that is its last occurrence/);
    await refuses(counted, THURSDAYS, '2027-01-29T09:00:00', /fromOccurrence "2027-01-29T09:00:00" (is not a current|does not name an) occurrence of/);
    await refuses(counted, THURSDAYS, '2027-01-21T09:00:00', /fromOccurrence "2027-01-21T09:00:00" /);
    await refuses(counted, THURSDAYS, 7, /^fromOccurrence must be a non-empty string/);
  });

  it('one with none left before it', async () => {
    const gone = inserted(SERIES, at('EXDATE', '20270107T090000'), at('EXDATE', '20270114T090000'));
    await refuses(record([gone]), THURSDAYS, FOURTH, /every occurrence before that one has been deleted\. To (change|delete) every occurrence left, pass series: true in place of fromOccurrence/);
    // An edited one is left, though its own start is excluded too.
    const { client } = makeServer(record([gone, EARLIER]), THURSDAYS);
    const result = await client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence: FOURTH }).catch((err: Error) => err);
    assert.ok(!(result instanceof Error), String(result));
  });

  it('a rule this server could not make, or that ends before it starts', async () => {
    await refuses(rule('FREQ=WEEKLY;BYSETPOS=1;BYDAY=TH'), THURSDAYS, FOURTH, /its repeat rule is not one create_calendar_event could make, so this server cannot work out where to cut the series/);
    await refuses(rule('FREQ=WEEKLY;UNTIL=20260101T000000Z'), THURSDAYS, FOURTH, /its repeat rule ends before its first occurrence/);
  });

  it('a number that cannot be raised', async () => {
    await refuses(record([swapped(SERIES, { 'SEQUENCE:': 'SEQUENCE:x' })]), THURSDAYS, FOURTH, /the revision number/);
    await refuses(record([swapped(SERIES, { 'SEQUENCE:': 'SEQUENCE:2147483647' })]), THURSDAYS, FOURTH, /the revision number/);
  });

  it('a series whose own block has no id, though an edited occurrence has one', async () => {
    await refuses(record([EARLIER, SERIES.filter(l => l !== `UID:${UID}`)]), THURSDAYS, FOURTH, /it is stored without an id/);
  });

  it('a deleted or edited occurrence that cannot be placed', async () => {
    await refuses(record([inserted(SERIES, 'EXDATE;TZID=Nowhere/Else:20270304T090000')]), THURSDAYS, FOURTH, /a deleted or edited occurrence of it is stored in a form that cannot be placed before or after that one/, undefined, { expands: record([SERIES]) });
  });

  it('someone else\'s series', async () => {
    const theirs = record([inserted(SERIES, 'ORGANIZER:mailto:boss@example.com', `ATTENDEE:mailto:${LOGIN}`)]);
    await refuses(theirs, THURSDAYS, FOURTH, /someone else organises it, and one occurrence and every later one of an invitation cannot be (changed|deleted): use occurrence for one or series for all/);
    const alone = await split(record([inserted(SERIES, `ORGANIZER:mailto:${LOGIN}`)]), THURSDAYS, { fromOccurrence: FOURTH, title });
    assert.ok(alone.later[0].includes(`ORGANIZER:mailto:${LOGIN}`), 'an organizer with no guests is no bar');
  });

  it('taking the rule off, and nothing to change', async () => {
    const stored = record([SERIES]);
    await refusesFields(stored, THURSDAYS, { clearFields: ['recurrenceRule'] }, /^recurrenceRule cannot be cleared with fromOccurrence\. To end the series before that occurrence, call delete_calendar_event with the same fromOccurrence\./);
    await refusesFields(stored, THURSDAYS, { notify: false }, /^Nothing to change from that occurrence on/);
    await refusesFields(stored, THURSDAYS, { start: '2027-01-29T09:00:00', moveSeriesTo: true }, /with fromOccurrence, a start on another date needs no flag/);
  });
});

describe('fromOccurrence: a change that lands in part', () => {
  const update = (options: ServerOptions, stored = EDITED) => {
    const server = makeServer(stored, THURSDAYS, options);
    return { ...server, run: () => server.client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, title }) };
  };
  type Outcome = Awaited<ReturnType<ReturnType<typeof update>['run']>> | Error;
  const outcomeOf = (server: ReturnType<typeof update>): Promise<Outcome> => server.run().catch((err: Error) => err);
  const textOf = async (server: ReturnType<typeof update>, outcome?: Outcome) => {
    const result = outcome ?? await accepted(server.run());
    if (result instanceof Error) assert.fail(result.message);
    assert.equal(result.split, undefined);
    const content = updateCalendarEventContent(result, '');
    // Every result of one that did not finish hands the record back.
    assert.equal(content.length, 2);
    assert.equal(recordIn(content[1].text), EDITED.replace(/\r\n/g, '\n'));
    return { text: content[0].text };
  };
  const OTHER = swapped(SERIES, { SUMMARY: 'SUMMARY:Other' });
  const newUrls = (server: ReturnType<typeof update>) => [...server.held.keys()].filter(url => url !== EVENT_URL);
  const originalIs = (server: ReturnType<typeof update>, data: string) => assert.equal(server.held.get(EVENT_URL)!.data, data);

  /** An undone change: an error that hands the record back, as the SeriesWriteError handler returns it. */
  const undone = (server: ReturnType<typeof update>, message: RegExp) => assert.rejects(server.run, (err: unknown) => {
    assert.ok(err instanceof SeriesWriteError, `expected SeriesWriteError, got ${err}`);
    assert.match(err.message, message);
    assert.equal(err.previousICalendar.replace(/\r?\n/g, '\n').trim(), EDITED.replace(/\r\n/g, '\n'));
    return true;
  });
  const REFUSALS = [400, 403, 404, 408, 409, 412, 423, 429];

  it('the new series is refused: an error, and nothing is touched', async () => {
    const server = update({ onCreate: answers(403) });
    await undone(server, /^Nothing was changed: the new series for the occurrence of 2027-01-28T09:00:00 and every later one of "Planning" could not be stored\. Failed to create calendar event: server returned 403\.$/);
    assert.deepEqual(server.log, ['create']);
  });

  it('the new series gets an error but reads back as sent: the change goes on', async () => {
    for (const onCreate of [lost(true), ...[500, ...REFUSALS].map(storedButAnswers)]) {
      const server = update({ onCreate });
      const result = await outcomeOf(server);
      assert.deepEqual(server.log, ['create', 'update']);
      assert.ok(!(result instanceof Error) && result.split);
    }
  });

  it('the new series cannot be shown stored: the original is left alone, and the new id is given', async () => {
    for (const [onCreate, why] of [[lost(false), /gave an error \(CalDAV request failed: "socket hang up"\), and it read as not stored just afterwards, though it may still be stored/],
      [(() => ({ status: 201 })) as OnWrite, /was sent, and it read as not stored just afterwards/]] as const) {
      const server = update({ onCreate });
      const { text } = await textOf(server);
      assert.match(text, /^Not confirmed: the new series for the occurrence of 2027-01-28T09:00:00/);
      assert.match(text, why);
      assert.match(text, /The original series was not changed\. Look for event ID "\S+@fastmail-mcp" with get_calendar_event before trying again: if it is there, those occurrences are listed twice until it is deleted with delete_calendar_event and series: true\./);
      assert.deepEqual(server.log, ['create']);
      originalIs(server, EDITED);
    }
    const unreadable = update({ onRead: () => ({ status: 500, body: '' }), onCreate: lost(true) });
    assert.match((await textOf(unreadable)).text, /the read that would show it failed\. The original series was not changed/);
    assert.deepEqual(unreadable.log, ['create'], 'nothing is removed that no read has shown');
  });

  it('the new series is refused and no read can show it absent: the new id is given', async () => {
    const server = update({ onCreate: storedButAnswers(412), onRead: () => ({ status: 500, body: '' }) });
    const outcome = await outcomeOf(server);
    assert.ok(!(outcome instanceof Error), 'the new id is lost in an error');
    const { text } = await textOf(server, outcome);
    assert.match(text, /^Not confirmed: the new series [\s\S]* gave an error \(Failed to create calendar event: server returned 412\), and the read that would show it failed\. The original series was not changed\. Look for event ID "\S+@fastmail-mcp" with get_calendar_event/);
    assert.deepEqual([server.log, newUrls(server).length], [['create'], 1]);
    const other = update({ onCreate: (land, sent) => { land(sent.replace('SUMMARY:Planning', 'SUMMARY:Other')); return { status: 412 }; } });
    await undone(other, /^Nothing was changed: the new series [\s\S]*so it was removed again/);
    assert.deepEqual([other.log, newUrls(other)], [['create', 'delete'], []]);
  });

  it('the new series could not be read at first and is then found: it is removed by what that read showed', async () => {
    let reads = 0;
    const server = update({ onCreate: lost(true), onRead: () => { reads += 1; return reads === 1 ? { status: 500, body: '' } : undefined; } });
    await undone(server, /^Nothing was changed: the new series [\s\S]*the read that would show it failed, so it was removed again/);
    assert.deepEqual([server.log, newUrls(server)], [['create', 'delete'], []]);
  });

  it('the new series is stored as something else: it is removed again, and nothing was changed', async () => {
    const onCreate: OnWrite = (land, sent) => { land(sent.replace('SUMMARY:Planning', 'SUMMARY:Other')); return { status: 201 }; };
    const server = update({ onCreate });
    await undone(server, /^Nothing was changed: the new series [\s\S]*was sent, but what the calendar server now holds is not what was asked for, so it was removed again and the original series was left as it is\.$/);
    assert.deepEqual([server.log, newUrls(server)], [['create', 'delete'], []]);
    assert.equal(server.deletes[0].headers?.['Scheduling-Enabled'], 'F');
    // One read with no etag is not deleted: the delete would take whatever is there by then.
    const bare = update({ onCreate, onRead: (_log, urls) => ({ body: multistatus(resp(new URL(urls[urls.length - 1]).pathname, dataProp(record([OTHER])))) }) });
    assert.match((await textOf(bare)).text, /^Not confirmed: /);
    assert.deepEqual(bare.log, ['create']);
    const stuck = update({ onCreate, onDelete: answers(500) });
    assert.match((await textOf(stuck)).text, /^Not confirmed: the new series [\s\S]*The original series was not changed\. Look for event ID/);
    originalIs(stuck, EDITED);
  });

  it('the original is refused and reads as it was: the new series is removed again', async () => {
    const server = update({ onUpdate: answers(412) });
    await undone(server, /^Nothing was changed: the original series could not be ended before the occurrence of 2027-01-28T09:00:00, so the new series [\s\S]* was removed again\. Failed to update calendar event: server returned 412\.$/);
    assert.deepEqual([server.log, newUrls(server)], [['create', 'update', 'delete'], []]);
    originalIs(server, EDITED);
  });

  it('the original is ended though the answer is a refusal: done, and the new series stays', async () => {
    for (const status of REFUSALS) {
      const server = update({ onUpdate: storedButAnswers(status) });
      const result = await outcomeOf(server);
      assert.deepEqual([server.log, newUrls(server).length], [['create', 'update'], 1], String(status));
      assert.ok(!(result instanceof Error) && result.split, String(status));
    }
  });

  it('the original is refused and does not read as it was: the new series stays, and both are named', async () => {
    const changed: OnWrite = (land) => { land(EDITED.replace('SUMMARY:Planning', 'SUMMARY:Other')); return { status: 412 }; };
    for (const [options, why] of [[{ onUpdate: changed }, /server returned 412\), and what the calendar server now holds is neither the series as it was nor what was asked for\./],
      [{ onUpdate: storedButAnswers(412), onRead: (log: string[]) => (log.includes('update') ? { status: 500, body: '' } : undefined) }, /server returned 412\), and the read that would show it failed\./]] as const) {
      const server = update(options);
      const outcome = await outcomeOf(server);
      assert.deepEqual([server.log, newUrls(server).length], [['create', 'update'], 1]);
      const { text } = await textOf(server, outcome);
      assert.match(text, /^Not confirmed: the new series [\s\S]* is stored, event ID "\S+@fastmail-mcp", but whether the original series now ends before it is unknown: /);
      assert.match(text, why);
    }
  });

  it('the original is refused and the removal is not shown: whether the new series is there is unknown', async () => {
    const said = /^Not as asked: the original series was not ended before the occurrence of 2027-01-28T09:00:00 \(Failed to update calendar event: server returned 412\), so the new series [\s\S]*, event ID "\S+@fastmail-mcp", was to be removed again, and whether it is still there is unknown\. Look for that ID with get_calendar_event: if it is not there, nothing was changed\. If it is, the occurrences from 2027-01-28T09:00:00 on are listed twice: to finish the change, call delete_calendar_event on the original with fromOccurrence "2027-01-28T09:00:00"; to go back, delete the new series with series: true\./;
    // The delete was done, whatever its answer, and only the read after it failed.
    for (const onDelete of [lands, storedButAnswers(412), storedButAnswers(503)]) {
      const gone = update({ onUpdate: answers(412), onDelete, onRead: log => (log.includes('delete') ? { status: 500, body: '' } : undefined) });
      const outcome = await outcomeOf(gone);
      assert.ok(!(outcome instanceof Error), 'said to be undone with no read showing it');
      assert.match((await textOf(gone, outcome)).text, said);
      assert.deepEqual(newUrls(gone), []);
      originalIs(gone, EDITED);
    }
    const refused = update({ onUpdate: answers(412), onDelete: answers(503) });
    assert.match((await textOf(refused)).text, said);
    assert.equal(newUrls(refused).length, 1);
    const shown = update({ onUpdate: answers(412), onDelete: storedButAnswers(503) });
    await undone(shown, /was removed again/);
  });

  it('the original gives no answer: the new series is never removed, whatever the read shows', async () => {
    const cases: Array<[OnWrite, RegExp]> = [
      [lost(false), /the write gave an error \(CalDAV request failed: "socket hang up"\), and the original read as unchanged just afterwards, though the write may still land/],
      [(() => ({ status: 204 })) as OnWrite, /unknown: the original read as unchanged just afterwards, though the write may still land/],
      [(land => { land(EDITED.replace('SUMMARY:Planning', 'SUMMARY:Other')); return { status: 204 }; }) as OnWrite, /unknown: what the calendar server now holds is neither the series as it was nor what was asked for/],
    ];
    for (const [onUpdate, why] of cases) {
      const server = update({ onUpdate });
      const { text } = await textOf(server);
      assert.match(text, /^Not confirmed: the new series [\s\S]* is stored, event ID "\S+", but whether the original series now ends before it is unknown: /);
      assert.match(text, why);
      assert.match(text, /Check both with list_calendar_events\. If the original does end before it, the change is done, and the new series must stay\. If both are stored in full, the occurrences from 2027-01-28T09:00:00 on are listed twice: to finish the change, /);
      assert.deepEqual([server.log, newUrls(server).length], [['create', 'update'], 1]);
    }
    const unreadable = update({ onRead: log => (log.includes('update') ? { status: 500, body: '' } : undefined) });
    assert.match((await textOf(unreadable)).text, /unknown: the read that would show it failed\./);
    assert.deepEqual(unreadable.log, ['create', 'update']);
  });

  it('the original gives an error but reads back as ended: done', async () => {
    assert.ok((await accepted(update({ onUpdate: lost(true) }).run())).split);
  });
});

describe('delete_calendar_event fromOccurrence', () => {
  it('ends the series, drops the later edits and hands the record back', async () => {
    const { blocks, content, result, creates, deletes, puts } = await cut(EDITED, THURSDAYS, FOURTH);
    assert.deepEqual(sorted(blocks), sorted([
      kept(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270126T220000Z', [at('EXDATE', '20270211')]: undefined }), kept(EARLIER),
    ]));
    assert.equal(creates.length + deletes.length, 0);
    assert.equal(puts[0].calendarObject.etag, '"v0"');
    assert.equal(puts[0].headers?.['Scheduling-Enabled'], 'F');
    assert.equal(content[0].text, `Deleted the occurrence of 2027-01-28T09:00:00 and every later one from a repeating event. Event ID: "${UID}", resource url: "${EVENT_URL}". `
      + 'The series now ends on 2027-01-27T09:00:00. Edited and deleted occurrences dropped with them: 1 edited occurrence and 1 exclusion for deleted occurrences.');
    assert.equal(content.length, 2);
    assert.equal(recordIn(content[1].text), EDITED.replace(/\r\n/g, '\n'));
    assert.deepEqual(result.from?.parts, { exclusions: 1, edited: 1 });
  });

  it('an edited occurrence can be named, which is not possible with occurrence', async () => {
    const { result, blocks } = await cut(EDITED, THURSDAYS, '2027-02-18T09:00:00');
    assert.deepEqual(result.from?.parts, { exclusions: 0, edited: 1 });
    assert.equal(blocks.length, 2);
  });

  it('is told apart: refused, unchanged, and not known, each with the record', async () => {
    const run = (options: ServerOptions) => makeServer(EDITED, THURSDAYS, options).client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence: FOURTH });
    for (const [onUpdate, message] of [[answers(412), /server returned 412/], [lost(false), /read as unchanged just afterwards, but the write may still land/]] as const) {
      await assert.rejects(() => run({ onUpdate }), (err: unknown) => {
        assert.ok(err instanceof SeriesWriteError);
        assert.match(err.message, message);
        assert.match(err.previousICalendar, /BEGIN:VCALENDAR/);
        return true;
      });
    }
    const other: OnWrite = (land) => { land(EDITED.replace('SUMMARY:Planning', 'SUMMARY:Other')); return { status: 204 }; };
    const content = deleteCalendarEventContent(await run({ onUpdate: other }), '');
    assert.match(content[0].text, /^Not confirmed: the delete of the occurrence of 2027-01-28T09:00:00 and every later one of "Planning" was sent, and what the calendar server now holds is neither/);
    assert.match(content[1].text, /previousICalendar/);
  });
});
