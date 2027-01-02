// Changing and reading one occurrence of a repeating event (#146).

import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import type { DAVClient } from 'tsdav';
import { CalDAVCalendarClient } from './caldav-client.js';
import { SeriesWriteError } from './caldav-record-write.js';
import { CALENDAR_MAX_OCCURRENCES_PER_SERIES } from './caldav-window.js';
import { updateCalendarEventContent } from './caldav-write-text.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { InvalidInputError, resolveCalendarInstantMs } from './coerce.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand, length, property, valueOf, without } from './testing/caldav-expansion.js';
import { makeMockDAVClient, scheduleAddressStubs } from './testing/caldav-mock.js';
import { callArguments } from './testing/mock-calls.js';

type FetchParams = Parameters<DAVClient['fetchCalendarObjects']>[0];
type PutParams = Parameters<DAVClient['updateCalendarObject']>[0];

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

const ALARM = ['BEGIN:VALARM', 'UID:alarm-1', 'TRIGGER;RELATED=START:-PT15M', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
// Weekly on Thursdays from 7 January 2027, as the web app stores one; the third is deleted.
const SERIES = vevent(
  `DTSTART;TZID=${SYDNEY}:20270107T090000`, 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', `EXDATE;TZID=${SYDNEY}:20270121T090000`,
  'SUMMARY:Planning', 'TRANSP:OPAQUE', 'SEQUENCE:3', ...ALARM,
);
const THURSDAYS = ['20270107', '20270114', '20270121', '20270128', '20270204', '20270211', '20270218'].map(d => `${d}T090000`);

interface ServerOptions {
  /** Alters what the first PUT stores, as a server that did something else would. */
  stores?: (written: string, previous: string) => string;
  /** What another client makes of the record between the first PUT and the next read. */
  other?: (stored: string) => string;
  /** Replaces the answer to an expand query made after the first PUT. */
  answers?: () => Array<{ data?: string; url: string; etag?: string }>;
  /** Alters every expansion; `puts` is how many PUTs came before it. */
  shows?: (blocks: string[][], puts: number) => string[][];
  /** The status of each PUT in turn, or 'lost' for one with no answer; 204 where it runs out. */
  statuses?: Array<number | 'lost'>;
  /** Whether a PUT that fails is stored all the same. */
  storesFailed?: boolean;
  /** The first PUT's answer carries no etag, as Fastmail's sometimes does not. */
  noPutEtag?: boolean;
  /** The status given to a second PUT that is not stored. */
  dropsRestore?: number;
  /** After the first PUT a plain read of the record fails, or gives no etag. */
  reread?: 'fails' | 'no etag';
  addresses?: string[] | Error;
}

/** A server that stores what it is sent, and answers 412 to a PUT conditional on anything but what it holds now. */
function makeServer(stored: string, starts: string[], options: ServerOptions = {}) {
  let current = stored;
  let version = 0;
  let puts = 0;
  const windows: Array<{ start: string; end: string }> = [];
  const etag = () => `"v${version}"`;
  const store = (data: string) => { current = data; version += 1; };
  const client = new CalDAVCalendarClient({ username: LOGIN, password: 'x' });
  const { addresses = [`mailto:${LOGIN}`] } = options;
  const dav = makeMockDAVClient([{ displayName: 'Personal', url: CAL_URL }], {
    ...scheduleAddressStubs(addresses instanceof Error ? [] : addresses),
    ...(addresses instanceof Error ? { propfind: mock.fn(async () => { throw addresses; }) } : {}),
    fetchCalendarObjects: mock.fn(async (p: FetchParams) => {
      if (!p.expand) {
        if (puts > 0 && options.reread === 'fails') throw new Error('offline');
        return [{ data: current, url: EVENT_URL, etag: puts > 0 && options.reread === 'no etag' ? undefined : etag() }];
      }
      if (puts > 0 && options.answers) return options.answers();
      windows.push(p.timeRange!);
      let blocks = expand(current, starts, Date.parse(p.timeRange!.start), Date.parse(p.timeRange!.end));
      if (options.shows) blocks = options.shows(blocks, puts);
      return blocks.length === 0 ? [] : [{ data: ['BEGIN:VCALENDAR', ...blocks.flat(), 'END:VCALENDAR'].join('\r\n'), url: EVENT_URL, etag: etag() }];
    }),
    updateCalendarObject: mock.fn(async (p: PutParams) => {
      const status = options.statuses?.[puts] ?? ([undefined, etag()].includes(p.calendarObject.etag) ? 204 : 412);
      const first = puts === 0;
      puts += 1;
      if (!first && options.dropsRestore) return { status: options.dropsRestore, headers: new Headers() };
      const data = p.calendarObject.data as string;
      if (status === 204 || options.storesFailed) store(first && options.stores ? options.stores(data, current) : data);
      const headers = new Headers(status !== 204 || (first && options.noPutEtag) ? {} : { etag: etag() });
      if (first && options.other) store(options.other(current));
      if (status === 'lost') throw new Error('socket hang up');
      return { status, headers };
    }),
  });
  (client as any).client = dav;
  return { client, dav, windows, stored: () => current };
}

const putCount = (dav: ReturnType<typeof makeServer>['dav']) => dav.updateCalendarObject.mock.calls.length;
const putObject = (dav: ReturnType<typeof makeServer>['dav'], n = 0) => callArguments(dav.updateCalendarObject, n)[0];
const settled = (data: string) => data.replace(/^(DTSTAMP|LAST-MODIFIED):(?!20261225T000000Z)\d{8}T\d{6}Z/gm, '$1:now');

/** The result of a call that must be accepted; a refusal fails here, with its own words. */
const accepted = <T>(call: Promise<T>): Promise<T> => call.catch((err: Error) => assert.fail(`refused: ${err.message}`));

/** Make the change and give what was stored, with the write's own timestamps replaced. */
async function change(stored: string, starts: string[], fields: UpdateEventFields, options: ServerOptions = {}) {
  const server = makeServer(stored, starts, options);
  const result = await accepted(server.client.updateCalendarEvent(UID, fields));
  assert.equal(putCount(server.dav), 1);
  return { ...server, result, blocks: eventBlocks(settled(putObject(server.dav).calendarObject.data as string)) };
}

async function refuses(stored: string, starts: string[], fields: UpdateEventFields, pattern: RegExp, options: ServerOptions = {}) {
  const { client, dav } = makeServer(stored, starts, options);
  await assert.rejects(() => client.updateCalendarEvent(UID, fields), (err: unknown) => {
    assert.ok(err instanceof InvalidInputError, `expected InvalidInputError, got ${err}`);
    assert.match(err.message, pattern);
    return true;
  });
  assert.equal(putCount(dav), 0);
}

const sequenced = (block: string[], n: number) => block.map(line => (line.startsWith('SEQUENCE:') ? `SEQUENCE:${n}` : line));
/** `block` as a write that raises the number leaves it, whatever else it changes. */
const raised = (block: string[], n: number) => {
  const at = block.findIndex(l => l === 'BEGIN:VALARM' || l === 'END:VEVENT');
  return [...sequenced(block, n).slice(0, at), 'LAST-MODIFIED:now', ...block.slice(at)].map(l => (l.startsWith('DTSTAMP') ? 'DTSTAMP:now' : l));
};
/** The same series with no deleted occurrence, so that no one occurrence of it was ever changed. */
const UNTOUCHED = SERIES.filter(l => !l.startsWith('EXDATE'));
const FOURTH = '2027-01-28T09:00:00';
/** Texts that, run on a line each, read the same with "Room 2" moved to the start of the location. */
const SHIFTED = ['DESCRIPTION:Agenda\\nRoom 2', 'LOCATION:Level 3'];

describe('update_calendar_event occurrence: what is stored', () => {
  it('a title change on an untouched occurrence adds a whole block for it, with the number and stamps the series has', async () => {
    const { blocks, dav, result, windows } = await change(record([SERIES]), THURSDAYS, { occurrence: FOURTH, title: 'Planning, long' });
    assert.deepEqual(blocks, [
      SERIES,
      ['BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20261225T000000Z',
        `RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, 'DURATION:PT1H',
        'SUMMARY:Planning\\, long', 'TRANSP:OPAQUE', 'SEQUENCE:3', ...ALARM, 'END:VEVENT'],
    ]);
    const { calendarObject, headers } = putObject(dav);
    assert.equal(calendarObject.etag, '"v0"');
    assert.equal(calendarObject.url, EVENT_URL);
    assert.equal(headers?.['Scheduling-Enabled'], 'F');
    // A definition that does not run out is the web app's own form, and stays.
    assert.ok((calendarObject.data as string).startsWith(record([SERIES]).split('BEGIN:VEVENT')[0]));
    assert.deepEqual(result, { eventId: UID, start: undefined, end: undefined, brokenCollections: undefined });
    assert.equal(updateCalendarEventContent(result, '').length, 1, 'a success carries no record');
    assert.equal(windows.length, 2, 'one read before the write and one after');
  });

  it('a time move of one occurrence changes that block\'s own start and end', async () => {
    // As create_calendar_event stores one: an end, and a definition with an end of its own.
    const series = vevent(`DTSTART;TZID=${SYDNEY}:20270107T090000`, `DTEND;TZID=${SYDNEY}:20270107T103000`, 'RRULE:FREQ=WEEKLY;COUNT=7', 'SUMMARY:Planning');
    const bounded = [...DEFINITION.slice(0, 2), 'TZUNTIL:20270218T000000Z', ...DEFINITION.slice(2)];
    const { blocks, dav, result, windows } = await change(record([series], bounded), THURSDAYS,
      { occurrence: '2027-01-27T22:00:00Z', start: '2027-05-03T11:00:00', end: '2027-05-03T12:00:00' });
    assert.deepEqual(blocks, [
      [...raised(series, 1).slice(0, -1), 'SEQUENCE:1', 'END:VEVENT'],
      ['BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:now',
        `RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270503T110000`, 'DURATION:PT1H',
        'SUMMARY:Planning', 'LAST-MODIFIED:now', 'SEQUENCE:1', 'END:VEVENT'],
    ]);
    const definitionEnd = /TZUNTIL:(\S+)/.exec(putObject(dav).calendarObject.data as string)?.[1];
    assert.equal(definitionEnd, '20270503T020000Z', 'the definition reaches the moved occurrence');
    assert.equal(result.start?.time, '2027-05-03T11:00:00');
    assert.equal(result.end?.time, '2027-05-03T12:00:00');
    assert.equal(windows.length, 4, 'both places are read before and after');
  });

  describe('a new start or end is stored as a start and a length', () => {
    const times = (block: string[]) => block.filter(l => /^(DTSTART|DTEND|DURATION)/.test(l));
    const at = (name: string, clock: string) => `${name};TZID=${SYDNEY}:${clock}`;
    const ended = vevent(at('DTSTART', '20270107T090000'), at('DTEND', '20270107T103000'), 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning');
    const daily = vevent('DTSTART;VALUE=DATE:20270117', 'DTEND;VALUE=DATE:20270119', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp');
    const days = ['20270117', '20270124', '20270131'];
    const run = async (series: string[], fields: UpdateEventFields) => times((await change(record([series]), THURSDAYS, { occurrence: FOURTH, ...fields })).blocks[1]);
    const lasting = (length?: string) => [...without(ended, 'DTEND', 'END:VEVENT'), ...(length ? [length] : []), 'END:VEVENT'];

    it('a start alone keeps the length, however it is stored', async () => {
      const start = '2027-01-28T11:00:00';
      assert.deepEqual(await run(ended, { start }), [at('DTSTART', '20270128T110000'), 'DURATION:PT1H30M']);
      for (const kept of ['DURATION:P1D', 'DURATION:PT5400S']) assert.deepEqual(await run(lasting(kept), { start }), [at('DTSTART', '20270128T110000'), kept]);
      assert.deepEqual(await run(lasting(), { start }), [at('DTSTART', '20270128T110000')], 'one with no length gains none');
      const { blocks } = await change(record([daily], []), days, { occurrence: '2027-01-24', start: '2027-01-25' });
      assert.deepEqual(times(blocks[1]), ['DTSTART;VALUE=DATE:20270125', 'DURATION:P2D']);
    });

    it('an end alone sets the length from the start it has', async () => {
      assert.deepEqual(await run(ended, { end: '2027-01-28T09:45:00' }), [at('DTSTART', '20270128T090000'), 'DURATION:PT45M']);
      assert.deepEqual(await run(lasting(), { end: '2027-01-28T09:45:00' }), [at('DTSTART', '20270128T090000'), 'DURATION:PT45M']);
      assert.deepEqual(await run(lasting('DURATION:P1D'), { end: '2027-01-29T08:00:00' }), [at('DTSTART', '20270128T090000'), 'DURATION:PT23H']);
      await refuses(record([ended]), THURSDAYS, { occurrence: FOURTH, end: FOURTH }, /^end must be later than start/);
      const utc = vevent('DTSTART:20270107T220000Z', 'DTEND:20270107T230000Z', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Call');
      const inUtc = await change(record([utc], []), ['20270107T220000Z', '20270114T220000Z'], { occurrence: '2027-01-14T22:00:00Z', end: '2027-01-15T11:00:00' });
      assert.deepEqual(times(inUtc.blocks[1]), ['DTSTART:20270114T220000Z', 'DURATION:PT2H'], 'the start stays as it was');
    });

    it('a length across a daylight-saving change is the time that passes', async () => {
      assert.deepEqual(await run(ended, { start: '2027-04-03T23:00:00', end: '2027-04-04T03:00:00' }), [at('DTSTART', '20270403T230000'), 'DURATION:PT5H']);
      const { blocks, result } = await change(record([ended]), THURSDAYS, { occurrence: FOURTH, start: '2027-04-04T02:45:00', end: '2027-04-04T02:15:00+10:00' });
      assert.deepEqual(times(blocks[1]), [at('DTSTART', '20270404T024500'), 'DURATION:PT30M']);
      assert.equal(result.end?.time, '2027-04-04T02:15:00+10:00');
      assert.doesNotMatch(updateCalendarEventContent(result, '')[0].text, /others can end/, 'only one occurrence changed');
    });

    it('a change of no time leaves the form the series has', async () => {
      assert.deepEqual(await run(ended, { title: 'New', start: FOURTH }), [at('DTSTART', '20270128T090000'), at('DTEND', '20270128T103000')]);
    });

    it('a start alone in the other form is refused, whichever way the length is stored', async () => {
      const both = (from: string, to: string) => new RegExp(`^start ".*" is ${from} and the event is ${to}, so its length cannot be kept\\. Pass end as well\\. Nothing was changed\\.$`);
      for (const series of [ended, lasting('DURATION:P1D'), lasting('DURATION:PT1H')]) {
        await refuses(record([series]), THURSDAYS, { occurrence: FOURTH, start: '2027-01-28' }, both('a date', 'timed'));
      }
      for (const series of [daily, [...without(daily, 'DTEND', 'END:VEVENT'), 'DURATION:P2D', 'END:VEVENT']]) {
        await refuses(record([series], []), days, { occurrence: '2027-01-24', start: '2027-01-24T09:00:00' }, both('a time', 'all-day'));
      }
      assert.deepEqual(await run(ended, { start: '2027-01-28', end: '2027-01-30' }), ['DTSTART;VALUE=DATE:20270128', 'DURATION:P2D']);
    });

    it('an end in another zone refuses a change of one side, and takes both', async () => {
      const zones = /starts in time zone "Australia\/Sydney" and ends in "(Asia\/Tokyo|UTC)", and a repeating event keeps a length, which cannot carry the second zone\. Make this change in Fastmail\. Nothing was changed\.$/;
      for (const end of ['DTEND;TZID=Asia/Tokyo:20270107T170000', 'DTEND:20270107T080000Z']) {
        const flight = [...without(ended, 'DTEND', 'END:VEVENT'), end, 'END:VEVENT'];
        await refuses(record([flight]), THURSDAYS, { occurrence: FOURTH, start: '2027-01-28T10:00:00' }, zones);
        await refuses(record([flight]), THURSDAYS, { occurrence: FOURTH, end: '2027-01-28T19:00:00' }, zones);
        const both = { start: '2027-01-28T10:00:00', end: '2027-01-28T12:00:00' };
        assert.deepEqual(await run(flight, { ...both, timeZone: 'Asia/Seoul' }), ['DTSTART;TZID=Asia/Seoul:20270128T100000', 'DURATION:PT2H']);
        assert.deepEqual(await run(flight, both), [at('DTSTART', '20270128T100000'), 'DURATION:PT2H']);
      }
    });
  });

  it('a second change to an edited occurrence patches its block in place', async () => {
    // Moved three days on and renamed; stored before the series block, which stays where it is.
    const edited = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270131T140000`, 'DURATION:PT2H',
      'SUMMARY:Planning offsite', 'X-EXAMPLE-NOTE:kept', 'SEQUENCE:5');
    const { blocks } = await change(record([edited, SERIES]), THURSDAYS, { occurrence: FOURTH, location: 'Room 2', transparency: 'free' });
    assert.deepEqual(blocks, [
      ['BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:now',
        `RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270131T140000`, 'DURATION:PT2H',
        'SUMMARY:Planning offsite', 'X-EXAMPLE-NOTE:kept', 'SEQUENCE:6', 'TRANSP:TRANSPARENT', 'LOCATION:Room 2', 'LAST-MODIFIED:now', 'END:VEVENT'],
      raised(SERIES, 6),
    ]);
  });

  it('an all-day occurrence is named and dated by date', async () => {
    for (const [length, written] of [['DURATION:P2D', 'DURATION:P2D'], ['DTEND;VALUE=DATE:20270119', 'DTEND;VALUE=DATE:20270202']]) {
      const series = vevent('DTSTART;VALUE=DATE:20270117', length, 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp', 'TRANSP:TRANSPARENT', 'SEQUENCE:0');
      const { blocks } = await change(record([series], []), ['20270117', '20270124', '20270131'], { occurrence: '2027-01-31', description: 'Bring boots' });
      assert.deepEqual(blocks, [
        raised(series, 1),
        ['BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:now', 'RECURRENCE-ID;VALUE=DATE:20270131', 'DTSTART;VALUE=DATE:20270131', written,
          'SUMMARY:Camp', 'TRANSP:TRANSPARENT', 'SEQUENCE:1', 'DESCRIPTION:Bring boots', 'LAST-MODIFIED:now', 'END:VEVENT'],
      ]);
    }
  });

  it('the first occurrence, named by its row\'s start, and a later one once the first is edited', async () => {
    const first = await change(record([SERIES]), THURSDAYS, { occurrence: '2027-01-07T09:00:00', start: '2027-01-07T10:00:00' });
    assert.deepEqual(first.blocks[1].slice(3, 6), [`RECURRENCE-ID;TZID=${SYDNEY}:20270107T090000`, `DTSTART;TZID=${SYDNEY}:20270107T100000`, 'DURATION:PT1H']);
    assert.equal(property(first.blocks[0], 'DTSTART'), `DTSTART;TZID=${SYDNEY}:20270107T090000`);

    const later = await change(first.stored(), THURSDAYS, { occurrence: FOURTH, title: 'Later' });
    assert.deepEqual(later.blocks.map(b => property(b, 'SEQUENCE')), ['SEQUENCE:3', 'SEQUENCE:3', 'SEQUENCE:3']);
    assert.equal(property(later.blocks[2], 'SUMMARY'), 'SUMMARY:Later');
    const unnumbered = (block: string[]) => without(block, 'SEQUENCE');
    assert.deepEqual(unnumbered(later.blocks[1]), unnumbered(first.blocks[1]));
  });

  it('a UTC series, and an end in another zone, keep their own forms', async () => {
    const utc = vevent('DTSTART:20270107T220000Z', 'DTEND:20270107T230000Z', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Call');
    const inUtc = await change(record([utc], []), ['20270107T220000Z', '20270114T220000Z'], { occurrence: '2027-01-14T22:00:00Z', title: 'New' });
    assert.deepEqual(inUtc.blocks[1].slice(3, 6), ['RECURRENCE-ID:20270114T220000Z', 'DTSTART:20270114T220000Z', 'DTEND:20270114T230000Z']);

    const flight = vevent(`DTSTART;TZID=${SYDNEY}:20270107T090000`, 'DTEND;TZID=Asia/Tokyo:20270107T170000', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Flight');
    const flown = await change(record([flight]), THURSDAYS, { occurrence: FOURTH, title: 'New' });
    assert.equal(property(flown.blocks[1], 'DTEND'), 'DTEND;TZID=Asia/Tokyo:20270128T170000');
  });

  it('an end no clock in its zone names is written as a length', async () => {
    // 4 April 2027: Sydney's 02:00 to 03:00 happens twice, and two hours from 01:30 end in the second.
    const series = vevent(`DTSTART;TZID=${SYDNEY}:20270328T013000`, `DTEND;TZID=${SYDNEY}:20270328T033000`, 'RRULE:FREQ=WEEKLY', 'SUMMARY:Night');
    const { blocks } = await change(record([series]), ['20270328T013000', '20270404T013000'], { occurrence: '2027-04-04T01:30:00', title: 'New' });
    assert.equal(property(blocks[1], 'DTEND'), undefined);
    assert.equal(property(blocks[1], 'DURATION'), 'DURATION:PT2H');
  });

  it('the number and stamps change as the web app changes them', async () => {
    const edited = (n: number, ...lines: string[]) => vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, 'DURATION:PT1H', 'SUMMARY:Mine', `SEQUENCE:${n}`, ...lines);
    const other = [...edited(3)].map(l => l.replace('20270128', '20270211'));
    const reminders = { reminders: [{ amount: 1, unit: 'hours' }], replaceReminders: true };
    const start = { start: '2027-01-28T10:00:00' };
    const cases: Array<[string, string[][], UpdateEventFields, number]> = [
      // The first change to one occurrence raises it, whatever the change and the number.
      ['first, title', [UNTOUCHED], { title: 'New' }, 4], ['first, move', [UNTOUCHED], start, 4],
      ['first, reminder', [UNTOUCHED], reminders, 4], ['first, free', [UNTOUCHED], { transparency: 'free' }, 4],
      ['first, from none', [without(UNTOUCHED, 'SEQUENCE')], { title: 'New' }, 1],
      // After it, a change to an occurrence not edited before does not.
      ['after a delete, title', [SERIES], { title: 'New' }, 3], ['after an edit, title', [UNTOUCHED, other], { title: 'New' }, 3],
      ['after an edit, move', [UNTOUCHED, other], start, 3], ['after an edit, reminder', [UNTOUCHED, other], reminders, 3],
      // One already edited: any field but these two.
      ['edited, title', [UNTOUCHED, edited(3)], { title: 'New' }, 4], ['edited, location', [UNTOUCHED, edited(3)], { location: 'Room 2' }, 4],
      ['edited, description', [UNTOUCHED, edited(3)], { description: 'x' }, 4], ['edited, move', [UNTOUCHED, edited(3)], start, 4],
      ['edited, length', [UNTOUCHED, edited(3)], { end: '2027-01-28T11:00:00' }, 4],
      ['edited, reminder', [UNTOUCHED, edited(3)], reminders, 3], ['edited, free', [UNTOUCHED, edited(3)], { transparency: 'free' }, 3],
      ['edited, both', [UNTOUCHED, edited(3)], { ...reminders, transparency: 'free' }, 3], ['edited, mixed', [UNTOUCHED, edited(3)], { ...reminders, title: 'New' }, 4],
      // By value, not by what was passed.
      ['edited, its own title beside a reminder', [UNTOUCHED, edited(3)], { ...reminders, title: 'Mine', start: FOURTH, end: '2027-01-28T10:00:00' }, 3],
      ['levelled without a raise', [UNTOUCHED, edited(7)], reminders, 7], ['levelled and raised', [UNTOUCHED, edited(7)], { title: 'New' }, 8],
    ];
    for (const [name, blocks, fields, number] of cases) {
      const written = (await change(record(blocks), THURSDAYS, { occurrence: FOURTH, ...fields })).blocks;
      assert.deepEqual(new Set(written.map(b => property(b, 'SEQUENCE'))), new Set([`SEQUENCE:${number}`]), name);
      const highest = Math.max(...blocks.map(b => Number(property(b, 'SEQUENCE')?.split(':')[1] ?? 0)));
      const stamps = written.flatMap(b => b.filter(l => /^(DTSTAMP|LAST-MODIFIED):/.test(l)));
      assert.deepEqual([...new Set(stamps)].sort(), number > highest ? ['DTSTAMP:now', 'LAST-MODIFIED:now'] : ['DTSTAMP:20261225T000000Z'], name);
    }
  });

  it('the times an occurrence has, in whatever zone they are stored, are no change', async () => {
    const utc = vevent('DTSTART:20270107T220000Z', 'DTEND:20270107T230000Z', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Call');
    const flight = vevent(`DTSTART;TZID=${SYDNEY}:20270107T090000`, 'DTEND;TZID=Asia/Tokyo:20270107T170000', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Flight');
    const cases: Array<[string[], string[], UpdateEventFields & { occurrence: string }]> = [
      [utc, ['20270107T220000Z', '20270114T220000Z'], { occurrence: '2027-01-14T22:00:00Z', start: '2027-01-15T09:00:00', end: '2027-01-15T10:00:00' }],
      [utc, ['20270107T220000Z', '20270114T220000Z'], { occurrence: '2027-01-14T22:00:00Z', start: '2027-01-15T09:00:00' }],
      [flight, THURSDAYS, { occurrence: FOURTH, start: FOURTH, end: '2027-01-28T19:00:00' }],
    ];
    for (const [series, starts, fields] of cases) {
      const { client, dav } = makeServer(record([series]), starts);
      assert.deepEqual((await accepted(client.updateCalendarEvent(UID, fields))).unchanged, { of: 'occurrence' }, JSON.stringify(fields));
      assert.equal(putCount(dav), 0);
    }
    // Another zone named for one side only reads it, so the result says which zone stays.
    for (const [series, starts, zone, fields] of [
      [flight, THURSDAYS, SYDNEY, { occurrence: FOURTH }], [utc, ['20270107T220000Z', '20270114T220000Z'], 'UTC', { occurrence: '2027-01-14T22:00:00Z' }],
    ] as const) {
      const start = zone === 'UTC' ? '2027-01-15T07:00:00' : '2027-01-28T07:00:00';
      const single = series === flight ? without(flight, 'DTEND') : [...series];
      const { client } = makeServer(record([single]), [...starts]);
      const result = await accepted(client.updateCalendarEvent(UID, { ...fields, start, timeZone: 'Asia/Tokyo' }));
      assert.deepEqual(result.unchanged, { of: 'occurrence', keptZone: zone });
      assert.equal(updateCalendarEventContent(result, '')[0].text, `Nothing was written: this occurrence already has every value passed. It is still stored in time zone "${zone}"; to store it in another, pass both start and end with timeZone. Event ID: "${UID}"`);
    }
    // Naming a zone for both puts them in it.
    const moved = await change(record([flight]), THURSDAYS, { occurrence: FOURTH, start: '2027-01-28T07:00:00', end: '2027-01-28T17:00:00', timeZone: 'Asia/Tokyo' });
    assert.equal(property(moved.blocks[1], 'DTSTART'), 'DTSTART;TZID=Asia/Tokyo:20270128T070000');
  });

  it('a new block takes the series\' stamps, not another edited occurrence\'s, where the number stays', async () => {
    const dated = (block: string[], day: string) => block.flatMap(l => (l.startsWith('DTSTAMP') ? [`DTSTAMP:${day}T010000Z`, `LAST-MODIFIED:${day}T020000Z`] : [l]));
    const other = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270211T090000`, `DTSTART;TZID=${SYDNEY}:20270211T090000`, 'DURATION:PT1H', 'SEQUENCE:3');
    const { dav } = await change(record([dated(other, '20261203'), dated(SERIES, '20261201')]), THURSDAYS, { occurrence: FOURTH, title: 'New' });
    const stamps = eventBlocks(putObject(dav).calendarObject.data as string).map(b => b.filter(l => /^(DTSTAMP|LAST-MODIFIED):/.test(l)).map(valueOf));
    assert.deepEqual(stamps, [['20261203T010000Z', '20261203T020000Z'], ['20261201T010000Z', '20261201T020000Z'], ['20261201T010000Z', '20261201T020000Z']]);
  });

  it('a call in which nothing differs writes nothing and says so', async () => {
    const mine = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, `DTEND;TZID=${SYDNEY}:20270128T100000`, 'SUMMARY:Mine', 'LOCATION:Room 2', 'TRANSP:OPAQUE', 'SEQUENCE:3', ...ALARM);
    const same: Array<[string[][], UpdateEventFields]> = [
      [[SERIES], { title: ' Planning ' }], [[SERIES], { transparency: 'busy' }], [[SERIES], { clearFields: ['transparency', 'location', 'description'] }],
      [[SERIES], { reminders: [{ amount: 15, unit: 'minutes' }] }], [[SERIES], { start: FOURTH }], [[SERIES], { end: '2027-01-28T10:00:00' }],
      [[SERIES, mine], { title: 'Mine', location: 'Room 2', start: '2027-01-27T22:00:00Z', end: '2027-01-27T23:00:00Z' }],
      [[SERIES, mine], { start: FOURTH, end: '2027-01-28T10:00:00', timeZone: SYDNEY }], [[SERIES, mine], { clearFields: ['transparency'] }],
    ];
    for (const [blocks, fields] of same) {
      const { client, dav } = makeServer(record(blocks), THURSDAYS);
      const result = await accepted(client.updateCalendarEvent(UID, { occurrence: FOURTH, ...fields }));
      assert.equal(putCount(dav), 0, JSON.stringify(fields));
      assert.deepEqual(result, { eventId: UID, unchanged: { of: 'occurrence' }, brokenCollections: undefined });
      assert.equal(updateCalendarEventContent(result, ' NOTE')[0].text, `Nothing was written: this occurrence already has every value passed. Event ID: "${UID}" NOTE`);
      const plan = await accepted(client.planCalendarUpdate(UID, { occurrence: FOURTH, ...fields }));
      assert.deepEqual(plan.unchanged, { of: 'occurrence' });
      assert.ok(plan.occurrence);
    }
  });

  it('a text stored with a space or a line break at its end, passed back as a read gives it, writes nothing', async () => {
    for (const [field, name, text] of [
      ['title', 'SUMMARY', 'Planning '], ['title', 'SUMMARY', 'Planning\\n'],
      ['description', 'DESCRIPTION', 'Bring notes '], ['description', 'DESCRIPTION', 'Bring notes\\n'],
      ['location', 'LOCATION', 'Level 3 '], ['location', 'LOCATION', 'Level 3\\n'],
    ] as const) {
      const series = [...SERIES.filter(l => !l.startsWith(`${name}:`) || l === 'DESCRIPTION:Reminder').slice(0, -1), `${name}:${text}`, `ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE:mailto:ann@example.com', 'END:VEVENT'];
      const own = [...vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, 'DURATION:PT1H', 'SEQUENCE:3', `${name}:${text}`,
        `ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE:mailto:ann@example.com')];
      for (const blocks of [[series], [series, own]]) {
        const { client, dav } = makeServer(record(blocks), THURSDAYS);
        const shown = (await client.getCalendarEventById(UID, FOURTH)).event[field];
        assert.equal(shown, text.replace('\\n', '\n'));
        const result = await accepted(client.updateCalendarEvent(UID, { occurrence: FOURTH, [field]: shown }));
        assert.deepEqual([result, putCount(dav)], [{ eventId: UID, unchanged: { of: 'occurrence' }, brokenCollections: undefined }, 0], `${name}:${text}`);
      }
    }
  });

  it('a text passed back beside a real change stays as stored, its space included', async () => {
    const { blocks } = await change(record([[...SERIES.slice(0, 2), 'DESCRIPTION:Bring notes ', 'LOCATION:Level 3\\n', ...SERIES.slice(2)]]), THURSDAYS,
      { occurrence: FOURTH, description: 'Bring notes ', location: 'Level 3\n', title: 'New' });
    assert.deepEqual(['SUMMARY', 'DESCRIPTION', 'LOCATION'].map(name => property(blocks[1], name)), ['SUMMARY:New', 'DESCRIPTION:Bring notes ', 'LOCATION:Level 3\\n']);
  });

  describe('a line moved from the end of the description to the start of the location', () => {
    const moved = { occurrence: FOURTH, description: 'Agenda', location: 'Room 2\nLevel 3' };
    /** The series and that occurrence, already edited, so that only a change of its own text raises the number. */
    const stored = (...lines: string[]) => record([UNTOUCHED, vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`,
      'DURATION:PT1H', 'SUMMARY:Mine', 'SEQUENCE:3', ...SHIFTED)].map(block => [...block.slice(0, -1), ...lines, 'END:VEVENT']));

    it('is a change', async () => {
      const { client, dav } = makeServer(stored(), THURSDAYS);
      const { unchanged } = await accepted(client.updateCalendarEvent(UID, moved));
      assert.deepEqual([unchanged, putCount(dav)], [undefined, 1]);
      const [, block] = eventBlocks(putObject(dav).calendarObject.data as string);
      assert.deepEqual(['DESCRIPTION', 'LOCATION', 'SEQUENCE'].map(name => property(block, name)), ['DESCRIPTION:Agenda', 'LOCATION:Room 2\\nLevel 3', 'SEQUENCE:4']);
    });

    it('raises the number and is mailed beside a change of reminders', async () => {
      const { blocks, result, dav } = await change(stored(`ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE:mailto:ann@example.com'), THURSDAYS, { ...moved, reminders: [{ amount: 1, unit: 'hours' }], notify: true });
      assert.deepEqual([result.scheduling, putObject(dav).headers?.['Scheduling-Enabled'], ...blocks.map(b => property(b, 'SEQUENCE'))],
        [{ notify: true, source: 'caller', role: 'organised' }, undefined, 'SEQUENCE:4', 'SEQUENCE:4']);
    });
  });

  it('levels blocks that differ at the highest number on any of them', async () => {
    const other = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270204T090000`, `DTSTART;TZID=${SYDNEY}:20270204T090000`, 'DURATION:PT1H', 'SEQUENCE:9');
    const { blocks } = await change(record([SERIES, other]), THURSDAYS, { occurrence: FOURTH, title: 'New' });
    assert.deepEqual(blocks.map(b => property(b, 'SEQUENCE')), ['SEQUENCE:9', 'SEQUENCE:9', 'SEQUENCE:9']);
  });

  it('a number keeps the parameters on its line, and goes to the highest there is', async () => {
    const series = UNTOUCHED.map(l => (l === 'SEQUENCE:3' ? 'SEQUENCE;X-NOTE="a:b":2147483646' : l));
    const { blocks } = await change(record([series]), THURSDAYS, { occurrence: FOURTH, title: 'New' });
    assert.deepEqual(blocks.map(b => property(b, 'SEQUENCE')), ['SEQUENCE;X-NOTE="a:b":2147483647', 'SEQUENCE;X-NOTE="a:b":2147483647']);
  });

  it('time zone definitions are left alone while no time changes', async () => {
    const bounded = [...DEFINITION.slice(0, 2), 'TZUNTIL:20270218T000000Z', ...DEFINITION.slice(2)];
    const unused = DEFINITION.map(l => l.replace(SYDNEY, 'Asia/Tokyo'));
    const stored = record([SERIES], [...unused, ...bounded]);
    const { dav } = await change(stored, THURSDAYS, { occurrence: FOURTH, title: 'New' });
    assert.equal((putObject(dav).calendarObject.data as string).split('BEGIN:VEVENT')[0], stored.split('BEGIN:VEVENT')[0]);
  });

  it('an all-day end is the date the server gives, across a day the configured zone skipped', async () => {
    // Apia had no 30 December 2011.
    setDefaultTimezone('Pacific/Apia');
    try {
      const series = vevent('DTSTART;VALUE=DATE:20111227', 'DTEND;VALUE=DATE:20111228', 'RRULE:FREQ=DAILY', 'SUMMARY:Camp');
      const days = ['20111227', '20111228', '20111229', '20111230', '20111231'];
      const { blocks } = await change(record([series], []), days, { occurrence: '2011-12-29', title: 'New' });
      assert.equal(property(blocks[1], 'DTEND'), 'DTEND;VALUE=DATE:20111230');
      const longer = (bs: string[][], puts: number) => (puts === 0 ? bs : bs.map(b => b.map(l => l.replace('DTEND;VALUE=DATE:20111230', 'DTEND;VALUE=DATE:20111231'))));
      await assert.rejects(() => makeServer(record([series], []), days, { shows: longer }).client.updateCalendarEvent(UID, { occurrence: '2011-12-29', title: 'New' }),
        /does not show the change on it/);
    } finally { setDefaultTimezone(SYDNEY); }
  });

  const FLAG = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE';
  const DEFAULT_ALARM = ALARM.flatMap(l => (l === 'END:VALARM' ? ['X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE', l] : [l]));
  /** A series that follows its calendar's default reminders, one alarm marked as the default on it. */
  const FOLLOWING = [...SERIES.slice(0, SERIES.indexOf('BEGIN:VALARM')), FLAG, ...DEFAULT_ALARM, 'END:VEVENT'];
  const flagOf = (block: string[]) => property(block, 'X-JMAP-USEDEFAULTALERTS');
  const triggers = (block: string[]) => block.filter(l => l.startsWith('TRIGGER'));

  it('new reminders end the calendar\'s defaults on that occurrence alone, and say so', async () => {
    const edited = [...without(FOLLOWING, 'DTSTART', 'RRULE', 'EXDATE', 'END:VEVENT'),
      `RECURRENCE-ID;TZID=${SYDNEY}:20270211T090000`, `DTSTART;TZID=${SYDNEY}:20270211T090000`, 'END:VEVENT'];
    const reminders = [{ amount: 1, unit: 'hours' as const }];
    const fields = { occurrence: FOURTH, reminders, replaceReminders: true };
    const { blocks, result, dav } = await change(record([FOLLOWING, edited]), THURSDAYS, fields);
    assert.equal(putObject(dav).headers?.['X-Cyrus-rewrite-usedefaultalerts'], 'F');
    assert.deepEqual(blocks.map(flagOf), [FLAG, FLAG, undefined]);
    assert.deepEqual(blocks.map(triggers), [['TRIGGER;RELATED=START:-PT15M'], ['TRIGGER;RELATED=START:-PT15M'], ['TRIGGER;RELATED=START:-PT1H']]);
    assert.match(updateCalendarEventContent(result, '')[0].text, /This occurrence no longer follows its calendar's default reminders: its reminders are now the ones stored on it\./);
    // Only the one it changed was not following them.
    const own = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, 'DURATION:PT1H', 'SEQUENCE:3', ...ALARM);
    assert.doesNotMatch(updateCalendarEventContent((await change(record([FOLLOWING, own]), THURSDAYS, fields)).result, '')[0].text, /default reminders/);
  });

  it('a default reminder the new list keeps stays as stored, its mark included', async () => {
    const { blocks } = await change(record([FOLLOWING]), THURSDAYS, { occurrence: FOURTH, reminders: [{ amount: 15, unit: 'minutes' }, { amount: 1, unit: 'hours' }] });
    assert.deepEqual(blocks[1].slice(blocks[1].indexOf('BEGIN:VALARM')).slice(0, DEFAULT_ALARM.length), DEFAULT_ALARM);
    assert.equal(flagOf(blocks[1]), undefined);
  });

  it('taking its reminders off leaves it with none and no mark for the defaults, as the web app stores it', async () => {
    const { blocks, result } = await change(record([FOLLOWING]), THURSDAYS, { occurrence: FOURTH, reminders: [], replaceReminders: true });
    assert.deepEqual(blocks.map(flagOf), [FLAG, undefined]);
    assert.deepEqual(blocks.map(triggers), [['TRIGGER;RELATED=START:-PT15M'], []]);
    assert.equal(result.unconfirmed, undefined);
    // The mark stored twice, the second of them the one that would put it back on the defaults.
    const twice = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, 'DURATION:PT1H', 'SEQUENCE:3', FLAG.replace('TRUE', 'FALSE'), FLAG, ...ALARM);
    assert.equal(flagOf((await change(record([FOLLOWING, twice]), THURSDAYS, { occurrence: FOURTH, reminders: [], replaceReminders: true })).blocks[1]), undefined);
  });

  it('a change to anything else, or to the reminders it has, leaves it following the defaults', async () => {
    const { blocks, dav } = await change(record([FOLLOWING]), THURSDAYS, { occurrence: FOURTH, title: 'New', reminders: [{ amount: 15, unit: 'minutes' }] });
    assert.deepEqual(blocks.map(flagOf), [FLAG, FLAG]);
    assert.equal(putObject(dav).headers?.['X-Cyrus-rewrite-usedefaultalerts'], 'F');
  });

  it('clearFields and reminders reach that occurrence alone', async () => {
    const series = vevent(...without(SERIES, 'BEGIN:VEVENT', 'UID:series', 'DTSTAMP', 'END:VEVENT').map(l => (l === 'SEQUENCE:3' ? 'DESCRIPTION:Agenda' : l)));
    const { blocks, result } = await change(record([series]), THURSDAYS,
      { occurrence: FOURTH, clearFields: ['description'], reminders: [{ amount: 1, unit: 'hours' }], replaceReminders: true });
    assert.equal(property(blocks[1].slice(0, blocks[1].indexOf('BEGIN:VALARM')), 'DESCRIPTION'), undefined);
    assert.deepEqual(blocks[1].filter(l => l.startsWith('TRIGGER')), ['TRIGGER;RELATED=START:-PT1H']);
    assert.deepEqual(blocks[0], series);
    assert.equal(result.reminders?.removed.length, 1);
  });
});

describe('update_calendar_event occurrence: what is refused, with nothing written', () => {
  const title = 'New';
  const inserted = (...lines: string[]) => [...SERIES.slice(0, -1), ...lines, 'END:VEVENT'];

  it('an occurrence the server does not list: excluded, or never there', async () => {
    await refuses(record([SERIES]), THURSDAYS, { occurrence: '2027-01-21T09:00:00', title }, /is not a current occurrence of "Planning"[\s\S]*Nothing was changed\. Pass the recurrenceId[\s\S]*or its start for the first occurrence/);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: '2027-01-29T09:00:00', title }, /is not a current occurrence of "Planning"/);
  });

  it('a value that names no occurrence', async () => {
    await refuses(record([SERIES]), THURSDAYS, { occurrence: ' ', title }, /occurrence must be a non-empty string; received a blank string\. Nothing was changed\./);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: 5, title }, /received number\. Nothing was changed\./);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: '2027-01-28', title }, /a date alone does not say which occurrence[\s\S]*Nothing was changed\./);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: '2027-01-28T10:00:00', title }, /this server only changes occurrences at that time\. Nothing was changed\./);
  });

  it('an occurrence of an event that does not repeat', async () => {
    const one = vevent(`DTSTART;TZID=${SYDNEY}:20270107T090000`, 'DURATION:PT1H', 'SUMMARY:Once');
    await refuses(record([one]), [], { occurrence: FOURTH, title }, /"Once" is not a repeating event, so it has no occurrences to change\. Nothing was changed\./);
  });

  it('a call with no occurrence, naming it as the way to change one', async () => {
    await refuses(record([SERIES]), THURSDAYS, { title }, /so the call must say which part of it is changed\.[\s\S]*occurrence for one: the recurrenceId/);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: null, title }, /or occurrence for one: /);
    const received = inserted('ORGANIZER:mailto:boss@example.com', 'ATTENDEE:mailto:guest@example.com');
    await refuses(record([received]), THURSDAYS, { title }, /or occurrence for one: [^;]*\. fromOccurrence would be refused: someone else organises it/);
    await refuses(record([inserted(`RDATE;TZID=${SYDNEY}:20270301T090000`)]), THURSDAYS, { title }, /occurrence would be refused: it lists extra occurrence dates/);
  });

  it('a series with guests and no organizer, or one someone else organises', async () => {
    const GUEST = 'ATTENDEE:mailto:guest@example.com';
    const unorganized = /cannot be changed here: it lists attendees but no organizer, so whether anyone would be mailed is unknown\. Nothing/;
    await refuses(record([inserted(GUEST)]), THURSDAYS, { occurrence: FOURTH, title }, unorganized);
    await refuses(record([inserted(`ATTENDEE:mailto:${LOGIN}`)]), THURSDAYS, { occurrence: FOURTH, title }, unorganized);
    const other = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270204T090000`, `DTSTART;TZID=${SYDNEY}:20270204T090000`, 'DURATION:PT1H', `ORGANIZER:mailto:${LOGIN}`, GUEST);

    const invited = inserted('ORGANIZER:mailto:boss@example.com', `ATTENDEE:mailto:${LOGIN}`);
    await refuses(record([invited]), THURSDAYS, { occurrence: FOURTH, title }, /^"Planning" is organised by someone else, so only its transparency and reminders can be changed/);
    await refuses(record([inserted('ORGANIZER:urn:uuid:x')]), THURSDAYS, { occurrence: FOURTH, title }, /cannot be changed here: its organizer cannot be read\./);
    await refuses(record([SERIES, [...other.slice(0, 5), ';X=1:mailto:boss@example.com', 'END:VEVENT']]), THURSDAYS, { occurrence: FOURTH, title }, /cannot be changed here: it is stored in a malformed form\./);
  });

  it('a series with a second organizer, or people outside its event blocks\' own lines', async () => {
    const OWN = `ORGANIZER:mailto:${LOGIN}`;
    const BOSS = 'ORGANIZER:mailto:boss@example.com';
    const GUEST = 'ATTENDEE:mailto:guest@example.com';
    const nested = (...lines: string[]) => inserted(OWN, 'BEGIN:X-PART', ...lines, 'END:X-PART');
    const sibling = (...lines: string[]) => ['BEGIN:X-PART', ...lines, 'END:X-PART'];
    const cases: Array<[string[][], RegExp]> = [
      [[inserted(OWN, BOSS)], /it names more than one organizer\./],
      [[inserted(OWN, OWN)], /it names more than one organizer\./],
      [[nested(BOSS)], /someone else organises it/],
      [[nested(GUEST)], /it is stored in a malformed form/],
      [[inserted(OWN), sibling(BOSS)], /someone else organises it/],
      [[inserted(OWN), sibling(GUEST)], /it is stored in a malformed form/],
      [[SERIES, sibling(BOSS)], /someone else organises it/],
    ];
    for (const [blocks, pattern] of cases) await refuses(record(blocks), THURSDAYS, { occurrence: FOURTH, title }, pattern);
  });

  it('a bare call refuses the series even when this account\'s addresses cannot be read', async () => {
    const own = inserted(`ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE:mailto:guest@example.com');
    await refuses(record([own]), THURSDAYS, { title }, /so the call must say which part of it is changed\. Pass series: true[\s\S]*occurrence for one: /, { addresses: new Error('offline') });
  });

  it('but not for a name that cannot be read outside every component with people', async () => {
    const odd = record([SERIES]).replace('VERSION:2.0', 'X_ODD:1\r\nVERSION:2.0').replace('BEGIN:STANDARD', 'X_ODD:1\r\nBEGIN:STANDARD');
    assert.equal((await change(odd, THURSDAYS, { occurrence: FOURTH, title })).result.unconfirmed, undefined);
    const hidden = ['BEGIN:X-PART', 'X_ODD:mailto:boss@example.com', 'END:X-PART'];
    await refuses(record([SERIES, hidden]), THURSDAYS, { occurrence: FOURTH, title }, /it is stored in a malformed form/);
  });

  it('a number that cannot be raised', async () => {
    for (const lines of [['SEQUENCE:99999999999999999999999'], ['SEQUENCE:2147483647'], ['SEQUENCE:-1'], ['SEQUENCE:x'], ['SEQUENCE:'], ['SEQUENCE:1', 'SEQUENCE:2']]) {
      const series = SERIES.flatMap(l => (l === 'SEQUENCE:3' ? lines : [l]));
      const edited = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270204T090000`, `DTSTART;TZID=${SYDNEY}:20270204T090000`, 'DURATION:PT1H', ...lines);
      const why = /cannot be changed here: the revision number stored on it is not one this server can raise\. Nothing/;
      await refuses(record([series]), THURSDAYS, { occurrence: FOURTH, title }, why);
      await refuses(record([SERIES, edited]), THURSDAYS, { occurrence: FOURTH, title }, why);
      // Even on a write that would not raise it.
      await refuses(record([series]), THURSDAYS, { occurrence: FOURTH, transparency: 'free' }, why);
    }
    await refuses(record([SERIES.map(l => l.replace('SEQUENCE:3', 'SEQUENCE:x'))]), THURSDAYS, { title }, /occurrence would be refused: the revision number/);
  });

  it('a new start another occurrence already has, where the rule cannot be stepped to that other one', async () => {
    const sundays = record([SERIES.map(l => (l.startsWith('RRULE') ? 'RRULE:FREQ=WEEKLY;WKST=SU' : l))]);
    await refuses(sundays, THURSDAYS, { occurrence: FOURTH, start: '2027-02-04T09:00:00' },
      /cannot be moved to start at "2027-02-04T09:00:00": another occurrence of the series starts then, the calendar server would show only one of them, and the repeat rule is not one this server can work the other out from\. Nothing was changed\./);
    // An edited one is known from its own block, whatever the rule is.
    const moved = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270211T090000`, `DTSTART;TZID=${SYDNEY}:20270202T150000`, 'DURATION:PT1H');
    const added = sundays.replace('END:VCALENDAR', [...moved, 'END:VCALENDAR'].join('\r\n'));
    assert.equal((await change(added, THURSDAYS, { occurrence: FOURTH, start: '2027-02-02T15:00:00' })).result.sharesStart, true);
  });

  it('an occurrence hidden behind another at its start, where the rule cannot be stepped to it', async () => {
    const over = record([SERIES.map(l => (l.startsWith('RRULE') ? 'RRULE:FREQ=WEEKLY;WKST=SU' : l)),
      vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270204T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, 'DURATION:PT1H')]);
    const hides = /another occurrence of the series is stored at the same start, and the calendar server shows only one of them/;
    await refuses(over, THURSDAYS, { occurrence: FOURTH, title }, hides);
    await assert.rejects(() => makeServer(over, THURSDAYS).client.getCalendarEventById(UID, FOURTH), hides);
    // Moving the one shown away uncovers it, which is no other change.
    assert.equal((await change(over, THURSDAYS, { occurrence: '2027-02-04T09:00:00', start: '2027-02-02T15:00:00' })).result.unconfirmed, undefined);
  });

  it('an occurrence taken from an expansion that names none', async () => {
    const bare = { shows: (blocks: string[][]) => blocks.map(b => without(b, 'RECURRENCE-ID')) };
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH, title }, /the answer does not say which occurrence one of its entries is\. Nothing/, bare);
    // The third is deleted, and the fifth was moved to its start.
    const moved = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270204T090000`, `DTSTART;TZID=${SYDNEY}:20270121T090000`, 'DURATION:PT1H');
    await refuses(record([SERIES, moved]), THURSDAYS, { occurrence: '2027-01-21T09:00:00', title }, /is not a current occurrence of "Planning"/, bare);
    await assert.rejects(() => makeServer(record([SERIES, moved]), THURSDAYS, bare).client.getCalendarEventById(UID, '2027-01-21T09:00:00'), /is not a current occurrence of "Planning"/);
  });

  it('but not a series this account organises with only itself on it, nor one with an email reminder', async () => {
    const own = inserted(`ORGANIZER:mailto:${LOGIN}`, `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${LOGIN}`);
    assert.equal((await change(record([own]), THURSDAYS, { occurrence: FOURTH, title, notify: true })).result.scheduling, undefined);
    const mailed = inserted('BEGIN:VALARM', 'ACTION:EMAIL', 'TRIGGER:-PT1H', `ATTENDEE:mailto:${LOGIN}`, 'SUMMARY:s', 'DESCRIPTION:d', 'END:VALARM');
    assert.equal((await change(record([mailed]), THURSDAYS, { occurrence: FOURTH, title })).blocks.length, 2);
  });

  it('a rule for one occurrence, and a call with nothing to change on it', async () => {
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH, recurrenceRule: { frequency: 'daily' } }, /recurrenceRule cannot be passed with occurrence: a repeat rule belongs to the whole series/);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH }, /Nothing to change on that occurrence/);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH, notify: true, clearFields: [] }, /Nothing to change on that occurrence: .* notify by itself is a change only when it is true and a guest is marked silent\.$/);
  });

  it('a new start in the second pass of an hour daylight saving repeats, or an end in one it skips', async () => {
    // Sydney repeats 02:00 to 03:00 on 4 April 2027 and skips it on 3 October.
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH, start: '2027-04-04T02:30:00+10:00', end: '2027-04-04T04:00:00+10:00' },
      /An occurrence of a repeating event cannot start in the hour that repeats when daylight saving ends, and start "2027-04-04T02:30:00\+10:00" falls in its second pass/);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH, start: '2027-10-03T01:00:00', end: '2027-10-03T02:30:00' },
      /^An occurrence of a repeating event cannot end at "2027-10-03T02:30:00": daylight saving skips that time that day in time zone "Australia\/Sydney"\. Pass another end\.$/);
  });

  it('a date beside a time, whose occurrences have no length', async () => {
    const mixed = vevent(`DTSTART;TZID=${SYDNEY}:20270107T090000`, 'DTEND;VALUE=DATE:20270108', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning');
    await refuses(record([mixed]), THURSDAYS, { occurrence: FOURTH, title },
      /^This event starts on a time and ends on a date, so it has no length for a repeating event to keep\. Change the series first, passing both start and end with series: true\. Nothing was changed\.$/);
  });

  it('the series the one-occurrence delete refuses for what they are', async () => {
    const as = (start: string, ...lines: string[]) => vevent(start, 'DURATION:PT1H', 'SUMMARY:Planning', ...lines);
    const RULE = 'RRULE:FREQ=WEEKLY';
    const NINE = `DTSTART;TZID=${SYDNEY}:20270107T090000`;
    const edited = (rid: string, start = NINE) => vevent(rid, start, 'DURATION:PT1H');
    const cases: Array<[string[][], RegExp]> = [

      [[as(NINE, `RDATE;TZID=${SYDNEY}:20270114T090000`)], /it is not one series with a single repeat rule on one main event\./],
      [[as(NINE, RULE, `RDATE;TZID=${SYDNEY}:20270115T090000`)], /it lists extra occurrence dates/],
      [[as(NINE, RULE, 'EXRULE:FREQ=MONTHLY')], /it excludes occurrences by a rule/],
      [[edited(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`)], /it is not one series with a single repeat rule/],
      [[SERIES, edited(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`), edited('RECURRENCE-ID:20270127T220000Z')], /it stores more than one edited copy of that occurrence\./],
      [[SERIES, edited(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, 'DTSTART:20270128T250000')], /that occurrence has been edited, and its own start cannot be read\./],
    ];
    for (const [blocks, pattern] of cases) await refuses(record(blocks), THURSDAYS, { occurrence: FOURTH, title }, pattern);
  });

  it('an expansion that cannot be read, around the occurrence or around its new start', async () => {
    for (const readable of [0, 1]) {
      const { client, dav } = makeServer(record([SERIES]), THURSDAYS);
      const real = dav.fetchCalendarObjects;
      let expansions = 0;
      (dav as any).fetchCalendarObjects = mock.fn(async (p: FetchParams) => {
        if (p.expand && expansions++ === readable) return [{ data: undefined, url: EVENT_URL }];
        return real(p);
      });
      await assert.rejects(() => client.updateCalendarEvent(UID, { occurrence: FOURTH, start: '2027-06-01T09:00:00' }),
        /expansion of "Planning" around occurrence "2027-01-28T09:00:00" cannot be used: the answer holds the series without any event data\. Nothing was changed\./);
      assert.equal(putCount(dav), 0);
    }
  });
});

describe('update_calendar_event occurrence: the check after the write', () => {
  const data = record([SERIES]);
  const fields = { occurrence: FOURTH, title: 'New' };

  function carriesRecord(err: unknown, from: string) {
    assert.ok(err instanceof SeriesWriteError, `expected SeriesWriteError, got ${err}`);
    assert.equal(err.previousICalendar, `${from}\r\n`);
  }

  async function undone(change: UpdateEventFields, options: ServerOptions, why: RegExp) {
    const { client, dav, stored } = makeServer(data, THURSDAYS, options);
    await assert.rejects(() => client.updateCalendarEvent(UID, change), (err: Error) => {
      carriesRecord(err, data);
      assert.match(err.message, /^Nothing was changed: occurrence "2027-01-28T09:00:00" of "Planning" could not be changed as asked/);
      assert.match(err.message, why);
      assert.match(err.message, /The series was put back as it was\.$/);
      return true;
    });
    assert.equal(putCount(dav), 2);
    const restore = putObject(dav, 1);
    assert.equal(restore.calendarObject.data, data);
    assert.equal(restore.calendarObject.etag, '"v1"');
    assert.equal(restore.headers?.['Scheduling-Enabled'], 'F');
    assert.equal(stored(), data);
  }

  it('undoes a write after which the occurrence does not show the change', async () => {
    const why = /the calendar server does not show the change on it/;
    const dropped = { stores: (_: string, previous: string) => previous };
    for (const change of [
      { title: 'New' }, { description: 'New' }, { location: 'New' }, { transparency: 'free' },
      { start: '2027-01-28T09:30:00' }, { start: '2027-01-28T09:00:00', end: '2027-01-28T11:00:00' },
    ]) await undone({ occurrence: FOURTH, ...change }, dropped, why);
    // The title is right, and the start is not the one it had.
    await undone(fields, { stores: written => written.replace(`DTSTART;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270128T093000`) }, why);
  });

  it('a change of the zone alone, which the expansion cannot show, is judged on the stored record', async () => {
    const zone = { occurrence: FOURTH, start: '2027-01-28T07:00:00', end: '2027-01-28T08:00:00', timeZone: 'Asia/Tokyo' };
    const previous = { stores: (_: string, before: string) => before };
    await undone(zone, previous, /the calendar server does not show the change on it/);
    const { client, stored } = makeServer(data, THURSDAYS);
    assert.equal((await accepted(client.updateCalendarEvent(UID, zone))).unconfirmed, undefined);
    assert.match(stored(), /^DTSTART;TZID=Asia\/Tokyo:20270128T070000\r$/m);
    // Behind an error, the record says which of the two it was.
    const failed = (storesFailed: boolean) => makeServer(data, THURSDAYS, { statuses: [503], storesFailed }).client.updateCalendarEvent(UID, zone);
    assert.equal((await accepted(failed(true))).unconfirmed, undefined);
    await assert.rejects(() => failed(false), /The series read as unchanged just afterwards/);
    // Beside a part the expansion does show, too: a title, and a trailing space it is compared without.
    const keepsZone = (written: string) => written.replace(/^(DTSTART);TZID=Asia\/Tokyo:20270128T07/m, `$1;TZID=${SYDNEY}:20270128T09`);
    const spaced = record([[...SERIES.slice(0, -1), 'DESCRIPTION:Bring notes ', 'END:VEVENT']]);
    const partly: Array<[string, UpdateEventFields, (written: string) => string]> = [
      [data, { ...zone, title: 'New' }, keepsZone],
      [spaced, { occurrence: FOURTH, title: 'New', description: 'Bring notes' }, written => written.replace(/^DESCRIPTION:Bring notes\r$/m, 'DESCRIPTION:Bring notes \r')],
    ];
    for (const [from, change, stores] of partly) {
      assert.equal((await accepted(makeServer(from, THURSDAYS).client.updateCalendarEvent(UID, change))).unconfirmed, undefined);
      const kept = makeServer(from, THURSDAYS, { stores });
      const said = (await accepted(kept.client.updateCalendarEvent(UID, change))).unconfirmed?.failure ?? 'reported as done';
      assert.match(said, /^Not confirmed: .* neither the series as it was nor what was asked for/);
    }
    // Neither one nor the other is not taken for either.
    const other = makeServer(data, THURSDAYS, { stores: written => written.replace(/Asia\/Tokyo:20270128T07/, 'Asia/Seoul:20270128T07') });
    assert.match((await accepted(other.client.updateCalendarEvent(UID, zone))).unconfirmed?.failure ?? '', /^Not confirmed: .* neither the series as it was nor what was asked for/);
    assert.equal(putCount(other.dav), 1);
  });

  it('a series that follows the defaults is not undone where the expansion leaves out the line that says so', async () => {
    const follows = record([SERIES.flatMap(l => (l === 'BEGIN:VALARM' ? ['X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE', l] : l === 'END:VALARM' ? ['X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE', l] : [l]))]);
    const shows = (blocks: string[][]) => blocks.map(b => without(b, 'X-JMAP-USEDEFAULTALERTS'));
    // Reminders passed as they are stored are no change of them.
    for (const change of [fields, { ...fields, reminders: [{ amount: 15, unit: 'minutes' as const }] }]) {
      const { client, dav } = makeServer(follows, THURSDAYS, { shows });
      assert.equal((await accepted(client.updateCalendarEvent(UID, change))).unconfirmed, undefined);
      assert.equal(putCount(dav), 1);
    }
  });

  it('undoes a write after which the occurrence is gone', async () => {
    const why = /the calendar server no longer lists that occurrence/;
    await undone(fields, { stores: (_, previous) => previous.replace(`EXDATE;TZID=${SYDNEY}:20270121T090000`, `EXDATE;TZID=${SYDNEY}:20270128T090000`) }, why);
  });

  it('undoes a write that changed another occurrence, where it was or where it went', async () => {
    const why = /shows another occurrence of the series changed too/;
    const other = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270204T090000`, `DTSTART;TZID=${SYDNEY}:20270204T090000`, 'DURATION:PT1H', 'SUMMARY:Wrong');
    await undone(beside, { stores: written => written.replace('END:VCALENDAR', [...other, 'END:VCALENDAR'].join('\r\n')) }, why);
    await undone(beside, { stores: written => written.replace('RRULE:FREQ=WEEKLY', `RRULE:FREQ=WEEKLY\r\nEXDATE;TZID=${SYDNEY}:20270204T090000`) }, why);
  });

  // Next to the following occurrence, so that one is in what the check reads.
  const beside = { occurrence: FOURTH, start: '2027-02-04T11:00:00' };
  const wrongTitle = (written: string) => written.replace(/SUMMARY:New/, 'SUMMARY:Wrong');

  it('puts the record back without an etag from the write only once a read shows this call\'s own write', async () => {
    await undone(fields, { noPutEtag: true, shows: blocks => blocks.map(b => b.map(wrongTitle)) }, /does not show the change on it/);
  });

  it('puts back a series that follows its calendar\'s defaults, whose default alarm and flag line the server rewrote', async () => {
    const mark = 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE';
    const flagged = (tag: string) => `X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN${tag}:TRUE`;
    const following = record([SERIES.flatMap(l => (l === 'BEGIN:VALARM' ? [flagged(';X-JMAP-ATAG=one'), l] : l === 'END:VALARM' ? [mark, l] : [l]))]);
    const rewrites = (written: string) => written.replace(/X-JMAP-ATAG=one/g, 'X-JMAP-ATAG=two').replace(/DESCRIPTION:Reminder/g, 'DESCRIPTION:Planning');
    const shows = (blocks: string[][], puts: number) => (puts === 0 ? blocks : blocks.map(b => b.map(wrongTitle)));
    const back = makeServer(following, THURSDAYS, { stores: rewrites, noPutEtag: true, shows });
    await assert.rejects(() => back.client.updateCalendarEvent(UID, fields), /The series was put back as it was\.$/);
    assert.equal(putCount(back.dav), 2);
    assert.equal(putObject(back.dav, 1).headers?.['X-Cyrus-rewrite-usedefaultalerts'], 'F', 'or the undo would end the defaults');
    // Any other difference may be someone else's: an alarm with no mark, another block's flag, another parameter.
    const others: Array<(written: string) => string> = [
      w => rewrites(w).replace(`${mark}\r\n`, ''), w => rewrites(w).replace('VALUE=BOOLEAN;X-JMAP-ATAG=two:TRUE', 'VALUE=BOOLEAN;X-JMAP-ATAG=two:FALSE'),
      w => rewrites(w).replace(`${mark}\r\n`, `${mark}\r\nACKNOWLEDGED:20270107T000000Z\r\n`), w => rewrites(w).replace('X-JMAP-ATAG=two', 'X-OTHER=1'), w => rewrites(w).replace('SEQUENCE:', 'X-THEIRS:1\r\nSEQUENCE:'),
    ];
    for (const stores of others) {
      const left = makeServer(following, THURSDAYS, { stores, noPutEtag: true, shows });
      assert.match((await accepted(left.client.updateCalendarEvent(UID, fields))).unconfirmed?.failure ?? '', /not shown to be put back/);
      assert.equal(putCount(left.dav), 1);
    }
  });

  it('counts the record as put back on what is then stored, not on the answer to that write', async () => {
    await undone(fields, { shows: blocks => blocks.map(b => b.map(wrongTitle)), statuses: [204, 503], storesFailed: true }, /does not show the change on it/);
  });

  it('puts nothing back where the server kept the record as it was', async () => {
    const { client, dav, stored } = makeServer(data, THURSDAYS, { stores: (_, previous) => previous, noPutEtag: true });
    await assert.rejects(() => client.updateCalendarEvent(UID, fields),
      /^SeriesWriteError: Nothing was changed: occurrence "2027-01-28T09:00:00" of "Planning" could not be changed as asked, because after the write the calendar server does not show the change on it\. The series is stored as it was\.$/);
    assert.equal(putCount(dav), 1);
    assert.equal(stored(), data);
  });

  it('never overwrites what another client wrote after it', async () => {
    const theirs: Array<[string, (stored: string) => string]> = [
      ['the same occurrence', stored => stored.replace('20270204T110000', '20270204T113000')],
      ['a neighbour', stored => stored.replace('END:VCALENDAR', [
        ...vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270204T090000`, `DTSTART;TZID=${SYDNEY}:20270204T090000`, 'DURATION:PT1H', 'SUMMARY:Theirs'),
        'END:VCALENDAR'].join('\r\n'))],
      ['the series title', stored => stored.replace('SUMMARY:Planning', 'SUMMARY:Theirs')],
    ];
    for (const [what, other] of theirs) {
      for (const noPutEtag of [false, true]) {
        const { client, dav, stored } = makeServer(data, THURSDAYS, { other, noPutEtag });
        const label = `${what}, ${noPutEtag ? 'no etag' : 'etag'}`;
        const result = await client.updateCalendarEvent(UID, beside).catch((err: Error) => assert.fail(`${label}: ${err.message}`));
        assert.equal(stored(), other(putObject(dav).calendarObject.data as string), label);
        assert.match(result.unconfirmed?.failure ?? '', /^Not as asked: .* was written, but .*was not shown to be put back/, label);
        assert.equal(result.unconfirmed?.previousICalendar, `${data}\r\n`);
        assert.equal(putCount(dav), noPutEtag ? 1 : 2, label);
      }
    }
  });

  it('says the change is still stored when it cannot be undone', async () => {
    const shows = (blocks: string[][]) => blocks.map(b => b.map(wrongTitle));
    const cases: ServerOptions[] = [{ statuses: [204, 503] }, { dropsRestore: 204 }, { dropsRestore: 202 }, { reread: 'fails' }, { noPutEtag: true, reread: 'fails' }, { noPutEtag: true, reread: 'no etag' }];
    for (const options of cases) {
      const { client, dav } = makeServer(data, THURSDAYS, { shows, ...options });
      const { unconfirmed } = await accepted(client.updateCalendarEvent(UID, fields));
      assert.match(unconfirmed!.failure, /^Not as asked: occurrence "2027-01-28T09:00:00" of "Planning" was written, but after the write the calendar server does not show the change on it, and the series was not shown to be put back as it was/);
      assert.equal(unconfirmed!.previousICalendar, `${data}\r\n`);
      assert.equal(putCount(dav), options.noPutEtag ? 1 : 2);
    }
  });

  it('undoes a change of reminders alone that the server dropped', async () => {
    await undone({ occurrence: FOURTH, reminders: [], replaceReminders: true }, { stores: (_, previous) => previous }, /does not show the change on it/);
  });

  it('is judged on the content alone, whatever the number and the stamps', async () => {
    const bare = (blocks: string[][]) => blocks.map(b => without(b, 'SEQUENCE', 'DTSTAMP', 'LAST-MODIFIED'));
    for (const change of [fields, { occurrence: FOURTH, reminders: [], replaceReminders: true }]) {
      assert.equal((await accepted(makeServer(data, THURSDAYS, { shows: bare }).client.updateCalendarEvent(UID, change))).unconfirmed, undefined);
      // The number and stamps say the write was stored, and what it changed does not.
      const renumbers = (_: string, previous: string) => previous.replace('SEQUENCE:3', 'SEQUENCE:4').replace(/DTSTAMP:\w+/, 'DTSTAMP:20991231T000000Z');
      await undone(change, { stores: renumbers }, /does not show the change on it/);
    }
  });

  it('counts the reminders of every occurrence it reads, but for the alarms that are the calendar\'s own', async () => {
    const neighbour = (blocks: string[][], edit: (line: string) => string) => blocks.map(b => (property(b, 'RECURRENCE-ID')?.endsWith('20270203T220000Z') ? b.map(edit) : b));
    const later = (l: string) => l.replace('-PT15M', '-PT20M');
    await undone(beside, { shows: (blocks, puts) => (puts === 1 ? neighbour(blocks, later) : blocks) }, /shows another occurrence of the series changed too/);
    // On a block that follows the defaults the marked alarm is the server's; that it still follows them is compared.
    const follows = [...SERIES.slice(0, SERIES.indexOf('BEGIN:VALARM')), 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE',
      ...ALARM.slice(0, -1), 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE', 'END:VALARM', 'END:VEVENT'];
    const on = (edit: (line: string) => string) => makeServer(record([follows]), THURSDAYS, { shows: (blocks, puts) => (puts === 1 ? blocks.map(b => b.map(edit)) : blocks) })
      .client.updateCalendarEvent(UID, fields);
    assert.equal((await accepted(on(later))).unconfirmed, undefined);
    await assert.rejects(() => on(l => l.replace(/(ALERTS;VALUE=BOOLEAN):TRUE/, '$1:FALSE')), /does not show the change on it/);
  });

  it('confirms nothing by an expansion that holds the occurrence twice', async () => {
    const other = (blocks: string[][]) => blocks.map(b => b.map(l => l.replace('SUMMARY:New', 'SUMMARY:Planning')));
    for (const second of [other, (blocks: string[][]) => blocks]) {
      const { client, dav } = makeServer(data, THURSDAYS, { shows: (blocks, puts) => (puts === 0 ? blocks : [...second(blocks), ...blocks]) });
      assert.match((await accepted(client.updateCalendarEvent(UID, fields))).unconfirmed?.failure ?? '', /^Not confirmed: .* the answer holds one occurrence more than once, so/);
      assert.equal(putCount(dav), 1);
    }
  });

  describe('a write whose answer was an error or was lost', () => {
    for (const status of [503, 'lost'] as const) {
      it(`${status}: is a success where the series then reads as asked`, async () => {
        const { client, dav } = makeServer(data, THURSDAYS, { statuses: [status], storesFailed: true });
        const result = await client.updateCalendarEvent(UID, beside).catch((err: Error) => assert.fail(err.message));
        assert.equal(result.unconfirmed, undefined);
        assert.equal(result.start?.time, '2027-02-04T11:00:00');
        assert.equal(putCount(dav), 1);
      });
      it(`${status}: fails where the series then reads as it did`, async () => {
        for (const change of [fields, beside, { occurrence: FOURTH, reminders: [], replaceReminders: true }]) {
          const { client, dav, windows } = makeServer(data, THURSDAYS, { statuses: [status] });
          await assert.rejects(() => client.updateCalendarEvent(UID, change), (err: Error) => {
            carriesRecord(err, data);
            assert.match(err.message, status === 'lost' ? /socket hang up/ : /^Failed to change one occurrence: server returned 503/);
            assert.match(err.message, /\. The series read as unchanged just afterwards, but the write may still land: check it with list_calendar_events before trying again\.$/);
            return true;
          });
          assert.equal(putCount(dav), 1);
          assert.equal(windows.length, change === beside ? 4 : 2, 'the series was read again');
        }
      });
      it(`${status}: is not confirmed otherwise, and nothing is undone`, async () => {
        const cases: Array<[ServerOptions, RegExp]> = [
          [{ stores: wrongTitle, storesFailed: true }, /the calendar server does not show the change on it/],
          [{ other: stored => stored.replace('SUMMARY:Planning', 'SUMMARY:Theirs') }, /the calendar server does not show the change on it/],
          [{ answers: () => { throw new Error('offline'); } }, /the read that would confirm it failed/],
          [{ answers: () => [{ url: EVENT_URL }] }, /the answer holds the series without any event data/],
        ];
        for (const [options, why] of cases) {
          const { client, dav } = makeServer(data, THURSDAYS, { statuses: [status], ...options });
          const { unconfirmed } = await client.updateCalendarEvent(UID, fields).catch((err: Error) => assert.fail(err.message));
          assert.match(unconfirmed!.failure, /^Not confirmed: the write that changes occurrence "2027-01-28T09:00:00" of "Planning" gave an error \(/);
          assert.match(unconfirmed!.failure, why);
          assert.equal(unconfirmed!.previousICalendar, `${data}\r\n`);
          assert.equal(putCount(dav), 1);
        }
      });
    }
  });

  it('reports a check that could not be made, and undoes nothing', async () => {
    const failures: Array<[ServerOptions['answers'], RegExp]> = [
      [() => { throw new Error('offline'); }, /but the read that would confirm it failed, so/],
      [() => [{ url: EVENT_URL }], /but the answer holds the series without any event data, so/],
    ];
    for (const [answers, why] of failures) {
      const { client, dav } = makeServer(data, THURSDAYS, { answers });
      const result = await client.updateCalendarEvent(UID, fields);
      assert.match(result.unconfirmed!.failure, /^Not confirmed: the change to occurrence "2027-01-28T09:00:00" of "Planning" was written/);
      assert.match(result.unconfirmed!.failure, why);
      assert.equal(putCount(dav), 1);
      const [text, extra] = updateCalendarEventContent(result, ' NOTE');
      assert.equal(text.text, `${result.unconfirmed!.failure} Event ID: "${UID}" NOTE`);
      assert.deepEqual(JSON.parse(extra.text), { previousICalendar: `${data}\r\n` });
    }
  });

  // A request sent twice on its way can be stored the first time and refused the second.
  describe('a write the server refused', () => {
    const both = record([SERIES, vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270128T140000`, 'DURATION:PT1H', 'SUMMARY:Dentist', 'DESCRIPTION:only copy', 'SEQUENCE:3')]);
    for (const status of [400, 403, 404, 409, 412, 429]) {
      for (const [which, occurrence] of [['an edited one', FOURTH], ['an unedited one', '2027-02-04T09:00:00']]) {
        const retitled = { occurrence, title: 'New' };
        it(`a ${status} to ${which}, stored all the same: a success without the record, and a retry has nothing to write`, async () => {
          const { client, dav } = makeServer(both, THURSDAYS, { statuses: [status], storesFailed: true });
          const result = await accepted(client.updateCalendarEvent(UID, retitled));
          assert.equal(result.unconfirmed, undefined);
          assert.equal(updateCalendarEventContent(result, '').length, 1, 'a success carries no record');
          assert.deepEqual((await client.updateCalendarEvent(UID, retitled)).unchanged, { of: 'occurrence' });
          assert.equal(putCount(dav), 1);
        });

        it(`a ${status} to ${which}, not stored: the refusal, with the record`, async () => {
          const { client, dav } = makeServer(both, THURSDAYS, { statuses: [status] });
          await assert.rejects(() => client.updateCalendarEvent(UID, retitled), (err: Error) => {
            carriesRecord(err, both);
            assert.match(err.message, new RegExp(`^Failed to change one occurrence: server returned ${status}.*\\. Nothing was changed: the series read as unchanged just afterwards\\.$`));
            return true;
          });
          assert.equal(putCount(dav), 1);
        });

        it(`a ${status} to ${which}, with something else stored: not confirmed, with the record`, async () => {
          const { client, dav } = makeServer(both, THURSDAYS, { statuses: [status], storesFailed: true, stores: wrongTitle });
          const { unconfirmed } = await accepted(client.updateCalendarEvent(UID, retitled));
          assert.match(unconfirmed?.failure ?? '', new RegExp(`^Not confirmed: the write that changes .* gave an error \\(.*${status}.*\\), and after it the calendar server does not show the change on it, so whether the change is stored is unknown; `));
          assert.equal(unconfirmed?.previousICalendar, `${both}\r\n`);
          assert.equal(putCount(dav), 1, 'what is stored may not be this call\'s write');
        });
      }
    }
  });

  it('plans an edited occurrence under its own title and current start', async () => {
    const edited = (start: string, summary: string) => vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, start, 'DURATION:PT1H', summary);
    const plan = async (start: string, summary: string) =>
      (await makeServer(record([SERIES, edited(start, summary)]), THURSDAYS).client.planCalendarUpdate(UID, { occurrence: FOURTH, location: 'x' })).occurrence;
    assert.deepEqual(await plan('DTSTART;TZID=Asia/Tokyo:20270129T140000', 'SUMMARY:Offsite\\, long'), { on: FOURTH, title: 'Offsite, long', now: '2027-01-29T16:00:00' });
    assert.deepEqual(await plan('DTSTART;VALUE=DATE:20270128', 'X-EXAMPLE:1'), { on: FOURTH, title: '', now: '2027-01-28' });
  });

  it('plans a write for the approval preview, and sends none', async () => {
    const { client, dav } = makeServer(data, THURSDAYS);
    const plan = await client.planCalendarUpdate(UID, { occurrence: '2027-01-27T22:00:00Z', reminders: [], replaceReminders: true });
    assert.equal(putCount(dav), 0);
    assert.deepEqual(plan.occurrence, { on: FOURTH, title: 'Planning' });
    assert.equal(plan.notify, false);
    assert.deepEqual(plan.guests, []);
    assert.equal(plan.reminders?.removed.length, 1);
  });
});

describe('get_calendar_event occurrence', () => {
  const read = async (stored: string, starts: string[], occurrence?: unknown) =>
    (await makeServer(stored, starts).client.getCalendarEventById(UID, occurrence)).event;
  const cannot = (stored: string, starts: string[], occurrence: unknown, pattern: RegExp) =>
    assert.rejects(() => read(stored, starts, occurrence), (err: unknown) => {
      assert.ok(err instanceof InvalidInputError, `${err}`);
      assert.match(err.message, pattern);
      assert.doesNotMatch(err.message, /Nothing was/);
      return true;
    });

  const readOne = async (...args: Parameters<typeof read>) => accepted(read(...args));

  it('gives an unedited occurrence the series\' content at its own times', async () => {
    const event = await readOne(record([SERIES]), THURSDAYS, FOURTH);
    assert.deepEqual(event, {
      id: UID, url: EVENT_URL, title: 'Planning', description: undefined, start: FOURTH, end: '2027-01-28T10:00:00', location: undefined,
      transparency: 'busy', isRecurring: true, reminders: [{ amount: 15, unit: 'minutes', when: 'before', action: 'display' }],
    });
  });

  it('gives an edited occurrence its own content, wherever it has been moved', async () => {
    const edited = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, 'DTSTART;TZID=Asia/Tokyo:20270315T140000', 'DURATION:PT2H', 'SUMMARY:Offsite', 'TRANSP:TRANSPARENT');
    const event = await readOne(record([SERIES, edited]), THURSDAYS, FOURTH);
    assert.equal(event.title, 'Offsite');
    assert.equal(event.start, '2027-03-15T16:00:00');
    assert.equal(event.end, '2027-03-15T18:00:00');
    assert.equal(event.transparency, 'free');
    assert.equal(event.reminders, undefined);
    assert.equal(event.recurrenceId, undefined);
    assert.equal(event.isRecurring, true);
  });

  it('leaves a bare id as it was, and reads null as one', async () => {
    for (const occurrence of [undefined, null]) {
      const event = await readOne(record([SERIES]), THURSDAYS, occurrence);
      assert.equal(event.start, '2027-01-07T09:00:00');
      assert.deepEqual(event.recurrenceRule, { frequency: 'weekly' });
    }
  });

  it('reads one with guests, and one the rule puts at another time of day', async () => {
    const meeting = [...SERIES.slice(0, -1), 'ORGANIZER:mailto:boss@example.com', 'ATTENDEE:mailto:guest@example.com', 'END:VEVENT'];
    const event = await readOne(record([meeting]), THURSDAYS, '2027-02-04T09:00:00');
    assert.equal(event.organizer?.email, 'boss@example.com');
    assert.equal(event.participants?.length, 1);
    assert.equal((await readOne(record([SERIES]), [...THURSDAYS, '20270128T150000'], '2027-01-28T15:00:00')).end, '2027-01-28T16:00:00');
    // The second 02:30 on 4 April has no clock of its own in Sydney.
    const second = await readOne(record([SERIES]), [...THURSDAYS, '20270403T163000Z'], '2027-04-04T02:30:00+10:00');
    assert.deepEqual([second.start, second.end], ['2027-04-04T02:30:00+10:00', '2027-04-04T03:30:00']);
  });

  it('refuses an occurrence that is not there, and an event that does not repeat', async () => {
    await cannot(record([SERIES]), THURSDAYS, '2027-01-21T09:00:00', /is not a current occurrence of "Planning"/);
    await cannot(record([SERIES]), THURSDAYS, '2027-01-29T09:00:00', /is not a current occurrence of "Planning"/);
    await cannot(record([vevent('DTSTART:20270107T090000Z', 'SUMMARY:Once')]), [], FOURTH, /"Once" is not a repeating event, so it has no occurrences to read\. Call again without occurrence\./);
  });
});

describe('one occurrence of a floating series', () => {
  // Weekly from Sunday 19 September 2027. In Sydney 2:30 on 3 October does not exist; on this series it does.
  const CAMP = vevent('DTSTART:20270919T023000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'EXDATE:20271010T023000', 'SUMMARY:Camp', 'SEQUENCE:3');
  const SUNDAYS = ['20270919', '20270926', '20271003', '20271010', '20271017'].map(d => `${d}T023000`);
  const THIRD = '2027-10-03T02:30:00';
  const edit = (...lines: string[]) => vevent('RECURRENCE-ID:20271003T023000', ...lines, 'SUMMARY:Camp', 'SEQUENCE:3');
  const camp = (...edited: string[][]) => record([CAMP, ...edited], []);
  const times = (block: string[]) => block.filter(l => /^(RECURRENCE-ID|DTSTART|DTEND|DURATION)/.test(l));
  const plan = async (stored: string, fields: UpdateEventFields) => accepted(makeServer(stored, SUNDAYS).client.planCalendarUpdate(UID, fields));

  it('is stored with no zone anywhere, on its own clock', async () => {
    const titled = await change(camp(), SUNDAYS, { occurrence: THIRD, title: 'Late camp' });
    assert.deepEqual(titled.blocks, [CAMP, ['BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20261225T000000Z', 'RECURRENCE-ID:20271003T023000', 'DTSTART:20271003T023000', 'DURATION:PT1H',
      'SUMMARY:Late camp', 'SEQUENCE:3', 'END:VEVENT']]);
    const { blocks, result, stored } = await change(camp(), SUNDAYS, { occurrence: THIRD, start: '2027-10-03T02:45:00', end: '2027-10-03T04:45:00' });
    assert.deepEqual(times(blocks[1]), ['RECURRENCE-ID:20271003T023000', 'DTSTART:20271003T024500', 'DURATION:PT2H']);
    assert.ok(!stored().includes('VTIMEZONE'));
    assert.deepEqual([result.start, result.end], [{ kind: 'floating', time: '2027-10-03T02:45:00' }, { kind: 'floating', time: '2027-10-03T04:45:00' }]);
    assert.equal(result.unconfirmed, undefined);
  });

  it('keeps the end of a series stored with one', async () => {
    const ended = without(CAMP, 'DURATION', 'END:VEVENT');
    const { blocks } = await change(record([[...ended, 'DTEND:20270919T033000', 'END:VEVENT']], []), SUNDAYS, { occurrence: THIRD, title: 'New' });
    assert.deepEqual(times(blocks[1]), ['RECURRENCE-ID:20271003T023000', 'DTSTART:20271003T023000', 'DTEND:20271003T033000']);
  });

  it('is found by its clock once edited, deleted or moved, and says where it was on that clock', async () => {
    const moved = edit('DTSTART:20271005T080000', 'DURATION:PT1H');
    const { blocks } = await change(camp(moved), SUNDAYS, { occurrence: THIRD, start: '2027-10-05T09:00:00', timeZone: 'floating' });
    assert.equal(blocks.length, 2);
    assert.deepEqual(times(blocks[1]), ['RECURRENCE-ID:20271003T023000', 'DTSTART:20271005T090000', 'DURATION:PT1H']);
    assert.deepEqual((await plan(camp(moved), { occurrence: THIRD, title: 'x' })).occurrence, { on: THIRD, title: 'Camp', now: '2027-10-05T08:00:00' });
    await refuses(camp(), SUNDAYS, { occurrence: '2027-10-10T02:30:00', title: 'x' }, /is not a current occurrence of "Camp"/);
    assert.equal((await change(camp(), SUNDAYS, { occurrence: THIRD, start: '2027-09-26T02:30:00' })).result.sharesStart, true);
  });

  it('shown back its own times, changes nothing', async () => {
    const { client, dav } = makeServer(camp(), SUNDAYS);
    const same = await accepted(client.updateCalendarEvent(UID, { occurrence: THIRD, start: THIRD, end: '2027-10-03T03:30:00' }));
    assert.deepEqual(same.unchanged, { of: 'occurrence' });
    assert.equal(putCount(dav), 0);
  });

  it('is read on its own clock, marked floating', async () => {
    for (const [stored, start, end] of [[camp(), THIRD, '2027-10-03T03:30:00'], [camp(edit('DTSTART:20271005T080000', 'DTEND:20271005T100000')), '2027-10-05T08:00:00', '2027-10-05T10:00:00']]) {
      const { event } = await accepted(makeServer(stored, SUNDAYS).client.getCalendarEventById(UID, THIRD));
      assert.deepEqual([event.start, event.end, event.floating, event.native], [start, end, true, undefined]);
    }
  });

  it('goes to all-day and back to a time with no zone', async () => {
    const { blocks } = await change(camp(), SUNDAYS, { occurrence: THIRD, start: '2027-10-03', end: '2027-10-04' });
    assert.deepEqual(times(blocks[1]), ['RECURRENCE-ID:20271003T023000', 'DTSTART;VALUE=DATE:20271003', 'DURATION:P1D']);
    const back = await change(camp(edit('DTSTART;VALUE=DATE:20271003', 'DURATION:P1D')), SUNDAYS, { occurrence: THIRD, start: '2027-10-03T09:00:00', end: '2027-10-03T10:00:00' });
    assert.deepEqual(times(back.blocks[1]), ['RECURRENCE-ID:20271003T023000', 'DTSTART:20271003T090000', 'DURATION:PT1H']);
  });

  it('refuses a name, a time or a zone that would place it, unless it was edited to a start in a zone', async () => {
    await refuses(camp(), SUNDAYS, { occurrence: '2027-10-03T02:30:00Z', title: 'x' }, /does not name an occurrence of "Camp": the times of this series have no time zone, so pass its clock as the row shows it, with no Z or offset\./);
    const both = { occurrence: THIRD, start: '2027-10-03T09:00:00', end: '2027-10-03T10:00:00' };
    for (const start of ['2027-10-03T09:00:00Z', '2027-10-03T09:00:00+10:00']) {
      await refuses(camp(), SUNDAYS, { occurrence: THIRD, start }, /^A start with Z or an offset cannot be passed for this occurrence: the times of its series have no time zone\. Pass start and end with neither\. Nothing was changed\.$/);
    }
    await refuses(camp(), SUNDAYS, { occurrence: THIRD, end: '2027-10-03T09:00:00Z' }, /^An end with Z or an offset cannot/);
    const zone = /^timeZone cannot be passed for this occurrence: the times of its series have no time zone\. Pass start and end with no Z or offset and no timeZone; to give every occurrence a time zone, pass both and timeZone with series: true in place of occurrence\. Nothing was changed\.$/;
    await refuses(camp(), SUNDAYS, { ...both, timeZone: SYDNEY }, zone);
    await refuses(camp(), SUNDAYS, { occurrence: THIRD, start: both.start, timeZone: 'Asia/Tokyo' }, zone);
    await refuses(camp(edit('DTSTART;VALUE=DATE:20271003', 'DURATION:P1D')), SUNDAYS, { ...both, timeZone: SYDNEY }, zone);
    const zoned = record([CAMP, edit(`DTSTART;TZID=${SYDNEY}:20271005T080000`, 'DURATION:PT1H')]);
    for (const start of ['2027-10-05T09:00:00', '2027-10-04T22:00:00Z']) {
      const { blocks } = await change(zoned, SUNDAYS, { occurrence: THIRD, start });
      assert.ok(blocks[1].includes(`DTSTART;TZID=${SYDNEY}:20271005T090000`), blocks[1].join('\n'));
    }
    assert.equal((await plan(zoned, { occurrence: THIRD, title: 'x' })).occurrence?.now, '2027-10-05T08:00:00');
  });
});

describe('an edited occurrence of an all-day series stored as a clock with no zone', () => {
  const alarm = (trigger: string) => ['BEGIN:VALARM', 'UID:alarm-1', `TRIGGER;RELATED=START:${trigger}`, 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
  const times = (block: string[]) => block.filter(l => /^(DTSTART|DTEND|DURATION|SHOW-WITHOUT-TIME|RECURRENCE-ID)/.test(l));
  const triggers = (block: string[]) => block.filter(l => l.startsWith('TRIGGER')).map(valueOf);
  const DAYS = ['20270201', '20270208', '20270215', '20270222'];
  const EIGHTH = '2027-02-08';
  const CAMP = vevent('DTSTART;VALUE=DATE:20270201', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Camp', 'TRANSP:TRANSPARENT', 'SEQUENCE:3');
  // 13:30 read as UTC is on the ninth in Sydney, so a date taken from the instant would be wrong.
  const CLOCK = 'DTSTART:20270208T133000';
  const MARK = 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE';
  const edited = (length = 'DURATION:P1D', start = CLOCK, ...more: string[]) =>
    vevent('RECURRENCE-ID;VALUE=DATE:20270208', start, length, MARK, 'SUMMARY:Stocktake', 'TRANSP:TRANSPARENT', 'SEQUENCE:3', ...more);
  const stored = (block = edited(), series = CAMP) => record([series, block], []);
  const read = async (data: string, starts = DAYS, occurrence = EIGHTH) =>
    (await accepted(makeServer(data, starts).client.getCalendarEventById(UID, occurrence))).event;
  const update = async (block: string[], fields: UpdateEventFields) => {
    const { blocks, result } = await change(stored(block), DAYS, { occurrence: EIGHTH, ...fields });
    assert.equal(result.unconfirmed, undefined);
    return { block: blocks[1], result };
  };

  /** What the listing makes of the server's expansion of `data` and of the stored record. */
  async function listed(data: string, starts: string[], day: string, options?: ServerOptions) {
    const { client, dav } = makeServer(data, starts, options);
    (dav as any).calendarMultiGet = mock.fn(async ({ objectUrls }: { objectUrls: string[] }) => objectUrls.map(href => ({ href, props: { getetag: '"v0"', calendarData: data } })));
    return (await client.getCalendarEvents(undefined, 50, day, day)).events;
  }

  it('is listed as all-day on the date of that clock, and on no other', async () => {
    const [row, ...others] = await listed(stored(), DAYS, EIGHTH);
    assert.deepEqual(others, []);
    assert.deepEqual([row.title, row.start, row.end, row.recurrenceId, row.floating, row.native], ['Stocktake', EIGHTH, '2027-02-09', EIGHTH, undefined, undefined]);
    assert.deepEqual(await listed(stored(), DAYS, '2027-02-09'), []);
  });

  it('is read as all-day, a length in hours being its one day and one in days those days', async () => {
    for (const [length, end] of [['DURATION:P1D', '2027-02-09'], ['DURATION:PT2H', '2027-02-09'], ['DURATION:PT26H', '2027-02-09'], ['DURATION:PT48H', '2027-02-09'], ['DURATION:P2D', '2027-02-10'], ['DURATION:P1W', '2027-02-15'], ['DTEND:20270210T133000', '2027-02-10']]) {
      const event = await read(stored(edited(length)));
      assert.deepEqual([event.title, event.start, event.end, event.floating, event.isRecurring], ['Stocktake', EIGHTH, end, undefined, true], length);
      assert.equal((await listed(stored(edited(length)), DAYS, EIGHTH))[0].end, end, length);
    }
    const { scheduling } = await makeServer(stored(edited('DURATION:PT2H')), DAYS).client.getCalendarEventById(UID, EIGHTH);
    assert.equal(scheduling.endMs, Date.parse('2027-02-08T13:00:00Z'), 'it ends with its day in Sydney');
  });

  it('is read at its clock where the series is timed, the mark is missing or false, or the clock has a zone', async () => {
    for (const block of [without(edited(), 'SHOW'), edited().map(l => l.replace('BOOLEAN:TRUE', 'BOOLEAN:FALSE'))]) {
      const event = await read(stored(block));
      assert.deepEqual([event.start, event.floating], ['2027-02-08T13:30:00', true]);
      assert.equal((await listed(stored(block), DAYS, EIGHTH))[0].floating, true);
    }
    const zoned = edited('DURATION:P1D', `DTSTART;TZID=${SYDNEY}:20270208T133000`);
    assert.equal((await read(stored(zoned))).start, '2027-02-08T13:30:00');
    assert.equal((await listed(stored(zoned), DAYS, EIGHTH))[0].start, '2027-02-08T13:30:00');
    const timed = [`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, 'DTSTART:20270128T133000', 'DURATION:P1D', MARK];
    const event = await read(record([SERIES, vevent(...timed)]), THURSDAYS, FOURTH);
    assert.deepEqual([event.start, event.floating], ['2027-01-28T13:30:00', true]);
    const [row] = (await listed(record([SERIES, vevent(...timed)]), THURSDAYS, '2027-01-28')).filter(r => r.recurrenceId === FOURTH);
    assert.deepEqual([row.start, row.floating], ['2027-01-28T13:30:00', true]);
  });

  it('a date named in a series that is itself timed is listed as before', async () => {
    const floating = vevent('DTSTART:20270201T133000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Camp');
    // Such a name comes back as the date it is stored as.
    const shows = (blocks: string[][]) => blocks.map(b => b.map(l => l.replace('RECURRENCE-ID:20270208T000000Z', 'RECURRENCE-ID;VALUE=DATE:20270208')));
    const [row] = await listed(record([floating, edited()], []), ['20270201T133000'], EIGHTH, { shows });
    assert.equal(row.recurrenceId, EIGHTH);
    assert.deepEqual([row.start, row.floating], ['2027-02-08T13:30:00', true]);
  });

  it('takes times in a time zone, or that name a moment, though its own clock has no zone', async () => {
    const brisbane = await update(edited(), { start: '2027-02-08T09:00:00', end: '2027-02-08T10:00:00', timeZone: 'Australia/Brisbane' });
    assert.deepEqual(times(brisbane.block), ['RECURRENCE-ID;VALUE=DATE:20270208', 'DTSTART;TZID=Australia/Brisbane:20270208T090000', 'DURATION:PT1H']);
    const moment = await update(edited(), { start: '2027-02-07T23:00:00Z', end: '2027-02-08T00:00:00Z' });
    assert.deepEqual(times(moment.block), ['RECURRENCE-ID;VALUE=DATE:20270208', `DTSTART;TZID=${SYDNEY}:20270208T100000`, 'DURATION:PT1H']);
  });

  it('a change with no dates leaves its start, its length and its mark as stored', async () => {
    const { block } = await update(edited(), { title: 'Count', location: 'Shed', transparency: 'busy' });
    assert.deepEqual(times(block), times(edited()));
    assert.ok(['SUMMARY:Count', 'LOCATION:Shed', 'TRANSP:OPAQUE', 'SEQUENCE:4'].every(l => block.includes(l)), block.join('\n'));
  });

  it('the dates a read shows, passed back, change nothing', async () => {
    const dates: UpdateEventFields[] = [{ start: EIGHTH, end: '2027-02-09' }, { start: EIGHTH }, { end: '2027-02-09' }];
    for (const length of ['DURATION:P1D', 'DURATION:PT2H']) {
      for (const shown of dates) {
        const { client, dav } = makeServer(stored(edited(length)), DAYS);
        const call = { occurrence: EIGHTH, ...shown };
        assert.deepEqual((await client.planCalendarUpdate(UID, call)).unchanged, { of: 'occurrence' }, JSON.stringify([length, shown]));
        assert.deepEqual((await client.updateCalendarEvent(UID, call)).unchanged, { of: 'occurrence' });
        assert.equal(putCount(dav), 0);
        const { block } = await update(edited(length), { title: 'Count', ...shown });
        assert.deepEqual(times(block), times(edited(length)));
      }
    }
  });

  it('new dates replace the start and the length, and take the mark away', async () => {
    const as = (start: string, days: string) => ['RECURRENCE-ID;VALUE=DATE:20270208', `DTSTART;VALUE=DATE:${start}`, `DURATION:${days}`];
    const cases: Array<[string, UpdateEventFields, string[]]> = [
      ['DURATION:P1D', { start: '2027-02-10', end: '2027-02-13' }, as('20270210', 'P3D')],
      ['DURATION:P1D', { start: '2027-02-10' }, as('20270210', 'P1D')],
      ['DURATION:PT2H', { start: '2027-02-10' }, as('20270210', 'P1D')],
      ['DURATION:P2D', { start: '2027-02-10' }, as('20270210', 'P2D')],
      ['DURATION:PT2H', { end: '2027-02-11' }, as('20270208', 'P3D')],
    ];
    for (const [length, fields, expected] of cases) {
      const { block } = await update(edited(length), fields);
      assert.deepEqual(times(block), expected, JSON.stringify([length, fields]));
      assert.ok(block.includes('SEQUENCE:4'));
    }
    const { block, result } = await update(edited(), { start: '2027-02-10' });
    assert.equal(result.start?.time, '2027-02-10');
    assert.equal(block.filter(l => l.startsWith('DTSTART')).length, 1);
  });

  it('can be given a time, with both start and end, and not with one', async () => {
    const { block } = await update(edited('DURATION:P1D', CLOCK, ...alarm('-PT1H')), { start: '2027-02-08T15:00:00', end: '2027-02-08T16:00:00' });
    assert.deepEqual(times(block), ['RECURRENCE-ID;VALUE=DATE:20270208', `DTSTART;TZID=${SYDNEY}:20270208T150000`, 'DURATION:PT1H']);
    assert.deepEqual(triggers(block), ['-PT1H'], 'a reminder stays as long before the start');
    await refuses(stored(), DAYS, { occurrence: EIGHTH, start: '2027-02-08T15:00:00' }, /^start "2027-02-08T15:00:00" is a time and the event is all-day, so its length cannot be kept\. Pass end as well\. Nothing was changed\.$/);
  });

  it('its reminders are given in the all-day form, on the clock they go off at', async () => {
    const withAlarm = edited('DURATION:P1D', CLOCK, ...alarm('-PT1H'));
    const atHalfPastTwelve = { daysBefore: 0, at: '12:30', action: 'display' };
    assert.deepEqual((await read(stored(withAlarm))).reminders, [atHalfPastTwelve]);
    const added = await update(withAlarm, { reminders: [atHalfPastTwelve, { daysBefore: 1, at: '09:00' }] as any });
    assert.deepEqual(triggers(added.block), ['-PT1H', '-PT28H30M']);
    assert.ok(added.block.includes('SEQUENCE:3'), 'reminders alone raise nothing');
    assert.deepEqual((await read(stored(added.block))).reminders?.map(r => [r.daysBefore, r.at]), [[0, '12:30'], [1, '09:00']]);
    await refuses(stored(withAlarm), DAYS, { occurrence: EIGHTH, reminders: [{ amount: 1, unit: 'hours' }] }, /this event is all-day: give /);
  });

  it('its reminders keep their day and clock when new dates replace that start', async () => {
    const own = edited('DURATION:P1D', CLOCK, ...alarm('-PT1H'));
    const { block } = await update(own, { start: '2027-02-10' });
    assert.deepEqual(triggers(block), ['PT12H30M']);
    const both = await update(own, { start: '2027-02-10', reminders: [{ daysBefore: 0, at: '12:30' }, { daysBefore: 1, at: '09:00' }] as any });
    assert.deepEqual(triggers(both.block), ['PT12H30M', '-PT15H']);
    // One the server supplies from the calendar's defaults is the server's own to place.
    const byDefault = edited('DURATION:P1D', CLOCK, 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE', ...alarm('-PT1H').flatMap((l, i) => (i ? [l] : [l, 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE'])));
    assert.deepEqual(triggers((await update(byDefault, { start: '2027-02-10' })).block), ['-PT1H']);
  });

  it('a reminder this server cannot write keeps its day and clock too, and is no reason to undo the change', async () => {
    const custom = (...lines: string[]) => ['BEGIN:VALARM', 'UID:alarm-2', ...lines, 'DESCRIPTION:Reminder', 'END:VALARM'];
    // From 12:30, the clock stored.
    const cases: Array<[string, string[], string[]]> = [
      ['an email to someone else', custom('ACTION:EMAIL', 'TRIGGER:-PT3H30M', 'SUMMARY:s', 'ATTENDEE:mailto:other@example.com'), ['TRIGGER:PT9H']],
      ['a sound', custom('ACTION:AUDIO', 'TRIGGER:-PT30M'), ['TRIGGER:PT12H']],
      ['one that repeats', custom('ACTION:DISPLAY', 'TRIGGER:-PT30M', 'REPEAT:2', 'DURATION:PT5M'), ['TRIGGER:PT12H']],
      ['two at one offset', [...custom('ACTION:DISPLAY', 'TRIGGER:-PT30M', 'X-ODD:1'), ...custom('ACTION:DISPLAY', 'TRIGGER:-PT30M', 'X-ODD:1')], ['TRIGGER:PT12H', 'TRIGGER:PT12H']],
      ['one the day after', custom('ACTION:DISPLAY', 'TRIGGER:PT12H'), ['TRIGGER:PT24H30M']],
      ['one with a parameter of its own', custom('ACTION:DISPLAY', 'TRIGGER;X-ODD=1:-PT30M'), ['TRIGGER;X-ODD=1:PT12H']],
      ['one with part of a minute', custom('ACTION:DISPLAY', 'TRIGGER:-PT90S'), ['TRIGGER:PT12H28M30S']],
      ['one that reaches a whole day', custom('ACTION:DISPLAY', 'TRIGGER:PT11H30M'), ['TRIGGER:P1D']],
      ['one from the end', custom('ACTION:DISPLAY', 'TRIGGER;RELATED=END:-PT30M'), ['TRIGGER;RELATED=END:-PT30M']],
      ['one from the end, in quotes', custom('ACTION:DISPLAY', 'TRIGGER;RELATED="END":-PT30M'), ['TRIGGER;RELATED="END":-PT30M']],
      ['one at a moment of its own', custom('ACTION:DISPLAY', 'TRIGGER;VALUE=DATE-TIME:20270207T220000Z'), ['TRIGGER;VALUE=DATE-TIME:20270207T220000Z']],
    ];
    for (const [name, lines, expected] of cases) {
      const { block } = await update(edited('DURATION:P1D', 'DTSTART:20270208T123000', ...lines), { end: '2027-02-10' });
      assert.deepEqual(block.filter(l => l.startsWith('TRIGGER')), expected, name);
      assert.ok(block.includes('DURATION:P2D'), name);
    }
  });

  it('new dates are kept where the server\'s expansion does not say the reminders are the calendar\'s defaults', async () => {
    const FLAG = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE';
    const own = alarm('-PT1H').map(l => l.replace('alarm-1', 'alarm-2'));
    const block = edited('DURATION:P1D', CLOCK, FLAG, ...alarm('-PT2H').flatMap((l, i) => (i ? [l] : [l, 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE'])), ...own);
    const shows = (blocks: string[][]) => blocks.map(b => without(b, 'X-JMAP-USEDEFAULTALERTS'));
    const { blocks } = await change(stored(block), DAYS, { occurrence: EIGHTH, start: '2027-02-10' }, { shows });
    assert.deepEqual(triggers(blocks[1]), ['-PT2H', 'PT12H30M']);
  });

  it('new dates are kept where its mark for the default reminders is stored twice, the first of them the one that counts', async () => {
    const shows = (blocks: string[][]) => blocks.map(b => without(b, 'X-JMAP-USEDEFAULTALERTS'));
    for (const values of [['TRUE', 'FALSE'], ['FALSE', 'TRUE']]) {
      const block = edited('DURATION:P1D', CLOCK, ...values.map(value => `X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:${value}`));
      const { result, blocks } = await change(stored(block), DAYS, { occurrence: EIGHTH, start: '2027-02-10' }, { shows });
      assert.equal(result.unconfirmed, undefined);
      assert.equal(property(blocks[1], 'DTSTART'), 'DTSTART;VALUE=DATE:20270210', values.join());
    }
  });

  it('new dates that gave an error and were not stored read as unchanged, whether or not the expansion says so of the defaults', async () => {
    const shows = (blocks: string[][]) => blocks.map(b => without(b, 'X-JMAP-USEDEFAULTALERTS'));
    for (const value of ['TRUE', 'FALSE']) {
      const { client } = makeServer(stored(edited('DURATION:P1D', CLOCK, `X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:${value}`)), DAYS, { shows, statuses: [500] });
      const { unconfirmed } = await client.updateCalendarEvent(UID, { occurrence: EIGHTH, start: '2027-02-10' }).catch((err: Error) => ({ unconfirmed: { failure: err.message } }));
      assert.match(unconfirmed?.failure ?? '', /The series read as unchanged just afterwards, but the write may still land/, value);
    }
  });

  it('is planned with its date, and is no obstacle to a change of another occurrence', async () => {
    const moved = edited('DURATION:P1D', 'DTSTART:20270210T133000');
    const { client } = makeServer(stored(moved), DAYS);
    assert.deepEqual((await client.planCalendarUpdate(UID, { occurrence: EIGHTH, title: 'Count' })).occurrence, { on: EIGHTH, title: 'Stocktake', now: '2027-02-10' });
    // On the day that one is on, at midnight, where the server shows both; at the same moment they share a start.
    const other = await change(stored(moved), DAYS, { occurrence: '2027-02-15', start: '2027-02-10' });
    assert.deepEqual([other.result.unconfirmed, other.result.sharesStart], [undefined, undefined]);
    const both = await change(stored(edited('DURATION:PT2H', 'DTSTART:20270210T000000')), DAYS, { occurrence: '2027-02-15', start: '2027-02-10' });
    assert.deepEqual([both.result.unconfirmed, both.result.sharesStart], [undefined, true]);
  });
});

describe('two occurrences at one start', () => {
  const title = 'New';
  const at = (rid: string, start: string, ...more: string[]) => vevent(`RECURRENCE-ID;TZID=${SYDNEY}:${rid}T090000`, `DTSTART;TZID=${SYDNEY}:${start}`, 'DURATION:PT1H', ...more);
  const OVER = at('20270204', '20270128T090000', 'SUMMARY:Moved');
  const FIFTH = '2027-02-04T09:00:00';
  /** Every row of a listing of January to March, as [the occurrence, its start, its end, its title]; the first occurrence has no recurrenceId. */
  async function rows(data: string, starts: string[], options?: ServerOptions, days = ['2027-01-01', '2027-03-01'], expanded = data) {
    const { client, dav } = makeServer(expanded, starts, options);
    (dav as any).calendarMultiGet = mock.fn(async ({ objectUrls }: { objectUrls: string[] }) => objectUrls.map(href => ({ href, props: { getetag: '"v0"', calendarData: data } })));
    const { events } = await accepted(client.getCalendarEvents(undefined, 50, days[0], days[1]));
    assert.ok(events.every(e => e.isRecurring));
    return events.map(e => [e.recurrenceId ?? 'first', e.start, e.end, e.title]);
  }
  const both = [[FOURTH, FOURTH, '2027-01-28T10:00:00', 'Planning'], [FIFTH, FOURTH, '2027-01-28T10:00:00', 'Moved']];
  const at28 = (listed: unknown[][]) => listed.filter(([, start]) => start === FOURTH).sort();

  it('are both listed, the one the server leaves out from the rule or from its own block', async () => {
    const plain = await rows(record([SERIES]), THURSDAYS);
    const listed = await rows(record([SERIES, OVER]), THURSDAYS);
    assert.equal(listed.length, plain.length, 'none is lost, and none is there twice');
    assert.deepEqual(at28(listed), both);
    const edited = at('20270128', '20270202T150000', 'SUMMARY:Early');
    for (const pair of [[edited, at('20270204', '20270202T150000', 'SUMMARY:Late')], [at('20270204', '20270202T150000', 'SUMMARY:Late'), edited]]) {
      const two = await rows(record([SERIES, ...pair]), THURSDAYS);
      assert.equal(two.length, plain.length);
      assert.deepEqual(two.filter(([, start]) => start === '2027-02-02T15:00:00').map(row => row[3]).sort(), ['Early', 'Late']);
    }
    // The first occurrence has no name in a listing, hidden or not.
    assert.deepEqual((await rows(record([SERIES, at('20270204', '20270107T090000', 'SUMMARY:Moved')]), THURSDAYS)).slice(0, 2).sort(),
      [[FIFTH, '2027-01-07T09:00:00', '2027-01-07T10:00:00', 'Moved'], ['first', '2027-01-07T09:00:00', '2027-01-07T10:00:00', 'Planning']]);
    // A server that lists both itself has neither added to.
    const own = expand(record([SERIES]), THURSDAYS, 0, Infinity).find(b => b.includes('RECURRENCE-ID:20270127T220000Z'))!;
    assert.deepEqual(at28(await rows(record([SERIES, OVER]), THURSDAYS, { shows: blocks => [...blocks, own] })), both);
    // A deleted occurrence is not one, and a window that holds neither lists neither.
    assert.equal((await rows(record([SERIES, at('20270204', '20270121T090000')]), THURSDAYS)).filter(([, start]) => start === '2027-01-21T09:00:00').length, 1);
    assert.deepEqual(await rows(record([SERIES, OVER]), THURSDAYS, undefined, ['2027-02-11', '2027-02-11']), [['2027-02-11T09:00:00', '2027-02-11T09:00:00', '2027-02-11T10:00:00', 'Planning']]);
  });

  it('are listed on an all-day and a floating series, and where one is a day and the other a time', async () => {
    const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
    const days = ['20270104', '20270111', '20270118'];
    const allDay = vevent(day('DTSTART', days[0]), 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;COUNT=3', 'SUMMARY:Stocktake');
    assert.deepEqual((await rows(record([allDay, vevent(day('RECURRENCE-ID', days[1]), day('DTSTART', days[2]), 'DURATION:P2D', 'SUMMARY:Moved')], []), days)).sort(), [
      ['2027-01-11', '2027-01-18', '2027-01-20', 'Moved'], ['2027-01-18', '2027-01-18', '2027-01-19', 'Stocktake'], ['first', '2027-01-04', '2027-01-05', 'Stocktake']]);
    // 11:00 in Sydney is midnight UTC, where the server has a day start.
    assert.deepEqual((await rows(record([allDay, vevent(day('RECURRENCE-ID', days[1]), `DTSTART;TZID=${SYDNEY}:20270118T110000`, 'DURATION:PT1H', 'SUMMARY:Moved')]), days)).sort(), [
      ['2027-01-11', '2027-01-18T11:00:00', '2027-01-18T12:00:00', 'Moved'], ['2027-01-18', '2027-01-18', '2027-01-19', 'Stocktake'], ['first', '2027-01-04', '2027-01-05', 'Stocktake']]);
    const clocks = days.map(d => `${d}T080000`);
    const floating = vevent(`DTSTART:${clocks[0]}`, 'DTEND:20270104T093000', 'RRULE:FREQ=WEEKLY;COUNT=3', 'SUMMARY:Camp');
    assert.deepEqual((await rows(record([floating, vevent(`RECURRENCE-ID:${clocks[1]}`, `DTSTART:${clocks[2]}`, 'DURATION:PT1H', 'SUMMARY:Moved')], []), clocks)).slice(1).sort(), [
      ['2027-01-11T08:00:00', '2027-01-18T08:00:00', '2027-01-18T09:00:00', 'Moved'], ['2027-01-18T08:00:00', '2027-01-18T08:00:00', '2027-01-18T09:30:00', 'Camp']]);
    // A clock with no zone in an all-day series, hidden by one stored after it at that time in UTC.
    const marked = vevent(day('RECURRENCE-ID', days[1]), 'DTSTART:20270113T123000', 'DURATION:PT2H', 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE', 'SUMMARY:Kept');
    const over = vevent(day('RECURRENCE-ID', days[2]), 'DTSTART:20270113T123000Z', 'DURATION:PT1H', 'SUMMARY:Moved');
    assert.deepEqual((await rows(record([allDay, marked, over], []), days)).slice(1).sort(), [['2027-01-11', '2027-01-13', '2027-01-14', 'Kept'], ['2027-01-18', '2027-01-13T23:30:00', '2027-01-14T00:30:00', 'Moved']]);
  });

  it('is told apart where one was moved to the start another left, which the server lists by the order they are stored in', async () => {
    const [left, took] = [at('20270128', '20270202T150000', 'SUMMARY:Left'), at('20270204', '20270128T090000', 'SUMMARY:Took')];
    for (const blocks of [[left, took], [took, left]]) assert.equal(at28(await rows(record([SERIES, ...blocks]), THURSDAYS)).map(r => r[3]).join(), 'Took');
  });

  it('every occurrence is listed once, wherever two edited ones start and in whichever order they are stored', async () => {
    const series = SERIES.filter(l => !l.startsWith('EXDATE'));
    const names = ['20270114', '20270121', '20270128'];
    const starts = [...names.map(day => `${day}T090000`), '20270119T150000'];
    const iso = (clock: string) => clock.replace(/^(\d{4})(\d{2})(\d{2})T(\d{2})(\d{2})(\d{2})$/, '$1-$2-$3T$4:$5:$6');
    for (const [a, b] of names.flatMap(x => names.filter(y => y !== x).map(y => [x, y]))) {
      for (const [startA, startB] of starts.flatMap(x => starts.map(y => [x, y]))) {
        const listed = await rows(record([series, at(a, startA), at(b, startB)]), THURSDAYS, undefined, ['2027-01-08', '2027-02-03']);
        const wanted = names.map(day => [iso(`${day}T090000`), iso(day === a ? startA : day === b ? startB : `${day}T090000`)]);
        assert.deepEqual(listed.map(row => row.slice(0, 2)).sort(), wanted.sort(), `${a} at ${startA}, ${b} at ${startB}`);
      }
    }
  });

  it('count towards the most occurrences a listing takes of one series, in the window it is for', async () => {
    // Daily for longer than that, each edited to one start: the server lists one of them.
    const days = Array.from({ length: CALENDAR_MAX_OCCURRENCES_PER_SERIES + 1 }, (_, i) => new Date(Date.UTC(2010, 0, 1 + i)).toISOString().slice(0, 10).replace(/-/g, ''));
    const daily = SERIES.filter(l => !l.startsWith('EXDATE')).map(l => (l.startsWith('RRULE') ? 'RRULE:FREQ=DAILY' : l.startsWith('DTSTART') ? `DTSTART;TZID=${SYDNEY}:20100101T090000` : l));
    const crowded = record([daily, ...days.map(day => at(day, '20270202T150000'))]);
    await assert.rejects(() => rows(crowded, ['20270218T090000'], undefined, ['2027-02-02', '2027-02-02']).catch((err: Error) => { throw new Error(err.message); }), /expands to \d+ occurrences in the range searched for this window/);
    assert.equal((await rows(crowded, ['20270218T090000'], undefined, ['2027-02-18', '2027-02-18'])).length, 1);
  });

  it('are listed without reading the whole record again for every row', async () => {
    const days = Array.from({ length: 2500 }, (_, i) => new Date(Date.UTC(2010, 0, 1 + i)).toISOString().slice(0, 10).replace(/-/g, ''));
    const daily = SERIES.filter(l => !l.startsWith('EXDATE')).map(l => (l.startsWith('RRULE') ? 'RRULE:FREQ=DAILY' : l.startsWith('DTSTART') ? `DTSTART;TZID=${SYDNEY}:20100101T090000` : l));
    const { client, dav } = makeServer(record([daily, ...days.map(day => at(day, '20270202T150000'))]), []);
    (dav as any).calendarMultiGet = mock.fn(async ({ objectUrls }: { objectUrls: string[] }) => objectUrls.map(href => ({ href, props: { getetag: '"v0"', calendarData: record([daily, ...days.map(day => at(day, '20270202T150000'))]) } })));
    const began = performance.now();
    assert.equal((await accepted(client.getCalendarEvents(undefined, 1, '2027-02-02', '2027-02-02'))).total, days.length);
    // About a second; a read of every block for every row takes most of a minute.
    assert.ok(performance.now() - began < 15_000);
  });

  it('a record this server cannot place every block of is still listed', async () => {
    const day = 'VALUE=DATE:20270128';
    const odd: Record<string, string[][]> = {
      'no start': [OVER, vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270211T090000`, 'DURATION:PT1H')],
      'a start in an unknown zone': [OVER, vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270211T090000`, 'DTSTART;TZID=Nowhere/Land:20270128T090000')],
      'a name in an unknown zone': [OVER, vevent('RECURRENCE-ID;TZID=Nowhere/Land:20270211T090000', `DTSTART;TZID=${SYDNEY}:20270128T090000`)],
      'a name that is a day': [OVER, vevent(`RECURRENCE-ID;${day}`, `DTSTART;${day}`)],
      'a start that is no date': [OVER, vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270211T090000`, 'DTSTART:soon')],
      'a name that is no date': [OVER, vevent('RECURRENCE-ID:soon', `DTSTART;TZID=${SYDNEY}:20270128T090000`)],
      'an empty name': [OVER, vevent('RECURRENCE-ID:', `DTSTART;TZID=${SYDNEY}:20270128T090000`)],
      'two copies': [OVER, OVER],
      'an end that is no date': [OVER, vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270211T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, 'DTEND:soon')],
    };
    // Expanded from the plain series, since what the server makes of such a block is not what is tested.
    const from = record([SERIES, OVER]);
    for (const [name, blocks] of Object.entries(odd)) {
      const listed = await rows(record([SERIES, ...blocks]), THURSDAYS, undefined, undefined, from);
      assert.ok(listed.some(([of, start]) => of === FIFTH && start === FOURTH), name);
    }
    const allDay = vevent('DTSTART;VALUE=DATE:20270104', 'RRULE:FREQ=WEEKLY;COUNT=3', 'SUMMARY:Stocktake');
    const timedName = vevent('RECURRENCE-ID:20270111T000000Z', 'DTSTART;VALUE=DATE:20270118');
    assert.equal((await rows(record([allDay, timedName], []), ['20270104', '20270111'], undefined, undefined, record([allDay], []))).length >= 2, true);
    for (const rule of ['FREQ=NEVER', 'FREQ=SECONDLY', '', 'FREQ=DAILY;UNTIL=x', 'FREQ=DAILY;INTERVAL=0', 'FREQ=DAILY;COUNT=-1']) {
      const strange = SERIES.map(l => (l.startsWith('RRULE') ? `RRULE:${rule}` : l));
      assert.ok((await rows(record([strange, OVER]), THURSDAYS, undefined, undefined, from)).length > 0, rule);
    }
  });

  it('a series with a date this server cannot read, or place in four-digit years, is listed as the server gives it', async () => {
    const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
    const daily = (start: string) => vevent(start, 'DURATION:P1D', 'RRULE:FREQ=DAILY;COUNT=9', 'SUMMARY:Camp');
    const edited = vevent(day('RECURRENCE-ID', '20270107'), day('DTSTART', '20270108'), 'DURATION:P1D', 'SUMMARY:Moved');
    const days = ['20270105', '20270106', '20270107', '20270108', '20270109'];
    const listed = await rows(record([daily(day('DTSTART', '20270105T000000')), edited], []), days, undefined, undefined, record([daily(day('DTSTART', '20270105')), edited], []));
    assert.deepEqual(listed.map(row => row[1]), ['2027-01-05', '2027-01-06', '2027-01-08', '2027-01-09']);

    const newYork = (name: string, clock: string) => `${name};TZID=America/New_York:${clock}`;
    const weekly = vevent(newYork('DTSTART', '20271108T000000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Night');
    const late = vevent(newYork('RECURRENCE-ID', '99991231T235959'), newYork('DTSTART', '20271227T000000'), 'DURATION:PT1H', 'SUMMARY:Late');
    const moved = vevent(newYork('RECURRENCE-ID', '20271115T000000'), 'DTSTART:20271227T050000Z', 'DURATION:PT1H', 'SUMMARY:Moved');
    const mondays = ['20271108', '20271115', '20271122', '20271129'].map(d => `${d}T000000`);
    assert.ok((await rows(record([weekly, late, moved], []), mondays, undefined, ['2027-11-01', '2027-11-30'])).length > 0);
    assert.equal((await accepted(makeServer(record([weekly, late, moved], []), mondays).client.getCalendarEventById(UID, '2027-11-22T05:00:00Z'))).event.title, 'Night');
  });

  it('no stored form of a start, a name, an exclusion, a length or a rule fails a listing', async () => {
    const forms = ['', ':', ':soon', ':20270128', ':20270128T090000', ':20270128T090000Z', ':20271332T996199Z', ':00000000T000000', ':99991231T235959Z', ';VALUE=DATE:', ';VALUE=DATE:20270128', ';VALUE=DATE:20270128T000000', ';VALUE=DATE:99991231', ';VALUE=DATE:20271399',
      `;TZID=${SYDNEY}:20270128T090000`, `;TZID=${SYDNEY}:20270128`, ';TZID=America/New_York:99991231T235959', `;TZID=${SYDNEY}:00010101T000000`, ';TZID=Nowhere/Land:20270128T090000', ';TZID=:20270128T090000', ';TZID="Australia/Sydney:20270128T090000'];
    const lengths = ['DURATION:soon', 'DURATION:-P1D', 'DURATION:P99999999999D', 'DURATION:P9999999999999999999W', 'DTEND:soon', 'DTEND;VALUE=DATE:20270129', 'DTEND:99991231T235959Z', 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE'];
    const rules = ['RRULE:', 'RRULE:FREQ=WEEKLY;UNTIL=99991231T235959Z', 'RRULE:FREQ=WEEKLY;UNTIL=00000000', 'RRULE:FREQ=WEEKLY;COUNT=99999999999', 'RRULE:FREQ=YEARLY;INTERVAL=9999'];
    const plain = record([SERIES]);
    const allDay = vevent('DTSTART;VALUE=DATE:20270107', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning');
    for (const series of [SERIES, allDay]) {
      const put = (name: string, line: string) => series.map(l => (l.startsWith(name) ? line : l));
      const records = [
        ...forms.flatMap(form => [put('DTSTART', `DTSTART${form}`), [...series.slice(0, -1), `EXDATE${form}`, 'END:VEVENT']]).map(changed => [changed, OVER]),
        ...lengths.map(line => [put('DURATION', line), OVER]), ...rules.map(line => [put('RRULE', line), OVER]),
        ...forms.flatMap(form => forms.map(other => [series, OVER, vevent(`RECURRENCE-ID${form}`, `DTSTART${other}`, 'DURATION:PT1H')])),
        ...forms.flatMap(form => lengths.map(line => [series, OVER, vevent(`RECURRENCE-ID${form}`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, line)])),
      ];
      for (const blocks of records) {
        const listed = await rows(record(blocks), THURSDAYS, undefined, undefined, plain).catch((err: Error) => err.message);
        // One named on the series' clock takes the place of the series' own, wherever it starts itself.
        const least = blocks.some(block => block.some(line => /^RECURRENCE-ID(;TZID=)?:20270128T090000$/.test(line))) ? 5 : 6;
        assert.ok(Array.isArray(listed) && listed.length >= least, `${listed}\n${blocks.flat().join('\n')}`);
      }
    }
  });

  it('are both read by the starts the series gave them', async () => {
    const { client } = makeServer(record([SERIES, OVER]), THURSDAYS);
    for (const [occurrence, wanted] of [[FOURTH, 'Planning'], [FIFTH, 'Moved']]) {
      const { event } = await accepted(client.getCalendarEventById(UID, occurrence));
      assert.deepEqual([event.title, event.start, event.end], [wanted, FOURTH, '2027-01-28T10:00:00']);
    }
    // Deleted, it is not one that is hidden.
    await assert.rejects(() => makeServer(record([SERIES, at('20270204', '20270121T090000')]), THURSDAYS).client.getCalendarEventById(UID, '2027-01-21T09:00:00'), /is not a current occurrence/);
  });

  it('is how one occurrence can be left, with no exclusion, and the result and the plan say so', async () => {
    const { blocks, result, stored } = await change(record([SERIES]), THURSDAYS, { occurrence: FIFTH, start: FOURTH });
    assert.deepEqual(blocks[0].filter(l => l.startsWith('EXDATE')), SERIES.filter(l => l.startsWith('EXDATE')));
    assert.deepEqual(blocks[1].filter(l => /^(RECURRENCE-ID|DTSTART|DURATION)/.test(l)), [`RECURRENCE-ID;TZID=${SYDNEY}:20270204T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, 'DURATION:PT1H']);
    assert.deepEqual([result.sharesStart, result.unconfirmed], [true, undefined]);
    assert.match(updateCalendarEventContent(result, '')[0].text, / Another occurrence of the series starts at that time too\./);
    assert.equal(at28(await rows(stored(), THURSDAYS)).length, 2);
    const planned = await makeServer(record([SERIES]), THURSDAYS).client.planCalendarUpdate(UID, { occurrence: FIFTH, start: FOURTH });
    assert.equal(planned.occurrence?.sharesStart, true);
    // Its own start is no other's.
    assert.equal((await change(record([SERIES]), THURSDAYS, { occurrence: FOURTH, start: FOURTH, end: '2027-01-28T12:00:00' })).result.sharesStart, undefined);
  });

  it('can each be changed, and moved apart again', async () => {
    const over = record([SERIES, OVER]);
    for (const occurrence of [FOURTH, FIFTH]) {
      const { result, stored } = await change(over, THURSDAYS, { occurrence, title });
      assert.equal(result.unconfirmed, undefined, occurrence);
      assert.deepEqual(at28(await rows(stored(), THURSDAYS)).find(([name]) => name === occurrence)?.[3], title);
    }
    for (const occurrence of [FOURTH, FIFTH]) {
      const { result, stored } = await change(over, THURSDAYS, { occurrence, start: '2027-02-02T15:00:00' });
      assert.deepEqual([result.unconfirmed, result.sharesStart], [undefined, undefined], occurrence);
      const listed = await rows(stored(), THURSDAYS);
      assert.equal(at28(listed).length, 1);
      assert.equal(listed.find(([name]) => name === occurrence)?.[1], '2027-02-02T15:00:00');
    }
  });

  it('a block that takes a start another left is stored after that other', async () => {
    const [took, left] = [at('20270204', '20270202T150000', 'SUMMARY:Took'), at('20270128', '20270129T100000', 'SUMMARY:Left')];
    const { blocks, result } = await change(record([SERIES, took, left]), THURSDAYS, { occurrence: FIFTH, start: FOURTH });
    assert.deepEqual(blocks.slice(1).map(b => b.find(l => l.startsWith('SUMMARY'))), ['SUMMARY:Left', 'SUMMARY:Took']);
    assert.deepEqual([result.unconfirmed, result.sharesStart], [undefined, undefined]);
    // One far from the change that the new order brings into the server's listing is no other change.
    const far = await change(record([SERIES, at('20270225', '20270218T090000'), at('20270218', '20270219T150000')]), THURSDAYS, { occurrence: FOURTH, start: '2027-01-28T11:00:00' });
    assert.equal(far.result.unconfirmed, undefined);
  });

  /** How many of the starts edited occurrences have are left with nothing by blocks stored in this order, each as [the start it stands for, its own]. */
  const leftEmpty = (edits: string[][]) => {
    const held = new Map<string, boolean>();
    for (const [name, start] of edits) {
      if (name !== start) held.set(name, false);
      held.set(start, true);
    }
    return new Set(edits.map(([, start]) => start).filter(start => !held.get(start))).size;
  };
  const orders = <T>(list: T[]): T[][] => (list.length < 2 ? [list] : list.flatMap((first, i) => orders(list.filter((_, at) => at !== i)).map(rest => [first, ...rest])));
  const fewest = (edits: string[][]) => Math.min(...orders(edits).map(leftEmpty));
  const editsOf = (blocks: string[][]) => blocks.slice(1).map(b => ['RECURRENCE-ID', 'DTSTART'].map(name => valueOf(property(b, name)!)));

  it('are stored in the order the server lists the most of, wherever two or three edited ones start, and a move is refused only where none lists all', async () => {
    const series = vevent('DTSTART;VALUE=DATE:20270107', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Stocktake', 'SEQUENCE:3');
    const four = ['20270114', '20270121', '20270128', '20270204'];
    const days = THURSDAYS.map(d => d.slice(0, 8));
    const edit = (name: string, start: string) => vevent(`RECURRENCE-ID;VALUE=DATE:${name}`, `DTSTART;VALUE=DATE:${start}`, 'DURATION:P1D', 'SEQUENCE:3');
    const iso = (d: string) => `${d.slice(0, 4)}-${d.slice(4, 6)}-${d.slice(6)}`;
    const wrong: string[] = [];
    let [stored, refused] = [0, 0];
    // Which two of the four are edited makes no difference to where they are listed.
    for (const [a, b] of [four.slice(0, 2), four.slice(0, 2).reverse()]) {
      for (const [startA, startB] of four.flatMap(x => four.map(y => [x, y]))) {
        const was = [[a, startA], [b, startB]];
        for (const [name, to] of four.flatMap(x => four.map(y => [x, y]))) {
          const { client, dav } = makeServer(record([series, edit(a, startA), edit(b, startB)], []), days);
          const refusal = await client.updateCalendarEvent(UID, { occurrence: iso(name), start: iso(to) }).then(result => result.unconfirmed?.failure, (err: Error) => err.message);
          const is = [...was.filter(([n]) => n !== name), [name, to]];
          const says = `${was.join(' ')}, then ${name} to ${to}: ${refusal ?? 'stored'}`;
          if (refusal !== undefined) {
            refused += 1;
            if (!/taken each other's starts/.test(refusal) || fewest(is) === 0) wrong.push(says);
          } else if (putCount(dav) === 1) {
            stored += 1;
            const edits = editsOf(eventBlocks(putObject(dav).calendarObject.data as string));
            if (leftEmpty(edits) > fewest(is) || leftEmpty(edits) > fewest(was)) wrong.push(`${says} as ${edits.join(' ')}`);
          }
        }
      }
    }
    assert.deepEqual(wrong, []);
    assert.ok(stored > 300 && refused > 20, `${stored} stored, ${refused} refused`);
    // One that took a start two others share leaves its own to one of them.
    const pair = [at('20270128', '20270121T090000'), at('20270204', '20270121T090000')];
    const { blocks } = await change(record([SERIES.filter(l => !l.startsWith('EXDATE')), ...pair]), THURSDAYS, { occurrence: '2027-01-21T09:00:00', start: FOURTH });
    assert.deepEqual(editsOf(blocks).map(([name]) => name), ['20270128T090000', '20270121T090000', '20270204T090000']);
  });

  it('may not be left with nothing listed at one of them, as where two took each other\'s starts', async () => {
    const one = record([SERIES, at('20270128', '20270204T090000', 'SUMMARY:A')]);
    await refuses(one, THURSDAYS, { occurrence: FIFTH, start: FOURTH },
      /cannot be moved to start at "2027-01-28T09:00:00": it and another edited occurrence would then have taken each other's starts, and the calendar server would not list both\. Nothing was changed\. Move the other one to another start first\.$/);
    // Stored so elsewhere, a change to another occurrence is still made, and each reads.
    const swapped = record([SERIES, at('20270128', '20270204T090000', 'SUMMARY:A'), at('20270204', '20270128T090000', 'SUMMARY:B')]);
    assert.equal((await change(swapped, THURSDAYS, { occurrence: '2027-02-11T09:00:00', start: '2027-02-12T09:00:00' })).result.unconfirmed, undefined);
    for (const [occurrence, wanted] of [[FOURTH, 'A'], [FIFTH, 'B']]) {
      assert.equal((await accepted(makeServer(swapped, THURSDAYS).client.getCalendarEventById(UID, occurrence))).event.title, wanted);
    }
    // And one of the two can be moved out of it.
    assert.equal((await change(swapped, THURSDAYS, { occurrence: FIFTH, start: '2027-02-02T15:00:00' })).result.unconfirmed, undefined);
  });

  it('a write that stores the hidden one otherwise than asked is undone, and one that cannot be read again is not confirmed', async () => {
    const over = record([SERIES, OVER]);
    const { client } = makeServer(over, THURSDAYS, { stores: written => written.replace('SUMMARY:New', 'SUMMARY:Other') });
    await assert.rejects(() => client.updateCalendarEvent(UID, { occurrence: FOURTH, title: 'New' }), /Nothing was changed: .* after the write the calendar server does not show the change on it/);
    const offline = makeServer(over, THURSDAYS, { reread: 'fails' });
    assert.match((await accepted(offline.client.updateCalendarEvent(UID, { occurrence: FOURTH, title: 'New' }))).unconfirmed?.failure ?? '', /^Not confirmed: /);
  });

  it('a write whose block is gone from the record is not confirmed where the series has a line of its location in its description', async () => {
    const texts = ['DESCRIPTION:Agenda', 'LOCATION:Room 2\\nLevel 3'];
    const series = [...SERIES.slice(0, -1), ...SHIFTED, 'END:VEVENT'];
    const mine = at('20270128', '20270128T090000', 'SUMMARY:Mine', 'TRANSP:OPAQUE', 'SEQUENCE:3', ...texts, ...ALARM);
    // Two others at one start, so that the check reads the record.
    const over = at('20270211', '20270204T090000', 'SUMMARY:Moved', 'SEQUENCE:3');
    const { client } = makeServer(record([series, mine, over]), THURSDAYS, {
      stores: () => record([series, over]),
      // The listing still has the block.
      shows: (blocks, puts) => (puts === 0 ? blocks : blocks.map(b => (property(b, 'RECURRENCE-ID') === 'RECURRENCE-ID:20270127T220000Z'
        ? b.map(l => (l.startsWith('LOCATION:') ? texts[1] : l === SHIFTED[0] ? texts[0] : l)) : b))),
    });
    const { unconfirmed } = await accepted(client.updateCalendarEvent(UID, { occurrence: FOURTH, title: 'Planning' }));
    assert.match(unconfirmed?.failure ?? 'taken as done', /the record read back does not hold that occurrence as an edited one/);
  });

  it('a write after which the server shows one more at the old start than the rule gives there is undone', async () => {
    const early = record([SERIES, at('20270204', '20270202T150000')]);
    const extra = ['BEGIN:VEVENT', 'DTSTART:20270202T040000Z', 'DTEND:20270202T050000Z', 'RECURRENCE-ID:20270202T040000Z', 'SUMMARY:Planning', 'END:VEVENT'];
    const { client } = makeServer(early, THURSDAYS, { shows: (blocks, puts) => (puts === 1 ? [...blocks, extra] : blocks) });
    await assert.rejects(() => client.updateCalendarEvent(UID, { occurrence: FIFTH, start: '2027-02-03T15:00:00' }), /^SeriesWriteError: Nothing was changed: .* after the write the calendar server shows another occurrence of the series changed too/);
  });

  it('are refused where two edited copies stand for one occurrence', async () => {
    await refuses(record([SERIES, OVER, OVER]), THURSDAYS, { occurrence: FIFTH, title }, /it stores more than one edited copy of that occurrence/);
  });
});

describe('one occurrence at a time daylight saving skips', () => {
  // Sundays at 02:30. Sydney goes from 02:00 to 03:00 on 3 October 2027, so that one falls at 03:30.
  const NIGHTLY = vevent(`DTSTART;TZID=${SYDNEY}:20270926T023000`, 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Backup', 'TRANSP:OPAQUE', 'SEQUENCE:3');
  const SUNDAYS = ['20270926', '20271003', '20271010', '20271017'].map(d => `${d}T023000`);
  const FALLS = '2027-10-03T03:30:00';
  const NAMED = [`RECURRENCE-ID;TZID=${SYDNEY}:20271003T023000`, `DTSTART;TZID=${SYDNEY}:20271003T023000`, 'DURATION:PT1H'];
  const times = (block: string[]) => block.filter(l => /^(DTSTART|DTEND|DURATION|RECURRENCE-ID)/.test(l));
  const said = (result: Parameters<typeof updateCalendarEventContent>[0]) => updateCalendarEventContent(result, '')[0].text;

  it('is found by the time the listing shows, and stored by the series\' own clock', async () => {
    const { blocks, result } = await change(record([NIGHTLY]), SUNDAYS, { occurrence: FALLS, title: 'Backup, full' });
    assert.equal(result.unconfirmed, undefined);
    assert.deepEqual(times(blocks[1]), NAMED);
    const { event } = await accepted(makeServer(record([NIGHTLY]), SUNDAYS).client.getCalendarEventById(UID, FALLS));
    assert.deepEqual([event.start, event.end], [FALLS, '2027-10-03T04:30:00']);
    // Its own instant finds it too; the clock the zone skips names nothing.
    await change(record([NIGHTLY]), SUNDAYS, { occurrence: '2027-10-02T16:30:00Z', title: 'x' });
    await refuses(record([NIGHTLY]), SUNDAYS, { occurrence: '2027-10-03T02:30:00', title: 'x' }, /that clock does not exist in the configured time zone/);
    // The plan names it as the listing does.
    assert.deepEqual((await makeServer(record([NIGHTLY]), SUNDAYS).client.planCalendarUpdate(UID, { occurrence: FALLS, title: 'x' })).occurrence, { on: FALLS, title: 'Backup' });
  });

  it('is found again once it is edited, and passing back what is shown changes nothing', async () => {
    const edited = vevent(...NAMED, 'SUMMARY:Backup, full', 'TRANSP:OPAQUE', 'SEQUENCE:3');
    const { blocks } = await change(record([NIGHTLY, edited]), SUNDAYS, { occurrence: FALLS, location: 'Rack 2' });
    assert.equal(blocks.length, 2);
    assert.deepEqual(times(blocks[1]), NAMED);
    for (const start of [FALLS, '2027-10-03T02:30:00']) {
      const { client, dav } = makeServer(record([NIGHTLY]), SUNDAYS);
      assert.deepEqual((await accepted(client.updateCalendarEvent(UID, { occurrence: FALLS, start }))).unchanged, { of: 'occurrence' }, start);
      assert.equal(putCount(dav), 0);
    }
    const longer = await change(record([NIGHTLY]), SUNDAYS, { occurrence: FALLS, start: FALLS, end: '2027-10-03T05:30:00' });
    assert.deepEqual(times(longer.blocks[1]), [...NAMED.slice(0, 2), 'DURATION:PT2H']);
  });

  it('one stored with an end not after when it falls takes the start a read shows as no change, and no other', async () => {
    const edited = vevent(...NAMED.slice(0, 2), `DTEND;TZID=${SYDNEY}:20271003T033000`, 'SUMMARY:Backup, full', 'TRANSP:OPAQUE', 'SEQUENCE:3');
    const { blocks } = await change(record([NIGHTLY, edited]), SUNDAYS, { occurrence: FALLS, start: FALLS, title: 'k' });
    assert.deepEqual(times(blocks[1]), [...NAMED.slice(0, 2), `DTEND;TZID=${SYDNEY}:20271003T033000`]);
    assert.ok(blocks[1].includes('SUMMARY:k'));
    await refuses(record([NIGHTLY, edited]), SUNDAYS, { occurrence: FALLS, start: '2027-10-03T09:00:00' }, /^The stored end "2027-10-03T03:30:00" cannot be kept: /);
  });

  it('is deleted by the series\' own clock, and the result says where it falls and what was written', async () => {
    const { client, dav } = makeServer(record([NIGHTLY]), SUNDAYS);
    const { occurrence } = await accepted(client.deleteCalendarEvent(UID, FALLS));
    assert.ok((putObject(dav).calendarObject.data as string).includes(`EXDATE;TZID=${SYDNEY}:20271003T023000`));
    assert.equal(occurrence?.failure, undefined);
    assert.deepEqual([occurrence?.excluded, occurrence?.writtenAs], [FALLS, '2027-10-03T02:30:00']);
    // Said of no other occurrence.
    assert.equal((await makeServer(record([NIGHTLY]), SUNDAYS).client.deleteCalendarEvent(UID, '2027-10-10T02:30:00')).occurrence?.writtenAs, undefined);
  });

  {
    for (const [zone, clock, starts, shown] of [
      ['Australia/Lord_Howe', '021500', ['20270926', '20271003'], '2027-10-02T15:45:00Z'],
      ['America/Santiago', '003000', ['20270829', '20270905'], '2027-09-05T04:30:00Z'],
      // Nuuk skips 23:00 to midnight on 27 March 2027.
      ['America/Nuuk', '233000', ['20270320', '20270327'], '2027-03-28T01:30:00Z'],
    ] as Array<[string, string, string[], string]>) {
      const series = vevent(`DTSTART;TZID=${zone}:${starts[0]}T${clock}`, 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Backup', 'SEQUENCE:3');
      it(`is found where the clocks of ${zone} skip it`, async () => {
        const { blocks } = await change(record([series], []), starts.map(d => `${d}T${clock}`), { occurrence: shown, title: 'x' });
        assert.deepEqual(times(blocks[1]).slice(0, 2), [`RECURRENCE-ID;TZID=${zone}:${starts[1]}T${clock}`, `DTSTART;TZID=${zone}:${starts[1]}T${clock}`]);
      });
    }
  }

  it('one that is really at another time of day is still not changed', async () => {
    const odd = [...SUNDAYS, '20271010T033000'];
    await refuses(record([NIGHTLY]), odd, { occurrence: '2027-10-10T03:30:00', title: 'x' }, /is not at the series' own start time of day/);
  });

  it('a delete is refused, with nothing written, where two occurrences fall at that time', async () => {
    const twice = vevent(`DTSTART;TZID=${SYDNEY}:20271001T023000`, 'DURATION:PT1H', 'RRULE:FREQ=DAILY;COUNT=12;BYHOUR=2,3', 'SUMMARY:Backup', 'SEQUENCE:3');
    const starts = ['01', '02', '03', '04'].flatMap(d => [`202710${d}T023000`, `202710${d}T033000`]);
    // The stub holds one occurrence at an instant, so the second at 03:30 is added here.
    const shows = (blocks: string[][]) => blocks.flatMap(b => (b.includes('DTSTART:20271002T163000Z') ? [b, b] : [b]));
    const { client, dav } = makeServer(record([twice]), starts, { shows });
    await assert.rejects(() => client.deleteCalendarEvent(UID, FALLS),
      { name: 'InvalidInputError', message: 'The calendar server\'s expansion of "Backup" around occurrence "2027-10-03T03:30:00" cannot be used: the answer holds one occurrence more than once. Nothing was deleted.' });
    assert.equal(putCount(dav), 0);
    await client.deleteCalendarEvent(UID, '2027-10-04T02:30:00');
    assert.equal(putCount(dav), 1);
  });

  it('a delete is not refused because two others fall at one time near it', async () => {
    const series = vevent(`DTSTART;TZID=${SYDNEY}:20271001T123000`, 'DURATION:PT30M', 'RRULE:FREQ=DAILY;COUNT=24;BYHOUR=2,3,12', 'SUMMARY:Backup', 'SEQUENCE:3');
    const starts = ['20271001T123000', ...['02', '03', '04'].flatMap(d => ['02', '03', '12'].map(h => `202710${d}T${h}3000`))];
    const shows = (blocks: string[][]) => blocks.flatMap(b => (b.includes('DTSTART:20271002T163000Z') ? [b, b] : [b]));
    const { client, dav } = makeServer(record([series]), starts, { shows });
    const { occurrence } = await accepted(client.deleteCalendarEvent(UID, '2027-10-03T12:30:00'));
    assert.equal(occurrence?.failure, undefined);
    assert.ok((putObject(dav).calendarObject.data as string).includes(`EXDATE;TZID=${SYDNEY}:20271003T123000`));
  });

  it('a new start there is stored as given, and shown where it falls', async () => {
    const { blocks, result } = await change(record([SERIES]), THURSDAYS, { occurrence: FOURTH, start: '2027-10-03T02:30:00' });
    assert.equal(result.unconfirmed, undefined);
    assert.deepEqual(times(blocks[1]), [`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20271003T023000`, 'DURATION:PT1H']);
    assert.match(said(result), /Start 2027-10-03T03:30:00 \(written in zone "Australia\/Sydney" as 2027-10-03T02:30:00\)\./);
    const { client } = makeServer(record([SERIES]), THURSDAYS);
    assert.deepEqual((await client.planCalendarUpdate(UID, { occurrence: FOURTH, start: '2027-10-03T02:30:00' })).skippedStart,
      { falls: FALLS, clock: '2027-10-03T02:30:00', zone: SYDNEY });
    assert.equal((await client.planCalendarUpdate(UID, { occurrence: FOURTH, start: FALLS })).skippedStart, undefined);
    assert.equal((await makeServer(record([NIGHTLY]), SUNDAYS).client.planCalendarUpdate(UID, { occurrence: FALLS, title: 'x' })).skippedStart, undefined, 'the call gives no start');
  });

  it('its end is judged by when it really falls', async () => {
    const start = '2027-10-03T02:30:00';
    const { blocks } = await change(record([SERIES]), THURSDAYS, { occurrence: FOURTH, start, end: '2027-10-03T04:30:00' });
    assert.ok(blocks[1].includes('DURATION:PT1H'));
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH, start, end: FALLS }, /^end must be later than start.*so it falls at 2027-10-03T03:30:00 there/);
  });

  it('a new start skipped in one zone and stored in another is refused, and the zone to give it in is named', async () => {
    const tokyo = vevent('DTSTART;TZID=Asia/Tokyo:20270107T090000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3');
    const occurrence = '2027-01-28T09:00:00+09:00';
    await refuses(record([tokyo], []), THURSDAYS, { occurrence, start: '2027-10-03T02:30:00' },
      /^An occurrence of a repeating event cannot start at "2027-10-03T02:30:00": daylight saving skips that time that day in time zone "Australia\/Sydney", and the start is stored in time zone "Asia\/Tokyo"\. Give the times passed on that zone's clock, with timeZone: "Asia\/Tokyo"\.$/);
    const asked = await change(record([tokyo], []), THURSDAYS, { occurrence, start: '2027-10-03T01:30:00', timeZone: 'Asia/Tokyo' });
    assert.ok(asked.blocks[1].includes('DTSTART;TZID=Asia/Tokyo:20271003T013000'));
  });
});
