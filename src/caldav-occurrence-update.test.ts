// Changing and reading one occurrence of a repeating event (#146).

import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import type { DAVClient } from 'tsdav';
import { CalDAVCalendarClient, updateCalendarEventContent } from './caldav-client.js';
import type { UpdateEventFields } from './caldav-client.js';
import { InvalidInputError, resolveCalendarInstantMs } from './coerce.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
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

// ---- records ----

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
const without = (block: string[], ...starts: string[]) => block.filter(line => !starts.some(start => line.startsWith(start)));

// ---- a server that expands what is stored ----

const property = (block: string[], name: string) => block.find(line => new RegExp(`^${name}[;:]`).test(line));
const valueOf = (line: string) => line.slice(line.lastIndexOf(':') + 1);
const isDate = (value: string) => /^\d{8}$/.test(value);
const stamp = (ms: number) => new Date(ms).toISOString().replace(/[-:]|\.\d{3}/g, '');
function instant(line: string): number {
  const v = valueOf(line);
  const zone = v.endsWith('Z') ? 'UTC' : /TZID=([^:;]+)/.exec(line)?.[1] ?? 'UTC';
  const iso = `${v.slice(0, 4)}-${v.slice(4, 6)}-${v.slice(6, 8)}T${isDate(v) ? '00:00:00' : `${v.slice(9, 11)}:${v.slice(11, 13)}:${v.slice(13, 15)}`}`;
  return resolveCalendarInstantMs(iso, isDate(v) ? 'UTC' : zone);
}
const length = (block: string[]) => {
  const end = property(block, 'DTEND');
  if (end) return instant(end) - instant(property(block, 'DTSTART')!);
  const [, days, hours, seconds] = /^DURATION:P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)S)?)?$/.exec(property(block, 'DURATION')!)!;
  return ((Number(days ?? 0) * 24 + Number(hours ?? 0)) * 3600 + Number(seconds ?? 0)) * 1000;
};
function eventBlocks(data: string): string[][] {
  const lines = data.replace(/\r\n[ \t]/g, '').split('\r\n');
  const blocks: string[][] = [];
  lines.forEach((line, i) => { if (line === 'BEGIN:VEVENT') blocks.push(lines.slice(i, lines.indexOf('END:VEVENT', i) + 1)); });
  return blocks;
}

/**
 * The expansion in the form Fastmail's was measured in: UTC values, no rule, and a RECURRENCE-ID
 * on every block but an unedited first instance. `starts` are the rule's own occurrences.
 */
function expand(data: string, starts: string[], from: number, to: number): string[][] {
  const blocks = eventBlocks(data);
  const series = blocks.find(b => !property(b, 'RECURRENCE-ID'))!;
  const startLine = property(series, 'DTSTART')!;
  const params = startLine.slice(0, startLine.lastIndexOf(':')).replace('DTSTART', '');
  const day = isDate(valueOf(startLine));
  const show = (name: string, ms: number, ofDay: boolean) => (ofDay ? `${name};VALUE=DATE:${stamp(ms).slice(0, 8)}` : `${name}:${stamp(ms)}`);
  const excluded = series.filter(line => line.startsWith('EXDATE')).map(instant);
  return starts.map(value => instant(`X${params}:${value}`)).filter(ms => !excluded.includes(ms)).flatMap((ms) => {
    const own = blocks.find(b => property(b, 'RECURRENCE-ID') && instant(property(b, 'RECURRENCE-ID')!) === ms);
    const source = own ?? series;
    const start = own ? instant(property(own, 'DTSTART')!) : ms;
    if (start >= to || start + length(source) <= from) return [];
    const ownDay = isDate(valueOf(property(source, 'DTSTART')!));
    const rest = without(source, 'DTSTART', 'DTEND', 'DURATION', 'RRULE', 'EXDATE', 'RECURRENCE-ID').slice(1);
    return [['BEGIN:VEVENT', show('DTSTART', start, ownDay), show('DTEND', start + length(source), ownDay),
      ...(own || ms !== instant(startLine) ? [show('RECURRENCE-ID', ms, day)] : []), ...rest]];
  });
}

interface ServerOptions {
  /** Alters what the server has stored after the first PUT, as a server that did something else would. */
  stores?: (written: string, previous: string) => string;
  /** Replaces the answer to an expand query made after the first PUT. */
  answers?: () => Array<{ data?: string; url: string; etag?: string }>;
  /** The status of each PUT in turn; 204 where it runs out. */
  statuses?: number[];
  putEtag?: string;
  readEtag?: string | null;
  addresses?: string[];
}

function makeServer(stored: string, starts: string[], options: ServerOptions = {}) {
  let current = stored;
  let puts = 0;
  const windows: Array<{ start: string; end: string }> = [];
  const etag = () => (puts === 0 ? '"stored"' : options.readEtag === null ? undefined : options.readEtag ?? '"read-after"');
  const client = new CalDAVCalendarClient({ username: LOGIN, password: 'x' });
  const dav = makeMockDAVClient([{ displayName: 'Personal', url: CAL_URL }], {
    ...scheduleAddressStubs(options.addresses ?? [`mailto:${LOGIN}`]),
    fetchCalendarObjects: mock.fn(async (p: FetchParams) => {
      if (!p.expand) return [{ data: current, url: EVENT_URL, etag: etag() }];
      if (puts > 0 && options.answers) return options.answers();
      windows.push(p.timeRange!);
      const blocks = expand(current, starts, Date.parse(p.timeRange!.start), Date.parse(p.timeRange!.end));
      return blocks.length === 0 ? [] : [{ data: ['BEGIN:VCALENDAR', ...blocks.flat(), 'END:VCALENDAR'].join('\r\n'), url: EVENT_URL, etag: etag() }];
    }),
    updateCalendarObject: mock.fn(async (p: PutParams) => {
      const status = options.statuses?.[puts] ?? 204;
      puts += 1;
      const data = p.calendarObject.data as string;
      if (status < 300) current = puts === 1 && options.stores ? options.stores(data, current) : data;
      return { status, headers: new Headers(options.putEtag === undefined ? {} : { etag: options.putEtag }) };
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
const FOURTH = '2027-01-28T09:00:00';

describe('update_calendar_event occurrence: what is stored', () => {
  it('a title change on an untouched occurrence adds a whole block for it, and raises the number on both', async () => {
    const { blocks, dav, result, windows } = await change(record([SERIES]), THURSDAYS, { occurrence: FOURTH, title: 'Planning, long' });
    assert.deepEqual(blocks, [
      sequenced(SERIES, 4),
      ['BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:now',
        `RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, 'DURATION:PT1H',
        'SUMMARY:Planning\\, long', 'TRANSP:OPAQUE', 'SEQUENCE:4', 'LAST-MODIFIED:now', ...ALARM, 'END:VEVENT'],
    ]);
    const { calendarObject, headers } = putObject(dav);
    assert.equal(calendarObject.etag, '"stored"');
    assert.equal(calendarObject.url, EVENT_URL);
    assert.equal(headers?.['Scheduling-Enabled'], 'F');
    // A definition that does not run out is the web app's own form, and stays.
    assert.ok((calendarObject.data as string).startsWith(record([SERIES]).split('BEGIN:VEVENT')[0]));
    assert.deepEqual(result, { eventId: UID, start: undefined, end: undefined, brokenCollections: undefined });
    assert.equal(windows.length, 2, 'one read before the write and one after');
  });

  it('a time move of one occurrence changes that block\'s own start and end', async () => {
    // As create_calendar_event stores one: an end, and a definition with an end of its own.
    const series = vevent(`DTSTART;TZID=${SYDNEY}:20270107T090000`, `DTEND;TZID=${SYDNEY}:20270107T103000`, 'RRULE:FREQ=WEEKLY;COUNT=7', 'SUMMARY:Planning');
    const bounded = [...DEFINITION.slice(0, 2), 'TZUNTIL:20270218T000000Z', ...DEFINITION.slice(2)];
    const { blocks, dav, result, windows } = await change(record([series], bounded), THURSDAYS,
      { occurrence: '2027-01-27T22:00:00Z', start: '2027-05-03T11:00:00', end: '2027-05-03T12:00:00' });
    assert.deepEqual(blocks, [
      [...series.slice(0, -1), 'SEQUENCE:1', 'END:VEVENT'],
      ['BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:now',
        `RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270503T110000`, `DTEND;TZID=${SYDNEY}:20270503T120000`,
        'SUMMARY:Planning', 'LAST-MODIFIED:now', 'SEQUENCE:1', 'END:VEVENT'],
    ]);
    const definitionEnd = /TZUNTIL:(\S+)/.exec(putObject(dav).calendarObject.data as string)?.[1];
    assert.equal(definitionEnd, '20270503T020000Z', 'the definition reaches the moved occurrence');
    assert.equal(result.start?.time, '2027-05-03T11:00:00');
    assert.equal(result.end?.time, '2027-05-03T12:00:00');
    assert.equal(windows.length, 4, 'both places are read before and after');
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
      sequenced(SERIES, 6),
    ]);
  });

  it('an all-day occurrence is named and dated by date', async () => {
    for (const [length, written] of [['DURATION:P2D', 'DURATION:P2D'], ['DTEND;VALUE=DATE:20270119', 'DTEND;VALUE=DATE:20270202']]) {
      const series = vevent('DTSTART;VALUE=DATE:20270117', length, 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp', 'TRANSP:TRANSPARENT', 'SEQUENCE:0');
      const { blocks } = await change(record([series], []), ['20270117', '20270124', '20270131'], { occurrence: '2027-01-31', description: 'Bring boots' });
      assert.deepEqual(blocks, [
        sequenced(series, 1),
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
    assert.deepEqual(later.blocks.map(b => property(b, 'SEQUENCE')), ['SEQUENCE:5', 'SEQUENCE:5', 'SEQUENCE:5']);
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
    assert.equal(property(blocks[1], 'DURATION'), 'DURATION:PT7200S');
  });

  it('the number goes one above the highest on any block', async () => {
    const other = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270204T090000`, `DTSTART;TZID=${SYDNEY}:20270204T090000`, 'DURATION:PT1H', 'SEQUENCE:9');
    const { blocks } = await change(record([SERIES, other]), THURSDAYS, { occurrence: FOURTH, title: 'New' });
    assert.deepEqual(blocks.map(b => property(b, 'SEQUENCE')), ['SEQUENCE:10', 'SEQUENCE:10', 'SEQUENCE:10']);
  });

  it('clearFields and reminders reach that occurrence alone', async () => {
    const series = vevent(...without(SERIES, 'BEGIN:VEVENT', 'UID:series', 'DTSTAMP', 'END:VEVENT').map(l => (l === 'SEQUENCE:3' ? 'DESCRIPTION:Agenda' : l)));
    const { blocks, result } = await change(record([series]), THURSDAYS,
      { occurrence: FOURTH, clearFields: ['description'], reminders: [{ amount: 1, unit: 'hours' }], replaceReminders: true });
    assert.equal(property(blocks[1].slice(0, blocks[1].indexOf('BEGIN:VALARM')), 'DESCRIPTION'), undefined);
    assert.deepEqual(blocks[1].filter(l => l.startsWith('TRIGGER')), ['TRIGGER;RELATED=START:-PT1H']);
    assert.deepEqual(blocks[0], [...series.slice(0, series.indexOf('BEGIN:VALARM')), 'SEQUENCE:1', ...series.slice(series.indexOf('BEGIN:VALARM'))]);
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
    await refuses(record([SERIES]), THURSDAYS, { title }, /will not update it as a whole[\s\S]*To change one occurrence, pass occurrence: the recurrenceId/);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: null, title }, /To change one occurrence, pass occurrence/);
    const guests = inserted(`ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE:mailto:guest@example.com');
    await refuses(record([guests]), THURSDAYS, { title }, /One occurrence of it cannot be changed here either: it has guests/);
    await refuses(record([inserted(`RDATE;TZID=${SYDNEY}:20270301T090000`)]), THURSDAYS, { title }, /cannot be changed here either: it lists extra occurrence dates/);
  });

  it('a series with a guest in any block, or one someone else organises', async () => {
    const GUEST = 'ATTENDEE:mailto:guest@example.com';
    const cannot = /one occurrence of it cannot be changed here: it has guests, and an occurrence of an event with guests cannot yet be changed here\. Nothing was changed\./;
    await refuses(record([inserted(`ORGANIZER:mailto:${LOGIN}`, GUEST)]), THURSDAYS, { occurrence: FOURTH, title }, cannot);
    await refuses(record([inserted(GUEST)]), THURSDAYS, { occurrence: FOURTH, title }, cannot);
    await refuses(record([inserted('ATTENDEE;CN="unclosed:mailto:guest@example.com')]), THURSDAYS, { occurrence: FOURTH, title }, cannot);
    const other = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270204T090000`, `DTSTART;TZID=${SYDNEY}:20270204T090000`, 'DURATION:PT1H', `ORGANIZER:mailto:${LOGIN}`, GUEST);
    await refuses(record([SERIES, other]), THURSDAYS, { occurrence: FOURTH, title }, cannot);

    const invited = inserted('ORGANIZER:mailto:boss@example.com', `ATTENDEE:mailto:${LOGIN}`);
    await refuses(record([invited]), THURSDAYS, { occurrence: FOURTH, transparency: 'free' }, /cannot be changed here: someone else organises it, and this server does not change one occurrence of an invitation\. Nothing/);
    await refuses(record([inserted('ORGANIZER:urn:uuid:x')]), THURSDAYS, { occurrence: FOURTH, title }, /cannot be changed here: its organizer cannot be read\./);
    await refuses(record([SERIES, [...other.slice(0, 5), ';X=1:mailto:boss@example.com', 'END:VEVENT']]), THURSDAYS, { occurrence: FOURTH, title }, /cannot be changed here: it is stored in a malformed form\./);
  });

  it('but not a series this account organises with only itself on it, nor one with an email reminder', async () => {
    const own = inserted(`ORGANIZER:mailto:${LOGIN}`, `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${LOGIN}`);
    assert.equal((await change(record([own]), THURSDAYS, { occurrence: FOURTH, title, notify: true })).result.scheduling, undefined);
    const mailed = inserted('BEGIN:VALARM', 'ACTION:EMAIL', 'TRIGGER:-PT1H', `ATTENDEE:mailto:${LOGIN}`, 'SUMMARY:s', 'DESCRIPTION:d', 'END:VALARM');
    assert.equal((await change(record([mailed]), THURSDAYS, { occurrence: FOURTH, title })).blocks.length, 2);
  });

  it('a rule or guests for one occurrence, and a call with nothing to change on it', async () => {
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH, recurrenceRule: { frequency: 'daily' } }, /recurrenceRule cannot be passed with occurrence: a repeat rule belongs to the whole series/);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH, title, participants: [] }, /participants cannot be passed with occurrence/);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH }, /Nothing to change on that occurrence/);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH, notify: true, clearFields: [] }, /Nothing to change on that occurrence/);
  });

  it('a new start in an hour daylight saving skips, or a time in the second pass of one it repeats', async () => {
    // Sydney repeats 02:00 to 03:00 on 4 April 2027 and skips it on 3 October.
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH, start: '2027-10-03T02:30:00' },
      /An occurrence of a repeating event cannot start at "2027-10-03T02:30:00": daylight saving skips that time that day in time zone "Australia\/Sydney"/);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH, start: '2027-04-04T02:30:00+10:00', end: '2027-04-04T04:00:00+10:00' },
      /An occurrence of a repeating event cannot start or end in the hour that repeats when daylight saving ends, and start "2027-04-04T02:30:00\+10:00" falls in its second pass/);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH, start: '2027-04-04T01:00:00+11:00', end: '2027-04-04T02:30:00+10:00' },
      /and end "2027-04-04T02:30:00\+10:00" falls in its second pass/);
  });

  it('the series the one-occurrence delete refuses for what they are', async () => {
    const as = (start: string, ...lines: string[]) => vevent(start, 'DURATION:PT1H', 'SUMMARY:Planning', ...lines);
    const RULE = 'RRULE:FREQ=WEEKLY';
    const NINE = `DTSTART;TZID=${SYDNEY}:20270107T090000`;
    const edited = (rid: string, start = NINE) => vevent(rid, start, 'DURATION:PT1H');
    const cases: Array<[string[][], RegExp]> = [
      [[as('DTSTART:20270107T090000', RULE)], /its start is a time with no time zone, so the occurrences have no fixed instant\./],
      [[as(NINE, `RDATE;TZID=${SYDNEY}:20270114T090000`)], /it is not one series with a single repeat rule on one main event\./],
      [[as(NINE, RULE, `RDATE;TZID=${SYDNEY}:20270115T090000`)], /it lists extra occurrence dates/],
      [[as(NINE, RULE, 'EXRULE:FREQ=MONTHLY')], /it excludes occurrences by a rule/],
      [[edited(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`)], /it is not one series with a single repeat rule/],
      [[SERIES, edited(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`), edited('RECURRENCE-ID:20270127T220000Z')], /it stores more than one edited copy of that occurrence\./],
      [[SERIES, edited(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, 'DTSTART:20270128T100000')], /that occurrence has been edited, and its own start cannot be read\./],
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

  async function undone(change: UpdateEventFields, options: ServerOptions, why: RegExp, etag = '"read-after"') {
    const { client, dav, stored } = makeServer(data, THURSDAYS, options);
    await assert.rejects(() => client.updateCalendarEvent(UID, change), (err: Error) => {
      assert.match(err.message, /^Nothing was changed: occurrence "2027-01-28T09:00:00" of "Planning" could not be changed as asked/);
      assert.match(err.message, why);
      assert.match(err.message, /The series was put back as it was\.$/);
      return true;
    });
    assert.equal(putCount(dav), 2);
    const restore = putObject(dav, 1);
    assert.equal(restore.calendarObject.data, data);
    assert.equal(restore.calendarObject.etag, etag);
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

  it('undoes a write after which the occurrence is gone', async () => {
    const why = /the calendar server no longer lists that occurrence/;
    await undone(fields, { stores: written => written.replace(`EXDATE;TZID=${SYDNEY}:20270121T090000`, `EXDATE;TZID=${SYDNEY}:20270128T090000`) }, why);
  });

  it('undoes a write that changed another occurrence, where it was or where it went', async () => {
    const why = /shows another occurrence of the series changed too/;
    // The start moves next to the following occurrence, which the server then shows renamed.
    const beside = { occurrence: FOURTH, start: '2027-02-04T11:00:00' };
    const other = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270204T090000`, `DTSTART;TZID=${SYDNEY}:20270204T090000`, 'DURATION:PT1H', 'SUMMARY:Wrong');
    await undone(beside, { stores: written => written.replace('END:VCALENDAR', [...other, 'END:VCALENDAR'].join('\r\n')) }, why);
    await undone(beside, { stores: written => written.replace('RRULE:FREQ=WEEKLY', `RRULE:FREQ=WEEKLY\r\nEXDATE;TZID=${SYDNEY}:20270204T090000`) }, why);
  });

  it('puts the record back on the etag the write returned, where it returned one', async () => {
    await undone(fields, { stores: (_, previous) => previous, putEtag: '"written"' }, /does not show the change/, '"written"');
  });

  it('says the change is still stored when it cannot be undone', async () => {
    for (const options of [{ statuses: [204, 412] }, { readEtag: null }]) {
      const { client, dav } = makeServer(data, THURSDAYS, { stores: (_, previous) => previous, ...options });
      const { unconfirmed } = await accepted(client.updateCalendarEvent(UID, fields));
      assert.match(unconfirmed!.failure, /^Not as asked: occurrence "2027-01-28T09:00:00" of "Planning" was written, but after the write the calendar server does not show the change on it, and the series could not be put back/);
      assert.equal(unconfirmed!.previousICalendar, data);
      assert.equal(putCount(dav), 'statuses' in options ? 2 : 1);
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
      assert.deepEqual(JSON.parse(extra.text), { previousICalendar: data });
    }
  });

  it('fails a write the server refused, with one PUT', async () => {
    const { client, dav } = makeServer(data, THURSDAYS, { statuses: [412] });
    await assert.rejects(() => client.updateCalendarEvent(UID, fields), /Failed to change one occurrence: server returned 412/);
    assert.equal(putCount(dav), 1);
  });

  it('plans a write for the approval preview, and sends none', async () => {
    const { client, dav } = makeServer(data, THURSDAYS);
    const plan = await client.planCalendarUpdate(UID, { occurrence: '2027-01-27T22:00:00Z', reminders: [], replaceReminders: true });
    assert.equal(putCount(dav), 0);
    assert.equal(plan.occurrence, FOURTH);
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
    await cannot(record([vevent('DTSTART:20270107T090000', 'DURATION:PT1H', 'RRULE:FREQ=DAILY', 'SUMMARY:x')]), [], FOURTH, /one occurrence of it cannot be read here: its start is a time with no time zone/);
  });
});
