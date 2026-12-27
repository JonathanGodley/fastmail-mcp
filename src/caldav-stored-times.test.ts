// Stored times at the edges of what this server takes: read, changed, and asked whether a series
// could be made again from them (#146).

import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import type { DAVClient } from 'tsdav';
import { CalDAVCalendarClient, parseCalendarObject, presentCalendarEvent } from './caldav-client.js';
import type { ParsedCalendarEvent, UpdateEventFields } from './caldav-client.js';
import { InvalidInputError } from './coerce.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand } from './testing/caldav-expansion.js';
import { makeFakeCalDAVServer, makeFakeServerDAVClient } from './testing/caldav-fake-server.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { CAL_URL, EVENT_URL, LOGIN, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent } from './testing/caldav-series-server.js';
import { SERIES, THURSDAYS } from './testing/series-calls.js';

const NEW_YORK = 'America/New_York';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const with_ = (block: string[], start: string, ...lines: string[]) => block.flatMap(line => (line.startsWith(start) ? lines : [line]));
const refusal = (pattern: RegExp) => (err: unknown) => {
  assert.ok(err instanceof InvalidInputError, `expected InvalidInputError, got ${err}`);
  assert.match(err.message, pattern);
  return true;
};
/** The lines of a sent record's `index`th event that hold its times. */
const timesOf = (data: string, index = 0) => eventBlocks(data)[index].filter(line => /^(DTSTART|DTEND|DURATION)/.test(line));

describe('a stored time as a read gives it', () => {
  const parse = (lines: string[], reminderLogin?: string) => parseCalendarObject({ url: EVENT_URL, data: record([vevent(...lines)], []) }, { configuredZone: SYDNEY, reminderLogin });
  const read = (...lines: string[]) => { const { start, end } = parse(lines); return { start, end }; };

  it('has no part in the space around it, or around a length', () => {
    const plain = { start: '2027-01-07T09:00:00Z', end: '2027-01-07T10:00:00Z' };
    assert.deepEqual(read('DTSTART: 20270107T090000Z ', 'DTEND: 20270107T100000Z '), plain);
    assert.deepEqual(read('DTSTART:20270107T090000Z', 'DURATION: PT1H '), plain);
  });

  it('makes the end of a rule a date where it is one, space around it or not', () => {
    const event = { id: 'a', url: '', title: 'Camp', start: '2027-01-07 ', recurrenceRule: 'FREQ=WEEKLY;UNTIL=20270128T000000Z' } as ParsedCalendarEvent;
    assert.equal(presentCalendarEvent(event, NEW_YORK).recurrenceRule?.until, '2027-01-28');
  });

  describe('that is marked to be shown without its time', () => {
    const NAME = 'RECURRENCE-ID;VALUE=DATE:20270107';
    const MARK = 'SHOW-WITHOUT-TIME:TRUE';
    const day = { start: '2027-01-07', end: '2027-01-08' };

    it('is a date on an edited occurrence of an all-day series, for one day where its length is not in days', () => {
      for (const length of ['DURATION:PT2H', 'DTEND:20270108T120000', 'DTEND;VALUE=DATE:20270109', 'DURATION:SOON']) {
        assert.deepEqual(read(NAME, MARK, 'DTSTART:20270107T090000', length), day, length);
      }
      assert.deepEqual(read(NAME, MARK, 'DTSTART: 20270107T090000', 'DURATION:P1D'), day);
    });

    it('is a time on any other event, and where it cannot be read as one with no zone', () => {
      const end = { end: '2027-01-07T10:00:00' };
      assert.deepEqual(read(MARK, 'DTSTART:20270107T090000', 'DTEND:20270107T100000'), { start: '2027-01-07T09:00:00', ...end });
      assert.deepEqual(read(NAME, MARK, 'DTSTART;TZID =Foo:20270107T090000', 'DTEND:20270107T100000'), { start: '2027-01-07T09:00:00', ...end });
      assert.deepEqual(read(NAME, MARK, 'DTEND:20270107T100000'), { start: undefined, ...end });
      for (const start of ['X20270107T090000', '20270107T090000X']) assert.deepEqual(read(NAME, MARK, `DTSTART:${start}`, 'DTEND:20270107T100000'), { start, ...end });
    });

    it('is what its reminders are counted from', () => {
      const alarm = ['BEGIN:VALARM', 'UID:a', 'TRIGGER;RELATED=START:-PT1H', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
      const { reminders } = parse([NAME, MARK, 'DTSTART: 20270107T090000', 'DURATION:P1D', ...alarm], LOGIN);
      assert.deepEqual(reminders, [{ daysBefore: 0, at: '08:00', action: 'display' }]);
    });
  });

  it('is in the zone of the first of two edited copies of one occurrence', async () => {
    const copy = (zone: string, start: string) => vevent(at('RECURRENCE-ID', '20270114T090000'), `DTSTART;TZID=${zone}:${start}`, 'DURATION:PT1H', 'SUMMARY:Planning');
    const server = makeFakeCalDAVServer({ [CAL_URL]: [{
      href: EVENT_URL, etag: '"v0"',
      data: record([SERIES, copy(NEW_YORK, '20270113T170000'), copy('Europe/London', '20270113T220000')]),
      expandedData: record([vevent('RECURRENCE-ID:20270113T220000Z', 'DTSTART:20270113T220000Z', 'DTEND:20270113T230000Z', 'SUMMARY:Planning')], []),
    }] });
    const client = new CalDAVCalendarClient({ username: LOGIN, password: 'x' });
    (client as any).client = makeFakeServerDAVClient([{ displayName: 'Personal', url: CAL_URL }], server, {});
    const { events } = await client.getCalendarEvents(undefined, 50, '2027-01-14', '2027-01-15');
    assert.deepEqual(events.map(e => e.native?.timeZone), [NEW_YORK]);
  });
});

/** Change one event that does not repeat, and give the record sent. */
async function change(lines: string[], fields: UpdateEventFields): Promise<string> {
  const puts: string[] = [];
  const client = new CalDAVCalendarClient({ username: LOGIN, password: 'x' });
  (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: CAL_URL }], {
    fetchCalendarObjects: mock.fn(async () => [{ data: record([vevent(...lines, 'SUMMARY:Once')], []), url: EVENT_URL, etag: '"v0"' }]),
    updateCalendarObject: mock.fn(async (p: Parameters<DAVClient['updateCalendarObject']>[0]) => { puts.push(p.calendarObject.data as string); return { status: 204 }; }),
  });
  await client.updateCalendarEvent(UID, fields);
  assert.equal(puts.length, 1);
  return puts[0];
}

describe('new times on an event that does not repeat', () => {
  const start = '2027-01-07T08:00:00';

  it('are refused beside a stored line with a quote or a value missing, and taken beside a list of quoted values', async () => {
    const END = at('DTEND', '20270107T100000');
    await assert.rejects(change([`DTSTART;TZID="${SYDNEY}"`, END], { start }), refusal(/^The stored start is malformed: it has no value \(time zone /));
    await assert.rejects(change([`DTSTART;TZID="${SYDNEY}"x:20270107T090000`, END], { start }), refusal(/^The stored start is malformed: a quote in its parameters is misplaced \(time zone /));
    assert.deepEqual(timesOf(await change([`DTSTART;X-LIST="a","b";TZID=${SYDNEY}:20270107T090000`, END], { start })), [at('DTSTART', '20270107T080000'), END]);
  });

  it('are in the configured zone where a start alone gives an all-day event a time, whatever zone it was read in', async () => {
    assert.deepEqual(timesOf(await change(['DTSTART;VALUE=DATE:20270107'], { start, timeZone: NEW_YORK })), [at('DTSTART', '20270108T000000')]);
  });

  it('are in the zone passed with both, not in another name of it that is stored', async () => {
    const stored = ['DTSTART;TZID=Australia/NSW:20270107T090000', 'DTEND;TZID=Australia/NSW:20270107T100000'];
    assert.deepEqual(timesOf(await change(stored, { start, end: '2027-01-07T09:00:00', timeZone: SYDNEY })), [at('DTSTART', '20270107T080000'), at('DTEND', '20270107T090000')]);
  });

  it('are put in order by the clock where the stored start names an empty zone', async () => {
    await assert.rejects(change(['DTSTART;TZID="":20270107T090000', at('DTEND', '20270107T100000')], { end: start }), refusal(/^end must be later than start/));
  });
});

describe('a repeat rule given to an event', () => {
  const recurrenceRule = { frequency: 'daily', count: 3 };

  it('is refused where its start is missing or cannot be read, or its end cannot', async () => {
    await assert.rejects(change([at('DTEND', '20270107T100000')], { recurrenceRule }), refusal(/^This event's start or end cannot be read, so it cannot be made to repeat here\. Nothing was changed\.$/));
    const unread = `DTSTART;TZID=${SYDNEY}:0SOON`;
    await assert.rejects(change([unread, at('DTEND', '20270107T100000')], { recurrenceRule, end: '2027-01-07T11:00:00' }), refusal(/^The stored start cannot be read\. Pass both start and end\. Nothing was changed\.$/));
    const started = at('DTSTART', '20270107T090000');
    const start = '2027-01-07T08:00:00';
    await assert.rejects(change([started, `DTEND;TZID=${SYDNEY};X =1:20270107T100000`], { recurrenceRule, start }), refusal(/^The stored end is malformed: a parameter name has whitespace beside it/));
    await assert.rejects(change([started, at('DTEND', 'SOON')], { recurrenceRule, start }), refusal(/^The stored end cannot be read, so the length cannot be kept\. Pass end as well\. Nothing was changed\.$/));
  });

  it('takes the start passed, though daylight saving skips the stored one, which falls then', async () => {
    const data = await change([at('DTSTART', '20271003T023000'), at('DTEND', '20271003T050000')], { recurrenceRule, start: '2027-10-03T03:30:00', end: '2027-10-03T04:30:00' });
    assert.deepEqual(timesOf(data), [at('DTSTART', '20271003T033000'), 'DURATION:PT1H']);
  });

  it('takes an end read in another zone on an event whose times have none', async () => {
    const data = await change(['DTSTART:20270107T090000', 'DTEND:20270107T100000'], { recurrenceRule, end: '2027-01-07T10:30:00', timeZone: 'Australia/Brisbane' });
    assert.deepEqual(timesOf(data), ['DTSTART:20270107T090000', 'DURATION:PT2H30M']);
  });
});

interface Stored { starts?: string[]; lists?: string }
/** Lists the occurrences of `lists`, and after a write those of the record then held. */
function serverOf(stored: string, { starts = THURSDAYS, lists = stored }: Stored = {}) {
  const server = makeSeriesServer(stored, {
    starts,
    shows: (_, writes) => expand(writes === 0 ? lists : server.held.get(EVENT_URL)!.data.replace(/\r?\n[ \t]/g, '').replace(/\r?\n/g, '\r\n'), starts, -Infinity, Infinity),
  });
  return server;
}

describe('new times on a whole series', () => {
  const changeAll = async (block: string[], fields: UpdateEventFields) => {
    const { client, held, writes } = serverOf(record([block]));
    const result = await client.updateCalendarEvent(UID, { series: true, ...fields });
    return { result, writes, data: held.get(EVENT_URL)!.data };
  };

  it('are a change of zone where daylight saving skips the stored start, which falls at the moment passed', async () => {
    const skipped = with_(with_(SERIES, 'DTSTART', at('DTSTART', '20271003T023000')), 'EXDATE');
    const { data } = await changeAll(skipped, { start: '2027-10-03T02:30:00', end: '2027-10-03T03:30:00', timeZone: 'Australia/Brisbane' });
    assert.deepEqual(timesOf(data), ['DTSTART;TZID=Australia/Brisbane:20271003T023000', 'DURATION:PT1H']);
  });

  it('are none where the times a read shows are passed back, though the end is stored in another zone', async () => {
    const { result, writes } = await changeAll(with_(SERIES, 'DURATION', 'DTEND;TZID=Australia/Brisbane:20270107T090000'), { start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00' });
    assert.deepEqual([result.unchanged, writes], [{ of: 'series' }, []]);
  });

  it('are none where the stored start is passed back beside a length that cannot be read', async () => {
    const { result, data } = await changeAll(with_(SERIES, 'DURATION', 'DURATION:SOON'), { start: '2027-01-07T09:00:00', title: 'New' });
    assert.equal(result.start, undefined);
    assert.deepEqual(timesOf(data), [at('DTSTART', '20270107T090000'), 'DURATION:SOON']);
  });

  it('move the start beside a length that cannot be read', async () => {
    const { data } = await changeAll(with_(SERIES, 'DURATION', 'DURATION:SOON'), { start: '2027-01-07T10:00:00' });
    assert.deepEqual(timesOf(data), [at('DTSTART', '20270107T100000'), 'DURATION:SOON']);
  });

  it('leave the start\'s line as it is stored, folds included, where only the end is another', async () => {
    const folded = at('DTSTART', '20270107T090000').replace('Sydney', 'Syd\r\n ney');
    const { data } = await changeAll(with_(SERIES, 'DTSTART', folded), { start: '2027-01-07T09:00:00', end: '2027-01-07T11:00:00' });
    assert.ok(data.includes(folded));
    assert.ok(data.includes('DURATION:PT2H'));
  });

  it('a new rule is refused where the start holds a stray letter', async () => {
    const stray = with_(with_(SERIES, 'DTSTART', 'DTSTART:Z2027-01-07T09:00:00'), 'EXDATE');
    await assert.rejects(changeAll(stray, { recurrenceRule: { frequency: 'daily' } }), refusal(/start must be a real date/));
  });
});

describe('new times on one occurrence', () => {
  const changeOne = async (blocks: string[][], occurrence: string, fields: UpdateEventFields, options?: Stored) => {
    const { client, held, writes } = serverOf(record(blocks), options);
    const result = await client.updateCalendarEvent(UID, { occurrence, ...fields });
    return { result, writes, data: held.get(EVENT_URL)!.data };
  };

  it('are in the configured zone where both are passed for a series stored in UTC', async () => {
    const series = vevent('DTSTART:20270106T220000Z', 'DURATION:PT1H', 'RRULE:INTERVAL=1;FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3');
    const starts = ['20270106', '20270113', '20270120', '20270127'].map(day => `${day}T220000Z`);
    const { data } = await changeOne([series], '2027-01-28T09:00:00', { start: '2027-01-28T13:00:00', end: '2027-01-28T14:00:00' }, { starts });
    assert.deepEqual(timesOf(data, 1), [at('DTSTART', '20270128T130000'), 'DURATION:PT1H']);
  });

  it('are none where the clock passed is skipped and falls at the start it has', async () => {
    const starts = ['20271002', '20271003', '20271004'].map(day => `${day}T033000`);
    const nightly = with_(with_(with_(SERIES, 'DTSTART', at('DTSTART', starts[0])), 'EXDATE'), 'RRULE', 'RRULE:FREQ=DAILY');
    const { result, writes } = await changeOne([nightly], '2027-10-03T03:30:00', { start: '2027-10-03T02:30:00' }, { starts });
    assert.deepEqual([result.unchanged, writes], [{ of: 'occurrence' }, []]);
  });

  it('are none where a start alone, on another zone\'s clock, is the moment an edited one has in UTC', async () => {
    const edited = vevent(at('RECURRENCE-ID', '20270128T090000'), 'DTSTART:20270128T030000Z', 'DURATION:PT1H', 'SUMMARY:Planning', 'SEQUENCE:3');
    const { result, writes } = await changeOne([SERIES, edited], '2027-01-28T09:00:00', { start: '2027-01-28T13:00:00', timeZone: 'Australia/Brisbane' });
    assert.deepEqual([result.unchanged?.of, writes], ['occurrence', []]);
  });

  describe('of an all-day series, stored as a clock and given dates', () => {
    const series = vevent('DTSTART;VALUE=DATE:20270107', 'DURATION:P1D', 'RRULE:INTERVAL=1;FREQ=WEEKLY', 'SUMMARY:Camp', 'SEQUENCE:3');
    const alarm = (uid: string, trigger: string, ...more: string[]) => ['BEGIN:VALARM', `UID:${uid}`, trigger, 'ACTION:DISPLAY', ...more, 'END:VALARM'];
    const LONG = `DESCRIPTION:${'Bring the tent and '.repeat(6)}food`;
    const starts = THURSDAYS.map(clock => clock.slice(0, 8));
    /** The alarms sent for an occurrence stored at 09:00 with `alarms`. */
    const alarmsSent = async (alarms: string[], lineEnding: string) => {
      const edited = vevent('RECURRENCE-ID;VALUE=DATE:20270128', 'DTSTART:20270128T090000', 'DURATION:P1D', 'SHOW-WITHOUT-TIME:TRUE', 'SUMMARY:Camp', 'SEQUENCE:3');
      const stored = record([series, inserted(edited, ...alarms)], []);
      const { client, writes } = serverOf(stored.replaceAll('\r\n', lineEnding), { starts, lists: stored });
      await client.updateCalendarEvent(UID, { occurrence: '2027-01-28', start: '2027-01-29', end: '2027-01-30' });
      const sent = eventBlocks(writes[0].body!.join('\r\n').replace(/\n[ \t]/g, '').replace(/\r?\n/g, '\r\n'))[1];
      return sent.slice(sent.indexOf('BEGIN:VALARM'), sent.lastIndexOf('END:VALARM') + 1);
    };

    it('keep each reminder at the moment it was, and every other line of it', async () => {
      const [folded, whole] = [['DESCRIPTION:Re', ' m', ' i', ' n', ' d', ' er'], ['DESCRIPTION:Reminder']];
      const alarms = (description: string[], first: string, second: string) => [
        ...alarm('one', `TRIGGER;RELATED=START:${first}`, ...description, 'X-LAST-TRIGGER:-PT5M'),
        ...alarm('two', `TRIGGER;X-EDGE=END;RELATED=START:${second}`, LONG),
      ];
      for (const lineEnding of ['\r\n', '\n']) {
        assert.deepEqual(await alarmsSent(alarms(folded, '-PT1H', '-PT30M'), lineEnding), alarms(whole, 'PT8H', 'PT8H30M'), JSON.stringify(lineEnding));
      }
    });
  });
});

describe('whether create_calendar_event would make a deleted series again', () => {
  const remakeable = async (...lines: string[]) => {
    const { client } = serverOf(record([vevent(...lines, 'SUMMARY:Planning', 'SEQUENCE:3')], []));
    return (await client.deleteCalendarEvent(UID, undefined, undefined, { series: true })).series!.remakeable;
  };
  const DAILY = 'RRULE:FREQ=DAILY';

  it('it would not where its length cannot be read', async () => {
    assert.equal(await remakeable(at('DTSTART', '20270107T090000'), 'DURATION:SOON', DAILY), false);
  });

  it('it would one whose times the configured zone lacks and its own has', async () => {
    assert.equal(await remakeable(`DTSTART;TZID=${NEW_YORK}:20271003T013000`, 'DURATION:PT1H', DAILY), true);
  });

  it('it would not one in another zone that ends in the second pass of a repeated hour there', async () => {
    assert.equal(await remakeable(`DTSTART;TZID=${NEW_YORK}:20271107T003000`, 'DURATION:PT2H', DAILY), false);
  });

  it('it would one whose rule ends in the second pass of a repeated hour', async () => {
    assert.equal(await remakeable(at('DTSTART', '20270401T090000'), 'DURATION:PT1H', 'RRULE:FREQ=DAILY;UNTIL=20270403T163000Z'), true);
  });

  it('it would one whose rule is stored with space after it', async () => {
    assert.equal(await remakeable(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', `${DAILY} `), true);
  });

  // First of the two: a formatter made with no zone named is kept, with the host's zone of that moment.
  describe('on a host whose clock is behind UTC', () => {
    let hostZone: string | undefined;
    before(() => { hostZone = process.env.TZ; process.env.TZ = NEW_YORK; });
    after(() => { if (hostZone === undefined) delete process.env.TZ; else process.env.TZ = hostZone; });

    it('it would one in UTC and one with no time zone', async () => {
      assert.equal(await remakeable('DTSTART:20270107T090000Z', 'DURATION:PT1H', DAILY), true);
      assert.equal(await remakeable('DTSTART:20270107T090000', 'DURATION:PT1H', DAILY), true);
    });
  });

  describe('on a server configured for UTC', () => {
    before(() => setDefaultTimezone('UTC'));
    after(() => setDefaultTimezone(SYDNEY));

    it('it would one with no time zone on the first day a date can be written for, and not one in UTC', async () => {
      assert.equal(await remakeable('DTSTART:00010101T000000', 'DURATION:PT1H', DAILY), true);
      assert.equal(await remakeable('DTSTART:00010101T000000Z', 'DURATION:PT1H', DAILY), false);
    });
  });
});
