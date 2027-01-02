// Stored times at the edges of what this server takes: read, changed, and asked whether a series
// could be made again from them (#146).

import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import type { DAVClient } from 'tsdav';
import { CalDAVCalendarClient } from './caldav-client.js';
import { parseCalendarObject } from './caldav-event-parse.js';
import { updateCalendarEventContent } from './caldav-write-text.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { InvalidInputError } from './coerce.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand } from './testing/caldav-expansion.js';
import { makeFakeCalDAVServer, makeFakeServerDAVClient } from './testing/caldav-fake-server.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { CAL_URL, EVENT_URL, LOGIN, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent } from './testing/caldav-series-server.js';
import { SERIES, THURSDAYS } from './testing/series-calls.js';

const NEW_YORK = 'America/New_York';

let zoneBefore: string | undefined;
const hostZone = Intl.DateTimeFormat().resolvedOptions().timeZone;
const hostTz = process.env.TZ;
before(() => {
  zoneBefore = getDefaultTimezone();
  setDefaultTimezone(SYDNEY);
  // A host behind UTC, for the whole file: a formatter made with no zone named is kept, with the host's zone of that moment.
  process.env.TZ = NEW_YORK;
});
after(() => {
  setDefaultTimezone(zoneBefore);
  process.env.TZ = hostZone;
  if (hostTz === undefined) delete process.env.TZ; else process.env.TZ = hostTz;
});

const with_ = (block: string[], start: string, ...lines: string[]) => block.flatMap(line => (line.startsWith(start) ? lines : [line]));
const refusal = (pattern: RegExp) => (err: unknown) => {
  assert.ok(err instanceof InvalidInputError, `expected InvalidInputError, got ${(err as Error).stack}`);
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

  it('is refused where its length cannot be read, unless the call gives an end', async () => {
    const unread = [at('DTSTART', '20270107T090000'), 'DURATION:SOON'];
    await assert.rejects(change(unread, { recurrenceRule }), refusal(/^The stored length cannot be read, so it cannot be kept\. Pass end as well\. Nothing was changed\.$/));
    await assert.rejects(change(unread, { recurrenceRule, start: '2027-01-07T08:00:00' }), refusal(/^The stored length cannot be read, so it cannot be kept\. Pass end as well\. Nothing was changed\.$/));
    assert.deepEqual(timesOf(await change(unread, { recurrenceRule, end: '2027-01-07T11:00:00' })), [at('DTSTART', '20270107T090000'), 'DURATION:PT2H']);
  });

  it('is refused with a new start alone where there is an end, and the stored start is missing or cannot be read', async () => {
    for (const lines of [[at('DTEND', '20270107T100000')], [`DTSTART;TZID=${SYDNEY}:0SOON`, at('DTEND', '20270107T100000')], [at('DTSTART', '20270230T090000'), at('DTEND', '20270302T100000')]]) {
      await assert.rejects(change(lines, { recurrenceRule, start: '2027-01-07T08:00:00' }), refusal(/^The stored start cannot be read, so the length cannot be kept\. Pass end as well\. Nothing was changed\.$/), lines[0]);
    }
  });

  it('is refused with a new start alone where the parameters of a stored start with no time zone cannot be read', async () => {
    for (const lines of [['DTSTART;X =1:20270107T090000', 'DTEND:20270107T100000'], ['DTSTART;X =1:20270107T090000Z', 'DTEND:20270107T100000Z'], ['DTSTART;VALUE=DATE;X =1:20270107', 'DTEND;VALUE=DATE:20270108']]) {
      await assert.rejects(change(lines, { recurrenceRule, start: '2027-01-07T08:00:00' }), refusal(/^The stored start cannot be read, so the length cannot be kept\. Pass end as well\. Nothing was changed\.$/), lines[0]);
    }
  });

  it('is refused for the time zone of the stored start where that cannot be resolved, and taken as that refusal says', async () => {
    const start = '2027-01-07T08:00:00';
    const end = '2027-01-07T09:30:00';
    for (const zone of ['Nowhere/Z', 'AUS Eastern Standard Time']) {
      const lines = [`DTSTART;TZID=${zone}:20270107T090000`, `DTEND;TZID=${zone}:20270107T100000`];
      const message = `The stored start is in time zone "${zone}", which this server cannot resolve, so the new start cannot be converted into it. `
        + 'Pass both start and end with no Z or offset and with timeZone, which writes the event in that zone instead, or both as date-only values.';
      for (const zoned of [{}, { timeZone: SYDNEY }]) await assert.rejects(change(lines, { recurrenceRule, start, ...zoned }), { name: 'InvalidInputError', message });
      assert.deepEqual(timesOf(await change(lines, { recurrenceRule, start, end, timeZone: SYDNEY })), [at('DTSTART', '20270107T080000'), 'DURATION:PT1H30M']);
      await assert.rejects(change(lines, { recurrenceRule, start: '2027-01-07' }), refusal(/^start "2027-01-07" is a date and the event is timed, so its length cannot be kept\. Pass end as well\. Nothing was changed\.$/));
      assert.deepEqual(timesOf(await change(lines, { recurrenceRule, start: '2027-01-07', end: '2027-01-09' })), ['DTSTART;VALUE=DATE:20270107', 'DURATION:P2D']);
      for (const value of ['SOON', '20270107T250000']) {
        await assert.rejects(change([`DTSTART;TZID=${zone}:${value}`, lines[1]], { recurrenceRule, start }), refusal(/^The stored start cannot be read, so the length cannot be kept\. Pass end as well\. Nothing was changed\.$/), value);
      }
    }
  });

  it('takes a start in the first pass of a repeated hour and an end in the second, beside a length that cannot be read', async () => {
    // Sydney's clocks go from 3:00 back to 2:00 on 4 April 2027, so this end is half an hour after the start.
    const data = await change([at('DTSTART', '20270404T024500'), 'DURATION:SOON'], { recurrenceRule, start: '2027-04-04T02:45:00', end: '2027-04-04T02:15:00+10:00' });
    assert.deepEqual(timesOf(data), [at('DTSTART', '20270404T024500'), 'DURATION:PT30M']);
  });

  it('takes the length to a stored end over one stored beside it that cannot be read', async () => {
    const data = await change([at('DTSTART', '20270107T090000'), at('DTEND', '20270107T100000'), 'DURATION:SOON'], { recurrenceRule });
    assert.deepEqual(timesOf(data), [at('DTSTART', '20270107T090000'), 'DURATION:PT1H']);
  });

  it('keeps a length that can be read beside a stored start that cannot', async () => {
    const data = await change([`DTSTART;TZID=${SYDNEY}:0SOON`, 'DURATION:PT1H'], { recurrenceRule, start: '2027-01-07T08:00:00' });
    assert.deepEqual(timesOf(data), [at('DTSTART', '20270107T080000'), 'DURATION:PT1H']);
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

interface Stored { starts?: string[]; lists?: string; unread?: string }
/** Lists the occurrences of `lists`, and after a write those of the record then held, a line `unread` taken for an hour. */
function serverOf(stored: string, { starts = THURSDAYS, lists = stored, unread }: Stored = {}) {
  const readable = (data: string) => (unread === undefined ? data : data.replaceAll(`\r\n${unread}\r\n`, '\r\nDURATION:PT1H\r\n'));
  const server = makeSeriesServer(stored, {
    starts,
    shows: (_, writes) => expand(readable(writes === 0 ? lists : server.held.get(EVENT_URL)!.data.replace(/\r?\n[ \t]/g, '').replace(/\r?\n/g, '\r\n')), starts, -Infinity, Infinity),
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

  it('are refused as a start alone, or with a new rule, beside a length that cannot be read', async () => {
    const recurrenceRule = { frequency: 'daily' };
    const start = '2027-01-07T10:00:00';
    for (const length of ['DURATION:SOON', 'DURATION:P', 'DURATION:PT', 'DURATION:P1', 'DURATION:P99999999999D']) {
      const unread = with_(SERIES, 'DURATION', length);
      const noLength = (pass: string) => refusal(new RegExp(`^The stored length cannot be read, so it cannot be kept\\. Pass ${pass} as well\\. Nothing was changed\\.$`));
      for (const fields of [{ start }, { start: '2027-01-07T09:00:00', title: 'New' }, { start, recurrenceRule }]) await assert.rejects(changeAll(unread, fields), noLength('end'), `${length} ${JSON.stringify(fields)}`);
      await assert.rejects(changeAll(unread, { recurrenceRule }), noLength('start and end'), length);
    }
  });

  it('are taken beside a length that cannot be read where the call gives another, or changes neither time nor rule', async () => {
    const unread = with_(SERIES, 'DURATION', 'DURATION:SOON');
    const end = '2027-01-07T11:00:00';
    assert.deepEqual(timesOf((await changeAll(unread, { start: '2027-01-07T09:00:00', end, recurrenceRule: { frequency: 'daily' } })).data), [at('DTSTART', '20270107T090000'), 'DURATION:PT2H']);
    assert.deepEqual(timesOf((await changeAll(unread, { start: '2027-01-07T10:00:00', end })).data), [at('DTSTART', '20270107T100000'), 'DURATION:PT1H']);
    assert.deepEqual(timesOf((await changeAll(unread, { title: 'New', recurrenceRule: { frequency: 'weekly' } })).data), [at('DTSTART', '20270107T090000'), 'DURATION:SOON']);
  });

  it('keep a length stored with a space after it', async () => {
    const { data } = await changeAll(with_(SERIES, 'DURATION', 'DURATION:PT1H '), { start: '2027-01-07T10:00:00' });
    assert.deepEqual(timesOf(data).map(line => line.trimEnd()), [at('DTSTART', '20270107T100000'), 'DURATION:PT1H']);
  });

  it('leave one length where two are stored', async () => {
    const twice = with_(SERIES, 'DURATION', 'DURATION:PT1H', 'DURATION:PT3H');
    assert.deepEqual(timesOf((await changeAll(twice, { end: '2027-01-07T11:00:00' })).data), [at('DTSTART', '20270107T090000'), 'DURATION:PT2H']);
  });

  it('are refused where the stored start is on a day or at a time that does not exist', async () => {
    for (const start of ['20271307T090000', '20270230T090000', '20270107T240000', '20270107T096000']) {
      const impossible = with_(with_(SERIES, 'DTSTART', at('DTSTART', start)), 'EXDATE');
      await assert.rejects(changeAll(impossible, { start: '2027-01-07T10:00:00', end: '2027-01-07T11:00:00' }), refusal(/: its start cannot be read\. Nothing was changed\.$/), start);
    }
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

describe('a stored end or length that cannot be kept', () => {
  const recurrenceRule = { frequency: 'daily' };
  const daily = { series: true, recurrenceRule };
  const NO_END = (pass = 'end') => refusal(new RegExp(`^The stored end cannot be read, so the length cannot be kept\\. Pass ${pass} as well\\. Nothing was changed\\.$`));
  const NO_LENGTH = (pass = 'end') => refusal(new RegExp(`^The stored length cannot be read, so it cannot be kept\\. Pass ${pass} as well\\. Nothing was changed\\.$`));
  const START = at('DTSTART', '20270107T090000');
  /** With its rule spelled so that the stub server lists only what a test says. */
  const UNLISTED = with_(SERIES, 'RRULE', 'RRULE:INTERVAL=1;FREQ=WEEKLY');
  /** Ends on no day, at no time, or that are no time at all. */
  const ENDS = [...['20271307T100000', '20270107T250000', '20270107T240000', '20270107T096000', '20270107T106000', '20270230T100000', 'SOON', ''].map(value => at('DTEND', value)),
    'DTEND:20270107T250000Z', 'DTEND:20270107T250000', 'DTEND:', 'DTEND:SOON', 'DTEND;VALUE=DATE:20270230', 'DTEND;VALUE=DATE:20270108T100000'];

  it('refuses a repeat rule on an event with such an end, with or without a new start, until the call gives an end', async () => {
    const start = '2027-01-07T08:00:00';
    for (const end of ENDS) {
      await assert.rejects(change([START, end], { recurrenceRule }), NO_END(), end);
      await assert.rejects(change([START, end], { recurrenceRule, start }), NO_END(), end);
      assert.deepEqual(timesOf(await change([START, end], { recurrenceRule, end: '2027-01-07T11:00:00' })), [START, 'DURATION:PT2H'], end);
    }
    for (const [begins, end] of [[at('DTSTART', '20270228T090000'), at('DTEND', '20270229T100000')], [at('DTSTART', '20270228T220000'), at('DTEND', '20270230T010000')],
      [at('DTSTART', '20271003T023000'), at('DTEND', '20271003T026000')], ['DTSTART:20270107T090000', 'DTEND:20270107T250000'], ['DTSTART;VALUE=DATE:20270228', 'DTEND;VALUE=DATE:20270230']]) {
      await assert.rejects(change([begins, end], { recurrenceRule }), NO_END(), end);
    }
  });

  it('refuses a new start alone, or a new rule, on a series with such an end, until the call gives the times asked for', async () => {
    const changeAll = async (end: string, fields: UpdateEventFields) => {
      const stored = record([with_(SERIES, 'DURATION', end)]);
      const { client, held, writes } = serverOf(stored, { unread: end });
      await client.updateCalendarEvent(UID, { series: true, ...fields }).catch((err) => { assert.deepEqual(writes, []); throw err; });
      return held.get(EVENT_URL)!.data;
    };
    const start = '2027-01-07T10:00:00';
    const end = '2027-01-07T12:00:00';
    for (const line of ENDS) {
      await assert.rejects(changeAll(line, { start }), NO_END(), line);
      await assert.rejects(changeAll(line, daily), NO_END('start and end'), line);
      assert.deepEqual(timesOf(await changeAll(line, { start, end })), [at('DTSTART', '20270107T100000'), 'DURATION:PT2H'], line);
      assert.deepEqual(timesOf(await changeAll(line, { ...daily, start: '2027-01-07T09:00:00', end })), [START, 'DURATION:PT3H'], line);
      assert.deepEqual(timesOf(await changeAll(line, { title: 'New' })), [START, line], line);
    }
  });

  it('refuses a new start alone on one occurrence whose own end, or the series\', is such a one, until the call gives an end', async () => {
    const changeOne = async (blocks: string[][], unread: string, fields: UpdateEventFields) => {
      const { client, held, writes } = serverOf(record(blocks), { unread });
      await client.updateCalendarEvent(UID, { occurrence: '2027-01-28T09:00:00', ...fields }).catch((err) => { assert.deepEqual(writes, []); throw err; });
      return held.get(EVENT_URL)!.data;
    };
    const start = '2027-01-28T10:00:00';
    const edited = (...times: string[]) => vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T090000'), ...times, 'SUMMARY:Planning', 'SEQUENCE:3');
    for (const line of ENDS) {
      for (const blocks of [[with_(UNLISTED, 'DURATION', line)], [UNLISTED, edited(line)]]) {
        await assert.rejects(changeOne(blocks, line, { start }), NO_END(), `${line} ${blocks.length}`);
        assert.deepEqual(timesOf(await changeOne(blocks, line, { start, end: '2027-01-28T12:00:00' }), 1), [at('DTSTART', '20270128T100000'), 'DURATION:PT2H'], line);
      }
    }
    for (const length of ['DURATION:SOON', 'DURATION:']) await assert.rejects(changeOne([UNLISTED, edited(length)], length, { start }), NO_LENGTH(), length);
  });

  it('refuses a move of a series beside an edited occurrence with such an end or length, naming it and what to do', async () => {
    const start = '2027-01-07T10:00:00';
    const edited = (time: string) => vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T090000'), time, 'SUMMARY:Offsite', 'SEQUENCE:3');
    const moves = (time: string) => serverOf(record([SERIES, edited(time)]), { unread: time }).client.updateCalendarEvent(UID, { series: true, start });
    for (const line of ENDS) {
      await assert.rejects(moves(line), refusal(/: the stored end of the edited occurrence of 2027-01-28T09:00:00 cannot be read\. Change that occurrence first, passing both start and end\. Nothing was changed\.$/), line);
    }
    for (const line of ['DURATION:SOON', 'DURATION:']) {
      await assert.rejects(moves(line), refusal(/: the stored length of the edited occurrence of 2027-01-28T09:00:00 cannot be read\. Change that occurrence first/), line);
    }
  });

  it('refuses any change from one occurrence on beside such an end, until the call gives a start and an end', async () => {
    const changeFrom = async (end: string, fields: UpdateEventFields) => {
      const stored = record([with_(UNLISTED, 'DURATION', end)]);
      const { client, held, writes } = serverOf(stored, { unread: end });
      await client.updateCalendarEvent(UID, { fromOccurrence: '2027-01-28T09:00:00', ...fields }).catch((err) => { assert.deepEqual(writes, []); throw err; });
      return [...held.entries()].find(([url]) => url !== EVENT_URL)![1].data;
    };
    for (const line of ENDS) {
      for (const fields of [{ title: 'New' }, { recurrenceRule }]) await assert.rejects(changeFrom(line, fields), NO_END('start and end'), line);
      await assert.rejects(changeFrom(line, { start: '2027-01-28T10:00:00' }), NO_END(), line);
      await assert.rejects(changeFrom(line, { end: '2027-01-28T11:00:00' }), refusal(/: the end it is stored with cannot be read, so an end alone cannot be told from the end of another of its occurrences\. Pass start with it\. Nothing was changed\.$/), line);
      assert.deepEqual(timesOf(await changeFrom(line, { title: 'New', start: '2027-01-28T09:00:00', end: '2027-01-28T11:00:00' })), [at('DTSTART', '20270128T090000'), 'DURATION:PT2H'], line);
    }
  });

  it('refuses a blank length, and one that cannot be read stored beside one that can', async () => {
    for (const lengths of [['DURATION:'], ['DURATION: '], ['DURATION:PT2H', 'DURATION:SOON'], ['DURATION:SOON', 'DURATION:PT2H']]) {
      const series = with_(SERIES, 'DURATION', ...lengths);
      const changeAll = (fields: UpdateEventFields) => serverOf(record([series]), { lists: record([SERIES]) }).client.updateCalendarEvent(UID, { series: true, ...fields });
      await assert.rejects(changeAll({ start: '2027-01-07T10:00:00' }), NO_LENGTH(), lengths.join());
      await assert.rejects(changeAll({ recurrenceRule }), NO_LENGTH('start and end'), lengths.join());
      await assert.rejects(change([START, ...lengths], { recurrenceRule }), NO_LENGTH(), lengths.join());
      assert.deepEqual(timesOf(await change([START, ...lengths], { recurrenceRule, end: '2027-01-07T10:00:00' })), [START, 'DURATION:PT1H'], lengths.join());
    }
  });

  it('keeps the first of two lengths that can be read', async () => {
    const twice = ['DURATION:PT2H', 'DURATION:PT5H'];
    const { client, held } = serverOf(record([with_(SERIES, 'DURATION', ...twice)]));
    await client.updateCalendarEvent(UID, { series: true, start: '2027-01-07T10:00:00' });
    assert.deepEqual(timesOf(held.get(EVENT_URL)!.data), [at('DTSTART', '20270107T100000'), 'DURATION:PT2H']);
    const ruled = serverOf(record([with_(SERIES, 'DURATION', ...twice)]));
    await ruled.client.updateCalendarEvent(UID, daily);
    assert.deepEqual(timesOf(ruled.held.get(EVENT_URL)!.data), [START, 'DURATION:PT2H']);
    for (const start of [undefined, '2027-01-07T09:00:00']) assert.deepEqual(timesOf(await change([START, ...twice], { recurrenceRule, start })), [START, 'DURATION:PT2H']);
  });

  it('leaves a length that cannot be read as it is stored where a change does not need it', async () => {
    const occurrence = '2027-01-28T09:00:00';
    for (const length of ['DURATION:SOON', 'DURATION:']) {
      const sentFor = async (fields: UpdateEventFields) => {
        const { client, writes } = serverOf(record([with_(UNLISTED, 'DURATION', length)]), { unread: length });
        await client.updateCalendarEvent(UID, fields);
        return writes.flatMap(({ body }) => eventBlocks(body!.join('\r\n')).map((_, i) => timesOf(body!.join('\r\n'), i).join(' ')));
      };
      const [first, fourth] = [START, at('DTSTART', '20270128T090000')].map(start => `${start} ${length}`);
      assert.deepEqual(await sentFor({ occurrence, title: 'New' }), [first, fourth]);
      for (const fields of [{ title: 'New' }, { transparency: 'free' }]) assert.deepEqual((await sentFor({ fromOccurrence: occurrence, ...fields })).sort(), [first, fourth]);
      assert.deepEqual(await sentFor({ series: true, start: '2027-01-07' }), ['DTSTART;VALUE=DATE:20270107 DURATION:P1D']);
      assert.ok((await sentFor({ fromOccurrence: occurrence, start: '2027-01-28' })).includes('DTSTART;VALUE=DATE:20270128 DURATION:P1D'));
    }
  });

  it('gives a series a new length and leaves an edited occurrence whose own cannot be read, unless the series\' cannot be read either', async () => {
    const own = vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T090000'), 'DURATION:SOON', 'SUMMARY:Planning', 'SEQUENCE:3');
    const longer = { series: true, start: '2027-01-07T09:00:00', end: '2027-01-07T12:00:00' };
    const { client, held } = serverOf(record([SERIES, own]), { unread: 'DURATION:SOON' });
    await client.updateCalendarEvent(UID, longer);
    assert.deepEqual([0, 1].map(i => timesOf(held.get(EVENT_URL)!.data, i)[1]), ['DURATION:PT3H', 'DURATION:SOON']);
    const neither = serverOf(record([with_(SERIES, 'DURATION', 'DURATION:'), own]));
    await assert.rejects(neither.client.updateCalendarEvent(UID, longer), refusal(/: the stored length of the edited occurrence of 2027-01-28T09:00:00 cannot be read\. Change that occurrence first, /));
  });

  it('leaves both lengths of an edited occurrence that moves with its series, and of an event that does not repeat', async () => {
    const twice = ['DURATION:PT2H', 'DURATION:PT5H'];
    const { client, held } = serverOf(record([SERIES, vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T090000'), ...twice, 'SUMMARY:Planning', 'SEQUENCE:3')]));
    await client.updateCalendarEvent(UID, { series: true, start: '2027-01-07T10:00:00' });
    assert.deepEqual(timesOf(held.get(EVENT_URL)!.data, 1), [at('DTSTART', '20270128T100000'), ...twice]);
    assert.deepEqual(timesOf(await change([START, ...twice], { start: '2027-01-08T09:00:00' })), [at('DTSTART', '20270108T090000'), ...twice]);
  });

  it('refuses a new rule by the start where that cannot be read, with one length or two', async () => {
    const [NO_ZONE, NO_DATE] = ['start is in a time zone this server cannot read.', 'start must be a real date, or a date and time with no Z or offset.'];
    for (const [start, message] of [
      ['DTSTART;TZID=Nowhere/Land:20270107T090000', NO_ZONE], [at('DTSTART', '20270107T250000'), NO_DATE], [at('DTSTART', '20271307T090000'), NO_DATE],
      [at('DTSTART', 'soon'), NO_DATE], ['DTSTART:', NO_DATE], ['DTSTART;VALUE=DATE:20270230', NO_DATE], ['X-NO-START:', NO_DATE],
    ]) {
      for (const lengths of [['DURATION:PT2H'], ['DURATION:PT2H', 'DURATION:PT5H']]) {
        const stored = record([with_(with_(SERIES, 'DURATION', ...lengths), 'DTSTART', start)]);
        const { client, held } = serverOf(stored);
        await assert.rejects(client.updateCalendarEvent(UID, daily), { name: 'InvalidInputError', message }, start);
        assert.equal(held.get(EVENT_URL)!.data, stored);
      }
    }
  });

  it('refuses new times for a series with an edited occurrence stored with no start', async () => {
    const edited = vevent(at('RECURRENCE-ID', '20270128T090000'), 'DURATION:PT1H', 'SUMMARY:Planning', 'SEQUENCE:3');
    for (const [fields, why] of [
      [{ start: '2027-01-07', end: '2027-01-08' }, /: the start of the edited occurrence of 2027-01-28T09:00:00 cannot be read\. Nothing was changed\.$/],
      [{ start: '2027-01-07T09:00:00', end: '2027-01-07T12:00:00' }, /: the start of the edited occurrence of 2027-01-28T09:00:00 cannot be read\. Nothing was changed\.$/],
      [{ start: '2027-01-07T10:30:00' }, /: the start of the edited occurrence of 2027-01-28T09:00:00 cannot be placed among the series' occurrences, /],
    ] as const) {
      const { client } = serverOf(record([SERIES, edited]));
      await assert.rejects(client.updateCalendarEvent(UID, { series: true, ...fields }), refusal(why));
    }
  });
});

describe('a series with no time zone, cut in two', () => {
  it('has no date in common that is the start of an edited occurrence that cannot be read', async () => {
    const series = vevent('DTSTART:20270107T090000', 'DURATION:PT1H', 'RRULE:INTERVAL=1;FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3');
    const edited = (name: string, start: string) => vevent(`RECURRENCE-ID:${name}T090000`, `DTSTART:${start}`, 'DURATION:PT1H', 'SUMMARY:Planning', 'SEQUENCE:3');
    /** One edited occurrence on each side of the cut. */
    const told = async (first: string, second: string) => {
      const { client } = serverOf(record([series, edited('20270114', first), edited('20270211', second)]), { lists: record([series]) });
      return updateCalendarEventContent(await client.updateCalendarEvent(UID, { fromOccurrence: '2027-01-28T09:00:00', title: 'New' }), '')[0].text;
    };
    assert.match(await told('20270210T090000', '20270210T100000'), / Both series now have an occurrence on 2027-02-10\./);
    const unread = await told('soon', 'later');
    assert.match(unread, /are now a series of their own/);
    assert.doesNotMatch(unread, /Both series/);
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

  it('are refused as a start alone beside a length that cannot be read', async () => {
    const call = changeOne([with_(with_(SERIES, 'DURATION', 'DURATION:SOON'), 'RRULE', 'RRULE:INTERVAL=1;FREQ=WEEKLY')], '2027-01-28T09:00:00', { start: '2027-01-28T10:00:00' }, { lists: record([SERIES]) });
    await assert.rejects(call, refusal(/^The stored length cannot be read, so it cannot be kept\. Pass end as well\. Nothing was changed\.$/));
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

  it('it would one in UTC and one with no time zone, on a host behind UTC', async () => {
    assert.equal(await remakeable('DTSTART:20270107T090000Z', 'DURATION:PT1H', DAILY), true);
    assert.equal(await remakeable('DTSTART:20270107T090000', 'DURATION:PT1H', DAILY), true);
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
