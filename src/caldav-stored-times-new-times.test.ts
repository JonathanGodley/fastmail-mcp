// Stored times at the edges of what this server takes: read and changed (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { parseCalendarObject } from './caldav-event-parse.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { makeFakeCalDAVServer, makeFakeServerDAVClient } from './testing/caldav-fake-server.js';
import {
  CAL_URL, EVENT_URL, LOGIN, SYDNEY, UID, at, record, vevent,
} from './testing/caldav-series-server.js';
import { SERIES } from './testing/series-calls.js';
import {
  change, NEW_YORK, refusal, serverOf, timesOf, with_,
} from './testing/caldav-stored-times-helpers.js';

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
