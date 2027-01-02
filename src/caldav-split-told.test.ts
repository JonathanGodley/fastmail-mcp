// What a change from one occurrence of a repeating event on leaves and says at the edges: the
// record of the new series, what the occurrence it starts at keeps, and the dates both series are on (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { eventBlocks, expand } from './testing/caldav-expansion.js';
import { SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent } from './testing/caldav-series-server.js';
import { FOURTH, SERIES, THURSDAYS } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const with_ = (block: string[], start: string, ...lines: string[]) => block.flatMap(line => (line.startsWith(start) ? lines : [line]));
/** The fourth occurrence as edited by itself, with these lines after its name. */
const fourth = (...lines: string[]) => vevent(at('RECURRENCE-ID', '20270128T090000'), ...lines, 'SEQUENCE:3');
const AT_ITS_OWN = at('DTSTART', '20270128T090000');
const title = 'New';

// The stub server expands a rule by its spelling, and a length that cannot be read breaks it: with this one it goes by `lists` alone.
const UNLISTED = with_(SERIES, 'RRULE', 'RRULE:INTERVAL=1;FREQ=WEEKLY');
interface Options { starts?: string[]; from?: string; lists?: string }
/** `lists` is the record the server lists occurrences from, where it is not the stored one. */
function serverOf(stored: string, { starts = THURSDAYS, lists = stored }: Options) {
  return makeSeriesServer(stored, { starts, shows: () => expand(lists, starts, -Infinity, Infinity) });
}
async function plan(stored: string, fields: UpdateEventFields, options: Options = {}) {
  const { client } = serverOf(stored, options);
  return (await client.planCalendarUpdate(UID, { fromOccurrence: options.from ?? FOURTH, ...fields })).series!;
}
/** The record of the new series, unfolded, its new event id replaced. */
async function created(stored: string, fields: UpdateEventFields, options: Options = {}): Promise<{ data: string; blocks: string[][] }> {
  const { client, held } = serverOf(stored, options);
  const { split } = await client.updateCalendarEvent(UID, { fromOccurrence: options.from ?? FOURTH, ...fields });
  const sent = [...held].find(([url]) => url.includes(encodeURIComponent(split!.newEventId)) || url.includes(split!.newEventId))![1].data;
  const data = sent.replace(/\r?\n[ \t]/g, '').replaceAll(split!.newEventId, 'NEW');
  return { data: sent, blocks: eventBlocks(data.replace(/\r?\n/g, '\r\n')) };
}
const links = (block: string[]) => block.filter(line => line.startsWith('RELATED-TO'));

describe('the record of the series a change makes', () => {
  it('links to the first series of the chain, not to an event it is related to in another way', async () => {
    const { blocks } = await created(record([inserted(SERIES, 'RELATED-TO;RELTYPE=PARENT:parent@example.com')]), { title });
    assert.deepEqual(links(blocks[0]), ['RELATED-TO;RELTYPE=PARENT:parent@example.com', `RELATED-TO;RELTYPE=FIRST:${UID}`]);
  });

  it('links without the space stored after an id', async () => {
    const own = await created(record([with_(SERIES, 'UID', `UID:${UID} `)]), { title });
    assert.deepEqual(links(own.blocks[0]), [`RELATED-TO;RELTYPE=FIRST:${UID}`]);
    const chained = await created(record([inserted(SERIES, 'RELATED-TO;RELTYPE=FIRST:first@example.com ')]), { title });
    assert.deepEqual(links(chained.blocks[0]), ['RELATED-TO;RELTYPE=FIRST:first@example.com']);
  });

  it('has a time zone definition as long as one can be where an edited occurrence is further on', async () => {
    const definition = ['BEGIN:VTIMEZONE', `TZID:${SYDNEY}`, 'TZUNTIL:20270401T000000Z', 'BEGIN:STANDARD', 'DTSTART:20260405T030000', 'TZOFFSETFROM:+1100', 'TZOFFSETTO:+1000', 'END:STANDARD', 'END:VTIMEZONE'];
    const far = vevent(at('RECURRENCE-ID', '20270204T090000'), at('DTSTART', '21400107T090000'), 'DURATION:PT1H', 'SUMMARY:Reunion', 'SEQUENCE:3');
    const { data } = await created(record([with_(SERIES, 'RRULE', 'RRULE:FREQ=WEEKLY;COUNT=8'), far], definition), { title });
    assert.match(data, /TZUNTIL:2127/);
  });

  it('is sent without any of the reminders the server supplied, whatever the line endings', async () => {
    const supplied = (uid: string, ...more: string[]) => ['BEGIN:VALARM', `UID:${uid}`, 'TRIGGER;RELATED=START:-PT10M', 'ACTION:DISPLAY', ...more, 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE', 'END:VALARM'];
    const own = ['BEGIN:VALARM', 'UID:own', 'TRIGGER;RELATED=START:-PT1H', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
    const FOLLOWS = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE';
    const stored = record([inserted(UNLISTED, FOLLOWS, ...supplied('one'), ...own, ...supplied('two', 'DESCRIPTION:Reminder', 'X-NOTE:a'))]);
    for (const lineEnding of ['\r\n', '\n']) {
      const { blocks } = await created(stored.replaceAll('\r\n', lineEnding), { title }, { lists: stored });
      assert.deepEqual(blocks[0].filter((_, i, all) => i >= all.indexOf('BEGIN:VALARM') && i <= all.lastIndexOf('END:VALARM')), own, JSON.stringify(lineEnding));
    }
  });
});

describe('a cut that would leave the first occurrence of the new series ending after the year 9999', () => {
  const UTC_STARTS = ['20270106', '20270113', '20270120', '20270127', '20270203'].map(day => `${day}T220000Z`);
  const DATES = ['20270107', '20270114', '20270121', '20270128', '20270204'];
  /** The series with its own start and end or length, which the stub server lists by a length it can count with. */
  const ending = (start: string, ...ends: string[]) => with_(with_(UNLISTED, 'DTSTART', start), 'DURATION', ...ends);
  const START = at('DTSTART', '20270107T090000');
  const FORMS: Array<{ what: string; start?: string; end: string; starts?: string[]; from?: string }> = [
    { what: 'an end in UTC', end: 'DTEND:99991231T230000Z' },
    { what: 'an end in UTC that falls at the first moment past it', end: 'DTEND:99991211T000000Z' },
    { what: 'an end in the series\' zone', end: at('DTEND', '99991231T230000') },
    { what: 'an end in another zone', end: 'DTEND;TZID=America/New_York:99991231T060000' },
    { what: 'a length in days', end: 'DURATION:P2912060D' },
    { what: 'a length in hours', end: 'DURATION:PT69889440H' },
    { what: 'a series in UTC', start: 'DTSTART:20270106T220000Z', end: 'DTEND:99991231T230000Z', starts: UTC_STARTS },
    { what: 'a series with no zone', start: 'DTSTART:20270107T090000', end: 'DTEND:99991231T230000' },
    { what: 'an all-day series', start: 'DTSTART;VALUE=DATE:20270107', end: 'DTEND;VALUE=DATE:99991231', starts: DATES, from: '2027-01-28' },
    { what: 'an all-day series with a length', start: 'DTSTART;VALUE=DATE:20270107', end: 'DURATION:P2912060D', starts: DATES, from: '2027-01-28' },
  ];
  const ALL_DAY = FORMS.find(({ what }) => what === 'an all-day series')!;
  const far = ({ start = START, end, starts = THURSDAYS, from = FOURTH }: Omit<typeof FORMS[number], 'what'>) => {
    const listed = with_(ending(start, start.includes('VALUE=DATE') ? 'DURATION:P1D' : 'DURATION:PT1H'), 'RRULE', 'RRULE:FREQ=WEEKLY');
    const { client, writes } = serverOf(record([ending(start, end)]), { starts, lists: record([listed]) });
    return {
      writes,
      update: (fields: UpdateEventFields) => client.updateCalendarEvent(UID, { fromOccurrence: from, ...fields }),
      planned: (fields: UpdateEventFields) => client.planCalendarUpdate(UID, { fromOccurrence: from, ...fields }),
      remove: () => client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence: from }),
    };
  };
  const timesIn = (body: string[] | undefined) => eventBlocks(body!.join('\r\n'))[0].filter(line => /^(DTSTART|DTEND|DURATION)/.test(line));
  const REFUSED = {
    name: 'InvalidInputError',
    message: '"Planning" is a repeating event, but one occurrence of it and every later one cannot be changed here: the first occurrence of the new series would end after the year 9999. '
      + 'Pass an earlier start, or both start and end. Nothing was changed.',
  };

  for (const { what, ...form } of FORMS) {
    it(`is refused with nothing written: ${what}`, async () => {
      const { update, planned, writes } = far(form);
      await assert.rejects(update({ title }), REFUSED);
      await assert.rejects(planned({ title }), REFUSED);
      assert.deepEqual(writes, []);
    });
  }

  it('is refused as that, and goes by what the call gives or deletes, though the calendar server lists that occurrence with an end past it', async () => {
    const lists = record([with_(ending(START, 'DURATION:PT1H'), 'RRULE', 'RRULE:FREQ=WEEKLY')]);
    for (const listed of ['DTEND:100000121T230000Z', 'DURATION:PT251607171600S']) {
      const served = () => makeSeriesServer(record([ending(START, 'DTEND:99991231T230000Z')]), {
        starts: THURSDAYS, shows: () => expand(lists, THURSDAYS, -Infinity, Infinity).map(block => with_(block, 'DTEND', listed)),
      });
      const [refused, changed, ended] = [served(), served(), served()];
      await assert.rejects(refused.client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, title }), REFUSED, listed);
      await changed.client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, start: '2027-01-28T10:00:00', end: '2027-01-28T11:00:00' });
      await ended.client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence: FOURTH });
      assert.deepEqual([refused, changed, ended].map(({ writes }) => writes.map(write => write.method)), [[], ['create', 'update'], ['update']], listed);
    }
  });

  it('is refused at the last day of the year 9999 of an all-day series, one with no end, or an end before its start, included', async () => {
    const starts = ['99991210', '99991217', '99991224', '99991231'];
    for (const ends of [['DTEND;VALUE=DATE:99991211'], ['DTEND;VALUE=DATE:99991209'], []]) {
      const series = ending('DTSTART;VALUE=DATE:99991210', ...ends);
      const { client, writes } = serverOf(record([series]), { starts, lists: record([with_(ending('DTSTART;VALUE=DATE:99991210', 'DURATION:P1D'), 'RRULE', 'RRULE:FREQ=WEEKLY')]) });
      await assert.rejects(client.updateCalendarEvent(UID, { fromOccurrence: '9999-12-31', title }), REFUSED, ends[0]);
      assert.deepEqual(writes, []);
    }
  });

  it('is not what a series whose length cannot be read is refused as', async () => {
    const { update, writes } = far({ end: 'DURATION:SOON' });
    await update({ title });
    assert.deepEqual(timesIn(writes[0].body), [at('DTSTART', '20270128T090000'), 'DURATION:SOON']);
  });

  it('is refused with a new start alone, whether the stored length or the start is what is too much', async () => {
    for (const end of ['DTEND:99991231T120000Z', at('DTEND', '99991231T230000')]) {
      const { update, writes } = far({ end });
      await assert.rejects(update({ start: '2027-01-28T10:00:00' }), REFUSED, end);
      assert.deepEqual(writes, []);
    }
    for (const end of ['DURATION:PT1H', 'DURATION:P1D']) {
      const { update, writes } = far({ end });
      await assert.rejects(update({ start: '9999-12-31T23:30:00' }), REFUSED, end);
      assert.deepEqual(writes, []);
    }
    const shorter = fourth(AT_ITS_OWN, 'DURATION:PT10M', 'SUMMARY:Planning');
    await assert.rejects(plan(record([SERIES, shorter]), { start: '9999-12-31T23:30:00' }), REFUSED);
  });

  it('takes both a start and an end, and tells of the length there was', async () => {
    for (const [form, given, times, before] of [
      [{ end: 'DTEND:99991231T120000Z' }, { start: '2027-01-28T10:00:00', end: '2027-01-28T11:00:00' }, [at('DTSTART', '20270128T100000'), 'DURATION:PT1H'], '2912071 days 14 hours'],
      [ALL_DAY, { start: '2027-01-28', end: '2027-01-30' }, ['DTSTART;VALUE=DATE:20270128', 'DURATION:P2D'], '2912071 days'],
    ] as const) {
      const { update, writes } = far(form);
      assert.equal((await update(given)).series!.length!.before, before);
      assert.deepEqual(timesIn(writes[0].body), times);
    }
  });

  it('takes a start early enough for the end to be in the year 9999, as the refusal says', async () => {
    const { update, writes } = far({ end: 'DTEND:99991231T120000Z' });
    await update({ start: '2027-01-01T09:00:00' });
    assert.deepEqual(timesIn(writes[0].body), [at('DTSTART', '20270101T090000'), 'DURATION:PT69889718H']);
    const allDay = far(ALL_DAY);
    await allDay.update({ start: '2027-01-01' });
    assert.deepEqual(timesIn(allDay.writes[0].body), ['DTSTART;VALUE=DATE:20270101', 'DURATION:P2912071D']);
  });

  it('goes on with an end that is still in the year 9999, in the form it was stored in', async () => {
    const { update, writes } = far({ end: 'DTEND:99991210T120000Z' });
    await update({ title });
    assert.deepEqual(timesIn(writes[0].body), [at('DTSTART', '20270128T090000'), 'DTEND:99991231T120000Z']);
  });

  it('leaves the end of the original as it is stored, where both start and end are passed or the later ones are deleted', async () => {
    for (const { what, ...form } of FORMS) {
      const [cut, ended] = [far(form), far(form)];
      await cut.update(what.includes('all-day') ? { start: '2027-01-28', end: '2027-01-29' } : { start: '2027-01-28T10:00:00', end: '2027-01-28T11:00:00' });
      await ended.remove();
      for (const written of [cut.writes[1], ended.writes[0]]) assert.deepEqual(timesIn(written.body), [form.start ?? START, form.end], what);
    }
  });

  it('says that nothing changes where the call passes what the series has', async () => {
    const { update, writes } = far({ end: 'DTEND:99991231T120000Z' });
    assert.deepEqual((await update({ title: 'Planning' })).unchanged, { of: 'series' });
    assert.deepEqual(writes, []);
    // Its first occurrence was renamed by itself.
    const own = fourth(AT_ITS_OWN, 'DURATION:PT1H', 'SUMMARY:Offsite');
    const lists = record([with_(ending(START, 'DURATION:PT1H'), 'RRULE', 'RRULE:FREQ=WEEKLY'), own]);
    const { unchanged } = await serverOf(record([ending(START, 'DTEND:99991231T120000Z'), own]), { lists }).client.planCalendarUpdate(UID, { fromOccurrence: FOURTH, start: '2027-01-28T09:00:00' });
    assert.deepEqual(unchanged, { of: 'series' });
  });
});

describe('what the occurrence a change starts at keeps, where it was edited by itself', () => {
  const keeps = async (blocks: string[][], fields: UpdateEventFields, options?: Options) => {
    const keep = (await plan(record(blocks), fields, options)).from!.keeps;
    return keep && { what: keep.what, ...(keep.now ? { now: keep.now } : {}) };
  };
  const LONG = fourth(AT_ITS_OWN, 'DURATION:PT2H', 'SUMMARY:Planning');

  it('is not its length where the call says nothing of one', async () => {
    assert.equal(await keeps([SERIES, LONG], { title }), undefined);
  });

  it('is its length where the call passes an end that keeps the series\' length', async () => {
    assert.deepEqual(await keeps([SERIES, LONG], { start: '2027-01-28T11:00:00', end: '2027-01-28T12:00:00' }), { what: ['length'] });
  });

  it('is told without its length where a move alone changes how long its day is', async () => {
    // A day long by the calendar, which is 23 hours over the night the clocks go forward.
    const starts = ['20270923', '20270930', '20271007'].map(day => `${day}T090000`);
    const series = with_(with_(SERIES, 'DTSTART', at('DTSTART', starts[0])), 'EXDATE');
    const own = vevent(at('RECURRENCE-ID', starts[1]), at('DTSTART', starts[1]), 'DURATION:P1D', 'SUMMARY:Planning', 'SEQUENCE:3');
    assert.equal(await keeps([series, own], { start: '2027-10-02T09:00:00' }, { starts, from: '2027-09-30T09:00:00' }), undefined);
  });

  it('is told where its length, or that of the series, cannot be read', async () => {
    assert.deepEqual(await keeps([UNLISTED, fourth(AT_ITS_OWN, 'DURATION:SOON', 'SUMMARY:Offsite')], { title }, { lists: record([SERIES, fourth(AT_ITS_OWN, 'DURATION:PT1H', 'SUMMARY:Offsite')]) }), { what: ['title'] });
    const later = at('DTSTART', '20270128T140000');
    assert.deepEqual(await keeps([UNLISTED, fourth(later, 'DURATION:SOON', 'SUMMARY:Planning')], { start: '2027-01-28T10:00:00' }, { lists: record([SERIES, fourth(later, 'DURATION:PT1H', 'SUMMARY:Planning')]) }), { what: ['start'] });
    assert.deepEqual(await keeps([with_(UNLISTED, 'DURATION', 'DURATION:SOON'), fourth(later, 'DURATION:PT1H', 'SUMMARY:Planning')], { start: '2027-01-28T10:00:00', end: '2027-01-28T11:00:00' },
      { lists: record([SERIES, fourth(later, 'DURATION:PT1H', 'SUMMARY:Planning')]) }), { what: ['start'] });
  });

  it('is nothing where it is named by a day its zone skipped, and a move takes the start of the series to another', async () => {
    // Samoa had no 30 December 2011, so the occurrence of that day is at 9:00 on the 31st.
    const apia = (name: string, clock: string) => `${name};TZID=Pacific/Apia:${clock}`;
    const starts = ['20111216', '20111223', '20111230', '20120106'].map(day => `${day}T090000`);
    const weekly = with_(with_(SERIES, 'DTSTART', apia('DTSTART', starts[0])), 'EXDATE');
    const own = vevent(apia('RECURRENCE-ID', starts[2]), apia('DTSTART', starts[2]), 'DURATION:PT1H', 'SUMMARY:Offsite', 'SEQUENCE:3');
    setDefaultTimezone('Pacific/Apia');
    try {
      const told = async (start: string) => (await plan(record([weekly, own], []), { title, start }, { starts, from: '2011-12-31T09:00:00' })).from!.keeps;
      assert.deepEqual(await told('2011-12-31T10:00:00'), { what: ['title'], under: '2011-12-31T10:00:00' });
      assert.equal(await told('2012-01-01T09:00:00'), undefined);
    } finally {
      setDefaultTimezone(SYDNEY);
    }
  });

  it('is nothing where it goes with the series to another time zone, and is listed among those with a new start', async () => {
    const { from, zone } = await plan(record([SERIES, fourth(AT_ITS_OWN, 'DURATION:PT1H', 'SUMMARY:Planning', 'LOCATION:Room 2')]),
      { start: '2027-01-28T09:00:00', end: '2027-01-28T10:00:00', timeZone: 'Australia/Brisbane' });
    assert.equal(from!.keeps, undefined);
    assert.deepEqual(zone!.retimed, [{ of: FOURTH, start: '2027-01-28T10:00:00' }]);
  });

  it('is a start told once, not again in the list of edited occurrences a switch to all-day leaves', async () => {
    const other = vevent(at('RECURRENCE-ID', '20270204T090000'), at('DTSTART', '20270206T140000'), 'DURATION:PT1H', 'SUMMARY:Planning', 'SEQUENCE:3');
    const { from, switched } = await plan(record([SERIES, fourth(at('DTSTART', '20270130T140000'), 'DURATION:PT1H', 'SUMMARY:Planning'), other]), { start: '2027-01-28' });
    assert.equal(from!.keeps?.now?.start, '2027-01-30');
    assert.deepEqual(switched!.edited, [{ of: '2027-02-04T09:00:00', start: '2027-02-06' }]);
  });

  describe('on the night daylight saving starts', () => {
    const starts = ['20271001', '20271002', '20271003', '20271004'];
    const cut = async (clock: string, name: string, from: string, start: string) => {
      const clocks = starts.map(day => `${day}T${clock}`);
      const series = with_(with_(with_(SERIES, 'DTSTART', at('DTSTART', clocks[0])), 'EXDATE'), 'RRULE', 'RRULE:FREQ=DAILY');
      const edited = vevent(at('RECURRENCE-ID', `20271003T${name}`), at('DTSTART', `20271003T${name}`), 'DURATION:PT1H', 'SUMMARY:Offsite', 'SEQUENCE:3');
      return (await plan(record([series, edited]), { start, title }, { starts: clocks, from })).from!;
    };

    it('is told of the first one of the new series, with the start it then has where it is stored at the later clock of the skipped hour', async () => {
      for (const [name, now] of [['023000', {}], ['033000', { now: { start: '2027-10-03T05:00:00' } }]] as const) {
        assert.deepEqual((await cut('023000', name, '2027-10-03T03:30:00', '2027-10-03T04:00:00')).keeps, { what: ['title'], ...now, under: '2027-10-03T04:00:00' }, name);
      }
    });

    it('is not told of an occurrence that a move puts on the start of the series', async () => {
      assert.equal((await cut('090000', '100000', '2027-10-03T09:00:00', '2027-10-03T02:30:00')).keeps, undefined);
    });
  });
});

describe('the dates both series are on', () => {
  const days = (from: number, to: number, clock: string) => Array.from({ length: to - from + 1 }, (_, i) => `202701${String(from + i).padStart(2, '0')}T${clock}`);
  const daily = (line: string, ...more: string[]) => vevent(line, 'DURATION:PT30M', 'RRULE:FREQ=DAILY', 'SUMMARY:Medicine', 'SEQUENCE:3', ...more);

  it('are the days a series with no time zone has, whatever the hour', async () => {
    const { from } = await plan(record([daily('DTSTART:20270107T200000')], []), { start: '2027-01-10T20:00:00' }, { starts: days(7, 20, '200000'), from: '2027-01-12T20:00:00' });
    assert.deepEqual(from!.bothOn, { count: 2, first: ['2027-01-10', '2027-01-11'] });
  });

  it('are listed in order, that of an edited occurrence among them', async () => {
    const early = vevent(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '20270111T140000'), 'DURATION:PT30M', 'SUMMARY:Medicine', 'SEQUENCE:3');
    const { from } = await plan(record([daily(at('DTSTART', '20270107T090000')), early]), { start: '2027-01-09T09:00:00' }, { starts: days(7, 20, '090000'), from: '2027-01-12T09:00:00' });
    assert.deepEqual(from!.bothOn, { count: 3, first: ['2027-01-09', '2027-01-10', '2027-01-11'] });
  });

  it('are none where the new series starts after its rule has ended', async () => {
    const { from, pastEnd } = await plan(record([with_(SERIES, 'RRULE', 'RRULE:FREQ=WEEKLY;UNTIL=20270225T125959Z')]), { start: '2027-03-04T09:00:00' });
    assert.equal(from!.bothOn, undefined);
    assert.ok(pastEnd);
  });

  describe('where the configured clock is 25 hours ahead of the series\'', () => {
    const hostZone = Intl.DateTimeFormat().resolvedOptions().timeZone;
    const hostTz = process.env.TZ;
    before(() => { process.env.TZ = 'UTC'; setDefaultTimezone('Pacific/Kiritimati'); });
    after(() => {
      setDefaultTimezone(SYDNEY);
      process.env.TZ = hostZone;
      if (hostTz === undefined) delete process.env.TZ; else process.env.TZ = hostTz;
    });

    it('are dates on the configured clock', async () => {
      // 23:10 there is shown as 00:10 two days later.
      const PAGO = 'Pacific/Pago_Pago';
      const { from } = await plan(record([daily(`DTSTART;TZID=${PAGO}:20270107T231000`)], []), { start: '2027-01-13T23:40:00' }, { starts: days(7, 20, '231000'), from: '2027-01-14T00:10:00' });
      assert.deepEqual(from!.bothOn, { count: 1, first: ['2027-01-13'] });
    });
  });
});
