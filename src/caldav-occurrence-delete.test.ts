// Deleting one occurrence of a repeating event, against a server that lists what is stored (#146).
// Refusals of the series' shape and of the value are tested in caldav-client.test.ts.

import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { fetchCalendarObjects, type DAVClient } from 'tsdav';
import { CalDAVCalendarClient, SeriesWriteError, deleteCalendarEventContent } from './caldav-client.js';
import { InvalidInputError } from './coerce.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand, property, valueOf } from './testing/caldav-expansion.js';
import { makeFakeCalDAVServer } from './testing/caldav-fake-server.js';
import { makeMockDAVClient, scheduleAddressStubs } from './testing/caldav-mock.js';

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
const record = (...blocks: string[][]) => ['BEGIN:VCALENDAR', 'VERSION:2.0', ...blocks.flat(), 'END:VCALENDAR'].join('\r\n');
const at = (name: string, clock: string) => `${name};TZID=${SYDNEY}:${clock}`;

const SERIES = vevent(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Planning', 'SEQUENCE:0');
const THURSDAYS = ['20270107', '20270114', '20270121', '20270128'].map(day => `${day}T090000`);
/** The fourth, moved to 14:00 on its own. */
const FOURTH_EDITED = vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T140000'), 'DURATION:PT1H', 'SUMMARY:Planning', 'SEQUENCE:1');

type OnPut = (land: (as?: string) => void, sent: string, attempt: number) => unknown;
const lands: OnPut = (land) => { land(); return { status: 204 }; };

/** `shows` replaces what the server lists, `puts` being how many writes it has had; `addresses` are this account's own. */
interface ServerOptions {
  onPut?: OnPut;
  shows?: (blocks: string[][], puts: number) => string[][] | undefined;
  addresses?: string[];
}

function makeServer(stored: string, starts: string[], { onPut = lands, shows = blocks => blocks, addresses = [`mailto:${LOGIN}`] }: ServerOptions = {}) {
  const held = { data: stored, etag: '"v0"' };
  const puts: PutParams[] = [];
  const windows: Array<{ start: string; end: string }> = [];
  const client = new CalDAVCalendarClient({ username: LOGIN, password: 'x' });
  (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: CAL_URL }], {
    ...scheduleAddressStubs(addresses),
    fetchOverride: ((...request) => makeFakeCalDAVServer({ [CAL_URL]: [{ href: EVENT_URL, ...held }] }).fetch(...request)) as typeof globalThis.fetch,
    fetchCalendarObjects: mock.fn(async (p: FetchParams) => {
      if (p.objectUrls) return fetchCalendarObjects(p as Parameters<typeof fetchCalendarObjects>[0]);
      if (!p.expand) return [{ ...held, url: EVENT_URL }];
      windows.push(p.timeRange!);
      const blocks = shows(expand(held.data, starts, Date.parse(p.timeRange!.start), Date.parse(p.timeRange!.end)), puts.length);
      if (blocks === undefined) throw new Error('socket hang up');
      return blocks.length === 0 ? [] : [{ data: ['BEGIN:VCALENDAR', ...blocks.flat(), 'END:VCALENDAR'].join('\r\n'), url: EVENT_URL, etag: held.etag }];
    }),
    updateCalendarObject: mock.fn(async (p: PutParams) => {
      puts.push(p);
      const sent = p.calendarObject.data as string;
      return onPut((as = sent) => { held.data = as; held.etag = `"v${puts.length}"`; }, sent, puts.length);
    }),
  });
  return { client, held, puts, windows };
}

/** Delete one that must be accepted, and give the blocks as sent, the write's own stamps replaced. */
async function deletes(stored: string, starts: string[], occurrence: string, options: ServerOptions = {}) {
  const server = makeServer(stored, starts, options);
  const result = await server.client.deleteCalendarEvent(UID, occurrence).catch((err: Error) => assert.fail(`refused: ${err.message}`));
  assert.equal(result.occurrence?.failure, undefined);
  assert.equal(server.puts.length, 1);
  const sent = server.puts[0].calendarObject.data as string;
  const blocks = eventBlocks(sent.replace(/^(DTSTAMP|LAST-MODIFIED):(?!20261225T000000Z)\d{8}T\d{6}Z/gm, '$1:now'));
  return { ...server, result, sent, blocks, text: deleteCalendarEventContent(result, '')[0].text };
}

/** Refused before anything is written. */
async function refuses(stored: string, starts: string[], occurrence: string, message: RegExp | string, options: ServerOptions = {}) {
  const server = makeServer(stored, starts, options);
  await assert.rejects(() => server.client.deleteCalendarEvent(UID, occurrence), (err: unknown) => {
    assert.ok(err instanceof InvalidInputError, `expected InvalidInputError, got ${err}`);
    if (typeof message === 'string') assert.equal(err.message, message);
    else assert.match(err.message, message);
    assert.match(err.message, /Nothing was deleted\./);
    return true;
  });
  assert.equal(server.puts.length, 0);
  return server;
}

/** Blocks with their lines in one order, since where a new line lands says nothing about the event. */
const sorted = (blocks: string[][]) => blocks.map(b => [...b].sort());
const inserted = (block: string[], ...lines: string[]) => [...block.slice(0, -1), ...lines, 'END:VEVENT'];
const swapped = (block: string[], from: string, to: string) => {
  assert.ok(block.some(l => l.includes(from)), `the fixture holds ${from}`);
  return block.map(l => l.replace(from, to));
};
/** What a block becomes where the write raises the number. */
const raised = (block: string[], sequence: number, ...lines: string[]) => [
  ...block.slice(0, -1).filter(l => !l.startsWith('DTSTAMP') && !l.startsWith('SEQUENCE')), 'DTSTAMP:now', 'LAST-MODIFIED:now', `SEQUENCE:${sequence}`, ...lines, 'END:VEVENT'];

const FOURTH = '2027-01-28T09:00:00';
const instant = (iso: string) => new Date(iso).toISOString().replace(/[-:]|\.\d{3}/g, '');
/** The rows the calendar server lists of what is now stored: the start each occurrence had, by where it is. */
const listed = (data: string, starts: string[]) => expand(data, starts, Date.parse('2026-01-01'), Date.parse('2110-01-01')).map(b => valueOf(property(b, 'DTSTART')!));

describe('deleting one occurrence: what is stored', () => {
  // Measured in the web app on 26 December 2026.
  it('an edited one: its block goes, and its original start is excluded', async () => {
    const { blocks, text } = await deletes(record(SERIES, FOURTH_EDITED), THURSDAYS, FOURTH);
    assert.deepEqual(sorted(blocks), sorted([raised(SERIES, 2, at('EXDATE', '20270128T090000'))]));
    assert.match(text, /Excluded occurrence: 2027-01-28T09:00:00 \(written in zone "Australia\/Sydney"\)\. It had been edited on its own, and what it had of its own is only in previousICalendar\.$/);
  });

  it('the first one: an exclusion at the series\' start, which stays, as does the count', async () => {
    const { blocks, text } = await deletes(record(SERIES), THURSDAYS, '2027-01-07T09:00:00');
    assert.deepEqual(sorted(blocks), sorted([raised(SERIES, 1, at('EXDATE', '20270107T090000'))]));
    assert.doesNotMatch(text, /edited on its own/);
  });

  it('the number and the stamps move at the first change to one occurrence, and not at a later delete', async () => {
    const once = inserted(SERIES, at('EXDATE', '20270107T090000'));
    const { blocks } = await deletes(record(once), THURSDAYS, FOURTH);
    assert.deepEqual(sorted(blocks), sorted([inserted(once, at('EXDATE', '20270128T090000'))]));
    // Blocks that differ are given one number all the same.
    const levelled = (await deletes(record(SERIES, FOURTH_EDITED), THURSDAYS, '2027-01-14T09:00:00')).blocks;
    assert.deepEqual(sorted(levelled), sorted([inserted(swapped(SERIES, 'SEQUENCE:0', 'SEQUENCE:1'), at('EXDATE', '20270114T090000')), FOURTH_EDITED]));
  });

  const DAYS = ['20270107', '20270114', '20270121', '20270128'];
  const frames: Array<{ of: string; name: (start: string) => string; starts: string[]; own: string; named: (day: number) => string }> = [
    { of: 'a zoned', name: start => `;TZID=${SYDNEY}:${start}`, starts: THURSDAYS, own: 'T140000', named: d => `2027-01-${d}T09:00:00` },
    { of: 'an all-day', name: start => `;VALUE=DATE:${start}`, starts: DAYS, own: '', named: d => `2027-01-${d}` },
    { of: 'a UTC', name: start => `:${start}Z`, starts: THURSDAYS.map(t => `${t}Z`), own: 'T140000', named: d => `2027-01-${d}T09:00:00Z` },
    { of: 'a floating', name: start => `:${start}`, starts: THURSDAYS, own: 'T140000', named: d => `2027-01-${d}T09:00:00` },
  ];
  for (const { of, name, starts, own, named } of frames) {
    it(`any occurrence of ${of} series, in the series' own form, one after another down to the last`, async () => {
      const clock = (day: string) => name(`${day}${of === 'an all-day' ? '' : 'T090000'}`);
      const length = of === 'an all-day' ? 'DURATION:P1D' : 'DURATION:PT1H';
      const series = vevent(`DTSTART${clock('20270107')}`, length, 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Planning', 'SEQUENCE:0');
      const moved = vevent(`RECURRENCE-ID${clock('20270121')}`, `DTSTART${name(`20270123${own}`)}`, length, 'SUMMARY:Own', 'SEQUENCE:0');
      let data = record(series, moved);
      // The first, then the edited one, then an unedited one; one is left, which is not deleted.
      for (const [day, sequence] of [['07', 0], ['21', 1], ['14', 1]] as const) {
        const { sent, result } = await deletes(data, starts, named(day as unknown as number));
        const [master] = eventBlocks(sent);
        assert.ok(master.includes(`EXDATE${clock(`202701${day}`)}`), master.join('\n'));
        assert.ok(master.includes(`SEQUENCE:${sequence}`), master.join('\n'));
        assert.equal(result.occurrence?.wasEdited, day === '21' ? true : undefined);
        data = sent;
      }
      assert.equal(eventBlocks(data).length, 1);
      await refuses(data, starts, named(28), new RegExp(`^occurrence "${named(28)}" is the only occurrence left of "Planning", and this server does not leave a series empty\\. Nothing was deleted\\. To delete the whole series, pass series: true in place of occurrence\\.$`));
    });
  }

  it('a later one, once the first has been deleted or edited', async () => {
    const without = inserted(SERIES, at('EXDATE', '20270107T090000'));
    const editedFirst = vevent(at('RECURRENCE-ID', '20270107T090000'), at('DTSTART', '20270108T140000'), 'DURATION:PT1H', 'SUMMARY:Own', 'SEQUENCE:1');
    for (const [series, ...edited] of [[without], [SERIES, editedFirst]]) {
      const { blocks } = await deletes(record(series, ...edited), THURSDAYS, '2027-01-14T09:00:00');
      assert.ok(blocks[0].includes(at('EXDATE', '20270114T090000')));
      assert.equal(blocks.length, 1 + edited.length);
    }
  });

  it('one the series already excludes, which its own block brought back, gets no second exclusion', async () => {
    const both = inserted(SERIES, at('EXDATE', '20270128T090000'));
    const { blocks } = await deletes(record(both, FOURTH_EDITED), THURSDAYS, FOURTH);
    assert.deepEqual(sorted(blocks), sorted([raised(both, 2)]));
  });

  it('a time zone definition nothing uses any more goes, and the others stay as they are', async () => {
    const definition = (zone: string) => ['BEGIN:VTIMEZONE', `TZID:${zone}`, 'BEGIN:STANDARD', 'DTSTART:19700101T000000', 'TZOFFSETFROM:+0900', 'TZOFFSETTO:+0900', 'END:STANDARD', 'END:VTIMEZONE'];
    const tokyo = swapped(FOURTH_EDITED, `DTSTART;TZID=${SYDNEY}`, 'DTSTART;TZID=Asia/Tokyo');
    const { sent } = await deletes(record(definition(SYDNEY), definition('Asia/Tokyo'), SERIES, tokyo), THURSDAYS, FOURTH);
    assert.ok(!sent.includes('TZID:Asia/Tokyo'));
    assert.ok(sent.includes(definition(SYDNEY).join('\r\n')));
    // One nothing used before is not this call's to take out, whether or not a block goes.
    for (const edited of [[], [FOURTH_EDITED], [tokyo]]) {
      const { sent: kept } = await deletes(record(definition(SYDNEY), definition('Europe/Paris'), definition('Asia/Tokyo'), SERIES, ...edited), THURSDAYS, FOURTH);
      assert.ok(kept.includes(definition('Europe/Paris').join('\r\n')));
      assert.equal(kept.includes('TZID:Asia/Tokyo'), !edited.includes(tokyo));
    }
  });

  it('no block\'s default reminders end', async () => {
    const flag = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE';
    const { blocks, puts } = await deletes(record(inserted(SERIES, flag), inserted(FOURTH_EDITED, flag)), THURSDAYS, '2027-01-14T09:00:00');
    assert.ok(blocks.every(b => b.includes(flag)));
    assert.equal(puts[0].headers?.['X-Cyrus-rewrite-usedefaultalerts'], 'F');
  });

  it('one the clocks push later is named by where it falls, and excluded at the series\' own clock', async () => {
    const nightly = vevent(at('DTSTART', '20270926T023000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=3', 'SUMMARY:Backup', 'SEQUENCE:0');
    const { blocks } = await deletes(record(nightly), ['20270926T023000', '20271003T023000', '20271010T023000'], '2027-10-03T03:30:00');
    assert.ok(blocks[0].includes(at('EXDATE', '20271003T023000')));
  });

  it('an edited one of an all-day series stored as a clock with no zone', async () => {
    const camp = vevent('DTSTART;VALUE=DATE:20270201', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Camp', 'SEQUENCE:0');
    const own = vevent('RECURRENCE-ID;VALUE=DATE:20270208', 'DTSTART:20270208T133000', 'DURATION:P1D', 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE', 'SUMMARY:Stocktake', 'SEQUENCE:0');
    const { blocks } = await deletes(record(camp, own), ['20270201', '20270208', '20270215', '20270222'], '2027-02-08');
    assert.deepEqual(sorted(blocks), sorted([raised(camp, 1, 'EXDATE;VALUE=DATE:20270208')]));
  });
});

describe('deleting one of two occurrences at one start', () => {
  /** The third, moved onto the second's start. */
  const JOINED = vevent(at('RECURRENCE-ID', '20270121T090000'), at('DTSTART', '20270114T090000'), 'DURATION:PT1H', 'SUMMARY:Joined', 'SEQUENCE:1');
  const RENAMED = vevent(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '20270114T090000'), 'DURATION:PT1H', 'SUMMARY:Renamed', 'SEQUENCE:1');
  const [SECOND, THIRD] = ['2027-01-14T09:00:00', '2027-01-21T09:00:00'];
  const titles = (data: string) => expand(data, THURSDAYS, Date.parse('2027-01-01'), Date.parse('2027-02-01')).map(b => `${valueOf(property(b, 'DTSTART')!)} ${valueOf(property(b, 'SUMMARY')!)}`);
  const others = [`${instant('2027-01-06T22:00:00Z')} Planning`, `${instant('2027-01-27T22:00:00Z')} Planning`];
  const second = instant('2027-01-13T22:00:00Z');

  it('the hidden one, not edited, by its original start: the one in front stays', async () => {
    const { sent, blocks } = await deletes(record(SERIES, JOINED), THURSDAYS, SECOND);
    assert.ok(blocks[0].includes(at('EXDATE', '20270114T090000')));
    assert.deepEqual(titles(sent), [others[0], `${second} Joined`, others[1]]);
  });

  it('the hidden one, edited, by its original start: the one in front stays', async () => {
    const stored = record(SERIES, RENAMED, JOINED);
    assert.deepEqual(titles(stored), [others[0], `${second} Joined`, others[1]], 'the premise: the server lists one of the two');
    const { sent, blocks } = await deletes(stored, THURSDAYS, SECOND);
    assert.deepEqual(sorted(blocks), sorted([raised(SERIES, 2, at('EXDATE', '20270114T090000')), raised(JOINED, 2)]));
    assert.deepEqual(titles(sent), [others[0], `${second} Joined`, others[1]]);
  });

  it('the one in front: the one it hid is listed, edited or not', async () => {
    for (const [behind, title] of [[[], 'Planning'], [[RENAMED], 'Renamed']] as const) {
      const { sent } = await deletes(record(SERIES, ...behind, JOINED), THURSDAYS, THIRD);
      assert.deepEqual(titles(sent), [others[0], `${second} ${title}`, others[1]]);
    }
  });

  it('the one in front, where the rule is not one this server can step', async () => {
    const odd = swapped(SERIES, 'FREQ=WEEKLY;COUNT=4', 'FREQ=WEEKLY;BYSETPOS=1;BYDAY=TH;COUNT=4');
    const { sent } = await deletes(record(odd, JOINED), THURSDAYS, THIRD);
    assert.deepEqual(titles(sent), [others[0], `${second} Planning`, others[1]]);
    // The hidden one cannot be told from one that is not there.
    await refuses(record(odd, JOINED), THURSDAYS, SECOND, /another occurrence of the series is stored at the same start, and the calendar server shows only one of them/);
  });

  it('one edited away from a start another took, stored before it: the other is still listed', async () => {
    const away = vevent(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '20270115T140000'), 'DURATION:PT1H', 'SUMMARY:Away', 'SEQUENCE:1');
    const both = vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270114T090000'), 'DURATION:PT1H', 'SUMMARY:Third there', 'SEQUENCE:1');
    // With the last of these gone nothing would be listed at that start, in the order they are stored.
    const { sent } = await deletes(record(SERIES, JOINED, away, both), THURSDAYS, FOURTH);
    assert.deepEqual(titles(sent), [others[0], `${second} Joined`, `${instant('2027-01-15T03:00:00Z')} Away`]);
  });

  it('a hidden one the write did not take is seen, though the server\'s own list never changes', async () => {
    const { client, puts } = makeServer(record(SERIES, JOINED), THURSDAYS, { onPut: () => ({ status: 204 }) });
    await assert.rejects(() => client.deleteCalendarEvent(UID, SECOND), /^SeriesWriteError: Nothing was deleted: .* still lists that occurrence\. The series is stored as it was\.$/);
    assert.equal(puts.length, 1);
  });

  it('is no success where the server then lists nothing and holds the record as it was: the other one is known only from that record', async () => {
    const weekly = swapped(SERIES, ';COUNT=4', '');
    const joined = vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270114T090000'), 'DURATION:PT1H', 'SUMMARY:Joined', 'SEQUENCE:1');
    const silent = (blocks: string[][], puts: number) => (puts === 0 ? blocks : []);
    // The second already excludes it, and only its own block brought it back.
    for (const series of [weekly, inserted(weekly, at('EXDATE', '20270128T090000'))]) {
      const fails = (onPut: OnPut, message: RegExp) => assert.rejects(() => makeServer(record(series, joined), THURSDAYS, { onPut, shows: silent }).client.deleteCalendarEvent(UID, FOURTH), message);
      await fails(() => ({ status: 204 }), /^SeriesWriteError: Nothing was deleted: .* because after the write the calendar server does not hold it as deleted\. The series is stored as it was\.$/);
      await fails(() => ({ status: 412 }), /^SeriesWriteError: .* server returned 412.*\. Nothing was deleted: the series read as unchanged just afterwards\.$/);
      // Stored, the other one is the server's to list, and it lists nothing.
      await fails(lands, /^SeriesWriteError: Nothing was deleted: .* shows another occurrence of the series changed too\. The series was put back as it was\.$/);
    }
  });

  it('the blocks keep their order where none is removed', async () => {
    // In another order the server would list one at 14 January.
    const away = vevent(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '20270115T140000'), 'DURATION:PT1H', 'SUMMARY:Away', 'SEQUENCE:1');
    const { blocks } = await deletes(record(SERIES, JOINED, away), THURSDAYS, '2027-01-07T09:00:00');
    assert.deepEqual(blocks.map(b => property(b, 'SUMMARY')), ['SUMMARY:Planning', 'SUMMARY:Joined', 'SUMMARY:Away']);
  });

  it('one more at the edited one\'s start than the rule gives there is not taken for one it hid', async () => {
    const extra = ['BEGIN:VEVENT', 'DTSTART:20270128T030000Z', 'DTEND:20270128T040000Z', 'RECURRENCE-ID:20270128T030000Z', 'SUMMARY:Planning', 'END:VEVENT'];
    const { client } = makeServer(record(SERIES, FOURTH_EDITED), THURSDAYS, { shows: (blocks, puts) => (puts === 1 ? [...blocks, extra] : blocks) });
    await assert.rejects(() => client.deleteCalendarEvent(UID, FOURTH), /shows another occurrence of the series changed too\. The series was put back as it was\.$/);
  });
});

describe('deleting one occurrence: another must be found first', () => {
  const yearly = (start: string, rule = 'FREQ=YEARLY') => vevent(`DTSTART;VALUE=DATE:${start}`, 'DURATION:P1D', `RRULE:${rule}`, 'SUMMARY:Leap', 'SEQUENCE:0');
  const widest = (windows: Array<{ start: string; end: string }>) => Math.max(...windows.map(w => (Date.parse(w.end) - Date.parse(w.start)) / 86_400_000));

  it('a dense series is not expanded far', async () => {
    const daily = vevent(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', 'RRULE:FREQ=DAILY', 'SUMMARY:Daily', 'SEQUENCE:0');
    const { windows } = await deletes(record(daily), ['07', '08', '09', '10'].map(d => `202701${d}T090000`), '2027-01-08T09:00:00');
    assert.ok(widest(windows) < 21, `${widest(windows)} days`);
  });

  it('eight years on, across 2100, which has no 29 February', async () => {
    const leap = ['20920229', '20960229', '21040229'];
    const { windows } = await deletes(record(inserted(yearly('20920229'), 'EXDATE;VALUE=DATE:20920229')), leap, '2096-02-29');
    assert.ok(widest(windows) > 8 * 365);
    // The same the other way.
    await deletes(record(inserted(yearly('20960229', 'FREQ=YEARLY;UNTIL=21050101T000000Z'))), leap.slice(1), '2104-02-29');
  });

  it('eight times the interval of a yearly rule, and no further', async () => {
    const stored = record(yearly('20280229', 'FREQ=YEARLY;INTERVAL=3'));
    await deletes(stored, ['20280229', '20400229'], '2028-02-29');
    await refuses(stored, ['20280229', '20530101'], '2028-02-29', 'occurrence "2028-02-29" of "Leap" cannot be deleted by itself here: no other occurrence was found before 2052-03-18, where this server stops looking, '
      + 'so the series could be left empty. Nothing was deleted. To delete the whole series, pass series: true in place of occurrence.');
    // Not times the interval of any other rule.
    await refuses(record(yearly('20280229', 'FREQ=DAILY;INTERVAL=4000')), ['20280229', '20390211'], '2028-02-29', /found before 2036-03-06, where/);
  });

  it('on both sides, and the message says so where the series started before that', async () => {
    const sparse = record(inserted(yearly('20280201', 'FREQ=DAILY;INTERVAL=4000'), 'EXDATE;VALUE=DATE:20280201'));
    await refuses(sparse, ['20280201', '20390114', '20491227'], '2039-01-14', /no other occurrence was found from 2031-01-08 to 2047-01-20, where this server stops looking/);
  });

  it('a rule that matches no date but the start is not said to have one occurrence left', async () => {
    await refuses(record(yearly('20270822', 'FREQ=YEARLY;BYMONTH=2;BYMONTHDAY=30')), ['20270822'], '2027-08-22', /no other occurrence was found before 2035-08-28/);
    // Its end says where to stop.
    await refuses(record(yearly('20270822', 'FREQ=YEARLY;BYMONTH=2;BYMONTHDAY=30;UNTIL=20300101T000000Z')), ['20270822'], '2027-08-22', /is the only occurrence left of "Leap"/);
  });

  it('never past the year 9999', async () => {
    const { windows } = await refuses(record(yearly('99960229', 'FREQ=YEARLY;INTERVAL=2000000000')), ['99960229'], '9996-02-29', /no other occurrence was found before 9999-12-31, where/);
    assert.ok(windows.every(w => /^\d{4}-/.test(w.start) && /^\d{4}-/.test(w.end)));
  });

  it('an edited one moved away counts, where it now is', async () => {
    const far = vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20290601T090000'), 'DURATION:PT1H', 'SUMMARY:Far', 'SEQUENCE:1');
    const rest = inserted(SERIES, ...['14', '21'].map(d => at('EXDATE', `202701${d}T090000`)));
    const { sent } = await deletes(record(rest, far), THURSDAYS, '2027-01-07T09:00:00');
    assert.deepEqual(listed(sent, THURSDAYS), [instant('2029-05-31T23:00:00Z')]);
  });

  it('an answer that cannot be used on the way refuses', async () => {
    await refuses(record(SERIES), THURSDAYS, FOURTH, /cannot be used: the answer holds an occurrence whose date cannot be read/,
      { shows: blocks => (blocks.length > 1 ? [...blocks, ['BEGIN:VEVENT', 'DTSTART:soon', 'END:VEVENT']] : blocks) });
  });
});

describe('deleting one occurrence: refusals of its own', () => {
  const twice = (start: string) => (blocks: string[][]) => blocks.flatMap(b => (property(b, 'RECURRENCE-ID') === `RECURRENCE-ID:${instant(start)}` ? [b, b] : [b]));

  it('one the server lists twice, but not one beside another it lists twice', async () => {
    await refuses(record(SERIES), THURSDAYS, FOURTH, /cannot be used: the answer holds one occurrence more than once\./, { shows: twice('2027-01-27T22:00:00Z') });
    await deletes(record(SERIES), THURSDAYS, FOURTH, { shows: twice('2027-01-20T22:00:00Z') });
  });

  it('not for an end this server cannot read, which stops an update', async () => {
    const ends = swapped(SERIES, 'DURATION:PT1H', at('DTEND', '20270107T100000'));
    const shows = (blocks: string[][]) => blocks.map(b => b.map(l => l.replace(/^DTEND:.*/, 'DTEND:soon')));
    await deletes(record(ends), THURSDAYS, FOURTH, { shows });
    await assert.rejects(() => makeServer(record(ends), THURSDAYS, { shows }).client.updateCalendarEvent(UID, { occurrence: FOURTH, title: 'x' }), /The end of that occurrence cannot be read/);
  });

  it('two edited copies of it', async () => {
    await refuses(record(SERIES, FOURTH_EDITED, FOURTH_EDITED), THURSDAYS, FOURTH, /cannot be deleted here: it stores more than one edited copy of that occurrence\./);
  });

  it('a number this server cannot raise, even where this delete would not raise it', async () => {
    const stuck = inserted(swapped(SERIES, 'SEQUENCE:0', 'SEQUENCE:2147483647'), at('EXDATE', '20270107T090000'));
    await refuses(record(stuck), THURSDAYS, FOURTH, /cannot be deleted here: the revision number stored on it is not one this server can raise\./);
  });

  it('a series with guests, or someone else\'s; not one this account organises alone, nor an email reminder', async () => {
    const ours = `ORGANIZER:mailto:${LOGIN}`;
    await refuses(record(inserted(SERIES, ours, 'ATTENDEE:mailto:guest@example.com')), THURSDAYS, FOURTH, /cannot be deleted here: it has guests, and one occurrence of an event with guests cannot yet be deleted here\./);
    await refuses(record(inserted(SERIES, 'ORGANIZER:mailto:host@example.com')), THURSDAYS, FOURTH, /cannot be deleted here: someone else organises it, and this server does not yet delete one occurrence of an invitation\./);
    const { puts } = await deletes(record(inserted(SERIES, ours)), THURSDAYS, FOURTH);
    assert.equal(puts[0].headers?.['Scheduling-Enabled'], 'F');
    await deletes(record(inserted(SERIES, 'BEGIN:VALARM', 'ACTION:EMAIL', 'TRIGGER:-PT15M', `ATTENDEE:mailto:${LOGIN}`, 'SUMMARY:x', 'DESCRIPTION:x', 'END:VALARM')), THURSDAYS, FOURTH);
  });
});

describe('deleting one occurrence: judged by a reading after the write', () => {
  const STORED = record(SERIES, FOURTH_EDITED);
  const text = 'occurrence "2027-01-28T09:00:00" of "Planning"';
  const reminded = (blocks: string[][]) => blocks.map(b => (b.some(l => l.startsWith('RECURRENCE-ID:20270120')) ? inserted(b, 'BEGIN:VALARM', 'ACTION:DISPLAY', 'TRIGGER:-PT5M', 'DESCRIPTION:x', 'END:VALARM') : b));

  it('another occurrence\'s reminders changed: the earlier record is put back, and the call fails', async () => {
    const { client, held, puts } = makeServer(STORED, THURSDAYS, { shows: (blocks, n) => (n === 0 ? blocks : reminded(blocks)) });
    await assert.rejects(() => client.deleteCalendarEvent(UID, FOURTH),
      { name: 'SeriesWriteError', message: `Nothing was deleted: ${text} could not be deleted as asked, because after the write the calendar server shows another occurrence of the series changed too. The series was put back as it was.` });
    assert.equal(held.data, STORED);
    assert.deepEqual(puts[1].headers, puts[0].headers);
    assert.equal(puts[1].calendarObject.etag, '"v1"', 'only what this call wrote is written over');
  });

  const cases: Array<[string, ServerOptions, string]> = [
    ['still listed, and not put back', { onPut: (land, _, n) => { if (n === 1) land(STORED.replace('SUMMARY:Planning', 'SUMMARY:Elsewhere')); return { status: 204 }; } },
      `Not removed: the calendar server still lists ${text} after the write, and the series was not shown to be put back as it was. It may now carry an exclusion for 2027-01-28T09:00:00 (written in zone "Australia/Sydney"), which may have removed a different occurrence; check the series with list_calendar_events.`],
    ['gone, another one changed, and not put back', { onPut: (land, _, n) => { if (n === 1) land(); return { status: n === 1 ? 204 : 412 }; }, shows: (blocks, n) => (n === 0 ? blocks : reminded(blocks)) },
      `Not confirmed: after the write that deletes ${text} the calendar server shows another occurrence of the series changed too, and the series was not shown to be put back as it was; check it with list_calendar_events.`],
    ['the reading fails', { shows: (blocks, n) => (n === 0 ? blocks : undefined) },
      'Not confirmed: the series "Planning" now carries an exclusion for 2027-01-28T09:00:00 (written in zone "Australia/Sydney"), but the read that would confirm it failed, so whether occurrence "2027-01-28T09:00:00" is gone is unknown; check the series with list_calendar_events.'],
    ['the write gave an error, and the reading fails', { onPut: () => { throw new Error('socket hang up'); }, shows: (blocks, n) => (n === 0 ? blocks : undefined) },
      `Not confirmed: the write that deletes ${text} gave an error (CalDAV request failed: "socket hang up"), and the read that would confirm it failed, so what became of it is unknown; check the series with list_calendar_events.`],
  ];
  for (const [label, options, failure] of cases) {
    it(`${label}: the result leads with that, and carries the record`, async () => {
      const result = await makeServer(STORED, THURSDAYS, options).client.deleteCalendarEvent(UID, FOURTH);
      assert.equal(result.occurrence?.failure, failure);
      const [said, extra] = deleteCalendarEventContent(result, '');
      assert.ok(said.text.startsWith(failure));
      assert.match(said.text, /It had been edited on its own/);
      assert.equal(JSON.parse(extra.text).previousICalendar, `${STORED}\r\n`);
    });
  }

  it('a write that gave an error but was stored is a success, and one that was not is an error carrying the record', async () => {
    await deletes(STORED, THURSDAYS, FOURTH, { onPut: (land) => { land(); return { status: 504 }; } });
    await assert.rejects(() => makeServer(STORED, THURSDAYS, { onPut: () => ({ status: 504 }) }).client.deleteCalendarEvent(UID, FOURTH), (err: unknown) => {
      assert.ok(err instanceof SeriesWriteError);
      assert.match(err.message, /The series read as unchanged just afterwards, but the write may still land/);
      assert.equal(err.previousICalendar, `${STORED}\r\n`);
      return true;
    });
  });

  const recovers = (call: Promise<unknown>, message: RegExp | string) => assert.rejects(call, (err: unknown) => {
    assert.ok(err instanceof SeriesWriteError, `expected SeriesWriteError, got ${err}`);
    if (typeof message === 'string') assert.equal(err.message, message);
    else assert.match(err.message, message);
    assert.equal(err.previousICalendar, `${STORED}\r\n`);
    return true;
  });
  // A request sent twice on its way can be stored the first time and refused the second.
  for (const status of [400, 403, 404, 409, 412, 429]) {
    for (const [which, occurrence] of [['an edited one', FOURTH], ['an unedited one', '2027-01-14T09:00:00']]) {
      it(`a ${status} to ${which}, stored all the same: a success with the record, and a retry says it is already deleted`, async () => {
        const { client, puts } = makeServer(STORED, THURSDAYS, { onPut: (land) => { land(); return { status }; } });
        const result = await client.deleteCalendarEvent(UID, occurrence).catch((err: Error) => assert.fail(`refused: ${err.message}`));
        assert.equal(result.occurrence?.failure, undefined);
        assert.equal(result.occurrence?.previousICalendar, `${STORED}\r\n`);
        await assert.rejects(client.deleteCalendarEvent(UID, occurrence), /is already deleted: the series excludes it\. Nothing was deleted\./);
        assert.equal(puts.length, 1);
      });

      it(`a ${status} to ${which}, not stored: the refusal, with the record`, async () => {
        const { client, puts } = makeServer(STORED, THURSDAYS, { onPut: () => ({ status }) });
        await recovers(client.deleteCalendarEvent(UID, occurrence),
          new RegExp(`^Failed to delete one occurrence: server returned ${status}.*\\. Nothing was deleted: the series read as unchanged just afterwards\\.$`));
        assert.equal(puts.length, 1);
      });

      it(`a ${status} to ${which}, with something else stored: not confirmed, with the record`, async () => {
        const { client, puts } = makeServer(STORED, THURSDAYS, { onPut: (land, sent) => { land(sent.replace(/SUMMARY:Planning/, 'SUMMARY:Elsewhere')); return { status }; } });
        const result = await client.deleteCalendarEvent(UID, occurrence).catch((err: Error) => assert.fail(`refused: ${err.message}`));
        assert.match(result.occurrence?.failure ?? '', new RegExp(`^Not confirmed: the write that deletes .* gave an error \\(.*${status}.*\\), and after it the calendar server shows another occurrence of the series changed too, so what became of it is unknown; `));
        assert.equal(result.occurrence?.previousICalendar, `${STORED}\r\n`);
        assert.equal(puts.length, 1, 'what is stored may not be this call\'s write');
      });
    }
  }

  it('"Nothing was deleted" after the write carries the record, put back or never changed', async () => {
    await recovers(makeServer(STORED, THURSDAYS, { shows: (blocks, n) => (n === 0 ? blocks : reminded(blocks)) }).client.deleteCalendarEvent(UID, FOURTH), /^Nothing was deleted: .* The series was put back as it was\.$/);
    await recovers(makeServer(STORED, THURSDAYS, { onPut: () => ({ status: 204 }) }).client.deleteCalendarEvent(UID, FOURTH), /^Nothing was deleted: .* The series is stored as it was\.$/);
  });
});

it('one is said to have moved by where a listing shows it, not by its digits', async () => {
  const starts = ['05', '06', '07', '08', '09', '10', '11', '12'].map(d => `202701${d}T233000`);
  const series = vevent('DTSTART:20270105T233000', 'DURATION:PT30M', 'RRULE:FREQ=DAILY;COUNT=8', 'SUMMARY:Nightly', 'SEQUENCE:0');
  const on = '2027-01-08T23:30:00';
  // Sydney is 11 hours ahead: the first has the floating clock's digits and is shown elsewhere, the second the reverse.
  for (const [own, now] of [['20270108T233000Z', '2027-01-09T10:30:00'], ['20270108T123000Z', undefined]] as const) {
    const edited = vevent('RECURRENCE-ID:20270108T233000', `DTSTART:${own}`, 'DURATION:PT30M', 'SUMMARY:e', 'SEQUENCE:0');
    const { client } = makeServer(record(series, edited), starts);
    const row = (await client.getCalendarEvents(undefined, 50, '2027-01-04', '2027-01-15')).events.find(e => e.title === 'e');
    assert.equal(row?.start, now ?? on, 'the premise: where a listing shows it');
    const expected = { on, title: 'e', ...(now && { now }) };
    assert.deepEqual((await client.planCalendarDelete(UID, undefined, undefined, on)).occurrence, expected);
    assert.deepEqual((await client.planCalendarUpdate(UID, { occurrence: on, title: 'x' })).occurrence, expected);
    assert.equal((await client.planCalendarUpdate(UID, { fromOccurrence: on, title: 'x' })).series?.from?.now, now);
  }
});

it('a dry run says which occurrence, its own title and where it is, and writes nothing', async () => {
  const { client, puts } = makeServer(record(SERIES, swapped(FOURTH_EDITED, 'SUMMARY:Planning', 'SUMMARY:Own\\, long')), THURSDAYS);
  const plan = async (occurrence: string) => (await client.planCalendarDelete(UID, undefined, undefined, occurrence)).occurrence;
  assert.deepEqual(await plan(FOURTH), { on: FOURTH, title: 'Own, long', now: '2027-01-28T14:00:00' });
  assert.deepEqual(await plan('2027-01-07T09:00:00'), { on: '2027-01-07T09:00:00', title: 'Planning' });
  assert.equal(puts.length, 0);
});

// Every way of having deleted some of the first three, with at most one edited, on three kinds of series.
it('fromOccurrence on the last one points at occurrence exactly where occurrence takes it', async () => {
  const tally: Record<string, number> = {};
  const frames = [
    { rule: 'FREQ=WEEKLY;COUNT=4', name: (start: string) => `;TZID=${SYDNEY}:${start}`, starts: THURSDAYS },
    { rule: 'FREQ=WEEKLY;COUNT=4', name: (start: string) => `:${start}`, starts: THURSDAYS },
    // About ten years apart, so none is near enough to another at its own start.
    { rule: 'FREQ=WEEKLY;INTERVAL=520;COUNT=4', name: (start: string) => `:${start}`, starts: ['20270107', '20361225', '20461213', '20561130'].map(d => `${d}T090000`) },
  ];
  for (const { rule, name, starts } of frames) {
    for (let mask = 0; mask < 8; mask++) {
      const deleted = starts.slice(0, 3).filter((_, i) => mask & (1 << i)).map(start => `EXDATE${name(start)}`);
      const series = vevent(`DTSTART${name(starts[0])}`, 'DURATION:PT1H', `RRULE:${rule}`, ...deleted, 'SUMMARY:Planning', 'SEQUENCE:1');
      const edits = starts.flatMap(from => [...starts, from.replace('T09', 'T14')].map(to => vevent(`RECURRENCE-ID${name(from)}`, `DTSTART${name(to)}`, 'DURATION:PT1H', 'SUMMARY:Own', 'SEQUENCE:1')));
      for (const edit of [undefined, ...edits]) {
        const stored = record(series, ...(edit ? [edit] : []));
        const last = starts[3].replace(/^(....)(..)(..)T(..)(..)(..)$/, '$1-$2-$3T$4:$5:$6');
        const refusal = await makeServer(stored, starts).client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence: last }).then(() => assert.fail('accepted'), (err: Error) => err.message);
        const taken = await makeServer(stored, starts).client.deleteCalendarEvent(UID, last).then(r => r.occurrence?.failure ?? 'taken', (err: Error) => err.message);
        const said = /Pass occurrence in place/.test(refusal) ? 'occurrence' : /delete it in Fastmail/.test(refusal) ? 'Fastmail' : /pass series: true in place/.test(refusal) ? 'series' : refusal;
        assert.equal(said === 'occurrence', taken === 'taken', `${stored}\n${refusal}\n${taken}`);
        if (said === 'series') assert.match(taken, /pass series: true in place/);
        tally[said] = (tally[said] ?? 0) + 1;
      }
    }
  }
  assert.deepEqual(Object.keys(tally).sort(), ['Fastmail', 'occurrence', 'series'], JSON.stringify(tally));
});

describe('one never edited is never said to have moved', () => {
  const days = ['05', '06', '07', '08', '09', '10', '11', '12'].map(d => `202701${d}`);
  const timed = days.map(d => `${d}T090000`);
  const frames: Array<[of: string, start: string, starts: string[], on: string, told: string]> = [
    ['a floating', 'DTSTART:20270105T090000', timed, '2027-01-08T09:00:00', '2027-01-08T09:00:00 (floating, no time zone)'],
    ['a zoned', at('DTSTART', '20270105T090000'), timed, '2027-01-08T09:00:00', '2027-01-08T09:00:00 (written in zone "Australia/Sydney")'],
    // 09:00 UTC is 20:00 in Sydney.
    ['a UTC', 'DTSTART:20270105T090000Z', timed.map(t => `${t}Z`), '2027-01-08T20:00:00', '2027-01-08T20:00:00 (written in UTC as 2027-01-08T09:00:00Z)'],
    ['an all-day', 'DTSTART;VALUE=DATE:20270105', days, '2027-01-08', '2027-01-08 (all-day, no time component)'],
  ];
  for (const [of, start, starts, on, told] of frames) {
    const stored = record(vevent(start, of === 'an all-day' ? 'DURATION:P1D' : 'DURATION:PT30M', 'RRULE:FREQ=DAILY;COUNT=8', 'SUMMARY:Standup', 'SEQUENCE:0'));

    it(`${of} series: the prompt shows the date named`, async () => {
      const { client } = makeServer(stored, starts);
      assert.deepEqual((await client.planCalendarDelete(UID, undefined, undefined, on)).occurrence, { on, title: 'Standup' });
      assert.deepEqual((await client.planCalendarUpdate(UID, { occurrence: on, title: 'x' })).occurrence, { on, title: 'Standup' });
      assert.equal((await client.planCalendarUpdate(UID, { fromOccurrence: on, title: 'x' })).series?.from?.now, undefined);
    });

    it(`${of} series: the result names the date deleted`, async () => {
      const { text } = await deletes(stored, starts, on);
      assert.ok(text.endsWith(`Excluded occurrence: ${told}.`), text);
    });
  }
});

describe('fromOccurrence on the last one, and how far off another may be', () => {
  async function asked(stored: string, starts: string[], last: string) {
    const refusal = async (call: Promise<unknown>) => call.then(() => 'taken', (err: Error) => err.message);
    const { client } = makeServer(stored, starts);
    return {
      from: await refusal(client.planCalendarDelete(UID, undefined, undefined, undefined, last)),
      change: await refusal(client.planCalendarUpdate(UID, { fromOccurrence: last, title: 'x' })),
      one: await refusal(client.planCalendarDelete(UID, undefined, undefined, last)),
    };
  }
  const every = (interval: number, count: number, ...lines: string[]) =>
    record(vevent(at('DTSTART', '20270401T090000'), 'DURATION:PT1H', `RRULE:FREQ=DAILY;INTERVAL=${interval};COUNT=${count}`, ...lines, 'SUMMARY:Planning', 'SEQUENCE:0'));
  const TAKES = /Pass occurrence in place of fromOccurrence/;
  const CANNOT = /This server cannot delete that one by itself, because no other occurrence is near enough for it to find: delete it in Fastmail/;

  it('both go by one bound, the hours at each end of it included', async () => {
    // 2,928 days on the clock, and an hour more in fact: daylight saving ended between them.
    const inside = await asked(every(2928, 2), ['20270401T090000', '20350407T090000'], '2035-04-07T09:00:00');
    assert.match(inside.from, TAKES);
    assert.equal(inside.one, 'taken');
    const outside = await asked(every(2929, 2), ['20270401T090000', '20350408T090000'], '2035-04-08T09:00:00');
    assert.match(outside.from, CANNOT);
    assert.match(outside.one, /no other occurrence was found/);
    // A change needs no other one near it.
    assert.match(outside.change, TAKES);
  });

  it('one that started before the bound is not near, though it was still on at it', async () => {
    const { from, one } = await asked(every(2929, 2).replace('DURATION:PT1H', 'DURATION:P3D'), ['20270401T090000', '20350408T090000'], '2035-04-08T09:00:00');
    assert.match(from, CANNOT);
    assert.match(one, /no other occurrence was found/);
  });

  it('a deleted one is not another, and an exclusion by date alone deletes none from a timed series', async () => {
    // At 11:00 in Sydney, midnight UTC, which is where that date alone would be placed.
    const starts = ['20270401T110000', '20341130T110000', '20420731T110000'];
    for (const [line, from, one] of [[at('EXDATE', '20341130T110000'), CANNOT, /no other occurrence was found/], ['EXDATE;VALUE=DATE:20341130', TAKES, /^taken$/]] as const) {
      const said = await asked(every(2800, 3, line).replace('20270401T090000', '20270401T110000'), starts, '2042-07-31T11:00:00');
      assert.match(said.from, from);
      assert.match(said.one, one);
    }
  });
});
