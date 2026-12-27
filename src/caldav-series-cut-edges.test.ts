// A repeating event cut at one of its occurrences, and one occurrence deleted by itself, for records
// stored in forms other clients write or with little left of them: what is written, asked for and refused (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { InvalidInputError } from './coerce.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand, property } from './testing/caldav-expansion.js';
import { EVENT_URL, SYDNEY, UID, at, makeSeriesServer, record, vevent } from './testing/caldav-series-server.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const DAYS = ['0107', '0114', '0121', '0128', '0204', '0211', '0218', '0225'].map(day => `2027${day}`);
const NINE = DAYS.map(day => `${day}T090000`);
/** A line at 9:00 on the nth Thursday from 7 January 2027, counted from 0. */
const on = (name: string, n: number, clock = '090000') => at(name, `${DAYS[n]}T${clock}`);
const iso = (n: number, clock = '09:00:00') => `${DAYS[n].replace(/(\d{4})(\d{2})(\d{2})/, '$1-$2-$3')}T${clock}`;
const HOUR = 'DURATION:PT1H';

const series = (start: string, rule: string, ...lines: string[]) => vevent(start, rule, 'SUMMARY:Planning', 'SEQUENCE:3', ...lines);
const weekly = (rule = 'RRULE:FREQ=WEEKLY', ...lines: string[]) => series(on('DTSTART', 0), rule, HOUR, ...lines);
const edited = (name: string, start: string) => vevent(name, start, HOUR, 'SUMMARY:Edited', 'SEQUENCE:3');
const without = (...ns: number[]) => ns.map(n => on('EXDATE', n));

/** A server that lists the occurrences of any rule, given as `starts`, less the edited ones whose start says nothing, an end that says nothing or is in no known time zone read as an hour on. */
function serve(blocks: string[][], starts: string[]) {
  const made = makeSeriesServer(record(blocks), { starts });
  const dav = (made.client as any).client;
  const read = dav.fetchCalendarObjects;
  dav.fetchCalendarObjects = async (p: any) => {
    if (!p.expand || p.objectUrls) return read(p);
    const { start, end } = p.timeRange;
    made.requests.push(`list ${start} to ${end}`);
    const kept = eventBlocks(made.held.get(EVENT_URL)!.data).filter(block => !block.some(line => /^DTSTART.*:soon$/.test(line)))
      .map(block => block.map(line => (/^DTEND(:soon$|;TZID=Nowhere)/.test(line) ? HOUR : line)));
    const shown = expand(record(kept), starts, Date.parse(start), Date.parse(end));
    return shown.length === 0 ? [] : [{ data: ['BEGIN:VCALENDAR', ...shown.flat(), 'END:VCALENDAR'].join('\r\n'), url: EVENT_URL, etag: '"v0"' }];
  };
  dav.calendarMultiGet = async (p: { objectUrls: string[] }) =>
    p.objectUrls.map(href => ({ href, props: { getetag: '"v0"', calendarData: { _cdata: made.held.get(EVENT_URL)!.data } } }));
  return made;
}

const line = (body: string[], name: string) => property(eventBlocks(body.join('\r\n'))[0], name);

/** Renames the fourth occurrence and every later one, and gives the bodies of the two series that leaves. */
async function cut(blocks: string[][], { from = iso(3), starts = NINE }: { from?: string; starts?: string[] } = {}) {
  const { client, writes } = serve(blocks, starts);
  await client.updateCalendarEvent(UID, { fromOccurrence: from, title: 'New' });
  assert.deepEqual(writes.map(write => write.method), ['create', 'update']);
  return { later: writes[0].body!, earlier: writes[1].body! };
}

/** Deletes one occurrence, and gives the windows the server was asked to list. */
async function deleteOne(blocks: string[][], occurrence: string, starts = NINE) {
  const { client, writes, requests } = serve(blocks, starts);
  await client.deleteCalendarEvent(UID, occurrence);
  assert.equal(writes.length, 1);
  return requests.filter((r): r is string => typeof r === 'string' && r.startsWith('list '));
}

async function refused(blocks: string[][], call: { change?: string; remove?: string; one?: string }, pattern: RegExp, starts = NINE) {
  const { client, writes } = serve(blocks, starts);
  await assert.rejects(async () => (call.change !== undefined ? client.updateCalendarEvent(UID, { fromOccurrence: call.change, title: 'New' })
    : call.one !== undefined ? client.deleteCalendarEvent(UID, call.one) : client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence: call.remove })), (err: unknown) => {
    assert.ok(err instanceof InvalidInputError, `expected InvalidInputError, got ${err}`);
    assert.match(err.message, pattern);
    return true;
  });
  assert.equal(writes.length, 0);
}

describe('the two series a cut leaves', () => {
  it('share out a count that is written first in the rule', async () => {
    for (const rule of ['RRULE:COUNT=8;FREQ=WEEKLY', 'RRULE: COUNT=8;FREQ=WEEKLY']) {
      const { later, earlier } = await cut([weekly(rule)]);
      assert.equal(line(earlier, 'RRULE'), 'RRULE:FREQ=WEEKLY;COUNT=3');
      assert.equal(line(later, 'RRULE'), 'RRULE:FREQ=WEEKLY;COUNT=5');
    }
  });

  it('keep the links of other kinds, whatever else the link lines say', async () => {
    const link = (type: string) => `RELATED-TO;X-KIND=1;RELTYPE=${type}:${type.toLowerCase()}@example.com`;
    const links = (body: string[]) => body.filter(l => l.startsWith('RELATED-TO'));
    const { later, earlier } = await cut([weekly(undefined, link('FIRST'), link('NEXT'), link('PARENT'))]);
    assert.deepEqual(links(earlier), [link('FIRST'), link('PARENT'), 'RELATED-TO;RELTYPE=NEXT:NEW']);
    assert.deepEqual(links(later), [link('NEXT'), link('PARENT'), 'RELATED-TO;RELTYPE=FIRST:first@example.com']);

    // A line with no value is no link of either kind.
    assert.deepEqual(links((await cut([weekly(undefined, 'RELATED-TO;RELTYPE=NEXT')])).earlier), ['RELATED-TO;RELTYPE=NEXT', 'RELATED-TO;RELTYPE=NEXT:NEW']);
  });

  it('each keep their own values of one list of deleted occurrences', async () => {
    const { later, earlier } = await cut([weekly(undefined, at('EXDATE', '20270114T090000,20270121T090000,20270211T090000,20270218T090000'))]);
    assert.equal(line(earlier, 'EXDATE'), at('EXDATE', '20270114T090000,20270121T090000'));
    assert.equal(line(later, 'EXDATE'), at('EXDATE', '20270211T090000,20270218T090000'));
  });

  it('can be written where an earlier occurrence was moved centuries on', async () => {
    const { earlier } = await cut([weekly(), edited(on('RECURRENCE-ID', 1), at('DTSTART', '22000114T100000'))]);
    assert.ok(earlier.includes(at('DTSTART', '22000114T100000')));
  });

  it('end the earlier one on the day before the cut in a year before 100', async () => {
    const days = series('DTSTART;VALUE=DATE:00500107', 'RRULE:FREQ=DAILY', 'DURATION:P1D');
    const { earlier } = await cut([days], { from: '0050-01-10', starts: ['00500107', '00500108', '00500109', '00500110', '00500111'] });
    assert.equal(line(earlier, 'RRULE'), 'RRULE:FREQ=DAILY;UNTIL=00500109T000000Z');
  });

  it('end the earlier one on the day before where the occurrence before the cut was deleted, whatever zone this machine is in', async () => {
    const hostZone = Intl.DateTimeFormat().resolvedOptions().timeZone;
    const hostTz = process.env.TZ;
    process.env.TZ = 'Asia/Tokyo';
    try {
      // 6:00 in Tokyo is the day before in UTC.
      const floating = series('DTSTART:20270107T060000', 'RRULE:FREQ=WEEKLY;UNTIL=20270218T060000Z', HOUR, 'EXDATE:20270121T060000');
      const { earlier } = await cut([floating], { from: '2027-01-28T06:00:00', starts: DAYS.map(day => `${day}T060000`) });
      assert.equal(line(earlier, 'RRULE'), 'RRULE:FREQ=WEEKLY;UNTIL=20270127T235959Z');
      const days = series('DTSTART;VALUE=DATE:20270107', 'RRULE:FREQ=WEEKLY;UNTIL=20270218', 'DURATION:P1D', 'EXDATE;VALUE=DATE:20270121');
      assert.equal(line((await cut([days], { from: '2027-01-28', starts: DAYS })).earlier, 'RRULE'), 'RRULE:FREQ=WEEKLY;UNTIL=20270127T000000Z');
    } finally {
      process.env.TZ = hostZone;
      if (hostTz === undefined) delete process.env.TZ; else process.env.TZ = hostTz;
    }
  });
});

describe('the end of the later series, where it is not in the zone of the start', () => {
  const FROM = '2027-01-28T09:00:00';
  const UTC = NINE.map(start => `${start}Z`);
  const ending = async (start: string, end: string, from = FROM, starts = NINE) => {
    const { later } = await cut([series(start, 'RRULE:FREQ=WEEKLY', end)], { from, starts });
    return line(later, 'DTEND') ?? line(later, 'DURATION');
  };

  it('is a length counted on the configured clock where the end has no zone', async () => {
    assert.equal(await ending(on('DTSTART', 0), 'DTEND:20270107T110000'), 'DURATION:PT2H');
    // 20:00 in Sydney, so an end at 11:00 is before it.
    assert.equal(await ending('DTSTART:20270107T090000Z', 'DTEND:20270107T110000', `${FROM}Z`, UTC), 'DURATION:PT0S');
  });

  it('stays in its own zone where the start has none', async () => {
    assert.equal(await ending('DTSTART:20270107T090000', 'DTEND;TZID=Asia/Tokyo:20270107T090000'), 'DTEND;TZID=Asia/Tokyo:20270128T180000');
  });

  it('is refused where it cannot be read, or is a date beside a time', async () => {
    const utc = (end: string) => [series('DTSTART:20270107T090000Z', 'RRULE:FREQ=WEEKLY', end)];
    await refused(utc('DTEND:soon'), { change: `${FROM}Z` }, /^The stored end cannot be read, so the length cannot be kept\. Pass start and end as well\. Nothing was changed\.$/, UTC);
    await refused([series(on('DTSTART', 0), 'RRULE:FREQ=WEEKLY', 'DTEND;VALUE=DATE:20270108')], { change: FROM },
      /^This event starts on a time and ends on a date.* Change the series first, passing both start and end with series: true\. Nothing was changed\.$/);
  });

  it('is refused where it is in a time zone that cannot be resolved', async () => {
    await refused([series(on('DTSTART', 0), 'RRULE:FREQ=WEEKLY', 'DTEND;TZID=Nowhere/Zone:20270107T100000')], { change: FROM },
      /^"Planning" is a repeating event, but one occurrence of it and every later one cannot be changed here: its end cannot be read\. Nothing was changed\.$/);
  });
});

describe('a cut that is refused', () => {
  const FOUR = 'RRULE:FREQ=WEEKLY;COUNT=4';
  const EXTRA = '2027-02-01T09:00:00';
  /** An edited occurrence on a Monday, which the weekly rule does not give. */
  const extra = edited(at('RECURRENCE-ID', '20270201T090000'), at('DTSTART', '20270201T090000'));
  const NOT_GIVEN = 'that occurrence is an edited one on a date the repeat rule does not give, so the series cannot be cut there\\. ';
  const OTHERS = new RegExp(`${NOT_GIVEN}Pass occurrence in place of fromOccurrence, or name another one`);
  const ALONE = new RegExp(`${NOT_GIVEN}This server cannot delete that one by itself, because no other occurrence is near enough`);

  it('says so of an occurrence more than 36,600 steps on', async () => {
    await refused([series(at('DTSTART', '19200107T090000'), 'RRULE:FREQ=DAILY', HOUR)], { change: iso(1) }, /that occurrence is too far on for this server to work out/);
  });

  it('offers occurrence for a date the rule does not give only where that would be taken', async () => {
    await refused([weekly(), extra], { remove: EXTRA }, OTHERS);
    // The rule gives six, five of them deleted, so one is left.
    await refused([weekly('RRULE:FREQ=WEEKLY;COUNT=6', ...without(0, 1, 2, 3, 4)), extra], { remove: EXTRA }, OTHERS, NINE.slice(0, 6));
    const allGone = weekly(FOUR, ...without(0, 1, 2, 3));
    await refused([allGone, extra], { remove: EXTRA }, ALONE, NINE.slice(0, 4));
    // An edited one with an unreadable start is not one it could find.
    await refused([allGone, extra, edited(on('RECURRENCE-ID', 1), at('DTSTART', 'soon'))], { remove: EXTRA }, ALONE, NINE.slice(0, 4));
  });

  it('tells a last occurrence from one with none left before it', async () => {
    const lastLeft = weekly(FOUR, ...without(0, 1, 2));
    await refused([lastLeft], { change: iso(3) }, /that is its last occurrence\. Pass occurrence in place of fromOccurrence/, NINE.slice(0, 4));
    await refused([lastLeft], { remove: iso(3) }, /every occurrence before that one has been deleted\. To delete every occurrence left, pass series: true/, NINE.slice(0, 4));
    // The edited one is after the cut.
    await refused([weekly(undefined, ...without(0, 1, 2)), edited(on('RECURRENCE-ID', 4), on('DTSTART', 4, '100000'))], { remove: iso(3) }, /every occurrence before that one has been deleted/);
  });
});

describe('deleting one occurrence with few others left', () => {
  const FOUR = 'RRULE:FREQ=WEEKLY;COUNT=4';
  const ONLY = /is the only occurrence left of "Planning", and this server does not leave a series empty/;

  it('looks eight times as far on as the years a yearly rule skips', async () => {
    const lastList = async (rule: string, next: string) => (await deleteOne([weekly(rule)], iso(0), [NINE[0], next]))[4];
    assert.equal(await lastList('RRULE:INTERVAL=3;FREQ=YEARLY', '20300107T090000'), 'list 2027-01-06T08:00:00Z to 2051-01-25T12:00:00Z');
    assert.equal(await lastList('RRULE:FREQ=YEARLY;INTERVAL=12', '20390107T090000'), 'list 2027-01-06T08:00:00Z to 2123-03-21T12:00:00Z');
  });

  it('counts no edited one that starts just where the search ends', async () => {
    // Eight years of 366 days and 14 hours before 2027-01-06T22:00:00Z.
    const other = (start: string) => [weekly(FOUR, ...without(2, 3)), edited(on('RECURRENCE-ID', 1), `DTSTART:${start}`)];
    await refused(other('20181231T080000Z'), { one: iso(0) }, /no other occurrence was found from 2018-12-31 to 2035-01-12, where this server stops looking/, NINE.slice(0, 4));
    await deleteOne(other('20181231T080100Z'), iso(0), NINE.slice(0, 4));
  });

  it('stops looking at the last occurrence, by the clock of the series', async () => {
    const { client, requests } = serve([weekly(FOUR, ...without(1, 2, 3))], NINE.slice(0, 4));
    await assert.rejects(client.deleteCalendarEvent(UID, iso(0)), ONLY);
    assert.equal(requests.at(-1), 'list 2027-01-06T08:00:00Z to 2027-01-28T12:00:00Z');
  });

  it('is done with another one there whose start cannot be read', async () => {
    await deleteOne([weekly(FOUR, ...without(2, 3)), edited(on('RECURRENCE-ID', 1), at('DTSTART', 'soon'))], iso(0), NINE.slice(0, 4));
  });

  it('is refused for the one edited occurrence of a series whose rule ends before its start', async () => {
    await refused([weekly('RRULE:FREQ=WEEKLY;UNTIL=20261231T215959Z'), edited(on('RECURRENCE-ID', 1), on('DTSTART', 2, '110000'))], { one: iso(1) }, ONLY, []);
  });

  it('looks up to two days past the end date of a rule outside the repeat menu, whichever zone that is in', async () => {
    const la = (name: string, day: string) => `${name};TZID=America/Los_Angeles:2027${day}T230000`;
    const blocks = [series(la('DTSTART', '0304'), 'RRULE:UNTIL=20270318T235959;FREQ=WEEKLY;BYSETPOS=1', HOUR, la('EXDATE', '0311'))];
    // The last is at 23:00 in Los Angeles on 18 March, which is 06:00 the next day in UTC.
    const lists = await deleteOne(blocks, '2027-03-05T18:00:00', ['0304', '0311', '0318'].map(day => `2027${day}T230000`));
    assert.equal(lists[2], 'list 2027-03-04T17:00:00Z to 2027-03-20T14:00:00Z');
  });
});
