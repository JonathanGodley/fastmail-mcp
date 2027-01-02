// The offset a stored time zone definition gives, and the change to one occurrence that is refused
// where that is not the one its zone's name has (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { definitionOffsetMs } from './caldav-zone-offset.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { expand } from './testing/caldav-expansion.js';
import { EVENT_URL, LOGIN, SYDNEY, UID, inserted, makeSeriesServer, record, type SeriesServerOptions } from './testing/caldav-series-server.js';
import { ANN, FOURTH, ORGANIZER, SERIES, THURSDAYS } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const HOUR = 60 * 60 * 1000;
const part = (kind: string, ...lines: string[]) => [`BEGIN:${kind}`, ...lines, `END:${kind}`];
const definition = (...parts: string[][]) => ['BEGIN:VTIMEZONE', 'TZID:Test/Zone', ...parts.flat(), 'END:VTIMEZONE'].join('\n');
/** The offset at the start of 2027, in hours. */
const offsetOf = (...parts: string[][]) => {
  const ms = definitionOffsetMs(definition(...parts), Date.UTC(2027, 0, 1));
  return ms === undefined ? undefined : ms / HOUR;
};
const TEN = ['TZOFFSETFROM:+1000', 'TZOFFSETTO:+1000'];
const VALID = part('STANDARD', 'DTSTART:19900101T000000', ...TEN);

describe('the offset a stored time zone definition gives', () => {
  it('reads a change to the minute and second it is stated at', () => {
    const data = definition(part('STANDARD', 'DTSTART:20250101T123456', 'TZOFFSETFROM:+0000', 'TZOFFSETTO:+0100'));
    const change = Date.UTC(2025, 0, 1, 12, 34, 56);
    assert.equal(definitionOffsetMs(data, change - 1000), undefined);
    assert.equal(definitionOffsetMs(data, change), HOUR);
  });

  it('is the one of the part whose change came last, each on the clock before it', () => {
    // 02:00 UTC and 15:00 UTC on one day, though the second has the earlier clock.
    const first = part('STANDARD', 'DTSTART:20200101T120000', 'TZOFFSETFROM:+1000', 'TZOFFSETTO:-1000');
    const second = part('DAYLIGHT', 'DTSTART:20200101T050000', 'TZOFFSETFROM:-1000', 'TZOFFSETTO:-0900');
    assert.equal(offsetOf(first, second), -9);
    assert.equal(offsetOf(second, first), -9);
  });

  it('is not known where two parts change to different ones at one moment, unless a later change settles it', () => {
    const change = (to: string, year = 2020) => part('STANDARD', `DTSTART:${year}0101T000000`, 'TZOFFSETFROM:+0000', `TZOFFSETTO:${to}`);
    const [one, two, three] = ['+0100', '+0200', '+0300'].map(to => change(to));
    for (const parts of [[one, two], [two, one], [one, two, one], [one, two, three]]) assert.equal(offsetOf(...parts), undefined);
    assert.equal(offsetOf(one, one), 1);
    const later = change('+0400', 2021);
    for (const parts of [[one, two, later], [later, one, two], [one, later, two]]) assert.equal(offsetOf(...parts), 4);
  });

  it('is not known where any part lacks an offset or a start', () => {
    for (const lines of [
      ['DTSTART:19700101T000000', 'TZOFFSETFROM:+1000'],
      ['DTSTART:19700101T000000', 'TZOFFSETTO:+1000'],
      ['DTSTART:19700101T000000'],
      TEN,
    ]) assert.equal(offsetOf(part('STANDARD', ...lines), VALID), undefined, lines.join());
  });

  it('is not known where a start is more than a plain clock, and a space after one is no part of it', () => {
    for (const start of ['19700101T000000Z', '119700101T000000']) assert.equal(offsetOf(part('STANDARD', `DTSTART:${start}`, ...TEN)), undefined, start);
    assert.equal(offsetOf(part('STANDARD', 'DTSTART:19700101T000000 ', ...TEN)), 10);
  });

  it('is not known where a part has two rules', () => {
    const rule = 'RRULE:FREQ=YEARLY;BYMONTH=4;BYDAY=1SU';
    assert.equal(offsetOf(part('STANDARD', 'DTSTART:19700405T030000', rule, ...TEN)), 10);
    assert.equal(offsetOf(part('STANDARD', 'DTSTART:19700405T030000', rule, rule, ...TEN)), undefined);
  });

  it('takes a part only from a line that is its marker and nothing else', () => {
    assert.equal(offsetOf(part('STANDARD', 'COMMENT:BEGIN:DAYLIGHT', 'DTSTART:19700101T000000', ...TEN)), 10);
    assert.equal(offsetOf(VALID, part('DAYLIGHT-OLD', 'DTSTART:20200101T000000', 'TZOFFSETFROM:+1000', 'TZOFFSETTO:+1100')), 10);
  });
});

describe('changing one occurrence with mail on, by the zone definition stored', () => {
  const GUESTS = inserted(SERIES, ORGANIZER, ANN);
  const zone = (name: string, ...parts: string[][]) => ['BEGIN:VTIMEZONE', `TZID:${name}`, ...parts.flat(), 'END:VTIMEZONE'];
  const ELEVEN = part('STANDARD', 'DTSTART:19700101T000000', 'TZOFFSETFROM:+1100', 'TZOFFSETTO:+1100');
  const RIGHT = zone(SYDNEY, ELEVEN);
  const WRONG = zone(SYDNEY, part('STANDARD', 'DTSTART:19700101T000000', 'TZOFFSETFROM:-1300', 'TZOFFSETTO:-1300'));
  const NEW_YORK = zone('America/New_York', part('STANDARD', 'DTSTART:19800101T000000', 'TZOFFSETFROM:-0500', 'TZOFFSETTO:-0500'));
  const REFUSED = /: the time zone definition stored on it does not agree with "Australia\/Sydney", so the calendar server could take the change for another occurrence and mail its guests about that\. With notify: false it is made, checked, and undone if it went wrong/;
  const change = async (stored: string, options: Partial<SeriesServerOptions> = {}) => {
    const made = makeSeriesServer(stored, { starts: THURSDAYS, ...options });
    const { scheduling, unconfirmed } = await made.client.updateCalendarEvent(UID, { occurrence: FOURTH, title: 'New' });
    assert.equal(unconfirmed, undefined);
    assert.equal(made.writes.length, 1);
    return scheduling?.notify;
  };

  it('is made where every definition of the zone agrees with its name, or none is stored', async () => {
    for (const definitions of [RIGHT, [], [...RIGHT, ...RIGHT]]) assert.equal(await change(record([GUESTS], definitions)), true);
  });

  it('is refused where one of two definitions of the zone does not', async () => {
    for (const definitions of [[...RIGHT, ...WRONG], [...WRONG, ...RIGHT]]) await assert.rejects(change(record([GUESTS], definitions)), REFUSED);
  });

  it('is refused where the definition gives two offsets from one moment', async () => {
    const TEN_HOURS = part('STANDARD', 'DTSTART:19700101T000000', 'TZOFFSETFROM:+1100', 'TZOFFSETTO:+1000');
    for (const parts of [[ELEVEN, TEN_HOURS], [TEN_HOURS, ELEVEN]]) await assert.rejects(change(record([GUESTS], zone(SYDNEY, ...parts))), REFUSED);
  });

  it('is refused where one part of the definition states an offset or its start twice, or leaves out a change', async () => {
    const START = 'DTSTART:19700101T000000';
    const [FROM, TO] = ['TZOFFSETFROM:+1100', 'TZOFFSETTO:+1100'];
    const parts = [
      [START, FROM, TO, 'TZOFFSETTO:+0900'],
      [START, FROM, TO, TO],
      [START, FROM, 'TZOFFSETFROM:+1000', TO],
      [START, 'DTSTART:20280101T000000', FROM, TO],
      [START, FROM, TO, 'EXDATE:19700101T000000'],
    ];
    for (const lines of parts) await assert.rejects(change(record([GUESTS], zone(SYDNEY, part('STANDARD', ...lines)))), REFUSED, lines.join());
  });

  it('is made where the definition is one Outlook writes, or states the same change in two parts', async () => {
    const outlook = [
      part('STANDARD', 'DTSTART:16010101T030000', 'TZOFFSETFROM:+1100', 'TZOFFSETTO:+1000', 'RRULE:FREQ=YEARLY;INTERVAL=1;BYDAY=1SU;BYMONTH=4'),
      part('DAYLIGHT', 'DTSTART:16010101T020000', 'TZOFFSETFROM:+1000', 'TZOFFSETTO:+1100', 'RRULE:FREQ=YEARLY;INTERVAL=1;BYDAY=1SU;BYMONTH=10'),
    ];
    for (const parts of [outlook, [ELEVEN, ELEVEN]]) assert.equal(await change(record([GUESTS], zone(SYDNEY, ...parts))), true);
  });

  it('goes by no other zone\'s definition', async () => {
    for (const definitions of [[...RIGHT, ...NEW_YORK], [...NEW_YORK, ...RIGHT]]) assert.equal(await change(record([GUESTS], definitions)), true);
  });

  it('is refused where a line after the last part gives a change that cannot be read', async () => {
    await assert.rejects(change(record([GUESTS], [...RIGHT.slice(0, -1), 'RDATE:unknown', 'END:VTIMEZONE'])), REFUSED);
  });

  it('is made on a series in UTC, which no definition is for', async () => {
    const utc = GUESTS.map(line => line.replace(/;TZID=[^:]+:(\d{8})T090000/, (_, day) => `:${Number(day) - 1}T220000Z`));
    const starts = THURSDAYS.map(start => `${new Date(Date.UTC(+start.slice(0, 4), +start.slice(4, 6) - 1, +start.slice(6, 8) - 1)).toISOString().slice(0, 10).replaceAll('-', '')}T220000Z`);
    assert.equal(await change(record([utc], WRONG), { starts }), true);
  });

  it('reads a definition in a record whose lines end in a line feed alone', async () => {
    // The stand-in server expands a rule that starts with its frequency and lines that end in CRLF, so this one is left to `shows`.
    const block = GUESTS.map(line => line.replace('RRULE:', 'RRULE:WKST=MO;'));
    const changed = (definitions: string[]) => {
      const { client, held }: ReturnType<typeof makeSeriesServer> = makeSeriesServer(record([block], definitions).replaceAll('\r\n', '\n'), {
        starts: THURSDAYS, shows: () => expand(held.get(EVENT_URL)!.data.replaceAll('\n', '\r\n'), THURSDAYS, 0, Infinity),
      });
      return client.updateCalendarEvent(UID, { occurrence: FOURTH, title: 'New' });
    };
    const { scheduling, unconfirmed } = await changed(RIGHT);
    assert.deepEqual([scheduling?.notify, unconfirmed], [true, undefined]);
    await assert.rejects(changed(WRONG), REFUSED);
  });

  it('an answer is refused in words that offer no way without mail', async () => {
    const invited = inserted(SERIES, 'ORGANIZER:mailto:boss@example.invalid', `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${LOGIN}`);
    const { client, writes } = makeSeriesServer(record([invited], WRONG), { starts: THURSDAYS });
    await assert.rejects(client.respondToCalendarEvent(UID, 'accepted', { occurrence: FOURTH }), (err: Error) => {
      assert.match(err.message, /could take the change for another occurrence and mail its organizer about that\. Nothing was answered\.$/);
      return true;
    });
    assert.equal(writes.length, 0);
  });
});
