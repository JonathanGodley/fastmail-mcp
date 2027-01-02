// The times of an event that is made to repeat or changed as one: which are refused, and in what
// words (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { newSeriesRule, newTimesRefused } from './caldav-new-times.js';
import { type UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { CAL_URL, SYDNEY, UID, makeSeriesServer, record, vevent } from './testing/caldav-series-server.js';
import { SERIES, THURSDAYS } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const recurrenceRule = { frequency: 'weekly' };
const refusal = async (block: string[], fields: UpdateEventFields) => {
  const { client, writes } = makeSeriesServer(record([block]), { starts: THURSDAYS });
  const message = await client.updateCalendarEvent(UID, fields).then(() => 'not refused', (err: Error) => err.message);
  assert.equal(writes.length, 0, message);
  return message;
};

describe('making a stored event repeat where its times cannot be read', () => {
  const UNREAD = 'This event\'s start or end cannot be read, so it cannot be made to repeat here. Nothing was changed.';

  it('is refused for one with an end and no start', async () => {
    assert.equal(await refusal(vevent('DTEND:20270106T230000Z', 'SUMMARY:Once'), { recurrenceRule }), UNREAD);
  });

  it('is refused for one in a time zone nothing here can read', async () => {
    assert.equal(await refusal(vevent('DTSTART;TZID=Nowhere/Zone:20270107T090000', 'DTEND;TZID=Nowhere/Zone:20270107T100000', 'SUMMARY:Once'), { recurrenceRule }), UNREAD);
  });
});

describe('a start in the second pass of a repeated hour', () => {
  it('is refused for a series in the name of the zone the series is in', async () => {
    const series = SERIES.map(line => line.replace(SYDNEY, 'America/New_York').replace('20270107T090000', '20271107T003000')).filter(line => !line.startsWith('EXDATE'));
    assert.equal(await refusal(series, { series: true, start: '2027-11-07T01:30:00-05:00', end: '2027-11-07T03:00:00-05:00' }),
      'A repeating event cannot start in the hour that repeats when daylight saving ends, and start "2027-11-07T01:30:00-05:00" falls in its second pass in time zone "America/New_York". Pick another time.');
  });
});

describe('the times of a new event', () => {
  // Sydney's clocks go from 03:00 back to 02:00 on 4 April 2027.
  const SECOND_PASS = '2027-04-04T02:30:00+10:00';

  it('are refused, for one that does not repeat, in the name of the zone they are read in', async () => {
    const { client, writes } = makeSeriesServer(record([SERIES]), { starts: THURSDAYS });
    await assert.rejects(client.createCalendarEvent({ calendarId: CAL_URL, title: 'Once', start: '2027-04-04T01:00:00', end: SECOND_PASS }),
      /^InvalidInputError: end "2027-04-04T02:30:00\+10:00", read as .*, falls in the second pass through the hour repeated when daylight saving ends in zone "Australia\/Sydney", so no clock in that zone names it\./);
    assert.equal(writes.length, 0);
  });

  describe('are refused as a date and a time together', () => {
    const PLAIN = '2027-04-04T05:00:00';
    const repeated = async (end: string) => {
      const { client, writes } = makeSeriesServer(record([SERIES]), { starts: THURSDAYS });
      const message = await client.createCalendarEvent({ calendarId: CAL_URL, title: 'Camp', start: '2027-04-03', end, recurrenceRule }).then(() => 'not refused', (err: Error) => err.message);
      assert.equal(writes.length, 0, message);
      return message;
    };
    const mixed = (end: string) => `start and end must use the same date/time form — start "2027-04-03" is written as a date-only (all-day) value but end "${end}" (read as ${end} in time zone "Australia/Sydney") is written as a date-time in the account's configured time zone (Australia/Sydney), applied because you named none. `
      + 'Pass start and end together, both date-only (2026-03-20) or both with no Z or offset (2026-03-20T09:30:00) and with timeZone, which writes the event in that zone.';

    it('for a new series, though the end is in the second pass of a repeated hour', async () => {
      assert.equal(await repeated(PLAIN), mixed(PLAIN));
      assert.equal(await repeated(SECOND_PASS), mixed(SECOND_PASS));
    });

    it('for a stored series, though the end is in the second pass of a repeated hour', async () => {
      const camp = vevent('DTSTART;VALUE=DATE:20270403', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp');
      const single = vevent('DTSTART;VALUE=DATE:20270403', 'DTEND;VALUE=DATE:20270404', 'SUMMARY:Camp');
      for (const end of [PLAIN, SECOND_PASS]) {
        assert.match(await refusal(camp, { series: true, start: '2027-04-03', end }), /^start and end must use the same date\/time form — start "2027-04-03" is written as a date-only \(all-day\) value but end "[^"]*" \(read as [^)]*\) is written as a date-time in the account's configured time zone \(Australia\/Sydney\), /, end);
        assert.match(await refusal(single, { recurrenceRule, start: '2027-04-03', end }), /^start and end must use the same date\/time form — start "2027-04-03" is written as a date-only \(all-day\) value but end "[^"]*" \(read as [^)]*\) is written as a date-time in the account's configured time zone \(Australia\/Sydney\), /, end);
      }
    });
  });

  it('are refused as two forms where the stored start has no time zone and the end is in the second pass of a repeated hour', async () => {
    const floating = vevent('DTSTART:20270404T010000', 'DURATION:PT1H', 'SUMMARY:Once');
    for (const [end, readAs] of [['2027-04-04T05:00:00+10:00', '2027-04-04T05:00:00'], ['2027-04-04T02:30:00+10:00', '2027-04-04T02:30:00+10:00']]) {
      assert.equal(await refusal(floating, { recurrenceRule, end }), `start and end must use the same date/time form — the stored start "2027-04-04T01:00:00" is a date-time with no time zone but end "${end}" (read as ${readAs} in time zone "Australia/Sydney") is written as a date-time in the account's configured time zone (Australia/Sydney), applied because you named none. `
        + 'Pass start and end together, both date-only (2026-03-20) or both with no Z or offset (2026-03-20T09:30:00) and with timeZone, which writes the event in that zone.');
    }
  });

  it('are wrong by themselves only where a repeating event could not have them for a reason of its own', () => {
    assert.equal(newTimesRefused({ start: SECOND_PASS, end: '2027-04-04T05:00:00' }), false);
    assert.equal(newTimesRefused({ start: '2027-04-04T01:00:00', end: SECOND_PASS }), false);
    assert.equal(newTimesRefused({ start: '2027-04-04T05:00:00', end: '2027-04-04T04:00:00' }), true);
  });

  it('with no time zone, leave a time the rule ends at as it was given', () => {
    const until = '2027-03-04T09:00:00';
    // Two configured zones, so that one of them is not the host's.
    for (const configured of ['America/New_York', 'Asia/Tokyo']) {
      setDefaultTimezone(configured);
      try {
        const given = newSeriesRule({ start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00', timeZone: 'floating', recurrenceRule: { frequency: 'weekly', until } });
        assert.deepEqual([given!.rule.until, given!.untilZone], [until, undefined], configured);
      } finally {
        setDefaultTimezone(SYDNEY);
      }
    }
  });
});
