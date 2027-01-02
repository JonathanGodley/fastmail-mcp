// What update_calendar_event refuses, and what it writes, before a scope or a single event's own rules come into it.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import type { UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { LOGIN, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent, type SeriesServerOptions } from './testing/caldav-series-server.js';
import { ANN, ORGANIZER, SERIES, THURSDAYS } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const ONCE = vevent(at('DTSTART', '20270107T090000'), at('DTEND', '20270107T100000'), 'SUMMARY:Once', 'SEQUENCE:3');
const once = (...lines: string[]) => record([inserted(ONCE, ...lines)]);
const INVITED = ['ORGANIZER:mailto:host@example.com', `ATTENDEE:mailto:${LOGIN}`];
/** A guest line whose quote is never closed, so that no address can be read from it. */
const UNREADABLE = 'ATTENDEE;CN="Bob:mailto:bob@example.com';
const recurrenceRule = { frequency: 'weekly', count: 4 };

async function written(stored: string, fields: UpdateEventFields, options: Partial<SeriesServerOptions> = {}) {
  const { client, writes } = makeSeriesServer(stored, { starts: [], ...options });
  const result = await client.updateCalendarEvent(UID, fields);
  assert.equal(writes.length, 1);
  return { result, headers: writes[0].headers, body: writes[0].body! };
}

/** The whole refusal of a call that must write nothing. `lostLookups` is how many reads of this account's addresses fail first. */
async function refusal(stored: string, fields: UpdateEventFields, options: Partial<SeriesServerOptions> = {}, lostLookups = 0): Promise<string> {
  const { client, writes } = makeSeriesServer(stored, { starts: THURSDAYS, ...options });
  const dav = (client as any).client;
  const { propfind } = dav;
  dav.propfind = async (p: unknown) => { if (lostLookups-- > 0) throw new Error('offline'); return propfind(p); };
  const message = await client.updateCalendarEvent(UID, fields).then(() => assert.fail('accepted'), (err: Error) => err.message);
  assert.deepEqual(writes, []);
  return message;
}

describe('update_calendar_event on an event that does not repeat', () => {
  const timeZone = 'Europe/Paris';

  it('says in full why a time zone cannot go with the times passed, and what to pass', async () => {
    assert.equal(await refusal(once(), { start: '2027-01-07', end: '2027-01-08', timeZone }),
      'timeZone cannot be combined with a date-only start ("2027-01-07") — an all-day value has no time zone. Drop timeZone, or pass start with a time component for it to qualify.');
    assert.equal(await refusal(once(), { start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00Z', timeZone }),
      'timeZone cannot be combined with an end that already carries Z or a UTC offset ("2027-01-07T10:00:00Z") — that value already names a fixed instant of its own. '
      + 'Drop timeZone, or pass end as a bare wall-clock value (no Z, no offset) for timeZone to qualify.');
    assert.equal(await refusal(once(), { timeZone }),
      `timeZone was supplied ('${timeZone}') but neither start nor end was. timeZone only qualifies a start/end value being written in this same call — it cannot be applied to a stored value on its own. `
      + 'Pass both start and end, as that zone\'s clock times, alongside timeZone to re-zone the event, or drop timeZone.');
  });

  it('says what form a start or an end takes where one is not a date or a time', async () => {
    for (const value of ['on 2027-01-07', 'on 2027-01-07T09:00:00', '2027-01-07T09:00:0']) {
      for (const label of ['start', 'end']) {
        assert.equal(await refusal(once(), { [label]: value }), `Invalid ${label} date format: "${value}". Expected ISO 8601 (e.g. 2026-04-07T14:00:00Z or 2026-04-07)`);
      }
    }
  });

  it('refuses a location both set and cleared', async () => {
    assert.equal(await refusal(once('LOCATION:Room 1'), { location: 'Room 2', clearFields: ['location'] }), 'cannot both set and clear location; pass it as a value or in clearFields, not both');
  });

  it('replaces the number of an event with guests, leaving one', async () => {
    const { body } = await written(once(ORGANIZER, ANN), { location: 'Room 2' });
    assert.deepEqual(body.filter(line => line.startsWith('SEQUENCE')), ['SEQUENCE:4']);
  });

  it('gives an own copy of an invitation one last-modified stamp where the stored one is empty', async () => {
    const { body } = await written(once(...INVITED, 'LAST-MODIFIED:'), { transparency: 'free' });
    assert.deepEqual(body.filter(line => line.startsWith('LAST-MODIFIED')), ['LAST-MODIFIED:20261225T000000Z']);
  });

  it('does not say guests may have been mailed where this account is the only one on the event', async () => {
    const lost: Partial<SeriesServerOptions> = { onWrite: () => ({ status: 500 }) };
    const failure = async (...people: string[]) => {
      const { client } = makeSeriesServer(once(ORGANIZER, ...people), { starts: [], ...lost });
      return client.updateCalendarEvent(UID, { title: 'New', notify: true }).then(() => assert.fail('accepted'), (err: Error) => err.message);
    };
    assert.match(await failure(ANN), /Its guests may already have been mailed about it/);
    assert.doesNotMatch(await failure(`ATTENDEE:mailto:${LOGIN}`), /mailed/);
  });
});

describe('an event made to repeat', () => {
  it('is mailed about as the call says where a guest on it cannot be read', async () => {
    const on = await written(once(ORGANIZER, UNREADABLE), { recurrenceRule, notify: true });
    assert.deepEqual([on.result.scheduling, on.headers], [{ notify: true, source: 'caller', role: 'organised' }, {}]);
    const off = await written(once(ORGANIZER, ANN, UNREADABLE), { recurrenceRule, notify: false });
    assert.deepEqual([off.result.scheduling, off.headers], [{ notify: false, source: 'caller', role: 'organised' }, { 'Scheduling-Enabled': 'F' }]);
  });

  it('is refused where the address that organises it stops being this account\'s during the call', async () => {
    const { client, writes } = makeSeriesServer(once(ORGANIZER, ANN), { starts: [] });
    let reads = 0;
    (client as any).client.fetchCalendarUserAddresses = async () => [`mailto:${reads++ === 0 ? LOGIN : 'alias@example.com'}`];
    await assert.rejects(client.updateCalendarEvent(UID, { recurrenceRule }), {
      message: '"Once" cannot be made to repeat here: someone else organises it, and this server does not make an invitation repeat. Nothing was changed.',
    });
    assert.deepEqual([reads, writes], [2, []]);
  });
});

describe('update_calendar_event on a repeating event, naming no part of it', () => {
  const invitation = record([inserted(SERIES, ...INVITED)]);
  const NO_STOP = 'series would be refused: someone else organises it, and this server does not stop an invitation repeating.';

  it('offers series for an invitation, whether or not the call takes the repeat rule off', async () => {
    for (const fields of [{ title: 'New' }, { clearFields: ['recurrenceRule'] }]) {
      const message = await refusal(invitation, fields);
      assert.match(message, /Pass .*series: true/);
      assert.doesNotMatch(message, /series would be refused/);
    }
  });

  it('goes by a second read of this account\'s addresses where the first one fails', async () => {
    assert.ok((await refusal(invitation, { clearFields: ['recurrenceRule'] }, {}, 1)).includes(NO_STOP));
    assert.doesNotMatch(await refusal(invitation, { title: 'New' }, {}, 1), /series would be refused/);
  });

  it('with an empty rule and nothing else set, says that there is nothing to change', async () => {
    assert.match(await refusal(record([SERIES]), { series: true, recurrenceRule: '', title: undefined }), /^Nothing to change on that series: /);
  });
});
