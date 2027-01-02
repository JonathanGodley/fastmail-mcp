// The revision number update_calendar_event writes on an event that does not repeat (#300).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import type { UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { EVENT_URL, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent } from './testing/caldav-series-server.js';
import { ANN, ORGANIZER } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const ONCE = vevent(at('DTSTART', '20270107T090000'), at('DTEND', '20270107T100000'), 'SUMMARY:Once');
const once = (...lines: string[]) => record([inserted(ONCE, ...lines)]);
const meeting = (...lines: string[]) => once(ORGANIZER, ANN, ...lines);
const recurrenceRule = { frequency: 'weekly', count: 4 };
const SIGNIFICANT: UpdateEventFields[] = [
  { start: '2027-01-07T09:30:00' }, { end: '2027-01-07T11:00:00' }, { location: 'Room B' }, { participants: [{ email: 'bob@example.com' }] },
];
/** Stored lines that hold no number a write can raise. */
const STUCK: Record<string, string[]> = {
  'too large for exact arithmetic': ['SEQUENCE:99999999999999999999999'],
  'the largest the format allows': ['SEQUENCE:2147483647'],
  'negative': ['SEQUENCE:-1'],
  'a negative zero': ['SEQUENCE:-0'],
  'a sign alone': ['SEQUENCE:+'],
  'a number with two signs': ['SEQUENCE:+-3'],
  'a fraction': ['SEQUENCE:3.5'],
  'a number with text after it': ['SEQUENCE:3x'],
  'not a number': ['SEQUENCE:x'],
  'blank': ['SEQUENCE:'],
  'stored twice': ['SEQUENCE:3', 'SEQUENCE:4'],
};

/** The number lines of the event as the one write left them, byte for byte. */
async function sequenceAfter(stored: string, fields: UpdateEventFields): Promise<string[]> {
  const { client, held, writes } = makeSeriesServer(stored, { starts: [] });
  await client.updateCalendarEvent(UID, fields);
  assert.equal(writes.length, 1);
  return held.get(EVENT_URL)!.data.split('\r\n').filter(line => /^SEQUENCE/i.test(line));
}

async function refused(stored: string, fields: UpdateEventFields, message: string, dryRun = false): Promise<void> {
  const { client, held, writes } = makeSeriesServer(stored, { starts: [] });
  await assert.rejects(client.updateCalendarEvent(UID, fields, { dryRun }), { name: 'InvalidInputError', message });
  assert.deepEqual(writes, []);
  assert.equal(held.get(EVENT_URL)!.data, stored);
}

describe('the revision number of an event with guests that does not repeat', () => {
  const CANNOT = '"Once" cannot be given a new start, end, location or participants here: the revision number stored on it is not one this server can raise. Nothing was changed. '
    + 'Its title, description, free/busy and reminders can still be changed, in a call without those.';

  for (const [what, lines] of Object.entries(STUCK)) {
    it(`refuses a change that would raise one that is ${what}, and writes nothing`, async () => {
      for (const fields of SIGNIFICANT) await refused(meeting(...lines), fields, CANNOT);
      await refused(meeting(...lines), SIGNIFICANT[0], CANNOT, true);
    });
  }

  it('keeps the parameters of the stored line', async () => {
    assert.deepEqual(await sequenceAfter(meeting('SEQUENCE;X-NOTE=kept:3'), SIGNIFICANT[0]), ['SEQUENCE;X-NOTE=kept:4']);
    assert.deepEqual(await sequenceAfter(meeting('SEQUENCE;X-NOTE="a:b;c":3'), SIGNIFICANT[0]), ['SEQUENCE;X-NOTE="a:b;c":4']);
  });

  it('goes up by one from a number stored with a plus sign, and is written without one', async () => {
    assert.deepEqual(await sequenceAfter(meeting('SEQUENCE;X-NOTE=kept:+3'), SIGNIFICANT[0]), ['SEQUENCE;X-NOTE=kept:4']);
  });

  it('goes up by one from a whole number that can, and from none', async () => {
    for (const fields of SIGNIFICANT) {
      assert.deepEqual(await sequenceAfter(meeting('SEQUENCE:0'), fields), ['SEQUENCE:1']);
      assert.deepEqual(await sequenceAfter(meeting('SEQUENCE:3'), fields), ['SEQUENCE:4']);
      assert.deepEqual(await sequenceAfter(meeting('SEQUENCE:2147483646'), fields), ['SEQUENCE:2147483647']);
      assert.deepEqual(await sequenceAfter(meeting(), fields), ['SEQUENCE:1']);
    }
  });

  it('is left as stored, whatever it is, by a change that does not raise it', async () => {
    for (const lines of [['SEQUENCE:3'], ...Object.values(STUCK)]) {
      for (const fields of [{ title: 'New' }, { description: 'New' }, { transparency: 'free' }, { reminders: [{ amount: 1, unit: 'hours' }] }]) {
        assert.deepEqual(await sequenceAfter(meeting(...lines), fields), lines);
      }
      assert.deepEqual(await sequenceAfter(once(...lines), { location: 'Room B' }), lines);
    }
  });
});

describe('the revision number of an event made to repeat', () => {
  it('refuses one that cannot be raised, and writes nothing', async () => {
    const message = '"Once" cannot be made to repeat here: the revision number stored on it is not one this server can raise. Nothing was changed.';
    for (const lines of Object.values(STUCK)) {
      for (const stored of [once(...lines), meeting(...lines)]) await refused(stored, { recurrenceRule }, message);
    }
  });

  it('goes up by one, keeping the parameters of the stored line', async () => {
    assert.deepEqual(await sequenceAfter(once('SEQUENCE;X-NOTE=kept:2147483646'), { recurrenceRule }), ['SEQUENCE;X-NOTE=kept:2147483647']);
  });
});
