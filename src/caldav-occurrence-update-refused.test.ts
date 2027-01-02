// Changing and reading one occurrence of a repeating event (#146).

import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { InvalidInputError } from './coerce.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { without } from './testing/caldav-expansion.js';
import {
  accepted, change, EVENT_URL, FOURTH, LOGIN, makeServer, putCount, record, refuses, SERIES, SYDNEY,
  THURSDAYS, UID, vevent, type FetchParams,
} from './testing/caldav-occurrence-update-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

describe('update_calendar_event occurrence: what is refused, with nothing written', () => {
  const title = 'New';
  const inserted = (...lines: string[]) => [...SERIES.slice(0, -1), ...lines, 'END:VEVENT'];

  it('an occurrence the server does not list: excluded, or never there', async () => {
    await refuses(record([SERIES]), THURSDAYS, { occurrence: '2027-01-21T09:00:00', title }, /is not a current occurrence of "Planning"[\s\S]*Nothing was changed\. Pass the recurrenceId[\s\S]*or its start for the first occurrence/);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: '2027-01-29T09:00:00', title }, /is not a current occurrence of "Planning"/);
  });

  it('a value that names no occurrence', async () => {
    await refuses(record([SERIES]), THURSDAYS, { occurrence: ' ', title }, /occurrence must be a non-empty string; received a blank string\. Nothing was changed\./);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: 5, title }, /received number\. Nothing was changed\./);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: '2027-01-28', title }, /a date alone does not say which occurrence[\s\S]*Nothing was changed\./);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: '2027-01-28T10:00:00', title }, /this server only changes occurrences at that time\. Nothing was changed\./);
  });

  it('an occurrence of an event that does not repeat', async () => {
    const one = vevent(`DTSTART;TZID=${SYDNEY}:20270107T090000`, 'DURATION:PT1H', 'SUMMARY:Once');
    await refuses(record([one]), [], { occurrence: FOURTH, title }, /"Once" is not a repeating event, so it has no occurrences to change\. Nothing was changed\./);
  });

  it('a call with no occurrence, naming it as the way to change one', async () => {
    await refuses(record([SERIES]), THURSDAYS, { title }, /so the call must say which part of it is changed\.[\s\S]*occurrence for one: the recurrenceId/);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: null, title }, /or occurrence for one: /);
    const received = inserted('ORGANIZER:mailto:boss@example.com', 'ATTENDEE:mailto:guest@example.com');
    await refuses(record([received]), THURSDAYS, { title }, /or occurrence for one: [^;]*\. fromOccurrence would be refused: someone else organises it/);
    await refuses(record([inserted(`RDATE;TZID=${SYDNEY}:20270301T090000`)]), THURSDAYS, { title }, /occurrence would be refused: it lists extra occurrence dates/);
  });

  it('a series with guests and no organizer, or one someone else organises', async () => {
    const GUEST = 'ATTENDEE:mailto:guest@example.com';
    const unorganized = /cannot be changed here: it lists attendees but no organizer, so whether anyone would be mailed is unknown\. Nothing/;
    await refuses(record([inserted(GUEST)]), THURSDAYS, { occurrence: FOURTH, title }, unorganized);
    await refuses(record([inserted(`ATTENDEE:mailto:${LOGIN}`)]), THURSDAYS, { occurrence: FOURTH, title }, unorganized);
    const other = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270204T090000`, `DTSTART;TZID=${SYDNEY}:20270204T090000`, 'DURATION:PT1H', `ORGANIZER:mailto:${LOGIN}`, GUEST);

    const invited = inserted('ORGANIZER:mailto:boss@example.com', `ATTENDEE:mailto:${LOGIN}`);
    await refuses(record([invited]), THURSDAYS, { occurrence: FOURTH, title }, /^"Planning" is organised by someone else, so only its transparency and reminders can be changed/);
    await refuses(record([inserted('ORGANIZER:urn:uuid:x')]), THURSDAYS, { occurrence: FOURTH, title }, /cannot be changed here: its organizer cannot be read\./);
    await refuses(record([SERIES, [...other.slice(0, 5), ';X=1:mailto:boss@example.com', 'END:VEVENT']]), THURSDAYS, { occurrence: FOURTH, title }, /cannot be changed here: it is stored in a malformed form\./);
  });

  it('a series with a second organizer, or people outside its event blocks\' own lines', async () => {
    const OWN = `ORGANIZER:mailto:${LOGIN}`;
    const BOSS = 'ORGANIZER:mailto:boss@example.com';
    const GUEST = 'ATTENDEE:mailto:guest@example.com';
    const nested = (...lines: string[]) => inserted(OWN, 'BEGIN:X-PART', ...lines, 'END:X-PART');
    const sibling = (...lines: string[]) => ['BEGIN:X-PART', ...lines, 'END:X-PART'];
    const cases: Array<[string[][], RegExp]> = [
      [[inserted(OWN, BOSS)], /it names more than one organizer\./],
      [[inserted(OWN, OWN)], /it names more than one organizer\./],
      [[nested(BOSS)], /someone else organises it/],
      [[nested(GUEST)], /it is stored in a malformed form/],
      [[inserted(OWN), sibling(BOSS)], /someone else organises it/],
      [[inserted(OWN), sibling(GUEST)], /it is stored in a malformed form/],
      [[SERIES, sibling(BOSS)], /someone else organises it/],
    ];
    for (const [blocks, pattern] of cases) await refuses(record(blocks), THURSDAYS, { occurrence: FOURTH, title }, pattern);
  });

  it('a bare call refuses the series even when this account\'s addresses cannot be read', async () => {
    const own = inserted(`ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE:mailto:guest@example.com');
    await refuses(record([own]), THURSDAYS, { title }, /so the call must say which part of it is changed\. Pass series: true[\s\S]*occurrence for one: /, { addresses: new Error('offline') });
  });

  it('but not for a name that cannot be read outside every component with people', async () => {
    const odd = record([SERIES]).replace('VERSION:2.0', 'X_ODD:1\r\nVERSION:2.0').replace('BEGIN:STANDARD', 'X_ODD:1\r\nBEGIN:STANDARD');
    assert.equal((await change(odd, THURSDAYS, { occurrence: FOURTH, title })).result.unconfirmed, undefined);
    const hidden = ['BEGIN:X-PART', 'X_ODD:mailto:boss@example.com', 'END:X-PART'];
    await refuses(record([SERIES, hidden]), THURSDAYS, { occurrence: FOURTH, title }, /it is stored in a malformed form/);
  });

  it('a number that cannot be raised', async () => {
    for (const lines of [['SEQUENCE:99999999999999999999999'], ['SEQUENCE:2147483647'], ['SEQUENCE:-1'], ['SEQUENCE:x'], ['SEQUENCE:'], ['SEQUENCE:1', 'SEQUENCE:2']]) {
      const series = SERIES.flatMap(l => (l === 'SEQUENCE:3' ? lines : [l]));
      const edited = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270204T090000`, `DTSTART;TZID=${SYDNEY}:20270204T090000`, 'DURATION:PT1H', ...lines);
      const why = /cannot be changed here: the revision number stored on it is not one this server can raise\. Nothing/;
      await refuses(record([series]), THURSDAYS, { occurrence: FOURTH, title }, why);
      await refuses(record([SERIES, edited]), THURSDAYS, { occurrence: FOURTH, title }, why);
      // Even on a write that would not raise it.
      await refuses(record([series]), THURSDAYS, { occurrence: FOURTH, transparency: 'free' }, why);
    }
    await refuses(record([SERIES.map(l => l.replace('SEQUENCE:3', 'SEQUENCE:x'))]), THURSDAYS, { title }, /occurrence would be refused: the revision number/);
  });

  it('a new start another occurrence already has, where the rule cannot be stepped to that other one', async () => {
    const sundays = record([SERIES.map(l => (l.startsWith('RRULE') ? 'RRULE:FREQ=WEEKLY;WKST=SU' : l))]);
    await refuses(sundays, THURSDAYS, { occurrence: FOURTH, start: '2027-02-04T09:00:00' },
      /cannot be moved to start at "2027-02-04T09:00:00": another occurrence of the series starts then, the calendar server would show only one of them, and the repeat rule is not one this server can work the other out from\. Nothing was changed\./);
    // An edited one is known from its own block, whatever the rule is.
    const moved = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270211T090000`, `DTSTART;TZID=${SYDNEY}:20270202T150000`, 'DURATION:PT1H');
    const added = sundays.replace('END:VCALENDAR', [...moved, 'END:VCALENDAR'].join('\r\n'));
    assert.equal((await change(added, THURSDAYS, { occurrence: FOURTH, start: '2027-02-02T15:00:00' })).result.sharesStart, true);
  });

  it('an occurrence hidden behind another at its start, where the rule cannot be stepped to it', async () => {
    const over = record([SERIES.map(l => (l.startsWith('RRULE') ? 'RRULE:FREQ=WEEKLY;WKST=SU' : l)),
      vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270204T090000`, `DTSTART;TZID=${SYDNEY}:20270128T090000`, 'DURATION:PT1H')]);
    const hides = /another occurrence of the series is stored at the same start, and the calendar server shows only one of them/;
    await refuses(over, THURSDAYS, { occurrence: FOURTH, title }, hides);
    await assert.rejects(() => makeServer(over, THURSDAYS).client.getCalendarEventById(UID, FOURTH), hides);
    // Moving the one shown away uncovers it, which is no other change.
    assert.equal((await change(over, THURSDAYS, { occurrence: '2027-02-04T09:00:00', start: '2027-02-02T15:00:00' })).result.unconfirmed, undefined);
  });

  it('an occurrence taken from an expansion that names none', async () => {
    const bare = { shows: (blocks: string[][]) => blocks.map(b => without(b, 'RECURRENCE-ID')) };
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH, title }, /the answer does not say which occurrence one of its entries is\. Nothing/, bare);
    // The third is deleted, and the fifth was moved to its start.
    const moved = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270204T090000`, `DTSTART;TZID=${SYDNEY}:20270121T090000`, 'DURATION:PT1H');
    await refuses(record([SERIES, moved]), THURSDAYS, { occurrence: '2027-01-21T09:00:00', title }, /is not a current occurrence of "Planning"/, bare);
    await assert.rejects(() => makeServer(record([SERIES, moved]), THURSDAYS, bare).client.getCalendarEventById(UID, '2027-01-21T09:00:00'), /is not a current occurrence of "Planning"/);
  });

  it('but not a series this account organises with only itself on it, nor one with an email reminder', async () => {
    const own = inserted(`ORGANIZER:mailto:${LOGIN}`, `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${LOGIN}`);
    assert.equal((await change(record([own]), THURSDAYS, { occurrence: FOURTH, title, notify: true })).result.scheduling, undefined);
    const mailed = inserted('BEGIN:VALARM', 'ACTION:EMAIL', 'TRIGGER:-PT1H', `ATTENDEE:mailto:${LOGIN}`, 'SUMMARY:s', 'DESCRIPTION:d', 'END:VALARM');
    assert.equal((await change(record([mailed]), THURSDAYS, { occurrence: FOURTH, title })).blocks.length, 2);
  });

  it('a rule for one occurrence, and a call with nothing to change on it', async () => {
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH, recurrenceRule: { frequency: 'daily' } }, /recurrenceRule cannot be passed with occurrence: a repeat rule belongs to the whole series/);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH }, /Nothing to change on that occurrence/);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH, notify: true, clearFields: [] }, /Nothing to change on that occurrence: .* notify by itself is a change only when it is true and a guest is marked silent\.$/);
  });

  it('a new start in the second pass of an hour daylight saving repeats, or an end in one it skips', async () => {
    // Sydney repeats 02:00 to 03:00 on 4 April 2027 and skips it on 3 October.
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH, start: '2027-04-04T02:30:00+10:00', end: '2027-04-04T04:00:00+10:00' },
      /An occurrence of a repeating event cannot start in the hour that repeats when daylight saving ends, and start "2027-04-04T02:30:00\+10:00" falls in its second pass/);
    await refuses(record([SERIES]), THURSDAYS, { occurrence: FOURTH, start: '2027-10-03T01:00:00', end: '2027-10-03T02:30:00' },
      /^An occurrence of a repeating event cannot end at "2027-10-03T02:30:00": daylight saving skips that time that day in time zone "Australia\/Sydney"\. Pass another end\.$/);
  });

  it('a date beside a time, whose occurrences have no length', async () => {
    const mixed = vevent(`DTSTART;TZID=${SYDNEY}:20270107T090000`, 'DTEND;VALUE=DATE:20270108', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning');
    await refuses(record([mixed]), THURSDAYS, { occurrence: FOURTH, title },
      /^This event starts on a time and ends on a date, so it has no length for a repeating event to keep\. Change the series first, passing both start and end with series: true\. Nothing was changed\.$/);
  });

  it('the series the one-occurrence delete refuses for what they are', async () => {
    const as = (start: string, ...lines: string[]) => vevent(start, 'DURATION:PT1H', 'SUMMARY:Planning', ...lines);
    const RULE = 'RRULE:FREQ=WEEKLY';
    const NINE = `DTSTART;TZID=${SYDNEY}:20270107T090000`;
    const edited = (rid: string, start = NINE) => vevent(rid, start, 'DURATION:PT1H');
    const cases: Array<[string[][], RegExp]> = [

      [[as(NINE, `RDATE;TZID=${SYDNEY}:20270114T090000`)], /it is not one series with a single repeat rule on one main event\./],
      [[as(NINE, RULE, `RDATE;TZID=${SYDNEY}:20270115T090000`)], /it lists extra occurrence dates/],
      [[as(NINE, RULE, 'EXRULE:FREQ=MONTHLY')], /it excludes occurrences by a rule/],
      [[edited(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`)], /it is not one series with a single repeat rule/],
      [[SERIES, edited(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`), edited('RECURRENCE-ID:20270127T220000Z')], /it stores more than one edited copy of that occurrence\./],
      [[SERIES, edited(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, 'DTSTART:20270128T250000')], /that occurrence has been edited, and its own start cannot be read\./],
    ];
    for (const [blocks, pattern] of cases) await refuses(record(blocks), THURSDAYS, { occurrence: FOURTH, title }, pattern);
  });

  it('an expansion that cannot be read, around the occurrence or around its new start', async () => {
    for (const readable of [0, 1]) {
      const { client, dav } = makeServer(record([SERIES]), THURSDAYS);
      const real = dav.fetchCalendarObjects;
      let expansions = 0;
      (dav as any).fetchCalendarObjects = mock.fn(async (p: FetchParams) => {
        if (p.expand && expansions++ === readable) return [{ data: undefined, url: EVENT_URL }];
        return real(p);
      });
      await assert.rejects(() => client.updateCalendarEvent(UID, { occurrence: FOURTH, start: '2027-06-01T09:00:00' }),
        /expansion of "Planning" around occurrence "2027-01-28T09:00:00" cannot be used: the answer holds the series without any event data\. Nothing was changed\./);
      assert.equal(putCount(dav), 0);
    }
  });
});

describe('get_calendar_event occurrence', () => {
  const read = async (stored: string, starts: string[], occurrence?: unknown) =>
    (await makeServer(stored, starts).client.getCalendarEventById(UID, occurrence)).event;
  const cannot = (stored: string, starts: string[], occurrence: unknown, pattern: RegExp) =>
    assert.rejects(() => read(stored, starts, occurrence), (err: unknown) => {
      assert.ok(err instanceof InvalidInputError, `${err}`);
      assert.match(err.message, pattern);
      assert.doesNotMatch(err.message, /Nothing was/);
      return true;
    });

  const readOne = async (...args: Parameters<typeof read>) => accepted(read(...args));

  it('gives an unedited occurrence the series\' content at its own times', async () => {
    const event = await readOne(record([SERIES]), THURSDAYS, FOURTH);
    assert.deepEqual(event, {
      id: UID, url: EVENT_URL, title: 'Planning', description: undefined, start: FOURTH, end: '2027-01-28T10:00:00', location: undefined,
      transparency: 'busy', isRecurring: true, reminders: [{ amount: 15, unit: 'minutes', when: 'before', action: 'display' }],
    });
  });

  it('gives an edited occurrence its own content, wherever it has been moved', async () => {
    const edited = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, 'DTSTART;TZID=Asia/Tokyo:20270315T140000', 'DURATION:PT2H', 'SUMMARY:Offsite', 'TRANSP:TRANSPARENT');
    const event = await readOne(record([SERIES, edited]), THURSDAYS, FOURTH);
    assert.equal(event.title, 'Offsite');
    assert.equal(event.start, '2027-03-15T16:00:00');
    assert.equal(event.end, '2027-03-15T18:00:00');
    assert.equal(event.transparency, 'free');
    assert.equal(event.reminders, undefined);
    assert.equal(event.recurrenceId, undefined);
    assert.equal(event.isRecurring, true);
  });

  it('leaves a bare id as it was, and reads null as one', async () => {
    for (const occurrence of [undefined, null]) {
      const event = await readOne(record([SERIES]), THURSDAYS, occurrence);
      assert.equal(event.start, '2027-01-07T09:00:00');
      assert.deepEqual(event.recurrenceRule, { frequency: 'weekly' });
    }
  });

  it('reads one with guests, and one the rule puts at another time of day', async () => {
    const meeting = [...SERIES.slice(0, -1), 'ORGANIZER:mailto:boss@example.com', 'ATTENDEE:mailto:guest@example.com', 'END:VEVENT'];
    const event = await readOne(record([meeting]), THURSDAYS, '2027-02-04T09:00:00');
    assert.equal(event.organizer?.email, 'boss@example.com');
    assert.equal(event.participants?.length, 1);
    assert.equal((await readOne(record([SERIES]), [...THURSDAYS, '20270128T150000'], '2027-01-28T15:00:00')).end, '2027-01-28T16:00:00');
    // The second 02:30 on 4 April has no clock of its own in Sydney.
    const second = await readOne(record([SERIES]), [...THURSDAYS, '20270403T163000Z'], '2027-04-04T02:30:00+10:00');
    assert.deepEqual([second.start, second.end], ['2027-04-04T02:30:00+10:00', '2027-04-04T03:30:00']);
  });

  it('refuses an occurrence that is not there, and an event that does not repeat', async () => {
    await cannot(record([SERIES]), THURSDAYS, '2027-01-21T09:00:00', /is not a current occurrence of "Planning"/);
    await cannot(record([SERIES]), THURSDAYS, '2027-01-29T09:00:00', /is not a current occurrence of "Planning"/);
    await cannot(record([vevent('DTSTART:20270107T090000Z', 'SUMMARY:Once')]), [], FOURTH, /"Once" is not a repeating event, so it has no occurrences to read\. Call again without occurrence\./);
  });
});
