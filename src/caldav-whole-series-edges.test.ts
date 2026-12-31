// Every occurrence of a repeating event changed at once, for records stored in forms other clients
// write and for edited occurrences a change meets rarely: what is written, told and refused (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient, updateCalendarEventContent, type UpdateEventFields } from './caldav-client.js';
import { InvalidInputError } from './coerce.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand, property } from './testing/caldav-expansion.js';
import { LOGIN, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent } from './testing/caldav-series-server.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const THURSDAYS = ['20270107T090000', '20270114T090000', '20270121T090000', '20270128T090000'];
const HOUR = 'DURATION:PT1H';
const START = at('DTSTART', '20270107T090000');
const series = (start: string, rule: string, ...lines: string[]) => vevent(start, `RRULE${rule}`, 'SUMMARY:Planning', 'SEQUENCE:3', ...lines);
const weekly = (...lines: string[]) => series(START, ':FREQ=WEEKLY', HOUR, ...lines);
const edited = (name: string, start: string, ...lines: string[]) => vevent(name, start, 'SUMMARY:Edited', 'SEQUENCE:3', ...lines);
/** The occurrence of 14 January, edited to start an hour late. */
const late = (...lines: string[]) => edited(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '20270114T100000'), ...lines);
const ALL_DAY = series('DTSTART;VALUE=DATE:20270107', ':FREQ=WEEKLY', 'DURATION:P1D');
const alarm = (uid: string, trigger = '-PT15M', ...lines: string[]) =>
  ['BEGIN:VALARM', `UID:${uid}`, `TRIGGER;RELATED=START:${trigger}`, 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', ...lines, 'END:VALARM'];

const TO_ALL_DAY = { start: '2027-01-07', end: '2027-01-08' };
const TO_TIMED = { start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00' };
const HOUR_ON = { start: '2027-01-07T10:00:00', end: '2027-01-07T11:00:00' };

interface Options { starts?: string[]; /** Lists every one of `starts`, for a rule the stand-in server does not. */ listsAll?: boolean; now?: number; login?: string; lineEnding?: string; /** The stored time zone definition, by default Sydney's. */ definition?: string[] }
function serve(blocks: string[][], { starts = THURSDAYS, listsAll, now, login, lineEnding = '\r\n', definition }: Options = {}) {
  const made = makeSeriesServer(record(blocks, definition).replaceAll('\r\n', lineEnding), {
    starts, ...(now === undefined ? {} : { now }), ...(listsAll ? { shows: () => expand(record(blocks), starts, 0, Infinity) } : {}),
  });
  if (login === undefined) return made;
  const client = new CalDAVCalendarClient({ username: login, password: 'x', now: () => Date.parse('2026-12-26T00:00:00Z') });
  (client as any).client = (made.client as any).client;
  return { ...made, client };
}

/** Changes every occurrence, or those `fields` names; gives the result, its text and the event blocks written last. */
async function change(blocks: string[][], fields: UpdateEventFields, options?: Options) {
  const { client, writes } = serve(blocks, options);
  const result = await client.updateCalendarEvent(UID, { ...(fields.fromOccurrence ? {} : { series: true }), ...fields });
  const text = (updateCalendarEventContent(result, '')[0] as { text: string }).text;
  return { result, text, body: writes.at(-1)!.body!, written: eventBlocks(writes.at(-1)!.body!.join('\r\n')) };
}

async function refused(blocks: string[][], fields: UpdateEventFields, pattern: RegExp, options?: Options) {
  const { client, writes } = serve(blocks, options);
  await assert.rejects(client.updateCalendarEvent(UID, { ...(fields.fromOccurrence ? {} : { series: true }), ...fields }), (err: unknown) => {
    assert.ok(err instanceof InvalidInputError, `expected InvalidInputError, got ${err}`);
    assert.match(err.message, pattern);
    return true;
  });
  assert.equal(writes.length, 0);
}

describe('a new title for a series stored with parts missing or in another form', () => {
  const renamed = async (...blocks: string[][]) => assert.equal(property((await change(blocks, { title: 'New' })).written[0], 'SUMMARY'), 'SUMMARY:New');

  it('is written where a start is not stored', async () => {
    const unstarted = vevent(at('RECURRENCE-ID', '20270114T090000'), 'SUMMARY:Planning');
    await renamed(weekly(), unstarted);
    await renamed(vevent('RRULE:FREQ=WEEKLY', 'SUMMARY:Planning'), unstarted);
  });

  it('is written where the rule line has no value', async () => {
    await renamed(series(START, ';X-KIND=1', HOUR));
  });

  it('is written where an edited occurrence is named with no time zone', async () => {
    await renamed(weekly(), edited('RECURRENCE-ID:20270114T090000', at('DTSTART', '20270114T090000'), HOUR));
  });
});

describe('a move of a series', () => {
  it('reads a rule with a space before its first part', async () => {
    assert.equal(property((await change([series(START, ': FREQ=WEEKLY', HOUR)], HOUR_ON)).written[0], 'DTSTART'), at('DTSTART', '20270107T100000'));
    const { written } = await change([series(START, ': BYDAY=TH;FREQ=WEEKLY', HOUR)], { start: '2027-01-08T10:00:00', end: '2027-01-08T11:00:00', moveSeriesTo: true });
    assert.equal(property(written[0], 'RRULE'), 'RRULE:BYDAY=TH,FR;FREQ=WEEKLY');
  });

  it('keeps the last day of a rule that ends before the old and the new time of it', async () => {
    const { result, written } = await change([series(at('DTSTART', '20270107T200000'), ':FREQ=WEEKLY;UNTIL=20270119T125959Z', HOUR)],
      { start: '2027-01-07T21:00:00', end: '2027-01-07T22:00:00' });
    assert.equal(property(written[0], 'RRULE'), 'RRULE:FREQ=WEEKLY;UNTIL=20270119T125959Z');
    assert.equal(result.series?.ruleEnd, undefined);
  });

  it('past the end of its rule counts only the edited occurrences still listed', async () => {
    const early = edited(at('RECURRENCE-ID', '20261231T090000'), at('DTSTART', '20261231T100000'), HOUR);
    const { result, text } = await change([series(START, ':FREQ=WEEKLY;UNTIL=20270120T215959Z', HOUR), early, late(HOUR)],
      { start: '2027-02-04T09:00:00', end: '2027-02-04T10:00:00', moveSeriesTo: true });
    assert.equal(result.series?.pastEnd?.edited, 1);
    assert.match(text, /lists no occurrence of the series except its 1 edited one\./);
  });

  it('is refused for a deleted or edited occurrence named in a zone it cannot place', async () => {
    const pattern = /a deleted or edited occurrence of it is stored in a form that cannot be moved with the series/;
    await refused([weekly('EXDATE;TZID=/Australia/Sydney:20270114T090000,20270120T220000Z')], HOUR_ON, pattern);
    await refused([weekly(), edited('RECURRENCE-ID;X-KIND="EXDATE:";TZID=/Australia/Sydney:20270114T090000', at('DTSTART', '20270114T100000'), HOUR)], HOUR_ON, pattern);
  });

  describe('with an occurrence at a clock daylight saving skips', () => {
    // Sydney's clocks go from 2:00 to 3:00 on 3 October 2027, so an occurrence at 2:30 that day is at 3:30.
    const nightly = series(at('DTSTART', '20270926T023000'), ':FREQ=WEEKLY', HOUR);
    const moveOn = async (name: string, start: string, fields = { start: '2027-09-26T03:30:00', end: '2027-09-26T04:30:00' }) => {
      const { written } = await change([nightly, edited(at('RECURRENCE-ID', name), at('DTSTART', start), HOUR)], fields, { starts: [] });
      return [property(written[1], 'RECURRENCE-ID'), property(written[1], 'DTSTART')];
    };
    const NAMES = ['20271003T023000', '20271003T033000'];

    it('moves the name of an edited one, whichever clock it is stored by', async () => {
      for (const name of NAMES) assert.deepEqual(await moveOn(name, '20271003T150000'), [at('RECURRENCE-ID', '20271003T033000'), at('DTSTART', '20271003T150000')], name);
    });

    it('moves the start of an edited one stored at the series\' own clock, or at the later clock its name is stored at too, but not at the later clock under a name at the series\'', async () => {
      const [own, later] = NAMES;
      for (const [name, start, after] of [[own, own, '20271003T053000'], [later, own, '20271003T053000'], [later, later, '20271003T063000'], [own, later, later]]) {
        assert.deepEqual(await moveOn(name, start, { start: '2027-09-26T05:30:00', end: '2027-09-26T06:30:00' }),
          [at('RECURRENCE-ID', '20271003T053000'), at('DTSTART', after)], `${name} at ${start}`);
      }
    });

    it('says that one stored at the later clock, with its name there, moved by as much as the series (M54)', async () => {
      const daily = series(at('DTSTART', '20271001T023000'), ':FREQ=DAILY', HOUR);
      const both = edited(at('RECURRENCE-ID', '20271003T033000'), at('DTSTART', '20271003T033000'), HOUR);
      const at5 = { start: '2027-10-01T05:00:00', end: '2027-10-01T06:00:00' };
      const told = '1 edited occurrence stored in another time zone than the series, in none, or at the later clock of an hour its zone skips, moved with it: the one of 2027-10-03T03:30:00 at 2027-10-03T06:00:00.';
      const { written, text } = await change([daily, both], at5, { starts: [] });
      assert.deepEqual([property(written[1], 'RECURRENCE-ID'), property(written[1], 'DTSTART')], [at('RECURRENCE-ID', '20271003T050000'), at('DTSTART', '20271003T060000')]);
      assert.ok(text.includes(told), text);
      const floating = await change([daily, both], { ...at5, timeZone: 'floating' }, { starts: [] });
      assert.deepEqual([property(floating.written[1], 'RECURRENCE-ID'), property(floating.written[1], 'DTSTART')], ['RECURRENCE-ID:20271003T050000', 'DTSTART:20271003T060000']);
    });

    it('keeps one deleted that is named by the later clock', async () => {
      const holed = series(at('DTSTART', '20270926T023000'), ':FREQ=WEEKLY', HOUR, at('EXDATE', '20271003T033000'));
      const { written } = await change([holed], { start: '2027-09-26T03:30:00', end: '2027-09-26T04:30:00' }, { starts: [] });
      assert.equal(property(written[0], 'EXDATE'), at('EXDATE', '20271003T033000'));
    });

    it('keeps the clock of one moved to the later clock from another day, where the series changes time zone', async () => {
      const own = edited(at('RECURRENCE-ID', '20271010T023000'), at('DTSTART', '20271003T033000'), HOUR);
      const { written } = await change([nightly, own], { start: '2027-09-26T02:30:00', end: '2027-09-26T03:30:00', timeZone: 'Asia/Tokyo' }, { starts: [] });
      assert.equal(property(written[1], 'DTSTART'), 'DTSTART;TZID=Asia/Tokyo:20271003T033000');
    });
  });

  it('can be written where an edited occurrence is centuries on', async () => {
    const far = edited(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '22000114T100000'), HOUR);
    // With no definition of its time zone stored, one has to be written that covers it.
    const { written, body } = await change([series(START, ':FREQ=WEEKLY;COUNT=5', HOUR), far], HOUR_ON, { definition: [] });
    assert.ok(body.includes(`TZID:${SYDNEY}`));
    assert.equal(property(written[1], 'DTSTART'), at('DTSTART', '22000114T100000'));
  });

  it('tells of the occurrence a rule that ends in the year 9999 no longer reaches', async () => {
    setDefaultTimezone('America/New_York');
    try {
      const last = series('DTSTART;TZID=America/New_York:99991229T090000', ':FREQ=DAILY;UNTIL=99991231T150000Z', HOUR);
      const { result } = await change([last], { start: '9999-12-29T11:00:00', end: '9999-12-29T12:00:00' }, { starts: [] });
      assert.deepEqual(result.series?.recount, { fewer: { before: 3, after: 2, until: '9999-12-31T10:00:00' } });
    } finally { setDefaultTimezone(SYDNEY); }
  });
});

describe('a new rule for a series', () => {
  it('is refused where an edited occurrence decades back makes its span too long', async () => {
    const old = edited(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '19900114T100000'), HOUR);
    await refused([weekly(), old], { recurrenceRule: { frequency: 'yearly', count: 90 } }, /^This repeating event has an end, but runs for more than 36600 days/);
  });
});

describe('an end alone for an occurrence and every later one', () => {
  it('names the start it has where the end is on another date', async () => {
    await refused([weekly()], { fromOccurrence: '2027-01-14T09:00:00', end: '2027-01-15T10:00:00' },
      /: the series has that occurrence at 2027-01-14T09:00:00, and the end passed is on another date/);
  });
});

describe('a series in UTC made all-day', () => {
  const utc = (start: string, rule: string) => series(`DTSTART:${start}Z`, `:${rule}`, HOUR);

  it('is refused where the rule goes by other dates than the ones listed', async () => {
    // 22:00 in UTC is 9:00 the next day in Sydney.
    await refused([utc('20270107T220000', 'FREQ=WEEKLY;BYSETPOS=1')], { start: '2027-01-08', end: '2027-01-09' }, /where the first occurrence is on 2027-01-07, not 2027-01-08 as/);
    await refused([utc('20270107T220000', 'FREQ=MONTHLY;BYDAY=1TH')], { fromOccurrence: '2027-02-05T09:00:00', start: '2027-02-05', end: '2027-02-06' },
      /goes by the dates in UTC, where that occurrence is on 2027-02-04, not 2027-02-05 as/, { listsAll: true, starts: ['20270107T220000Z', '20270204T220000Z', '20270304T220000Z'] });
  });

  it('keeps a rule outside the repeat menu where both dates are one', async () => {
    const { written } = await change([utc('20270107T010000', 'FREQ=WEEKLY;BYSETPOS=1')], TO_ALL_DAY, { starts: [] });
    assert.equal(property(written[0], 'RRULE'), 'RRULE:FREQ=WEEKLY;BYSETPOS=1');
  });

  it('is told of as past its end where that is before the new first date', async () => {
    const { result } = await change([utc('20270107T133000', 'FREQ=WEEKLY;UNTIL=20270121T133000Z')], { start: '2027-02-10', end: '2027-02-11', moveSeriesTo: true }, { starts: [] });
    assert.ok(result.series?.pastEnd);
    assert.equal(result.series?.switched?.otherDates, undefined);
  });
});

describe('a series made all-day or timed', () => {
  it('keeps the start and length of an edited occurrence', async () => {
    const until = at('DTEND', '20270114T120000');
    const { written, result, text } = await change([weekly(), late(until)], { ...TO_ALL_DAY, transparency: 'free' });
    assert.deepEqual(written[1].filter(l => !/^(BEGIN|END|UID|DTSTAMP|LAST-MODIFIED)[:]/.test(l)).sort(), [
      'RECURRENCE-ID;VALUE=DATE:20270114', 'DTSTART:20270114T100000', 'SUMMARY:Edited', 'SEQUENCE:4', 'DURATION:PT2H',
      'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE', 'TRANSP:TRANSPARENT', 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE',
    ].sort());
    // The free/busy was asked for, so it is not told as a default.
    assert.equal(result.series?.switched?.byDefault, undefined);
    assert.match(text, /Every occurrence is now all-day\. /);
  });

  const LAST = '99991231';
  const LAST_TIMED = series(at('DTSTART', `${LAST}T090000`), ':FREQ=WEEKLY', HOUR);
  const lastDay = (...lines: string[]) => series(`DTSTART;VALUE=DATE:${LAST}`, ':FREQ=WEEKLY', ...lines);
  const editedDay = edited(`RECURRENCE-ID;VALUE=DATE:${LAST}`, `DTSTART;VALUE=DATE:${LAST}`, 'DURATION:P1D');

  it('is refused with an edited occurrence where the first one would end after the year 9999', async () => {
    for (const [blocks, start] of [
      [[LAST_TIMED, edited(at('RECURRENCE-ID', `${LAST}T090000`), at('DTSTART', `${LAST}T093000`), HOUR)], '9999-12-31'],
      [[lastDay('DURATION:P1D'), editedDay], '9999-12-31T23:30:00'],
    ] as const) {
      const { client, writes } = serve([...blocks]);
      await assert.rejects(client.updateCalendarEvent(UID, { series: true, start }), {
        name: 'InvalidInputError', message: '"Planning" is a repeating event, but all of it cannot be changed here in one call: the first occurrence changed would end after the year 9999, '
          + 'so the edited ones cannot be changed with it. Pass an earlier start. Nothing was changed.',
      }, start);
      assert.deepEqual(writes, []);
    }
  });

  it('is refused where an edited occurrence ends after the year 9999', async () => {
    for (const length of ['DURATION:P1D', 'DURATION: P1D ']) {
      const own = editedDay.map(line => (line.startsWith('DURATION') ? length : line));
      const { client, writes } = serve([series('DTSTART;VALUE=DATE:99991224', ':FREQ=WEEKLY', 'DURATION:P1D'), own]);
      await assert.rejects(client.updateCalendarEvent(UID, { series: true, start: '9999-12-24T09:00:00' }),
        /: the edited occurrence of 9999-12-31 ends after the year 9999\. Change that occurrence first, passing both start and end\. Nothing was changed\.$/, length);
      assert.deepEqual(writes, []);
    }
  });

  it('tells of its new length where the one it had cannot be read', async () => {
    const unread = series(START, ':INTERVAL=1;FREQ=WEEKLY', 'DURATION:SOON');
    const { text } = await change([unread], { series: true, start: '2027-01-07', end: '2027-01-08' });
    assert.ok(text.includes(' The series\' length changed from an unreadable length to 1 day. '), text);
  });

  it('tells of its new length where the first occurrence ends after the year 9999, before or after', async () => {
    for (const [block, start, told] of [
      [LAST_TIMED, '9999-12-31', 'from 1 hour to 1 day'],
      [lastDay('DURATION:P1D'), '9999-12-31T23:30:00', 'from 1 day to 1 hour'],
      [lastDay('DURATION:P2D'), '9999-12-31T09:00:00', 'from 2 days to 1 hour'],
      [lastDay(), '9999-12-31T09:00:00', 'from 1 day to 1 hour'],
    ] as const) {
      const { text } = await change([block], { series: true, start });
      assert.ok(text.includes(` The series' length changed ${told}. `), `${start}: ${text}`);
    }
  });

  it('keeps a line of only a no-break space in an edited occurrence, beside the mark that it is shown without its time', async () => {
    const { written } = await change([weekly(), late(HOUR, '\u00a0')], TO_ALL_DAY);
    assert.ok(written[1].includes('\u00a0'));
    assert.ok(written[1].includes('SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE'));
  });

  it('is shown as busy where its free/busy is cleared', async () => {
    const { result, written } = await change([weekly('TRANSP:TRANSPARENT')], { ...TO_ALL_DAY, clearFields: ['transparency'] });
    assert.equal(result.series?.switched?.transparency, 'busy');
    assert.equal(property(written[0], 'TRANSP'), undefined);
  });

  it('writes and tells of no free/busy where every occurrence has the right one already', async () => {
    const { result, written } = await change([ALL_DAY], TO_TIMED);
    assert.equal(property(written[0], 'TRANSP'), undefined);
    assert.equal(result.series?.switched?.byDefault, undefined);
  });

  it('tells of a free/busy only some occurrences did not have', async () => {
    const { result } = await change([weekly('TRANSP:TRANSPARENT'), late(HOUR)], TO_ALL_DAY);
    assert.equal(result.series?.switched?.byDefault, true);
  });

  it('tells of no date lost for an edited all-day occurrence that becomes timed', async () => {
    const moved = edited('RECURRENCE-ID;VALUE=DATE:20270114', 'DTSTART;VALUE=DATE:20270115', 'DURATION:P1D');
    const { result } = await change([ALL_DAY, moved], TO_TIMED);
    assert.deepEqual(result.series?.switched?.edited, [{ of: '2027-01-14', start: '2027-01-15T00:00:00' }]);
    assert.equal(result.series?.switched?.redated, undefined);
  });

  it('takes an edited occurrence that starts and ends in two zones, at the length of the series', async () => {
    const { written } = await change([weekly(), late('DTEND;TZID=Asia/Tokyo:20270114T090000')], TO_ALL_DAY);
    assert.equal(property(written[1], 'DURATION'), 'DURATION:P1D');
  });

  it('replaces the reminders of a record whose lines end in a bare line feed', async () => {
    const { result } = await change([weekly(...alarm('one')), late(HOUR, ...alarm('one'))], TO_ALL_DAY, { lineEnding: '\n' });
    assert.equal(result.reminders?.replaced?.length, 1);
    assert.equal(result.reminders?.defaultsFor, 'all-day');
  });

  it('swaps every reminder for the ones given, on the series and its edited occurrences', async () => {
    const pair = [...alarm('one'), ...alarm('two', '-PT30M')];
    const { result, written } = await change([weekly(...pair), late(HOUR, ...pair)], { ...TO_ALL_DAY, replaceReminders: true, reminders: [{ daysBefore: 1, at: '09:00' }] });
    assert.equal(result.reminders?.replaced?.length, 2);
    // Both are at 9:00 the day before; the edited one starts at 10:00 and not at midnight.
    assert.deepEqual(written.map(block => block.filter(l => l.startsWith('TRIGGER'))), [['TRIGGER;RELATED=START:-PT15H'], ['TRIGGER;RELATED=START:-PT25H']]);
  });

  it('tells of a default reminder that the ones given take the place of', async () => {
    const own = weekly('X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE', ...alarm('one', '-PT15M', 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE'));
    const { result } = await change([own], { ...TO_ALL_DAY, reminders: [{ daysBefore: 1, at: '09:00' }] });
    assert.equal(result.reminders?.replaced?.length, 1);
  });

  it('is refused an email reminder, alone or among others, where the account name is not an address', async () => {
    const reminder = (action: 'email' | 'display', amount: number) => ({ amount, unit: 'hours' as const, action });
    const login = { login: 'owner' };
    for (const reminders of [[reminder('email', 1)], [reminder('email', 1), reminder('display', 2)]]) {
      const { client, writes } = serve([ALL_DAY], login);
      await assert.rejects(client.updateCalendarEvent(UID, { series: true, ...TO_TIMED, reminders }), /The configured CalDAV username is not usable .*"owner"/);
      assert.equal(writes.length, 0);
    }
    const { written } = await change([ALL_DAY], { ...TO_TIMED, reminders: [reminder('display', 1)] }, login);
    assert.ok(written[0].includes('TRIGGER;RELATED=START:-PT1H'));
  });
});

describe('new reminders for a series', () => {
  it('gives back the ones of the series and of its edited occurrences', async () => {
    const { result } = await change([weekly(...alarm('one')), late(HOUR, ...alarm('two'))], { reminders: [{ amount: 1, unit: 'hours' }], replaceReminders: true });
    assert.deepEqual(result.reminders?.removed.map(text => /^UID:(.*)$/m.exec(text)![1].trim()), ['one', 'two']);
  });
});

describe('the mail about a series with guests', () => {
  const ORGANISER = 'ORGANIZER:mailto:owner@example.com';
  const guest = (name: string) => `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${name}@example.com`;
  const four = series(START, ':FREQ=WEEKLY;COUNT=4', HOUR, ORGANISER, guest('ann'));

  it('is planned knowing when the series ends where an edited occurrence has other guests', async () => {
    const plan = await serve([four, late(HOUR, ORGANISER, guest('bob'))]).client.planCalendarUpdate(UID, { series: true, title: 'New' });
    assert.deepEqual([plan.ended, plan.endKnown], [false, true]);
  });

  it('goes out for a later part that has ended where an earlier occurrence was moved past now', async () => {
    const moved = edited(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '20290114T100000'), HOUR, ORGANISER, guest('ann'));
    const { result } = await change([four, moved], { fromOccurrence: '2027-01-21T09:00:00', title: 'New' }, { now: Date.parse('2028-01-01T00:00:00Z') });
    assert.deepEqual([result.scheduling?.notify, result.scheduling?.reason], [true, 'mailed-guests']);
  });
});

describe('a call on every occurrence of a series with an edited one whose name is only in its alarm', () => {
  const nameless = vevent(at('DTSTART', '20270121T110000'), HOUR, 'SUMMARY:Edited', 'SEQUENCE:3',
    'BEGIN:VALARM', 'UID:a', 'TRIGGER:-PT5M', 'ACTION:DISPLAY', 'RECURRENCE-ID:20270121T090000', 'END:VALARM');
  const besides: Array<[string, string[][]]> = [['alone', []], ['beside one named in the zone', [late(HOUR)]],
    ['beside one named with no zone', [edited('RECURRENCE-ID:20270114T090000', at('DTSTART', '20270114T100000'), HOUR)]]];
  const moves: UpdateEventFields[] = [HOUR_ON, { ...HOUR_ON, timeZone: 'Asia/Tokyo' }, { ...TO_TIMED, timeZone: 'floating' }, TO_ALL_DAY, { ...HOUR_ON, recurrenceRule: { frequency: 'weekly', count: 5 } }];

  for (const [where, others] of besides) {
    it(`refuses new times, ${where}`, async () => {
      for (const fields of moves) await refused([weekly(), nameless, ...others], fields, /a deleted or edited occurrence of it is stored in a form that cannot be moved with the series\. Nothing was changed\.$/);
    });

    it(`gives a new rule, and leaves that one as it was, ${where}`, async () => {
      const changed = change([weekly(), nameless, ...others], { recurrenceRule: { frequency: 'weekly', count: 5 } });
      await assert.doesNotReject(changed);
      const { result, written } = await changed;
      assert.deepEqual([property(written[0], 'RRULE'), result.unconfirmed], ['RRULE:FREQ=WEEKLY;COUNT=5', undefined]);
      assert.deepEqual(['DTSTART', 'SUMMARY', 'RECURRENCE-ID'].map(name => property(written[1], name)), ['DTSTART', 'SUMMARY', 'RECURRENCE-ID'].map(name => property(nameless, name)));
    });
  }

  it('refuses a new end where the start of that one cannot be read either', async () => {
    await refused([weekly(), nameless.map(line => (line.startsWith('DTSTART') ? 'DTSTART:soon' : line))], { end: HOUR_ON.end }, /the start of the edited occurrence of an unreadable start cannot be read\. Nothing was changed\.$/);
  });

  it('confirms an answer to an invitation, and a change of this account\'s own copy', async () => {
    const people = ['ORGANIZER:mailto:boss@example.com', `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${LOGIN}`];
    const invitation = [weekly(), nameless].map(block => inserted(block, ...people));
    assert.equal((await serve(invitation).client.respondToCalendarEvent(UID, 'declined', { series: true })).unconfirmed, undefined);
    assert.equal((await change(invitation, { transparency: 'free' })).result.unconfirmed, undefined);
  });

  describe('answered with every other occurrence of an invitation', () => {
    const people = ['ORGANIZER:mailto:boss@example.com', `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${LOGIN}`];
    /** What the answer says is not confirmed, where the server stores the blocks sent as `stores` gives them. */
    const unconfirmed = async (blocks: string[][], stores: (sent: string[][]) => string[][]) => {
      const { client } = makeSeriesServer(record(blocks.map(block => inserted(block, ...people))), {
        starts: THURSDAYS, onWrite: (land, sent) => { land(record(stores(eventBlocks(sent)))); return { status: 204 }; },
      });
      return (await client.respondToCalendarEvent(UID, 'declined', { series: true })).unconfirmed?.failure;
    };

    it('is confirmed where the server stores the series\' own block at another place', async () => {
      assert.equal(await unconfirmed([nameless, weekly()], ([one, own]) => [own, one]), undefined);
    });

    const later = edited(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T120000'), HOUR);
    const unanswered = (block: string[]) => block.map(line => line.replace('PARTSTAT=DECLINED', 'PARTSTAT=ACCEPTED'));

    it('is confirmed where the server stores two edited occurrences in the other order', async () => {
      assert.equal(await unconfirmed([weekly(), late(HOUR), later], ([own, one, two]) => [own, two, one]), undefined);
    });

    it('is not confirmed where the server stores the answer on the edited occurrence and not on the series', async () => {
      assert.match(await unconfirmed([weekly(), late(HOUR)], ([own, one]) => [unanswered(own), one]) ?? 'confirmed', /^Not confirmed: the answer to every occurrence/);
    });

    it('is not confirmed where the server stores the answer on one of two edited ones with one name', async () => {
      for (const one of [late(HOUR), nameless]) {
        assert.match(await unconfirmed([weekly(), one, one], ([own, first, second]) => [own, first, unanswered(second)]) ?? 'confirmed', /^Not confirmed: the answer to every occurrence/);
      }
    });

    it('is not confirmed where the server holds one more under a name that was sent', async () => {
      const more = (sent: string[][]) => [...sent, sent[1].map(line => (line.startsWith('SUMMARY') ? 'SUMMARY:Another' : line))];
      for (const one of [late(HOUR), nameless]) {
        assert.equal(await unconfirmed([weekly(), one], sent => sent), undefined);
        assert.match(await unconfirmed([weekly(), one], more) ?? 'confirmed', /^Not confirmed: the answer to every occurrence/);
      }
    });
  });

  it('confirms each where two edited ones have no name of their own, or one name between them', async () => {
    const people = ['ORGANIZER:mailto:boss@example.com', `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${LOGIN}`];
    const other = (block: string[]) => block.map(line => (line.startsWith('SUMMARY') ? 'SUMMARY:Another' : line));
    for (const [what, one] of [['no name', nameless], ['one name', late(HOUR)]] as const) {
      const blocks = [weekly(), one, other(one)];
      const invitation = blocks.map(block => inserted(block, ...people));
      assert.equal((await serve(invitation).client.respondToCalendarEvent(UID, 'declined', { series: true })).unconfirmed, undefined, `answer, ${what}`);
      assert.equal((await change(invitation, { transparency: 'free' })).result.unconfirmed, undefined, `free/busy, ${what}`);
      assert.equal((await change(blocks, { title: 'New' })).result.unconfirmed, undefined, `title, ${what}`);
    }
  });
});
