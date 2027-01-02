// A whole series whose stored lines are spelled as this server would not write them, or cannot be
// read: what a change to all of it sends, says and refuses (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import type { UpdateEventFields } from './caldav-write-results.js';
import { InvalidInputError } from './coerce.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, property } from './testing/caldav-expansion.js';
import { LOGIN, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent } from './testing/caldav-series-server.js';
import { FOURTH, SERIES, SINGLE, THURSDAYS } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

/** `block` with each line starting as a key does replaced by that key's lines; undefined takes it out. */
const swapped = (block: string[], changes: Record<string, string | string[] | undefined>) => {
  for (const key of Object.keys(changes)) assert.ok(block.some(line => line.startsWith(key)), `the fixture has a line starting ${key}`);
  return block.flatMap((line) => {
    const key = Object.keys(changes).find(k => line.startsWith(k));
    return key === undefined ? [line] : changes[key] ?? [];
  });
};
const edited = (name: string, start: string, ...lines: string[]) => vevent(name, start, 'DURATION:PT1H', 'SUMMARY:Offsite', 'SEQUENCE:3', ...lines);
const CAMP = vevent('DTSTART;VALUE=DATE:20270107', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp');
const FLOATING = vevent('DTSTART:20270107T090000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp');

const serve = (blocks: string[][] | string) => makeSeriesServer(typeof blocks === 'string' ? blocks : record(blocks), { starts: THURSDAYS });
async function change(blocks: string[][] | string, fields: UpdateEventFields) {
  const server = serve(blocks);
  const result = await server.client.updateCalendarEvent(UID, fields).catch((err: Error) => assert.fail(`refused: ${err.message}`));
  assert.equal(server.writes.length, 1);
  return { ...server, result, sent: eventBlocks(server.writes[0].body!.join('\r\n')) };
}
async function refused(blocks: string[][], fields: UpdateEventFields, message: string) {
  const { client, writes } = serve(blocks);
  await assert.rejects(() => client.updateCalendarEvent(UID, fields), (err: unknown) => {
    assert.ok(err instanceof InvalidInputError, `expected InvalidInputError, got ${err}`);
    assert.equal(err.message, message);
    return true;
  });
  assert.equal(writes.length, 0);
}
const cannot = (title: string, why: string) => `"${title}" is a repeating event, but all of it cannot be changed here in one call: ${why}. Nothing was changed.`;
const starting = (block: string[], name: string) => block.filter(line => line.startsWith(name));
const RENAME = { series: true, title: 'New' };

describe('a new title for a series', () => {
  it('is refused where any name of an edited occurrence applies to later ones, and only then', async () => {
    const start = at('DTSTART', '20270211T093000');
    await refused([SERIES, vevent(at('RECURRENCE-ID', '20270211T090000'), `RECURRENCE-ID;TZID=${SYDNEY};RANGE=THISANDFUTURE:20270211T090000`, start, 'SUMMARY:Offsite')], RENAME,
      cannot('Planning', 'an edited occurrence of it applies to every later one too, which this server cannot make'));
    const { sent } = await change([SERIES, edited(at('RECURRENCE-ID', '20270211T090000;RANGE=THISANDFUTURE'), start)], RENAME);
    assert.equal(property(sent[0], 'SUMMARY'), 'SUMMARY:New');
  });

  it('is taken where an edited occurrence\'s name spells the zone another way than its start', async () => {
    const { sent } = await change([SERIES, edited('RECURRENCE-ID;TZID=/Australia/Sydney:20270211T090000', at('DTSTART', '20270211T090000'))], RENAME);
    assert.deepEqual(sent.map(block => property(block, 'SUMMARY')), ['SUMMARY:New', 'SUMMARY:Offsite']);
  });

  it('raises a number stored after a space or a plus sign, and refuses one that is not whole', async () => {
    for (const stored of ['SEQUENCE: 3', 'SEQUENCE:+3']) {
      const { sent } = await change([swapped(SERIES, { SEQUENCE: stored })], RENAME);
      assert.equal(property(sent[0], 'SEQUENCE'), 'SEQUENCE:4');
    }
    await refused([swapped(SERIES, { SEQUENCE: 'SEQUENCE:3.5' })], RENAME, cannot('Planning', 'the revision number stored on it is not one this server can raise'));
  });

  it('is refused where one part of the series names two organizers', async () => {
    const organizer = `ORGANIZER:mailto:${LOGIN}`;
    await refused([inserted(SERIES, organizer, organizer), edited(at('RECURRENCE-ID', '20270211T090000'), at('DTSTART', '20270211T093000'), organizer)], RENAME, cannot('Planning', 'it names more than one organizer'));
  });

  it('shows no start where the stored one is missing or is not a time, whatever dates its text holds', async () => {
    const starts = [undefined, 'DTSTART:before 2027-01-07', 'DTSTART:2027-01-07 or so'];
    for (const start of starts) {
      const { series } = await serve([swapped(FLOATING, { DTSTART: start })]).client.planCalendarUpdate(UID, RENAME);
      assert.deepEqual(series?.firstStart, { before: 'an unreadable start', after: 'an unreadable start' });
    }
  });

  it('shows a start in the second pass of a repeated hour with its offset', async () => {
    const { series } = await serve([swapped(FLOATING, { DTSTART: 'DTSTART:20270403T163000Z' })]).client.planCalendarUpdate(UID, RENAME);
    assert.equal(series?.firstStart.before, '2027-04-04T02:30:00+10:00');
  });
});

it('a change that raises no number leaves the number as it is spelled', async () => {
  const { sent } = await change([swapped(SERIES, { SEQUENCE: 'SEQUENCE:03' })], { occurrence: FOURTH, title: 'New' });
  assert.equal(property(sent[0], 'SEQUENCE'), 'SEQUENCE:03');
});

it('a series with blank lines in it can be deleted', async () => {
  const { client, writes } = serve([inserted(SERIES, '', '\u00a0')]);
  await client.deleteCalendarEvent(UID, undefined, undefined, { series: true });
  assert.deepEqual(writes.map(write => write.method), ['delete']);
});

describe('taking the repeat off says what had become of the first occurrence', () => {
  const dropped = async (...blocks: string[][]) => (await change(blocks, { series: true, clearFields: ['recurrenceRule'] })).result.stoppedRepeating?.dropped;
  const UNKNOWN = { exclusions: 1, edited: 0, firstWas: 'unknown' };

  it('as unknown where an exclusion cannot be read', async () => {
    for (const exclusion of [`EXDATE;X-NOTE=a"b";TZID=${SYDNEY}:20270107T090000`, at('EXDATE', '20270107T090000X')]) {
      assert.deepEqual(await dropped(swapped(SERIES, { EXDATE: exclusion })), UNKNOWN, exclusion);
    }
    for (const exclusion of ['EXDATE;VALUE=DATE:120270107', 'EXDATE;VALUE=DATE:202701070', 'EXDATE;VALUE=DATE:20270121T090000']) assert.deepEqual(await dropped(inserted(CAMP, exclusion)), UNKNOWN, exclusion);
  });

  it('as unknown where the exclusion is in a zone and the series has none', async () => {
    assert.deepEqual(await dropped(inserted(FLOATING, at('EXDATE', '20270121T090000'))), UNKNOWN);
  });

  it('as deleted where a series stored in UTC excludes that moment in a zone', async () => {
    const utc = swapped(FLOATING, { DTSTART: 'DTSTART:20270106T220000Z' });
    assert.deepEqual(await dropped(inserted(utc, at('EXDATE', '20270107T090000'))), { ...UNKNOWN, firstWas: 'deleted' });
  });

  it('as unknown where the first start cannot be read and any occurrence was deleted or edited', async () => {
    const startless = swapped(FLOATING, { DTSTART: undefined });
    const exclusion = 'EXDATE:20270121T090000';
    const own = edited('RECURRENCE-ID:20270211T090000', 'DTSTART:20270211T093000');
    const none = await dropped(startless);
    assert.ok(none);
    assert.equal(none.firstWas, undefined);
    assert.deepEqual(await dropped(inserted(startless, exclusion)), UNKNOWN);
    assert.deepEqual(await dropped(inserted(startless, exclusion), own), { ...UNKNOWN, edited: 1 });
    const unread = swapped(FLOATING, { DTSTART: 'DTSTART:soon' });
    assert.deepEqual(await dropped(inserted(unread, 'EXDATE:later')), UNKNOWN);
    assert.deepEqual(await dropped(unread, edited('RECURRENCE-ID:later', 'DTSTART:20270211T093000')), { exclusions: 0, edited: 1, firstWas: 'unknown' });
  });

  it('as unknown where the first start is in UTC and cannot be read, beside an exclusion in a zone', async () => {
    for (const start of ['soonZ', 'x20270106T220000Z', '20270106T220000ZZ']) {
      assert.deepEqual(await dropped(inserted(swapped(FLOATING, { DTSTART: `DTSTART:${start}` }), at('EXDATE', '20270107T090000'))), UNKNOWN, start);
    }
  });

  it('and counts an exclusion given twice once, with a space before one of them', async () => {
    assert.equal((await dropped(swapped(SERIES, { EXDATE: at('EXDATE', 'unknown, unknown') })))?.exclusions, 1);
  });
});

describe('a new time for a series', () => {
  const LATER = { series: true, start: '2027-01-07T10:00:00' };

  it('reaches every exclusion of a record with bare line feeds, and of one whose lines are folded', async () => {
    const plain = await change(record([SERIES]).replace(/\r\n/g, '\n'), LATER);
    assert.ok(plain.writes[0].body!.join('').includes(`\n${at('EXDATE', '20270121T100000')}\n`));
    const folded = swapped(SERIES, { EXDATE: [`EXDATE;TZID=${SYDNEY}:2027\r\n 0121T090000`, at('EXDATE', '20270128T090000')] });
    const { sent } = await change([folded], LATER);
    assert.deepEqual(starting(sent[0], 'EXDATE'), [at('EXDATE', '20270121T100000'), at('EXDATE', '20270128T100000')]);
    assert.deepEqual(starting(sent[0], 'SUMMARY'), ['SUMMARY:Planning']);
  });

  it('keeps an exclusion on the series\' clock where daylight saving skips that clock', async () => {
    const { sent } = await change([swapped(SERIES, { DTSTART: at('DTSTART', '20270905T090000'), EXDATE: at('EXDATE', '20271003T090000') })], { series: true, start: '2027-09-05T02:30:00' });
    assert.deepEqual(starting(sent[0], 'EXDATE'), [at('EXDATE', '20271003T023000')]);
  });

  const ruleSent = async (block: string[], fields: UpdateEventFields = LATER) => property((await change([block], fields)).sent[0], 'RRULE');
  const TIMED = { series: true, start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00' };

  it('takes the end of the repeat rule to the last second of its day, with or without a space after it', async () => {
    for (const until of ['20270601T235959Z', '20270601T235959Z ', '20270601T120000Z', '20270601T120000Z ']) {
      assert.equal((await ruleSent(swapped(FLOATING, { RRULE: `RRULE:FREQ=WEEKLY;UNTIL=${until}` })))?.trimEnd(), 'RRULE:FREQ=WEEKLY;UNTIL=20270601T235959Z', until);
    }
  });

  it('is refused where the repeat rule\'s end is in small letters', async () => {
    for (const until of ['20270601t235959z', '20270601T235959z', '20270601T120000z']) {
      await refused([swapped(FLOATING, { RRULE: `RRULE:FREQ=WEEKLY;UNTIL=${until}` })], LATER, cannot('Camp', 'the end of its repeat rule is stored in a form that cannot be moved with the series'));
    }
  });

  it('takes the end from the rule itself where a parameter of its line has the same name', async () => {
    for (const parameter of ['20270501', 'x20270601', '2x']) {
      const line = (end: string) => `RRULE;UNTIL=${parameter};X-NOTE=1:FREQ=WEEKLY;UNTIL=${end}`;
      assert.equal(await ruleSent(swapped(SERIES, { RRULE: line('20270527T000000Z') }), { series: true, start: '2027-01-07T11:00:00' }), line('20270527T135959Z'));
      assert.equal(await ruleSent(swapped(FLOATING, { RRULE: line('20270601T000000Z') })), line('20270601T235959Z'));
      assert.equal(await ruleSent(swapped(CAMP, { RRULE: line('20270601T000000Z') }), TIMED), line('20270601T135959Z'));
      // Stored in UTC, where the last occurrence is on the date before the one listed.
      const utc = swapped(FLOATING, { DTSTART: 'DTSTART:20270106T220000Z', RRULE: line('20270526T220000Z') });
      assert.equal(await ruleSent(utc, { series: true, start: '2027-01-07', end: '2027-01-08' }), line('20270527T000000Z'));
    }
  });

  it('takes no end from a parameter of a rule that has none', async () => {
    const rule = 'RRULE;UNTIL=20270501:FREQ=WEEKLY';
    assert.equal(await ruleSent(swapped(SERIES, { RRULE: rule })), rule);
  });

  it('is refused where a deleted occurrence is on a line with a quote that is never closed', async () => {
    await refused([inserted(FLOATING, 'EXDATE;X=":20270121T090000')], LATER, cannot('Camp', 'a deleted or edited occurrence of it is stored in a form that cannot be moved with the series'));
  });

  it('is refused where a deleted occurrence is before the year 1', async () => {
    const old = vevent('DTSTART;VALUE=DATE:00010104', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'EXDATE;VALUE=DATE:00001231', 'SUMMARY:Old');
    await refused([old], { series: true, start: '0001-01-11', moveSeriesTo: true }, cannot('Old', 'a deleted or edited occurrence of it is stored in a form that cannot be moved with the series'));
  });

  it('is refused where the stored start is missing or cannot be read, before what is passed is judged', async () => {
    await refused([swapped(FLOATING, { DTSTART: undefined })], LATER, cannot('Camp', 'its start cannot be read'));
    await refused([swapped(FLOATING, { DTSTART: 'DTSTART:soon' })], { series: true, end: '2027-01-08' }, cannot('Camp', 'its start cannot be read'));
  });

  it('is refused by name where it is not a time', async () => {
    await refused([FLOATING], { series: true, start: 'soon' }, 'start must be ISO-8601 date or datetime (got: "soon")');
    for (const scope of [{ series: true }, { fromOccurrence: FOURTH }]) {
      await refused([SERIES], { ...scope, end: 'soon' }, 'end must be ISO-8601 date or datetime (got: "soon")');
    }
    await refused([SERIES], { series: true, end: '2027-13-01' }, 'end is not a real calendar date (got: 2027-13-01)');
  });

  it('keeps the spelling of an all-day rule\'s end', async () => {
    const { sent } = await change([swapped(CAMP, { RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270601' })], { series: true, start: '2027-01-08', moveSeriesTo: true });
    assert.equal(property(sent[0], 'RRULE'), 'RRULE:FREQ=WEEKLY;UNTIL=20270601');
  });
});

describe('the length of a series', () => {
  it('is said to have been no time where none was stored', async () => {
    const { result } = await change([swapped(SERIES, { DURATION: undefined })], { series: true, end: '2027-01-07T10:00:00' });
    assert.deepEqual(result.series?.length, { before: 'no time', after: '1 hour' });
  });

  it('is written over both an end and a length an edited occurrence is stored with', async () => {
    const own = edited(at('RECURRENCE-ID', '20270211T090000'), at('DTSTART', '20270211T090000'), at('DTEND', '20270211T100000'));
    const { sent } = await change([SERIES, own], { series: true, end: '2027-01-07T11:00:00' });
    assert.deepEqual(sent[1].filter(line => /^(DTEND|DURATION)/.test(line)), ['DURATION:PT2H']);
  });

  it('goes to an edited occurrence stored with the same one, a day that is 25 hours long there, spaces aside', async () => {
    // A day from 9:00 on 3 April 2027 has the end of daylight saving in it.
    const stored = (series: string, own: string) => [swapped(SERIES, { DURATION: series }), swapped(edited(at('RECURRENCE-ID', '20270401T090000'), at('DTSTART', '20270403T090000')), { DURATION: own })];
    for (const [series, own] of [['DURATION:P1D', 'DURATION: P1D'], ['DURATION: P1D', 'DURATION:P1D']]) {
      const { sent } = await change(stored(series, own), { series: true, start: '2027-01-07T09:00:00', end: '2027-01-07T11:00:00' });
      assert.deepEqual(sent.map(block => property(block, 'DURATION')), ['DURATION:PT2H', 'DURATION:PT2H']);
    }
  });

  it('is refused a change of one side where the two have different zones, naming each', async () => {
    const refusal = (sides: string) => `This event ${sides}, and a repeating event keeps a length, which cannot carry the second zone. Make this change in Fastmail. Nothing was changed.`;
    const later = { series: true, start: '2027-01-07T10:00:00' };
    await refused([swapped(SERIES, { DURATION: 'DTEND:20270107T100000' })], later, refusal(`starts in time zone "${SYDNEY}" and ends in no time zone`));
    await refused([swapped(FLOATING, { DURATION: 'DTEND;TZID=Asia/Tokyo:20270107T100000' })], later, refusal('starts in no time zone and ends in "Asia/Tokyo"'));
  });
});

describe('making an event repeat', () => {
  const recurrenceRule = { frequency: 'weekly' };

  it('is refused where the event has an end and no start', async () => {
    await refused([swapped(SINGLE, { DTSTART: undefined })], { recurrenceRule }, 'This event\'s start or end cannot be read, so it cannot be made to repeat here. Nothing was changed.');
  });

  it('is refused where the organizer stops being one of this account\'s addresses during the call', async () => {
    const { client, writes } = serve([inserted(SINGLE, `ORGANIZER:mailto:${LOGIN}`)]);
    const answers = [LOGIN, 'other@example.com'];
    (client as any).client.fetchCalendarUserAddresses = async () => [`mailto:${answers.shift()}`];
    await assert.rejects(() => client.updateCalendarEvent(UID, { recurrenceRule }), { message: '"Once" cannot be made to repeat here: someone else organises it, and this server does not make an invitation repeat. Nothing was changed.' });
    assert.equal(writes.length, 0);
  });

  it('with the start it has, changes no time of one stored with two lengths', async () => {
    const { result } = await change([swapped(SINGLE, { DTEND: ['DURATION:PT1H', 'DURATION:PT2H'] })], { recurrenceRule, start: '2027-01-07T09:00:00' });
    assert.equal(result.start, undefined);
  });
});

it('new reminders for a series leave an edited occurrence whose default reminders are other ones', async () => {
  const following = (minutes: number) => ['X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE', 'BEGIN:VALARM', `UID:alarm-${minutes}`, `TRIGGER;RELATED=START:-PT${minutes}M`,
    'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE', 'END:VALARM'];
  const own = edited(at('RECURRENCE-ID', '20270211T090000'), at('DTSTART', '20270211T093000'), ...following(30));
  const { sent } = await change([inserted(SERIES, ...following(15)), own], { series: true, reminders: [{ amount: 1, unit: 'hours' }], replaceReminders: true });
  assert.deepEqual(sent.map(block => starting(block, 'TRIGGER')), [['TRIGGER;RELATED=START:-PT1H'], ['TRIGGER;RELATED=START:-PT30M']]);
});

describe('an invitation with extra dates', () => {
  const invited = (block: string[], ...lines: string[]) => inserted(block, 'ORGANIZER:mailto:boss@example.com', `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${LOGIN}`, ...lines);
  const own = (name: string, start: string, ...lines: string[]) => invited(edited(at('RECURRENCE-ID', name), at('DTSTART', start)), ...lines);

  it('is refused where one of them is not the rule\'s or cannot be read, or an edited occurrence has them', async () => {
    const refusal = '"Planning" is a repeating event, but one occurrence of it cannot be answered here: it lists extra occurrence dates, which this server cannot verify. Nothing was answered.';
    for (const blocks of [
      [invited(SERIES, at('RDATE', '20270211T090000,20270212T090000'))],
      [invited(SERIES, at('RDATE', '20270211T090000,soon'))],
      [invited(swapped(SERIES, { RRULE: 'RRULE:FREQ=DAILY' }), at('RDATE', 'soon,22000101T090000'))],
      [invited(SERIES), own('20270211T090000', '20270211T093000', at('RDATE', '20270212T090000'))],
    ]) {
      const { client, writes } = serve(blocks);
      await assert.rejects(() => client.respondToCalendarEvent(UID, 'accepted', { occurrence: FOURTH }), { message: refusal });
      assert.equal(writes.length, 0);
    }
  });

  it('does not show an occurrence hidden behind another where the rule cannot say what the dates are', async () => {
    const hourly = swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;BYHOUR=9' });
    const blocks = [invited(hourly, at('RDATE', '20270218T090000')), own('20270128T090000', '20270130T090000'), own('20270211T090000', '20270130T090000')];
    await assert.rejects(() => serve(blocks).client.getCalendarEventById(UID, FOURTH), { message: '"Planning" is a repeating event, but one occurrence of it cannot be read here: '
      + 'another occurrence of the series is stored at the same start, and the calendar server shows only one of them.' });
  });
});
