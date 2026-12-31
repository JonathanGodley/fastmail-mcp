// Changing and deleting a whole repeating event, removing its repeat rule, and giving a rule to
// an event that has none (#146).

import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { fetchCalendarObjects, type DAVClient } from 'tsdav';
import { CalDAVCalendarClient, SeriesWriteError, deleteCalendarEventContent, describeMoveEffects, seriesWriteErrorResult, updateCalendarEventContent } from './caldav-client.js';
import type { CalendarRecurrenceRule, UpdateCalendarEventResult, UpdateEventFields } from './caldav-client.js';
import { InvalidInputError } from './coerce.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { dataProp, etagProp, makeFakeCalDAVServer, multistatus, resp, type FakeOverride } from './testing/caldav-fake-server.js';
import { makeMockDAVClient, scheduleAddressStubs } from './testing/caldav-mock.js';

type PutParams = Parameters<DAVClient['updateCalendarObject']>[0];
type DeleteParams = Parameters<DAVClient['deleteCalendarObject']>[0];

const LOGIN = 'owner@example.com';
const UID = 'series-146@example.com';
const CAL_URL = 'https://caldav.example.invalid/dav/calendars/user/probe/personal/';
const EVENT_URL = `${CAL_URL}series.ics`;
const SYDNEY = 'Australia/Sydney';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const vevent = (...lines: string[]) => ['BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20261225T000000Z', ...lines, 'END:VEVENT'];
const DEFINITION = [
  'BEGIN:VTIMEZONE', `TZID:${SYDNEY}`,
  'BEGIN:STANDARD', 'DTSTART:19700405T030000', 'RRULE:FREQ=YEARLY;BYMONTH=4;BYDAY=1SU', 'TZOFFSETFROM:+1100', 'TZOFFSETTO:+1000', 'END:STANDARD',
  'BEGIN:DAYLIGHT', 'DTSTART:19701004T020000', 'RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=1SU', 'TZOFFSETFROM:+1000', 'TZOFFSETTO:+1100', 'END:DAYLIGHT',
  'END:VTIMEZONE',
];
const BOUNDED = [...DEFINITION.slice(0, 2), 'TZUNTIL:20270218T000000Z', ...DEFINITION.slice(2)];
const record = (blocks: string[][], definition: string[] = DEFINITION) =>
  ['BEGIN:VCALENDAR', 'VERSION:2.0', ...definition, ...blocks.flat(), 'END:VCALENDAR'].join('\r\n');

const at = (name: string, clock: string) => `${name};TZID=${SYDNEY}:${clock}`;
const ALARM = ['BEGIN:VALARM', 'UID:alarm-1', 'TRIGGER;RELATED=START:-PT15M', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
// Weekly on Thursdays from 7 January 2027, as the web app stores one; the third is deleted.
const SERIES = vevent(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', at('EXDATE', '20270121T090000'),
  'SUMMARY:Planning', 'TRANSP:OPAQUE', 'SEQUENCE:3', ...ALARM);
/** Edited in its location alone, so it still has the series' title and time. */
const FOLLOWER = vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270128T090000'), 'DURATION:PT1H', 'SUMMARY:Planning', 'LOCATION:Room 2', 'SEQUENCE:3', ...ALARM);
/** Edited in its title, its time and its length. */
const OWN = vevent(at('RECURRENCE-ID', '20270211T090000'), at('DTSTART', '20270211T093000'), 'DURATION:PT2H', 'SUMMARY:Planning offsite', 'SEQUENCE:3');
const EDITED = record([SERIES, FOLLOWER, OWN]);
const GUEST = 'ATTENDEE:mailto:guest@example.com';
const OURS = `ORGANIZER:mailto:${LOGIN}`;
const inserted = (block: string[], ...lines: string[]) => [...block.slice(0, -1), ...lines, 'END:VEVENT'];
/** `block` with each line starting as a key does replaced by that key's value; undefined takes it out. */
const swapped = (block: string[], changes: Record<string, string | undefined>) => block.flatMap((line) => {
  const key = Object.keys(changes).find(k => line.startsWith(k));
  return key === undefined ? [line] : changes[key] === undefined ? [] : [changes[key]!];
});

/** The record's event blocks, unfolded, with the write's own timestamps and generated ids replaced. */
function eventBlocks(data: string): string[][] {
  const lines = data.replace(/\r\n[ \t]/g, '')
    .replace(/^(DTSTAMP|LAST-MODIFIED):(?!20261225T000000Z)\d{8}T\d{6}Z/gm, '$1:now').replace(/^UID:[0-9a-f-]{36}/gm, 'UID:new').split('\r\n');
  return lines.flatMap((line, i) => (line === 'BEGIN:VEVENT' ? [lines.slice(i, lines.indexOf('END:VEVENT', i) + 1)] : []));
}
/** A block's lines in one order, since where a new line lands says nothing about the event. */
const sorted = (blocks: string[][]) => blocks.map(b => [...b].sort());
/** `block` as a write that changed it leaves it: its number raised and stamped. */
const changed = (block: string[], changes: Record<string, string | undefined> = {}, ...lines: string[]) =>
  inserted(swapped(block, { DTSTAMP: 'DTSTAMP:now', 'SEQUENCE:': 'SEQUENCE:4', ...changes }), 'LAST-MODIFIED:now', ...lines);
/** `block` as a write that raised the number leaves it where it changed nothing else on it. */
const renumbered = (block: string[]) => changed(block);
const definitionOf = (data: string) => data.split('BEGIN:VEVENT')[0];

/** How a stub server answers a write: `land` stores it, and what is returned (or thrown) is the answer. */
type OnWrite = (land: (as?: string) => void, sent: string | undefined) => unknown;
const lands: OnWrite = (land) => { land(); return { status: 204 }; };

function makeServer(stored: string, addresses: string[] | Error = [`mailto:${LOGIN}`], onWrite: OnWrite = lands, onReadBack?: () => FakeOverride) {
  let held: string | undefined = stored;
  const puts: PutParams[] = [];
  const deletes: DeleteParams[] = [];
  const client = new CalDAVCalendarClient({ username: LOGIN, password: 'x' });
  (client as any).client = makeMockDAVClient([{ displayName: 'Personal', url: CAL_URL }], {
    ...scheduleAddressStubs(addresses instanceof Error ? [] : addresses),
    ...(addresses instanceof Error ? { propfind: mock.fn(async () => { throw addresses; }) } : {}),
    // The read after a write names the record's url, and goes through the library's own code.
    fetchOverride: ((...request) => makeFakeCalDAVServer(
      { [CAL_URL]: held == null ? [] : [{ href: EVENT_URL, data: held, etag: '"v0"' }] }, onReadBack,
    ).fetch(...request)) as typeof globalThis.fetch,
    fetchCalendarObjects: mock.fn(async (p: Parameters<typeof fetchCalendarObjects>[0]) =>
      (p.objectUrls ? fetchCalendarObjects(p) : [{ data: held!, url: EVENT_URL, etag: '"v0"' }])),
    updateCalendarObject: mock.fn(async (p: PutParams) => {
      puts.push(p);
      const sent = p.calendarObject.data as string;
      return onWrite((as = sent) => { held = as; }, sent);
    }),
    deleteCalendarObject: mock.fn(async (p: DeleteParams) => { deletes.push(p); return onWrite((as) => { held = as; }, undefined); }),
  });
  return { client, puts, deletes };
}

/** The result of a call that must be accepted; a refusal fails here, with its own words. */
const accepted = <T>(call: Promise<T>): Promise<T> => call.catch((err: Error) => assert.fail(`refused: ${err.message}`));

/** Make the change and give what was sent. Every write here is conditional on the record read, and mails nobody. */
async function change(stored: string, fields: UpdateEventFields) {
  const { client, puts } = makeServer(stored);
  const result = await accepted(client.updateCalendarEvent(UID, fields));
  assert.equal(result.unconfirmed, undefined);
  assert.equal(puts.length, 1);
  assert.equal(puts[0].calendarObject.etag, '"v0"');
  assert.equal(puts[0].headers?.['Scheduling-Enabled'], 'F');
  const data = puts[0].calendarObject.data as string;
  return { result, data, blocks: eventBlocks(data) };
}
const changeAll = (stored: string, fields: UpdateEventFields) => change(stored, { series: true, ...fields });

const isRefusal = (pattern: RegExp) => (err: unknown) => {
  assert.ok(err instanceof InvalidInputError, `expected InvalidInputError, got ${err}`);
  assert.match(err.message, pattern);
  return true;
};
async function refuses(stored: string, fields: UpdateEventFields, pattern: RegExp) {
  const { client, puts } = makeServer(stored);
  await assert.rejects(() => client.updateCalendarEvent(UID, fields), isRefusal(pattern));
  assert.equal(puts.length, 0);
}
const refusesAll = (stored: string, fields: UpdateEventFields, pattern: RegExp) => refuses(stored, { series: true, ...fields }, pattern);
async function refusesDelete(stored: string, scope: { occurrence?: unknown; series?: unknown }, pattern: RegExp) {
  const { client, puts, deletes } = makeServer(stored);
  await assert.rejects(() => client.deleteCalendarEvent(UID, scope.occurrence, undefined, { series: scope.series }), isRefusal(pattern));
  assert.equal(puts.length + deletes.length, 0);
}

const SINGLE = vevent(at('DTSTART', '20270107T090000'), at('DTEND', '20270107T100000'), 'SUMMARY:Once', 'SEQUENCE:3');
const title = 'New';

describe('the scope of a write to a repeating event', () => {
  it('is refused when it is not stated, naming the choices', async () => {
    await refuses(record([SERIES]), { title }, /^"Planning" is a repeating event, so the call must say which part of it is changed\. Pass series: true for every occurrence; or occurrence for one: the recurrenceId of that occurrence's list_calendar_events row, or its start for the first occurrence, whose row has no recurrenceId; or fromOccurrence, with that recurrenceId, for one other than the first and every later one\. Nothing was changed\. /);
    await refuses(record([SERIES]), { title, series: 'false', occurrence: null }, /so the call must say which part/);
    await refusesDelete(record([SERIES]), {}, /^"Planning" is a repeating event, so the call must say which part of it is deleted\. Pass series: true for every occurrence; or occurrence for one: the recurrenceId of that occurrence's list_calendar_events row, or its start for the first occurrence, whose row has no recurrenceId; or fromOccurrence, with that recurrenceId, for one other than the first and every later one\. Nothing was deleted\. /);
  });

  it('is refused when both are passed, on any event', async () => {
    const occurrence = '2027-01-28T09:00:00';
    for (const stored of [record([SERIES]), record([SINGLE])]) {
      await refuses(stored, { title, occurrence, series: true }, /^series and occurrence were both passed, and a call changes one part of a repeating event\. Pass only one: series: true for every occurrence; or occurrence for one: /);
      await refusesDelete(stored, { occurrence, series: 'true' }, /^series and occurrence were both passed, and a call deletes one part [\s\S]*Nothing was deleted\.$/);
    }
  });

  it('series is refused on an event that does not repeat', async () => {
    await refuses(record([SINGLE]), { title, series: true }, /^series was passed, but "Once" is not a repeating event\. Nothing was changed\. To change this event, call again without series; to make it repeat, pass recurrenceRule without series\.$/);
    await refusesDelete(record([SINGLE]), { series: true }, /^series was passed, but "Once" is not a repeating event\. Nothing was deleted\. To delete this event, call again without series\.$/);
  });

  it('a series no choice would work on gets the reasons, and is offered neither', async () => {
    const received = record([inserted(SERIES, 'ORGANIZER:mailto:boss@example.com', `ATTENDEE:mailto:${LOGIN}`)]);
    await refuses(received, { title }, /Pass series: true for every occurrence; or occurrence for one: [^;]*\. fromOccurrence would be refused: someone else organises it, and one occurrence and every later one of an invitation cannot be changed\. Someone else organises it, so only its transparency and reminders can be changed, in a call that passes nothing else but which part of it is meant\. Nothing/);
    await refusesDelete(received, {}, /Pass series: true for every occurrence; or occurrence for one: [^;]*\. fromOccurrence would be refused: someone else organises it, and one occurrence and every later one of an invitation cannot be deleted\. Nothing/);
    await refuses(record([inserted(SERIES, 'EXRULE:FREQ=MONTHLY')]), { title }, /cannot be changed here, whole or in part, and no other parameter allows it\. series would be refused: it excludes occurrences by a rule/);
    await refuses(record([inserted(SERIES, OURS, GUEST)]), { title }, /so the call must say which part of it is changed\. Pass series: true for every occurrence; or occurrence for one: .*; or fromOccurrence, with that recurrenceId/);
    await refusesDelete(record([inserted(SERIES, OURS)]), {}, /Pass series: true for every occurrence; or occurrence for one: .*; or fromOccurrence, with that recurrenceId, for one other than the first and every later one\. Nothing/);
  });
});

describe('update_calendar_event series: a field change', () => {
  it('a new title reaches the edited occurrence that had the series\' old one, and not one with its own', async () => {
    const { blocks, data, result } = await changeAll(EDITED, { title: 'Planning, long' });
    assert.deepEqual(sorted(blocks), sorted([
      changed(SERIES, { SUMMARY: 'SUMMARY:Planning\\, long' }), changed(FOLLOWER, { SUMMARY: 'SUMMARY:Planning\\, long' }), renumbered(OWN),
    ]));
    assert.equal(definitionOf(data), definitionOf(EDITED), 'a definition with no end is the web app\'s own form, and stays');
    assert.deepEqual(result, { eventId: UID, start: undefined, end: undefined, brokenCollections: undefined });
  });

  it('a field the series lacked reaches each edited occurrence that lacked it, an empty one included', async () => {
    const blank = inserted(OWN, 'LOCATION:');
    const { blocks } = await changeAll(record([SERIES, FOLLOWER, blank]), { location: 'Room 9', description: 'Agenda', transparency: 'free' });
    assert.deepEqual(sorted(blocks), sorted([
      changed(SERIES, { TRANSP: 'TRANSP:TRANSPARENT' }, 'LOCATION:Room 9', 'DESCRIPTION:Agenda'),
      // An absent free/busy statement means busy, the series' old value.
      changed(FOLLOWER, {}, 'TRANSP:TRANSPARENT', 'DESCRIPTION:Agenda'),
      changed(OWN, {}, 'LOCATION:Room 9', 'TRANSP:TRANSPARENT', 'DESCRIPTION:Agenda'),
    ].map(b => b.filter(l => l !== 'LOCATION:'))));
  });

  it('clearing a field clears it where it equalled the series\' own', async () => {
    const series = inserted(SERIES, 'LOCATION:Room 2');
    const other = inserted(OWN, 'LOCATION:Room 7');
    const { blocks } = await changeAll(record([series, FOLLOWER, other]), { clearFields: ['location', 'transparency'] });
    assert.deepEqual(sorted(blocks), sorted([changed(SERIES), changed(FOLLOWER, { LOCATION: undefined }), renumbered(other)]));
  });

  it('new reminders reach the edited occurrence that had the series\' own', async () => {
    const { blocks, result } = await changeAll(EDITED, { reminders: [{ amount: 1, unit: 'hours' }], replaceReminders: true });
    const triggers = blocks.map(b => b.filter(l => l.startsWith('TRIGGER')));
    assert.deepEqual(triggers, [['TRIGGER;RELATED=START:-PT1H'], ['TRIGGER;RELATED=START:-PT1H'], []]);
    assert.deepEqual(blocks.map(b => b.filter(l => /^(DTSTAMP|LAST-MODIFIED|SEQUENCE)/.test(l))), Array(3).fill(['DTSTAMP:20261225T000000Z', 'SEQUENCE:3']), 'reminders alone raise and stamp nothing');
    assert.equal(result.reminders?.removed.length, 1, 'the two were the same');
    await refusesAll(EDITED, { reminders: [] }, /replaceReminders/);
  });

  it('an edited occurrence with reminders of its own keeps them, and one with the same ones in another order does not', async () => {
    const [first, second, third] = ['PT30M', 'P1D', 'PT45M'].map((before, i) => ['BEGIN:VALARM', `UID:alarm-${i + 2}`, `TRIGGER;RELATED=START:-${before}`, 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM']);
    const plain = swapped(SERIES.filter(l => !ALARM.includes(l)), {});
    const own = inserted(OWN, ...first, ...third);
    const same = inserted(swapped(OWN, { RECURRENCE: at('RECURRENCE-ID', '20270218T090000') }), ...second, ...first);
    const { blocks } = await changeAll(record([inserted(plain, ...first, ...second), own, same]), { reminders: [{ amount: 2, unit: 'hours' }], replaceReminders: true });
    assert.deepEqual(blocks.map(b => b.filter(l => l.startsWith('TRIGGER'))), [['TRIGGER;RELATED=START:-PT2H'], ['TRIGGER;RELATED=START:-PT30M', 'TRIGGER;RELATED=START:-PT45M'], ['TRIGGER;RELATED=START:-PT2H']]);
  });

  it('an edited occurrence whose email reminder goes to someone else than the series\' does keeps its reminders', async () => {
    const mailed = (who: string) => [...ALARM, 'BEGIN:VALARM', 'UID:mail-1', 'TRIGGER;RELATED=START:-P1D', 'ACTION:EMAIL', `ATTENDEE:mailto:${who}@example.com`, 'END:VALARM'];
    const plain = swapped(SERIES.filter(l => !ALARM.includes(l)), {});
    const same = swapped(OWN, { RECURRENCE: at('RECURRENCE-ID', '20270218T090000') });
    const stored = record([inserted(plain, ...mailed('ann')), inserted(OWN, ...mailed('bob')), inserted(same, ...mailed('ann'))]);
    const { blocks } = await changeAll(stored, { reminders: [{ amount: 2, unit: 'hours' }], replaceReminders: true });
    const [series, own] = [['TRIGGER;RELATED=START:-P1D', 'TRIGGER;RELATED=START:-PT2H'], ['TRIGGER;RELATED=START:-PT15M', 'TRIGGER;RELATED=START:-P1D']];
    assert.deepEqual(blocks.map(b => b.filter(l => l.startsWith('TRIGGER'))), [series, own, series]);
  });

  it('new reminders reach an edited occurrence whose own copy of the series\' reminder was dismissed, or has another id', async () => {
    const mail = (...own: string[]) => ['BEGIN:VALARM', 'TRIGGER;RELATED=START:-P1D', 'ACTION:EMAIL', 'ATTENDEE:mailto:ann@example.com', ...own, 'END:VALARM'];
    const popup = (...own: string[]) => ['BEGIN:VALARM', 'TRIGGER;RELATED=START:-P1D', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', ...own, 'END:VALARM'];
    const bare = (block: string[]) => block.filter(l => !ALARM.includes(l));
    for (const alarm of [mail, popup]) {
      for (const own of [['UID:one', 'X-JMAP-ID:one', 'ACKNOWLEDGED:20270127T000000Z'], ['UID:two', 'X-JMAP-ID:one'], ['UID:two', 'X-JMAP-ID:two']]) {
        const stored = record([inserted(bare(SERIES), ...alarm('UID:one', 'X-JMAP-ID:one')), inserted(bare(OWN), ...alarm(...own))]);
        const { blocks } = await changeAll(stored, { reminders: [{ amount: 2, unit: 'hours' }], replaceReminders: true });
        assert.deepEqual(blocks.map(b => b.includes('TRIGGER;RELATED=START:-PT2H')), [true, true], `${alarm()[2]} ${own.join()}`);
      }
    }
  });

  it('new reminders end the calendar\'s defaults on the blocks that take them, and on no other', async () => {
    const FLAG = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE';
    const flags = (blocks: string[][]) => blocks.map(b => b.find(l => l.startsWith('X-JMAP-USEDEFAULTALERTS'))?.split(':')[1]);
    const fields = { reminders: [{ amount: 1, unit: 'hours' }], replaceReminders: true };
    const [series, follower, own] = [SERIES, FOLLOWER, OWN].map(b => inserted(b, FLAG));
    const { client, puts } = makeServer(record([series, follower, own]));
    const said = updateCalendarEventContent(await accepted(client.updateCalendarEvent(UID, { series: true, ...fields })), '')[0].text;
    assert.match(said, /The series no longer follows its calendar's default reminders: its reminders are now the ones stored on it\./);
    assert.deepEqual(flags(eventBlocks(puts[0].calendarObject.data as string)), [undefined, undefined, 'TRUE']);
    const none = (await changeAll(record([series, follower, own]), { reminders: [], replaceReminders: true })).blocks;
    assert.deepEqual([flags(none), none.map(b => b.includes('BEGIN:VALARM'))], [[undefined, undefined, 'TRUE'], [false, false, OWN.includes('BEGIN:VALARM')]]);
    assert.equal(puts[0].headers?.['X-Cyrus-rewrite-usedefaultalerts'], 'F');
    // Without a change of the reminders themselves the defaults go on, whatever else changes.
    assert.deepEqual(flags((await changeAll(record([series, follower, own]), { title, reminders: [{ amount: 15, unit: 'minutes' }] })).blocks), ['TRUE', 'TRUE', 'TRUE']);
    // The one event left where the repeat goes keeps its flag too, unless it is given reminders.
    const clearFields = ['recurrenceRule'];
    assert.deepEqual(flags((await changeAll(record([series]), { clearFields })).blocks), ['TRUE']);
    assert.deepEqual(flags((await changeAll(record([series]), { clearFields, ...fields })).blocks), ['FALSE']);
  });

  it('what an edited occurrence takes is judged by its value now, a field at a time', async () => {
    const free = (block: string[]) => (block.some(l => l.startsWith('TRANSP')) ? swapped(block, { TRANSP: 'TRANSP:TRANSPARENT' }) : inserted(block, 'TRANSP:TRANSPARENT'));
    const busyOf = (blocks: string[][]) => blocks.map(b => b.includes('TRANSP:TRANSPARENT') ? 'free' : 'busy');
    // Set free by itself: it stays free while the series is busy, and goes back to busy with a series that has been free since.
    assert.deepEqual(busyOf((await changeAll(record([SERIES, free(FOLLOWER)]), { title })).blocks), ['busy', 'free']);
    assert.deepEqual(busyOf((await changeAll(record([free(SERIES), free(FOLLOWER), OWN]), { transparency: 'busy' })).blocks), ['busy', 'busy', 'busy']);
    assert.deepEqual(busyOf((await changeAll(record([SERIES, free(FOLLOWER), OWN]), { transparency: 'free' })).blocks), ['free', 'free', 'free']);
    // The same reminders are not the same where only one of the two follows the calendar's defaults.
    const follows = (block: string[]) => inserted(block, 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE');
    const triggers = (block: string[]) => block.filter(l => l.startsWith('TRIGGER'));
    const { blocks } = await changeAll(record([follows(SERIES), FOLLOWER, follows(swapped(FOLLOWER, { RECURRENCE: at('RECURRENCE-ID', '20270204T090000'), DTSTART: at('DTSTART', '20270204T090000') }))]),
      { reminders: [], replaceReminders: true });
    assert.deepEqual(blocks.map(triggers), [[], ['TRIGGER;RELATED=START:-PT15M'], []]);
    // One field of its own does not keep it from the others.
    const mixed = (await changeAll(EDITED, { title, location: 'Room 9', start: '2027-01-07T11:00:00' })).blocks[1];
    for (const line of ['SUMMARY:New', 'LOCATION:Room 2', at('DTSTART', '20270128T110000')]) assert.ok(mixed.includes(line), line);
  });

  it('leaving the calendar\'s default reminders is not said where no block that changed followed them', async () => {
    const following = inserted(OWN, 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE');
    const { result } = await changeAll(record([SERIES, following]), { reminders: [{ amount: 15, unit: 'minutes' }, { amount: 1, unit: 'hours' }] });
    assert.equal(result.reminders?.leftDefaults, false);
  });

  it('the number goes one above the highest on any block, and the blocks keep their order', async () => {
    const { blocks } = await changeAll(record([swapped(OWN, { SEQUENCE: 'SEQUENCE:9' }), SERIES]), { title });
    assert.deepEqual(blocks.map(b => b.find(l => l.startsWith('SEQUENCE'))), ['SEQUENCE:10', 'SEQUENCE:10']);
    assert.ok(blocks[0].includes('SUMMARY:Planning offsite') && blocks[1].includes('SUMMARY:New'));
  });

  it('the number and stamps change as the web app changes them', async () => {
    const reminders = { reminders: [{ amount: 1, unit: 'hours' }], replaceReminders: true };
    const uneven = record([SERIES, swapped(OWN, { SEQUENCE: 'SEQUENCE:7' })]);
    const cases: Array<[string, string, UpdateEventFields, number]> = [
      ['title', EDITED, { title }, 4], ['description', EDITED, { description: 'x' }, 4], ['location', EDITED, { location: 'x' }, 4],
      ['length', EDITED, { end: '2027-01-07T11:00:00' }, 4], ['time', EDITED, { start: '2027-01-07T11:00:00' }, 4],
      ['rule', EDITED, { recurrenceRule: { frequency: 'daily' } }, 4], ['repeat off', EDITED, { clearFields: ['recurrenceRule'] }, 4],
      ['reminders', EDITED, reminders, 3], ['free', EDITED, { transparency: 'free' }, 3], ['both', EDITED, { ...reminders, transparency: 'free' }, 3],
      ['never edited, free', record([swapped(SERIES, { EXDATE: undefined })]), { transparency: 'free' }, 3],
      ['mixed', EDITED, { ...reminders, title }, 4], ['the title it has, beside reminders', EDITED, { ...reminders, title: 'Planning', start: '2027-01-07T09:00:00' }, 3],
      ['levelled without a raise', uneven, { transparency: 'free' }, 7], ['levelled and raised', uneven, { title }, 8],
    ];
    for (const [name, stored, fields, number] of cases) {
      const { blocks } = await changeAll(stored, fields);
      assert.deepEqual([...new Set(blocks.map(b => b.find(l => l.startsWith('SEQUENCE'))))], [`SEQUENCE:${number}`], name);
      const stamps = [...new Set(blocks.flatMap(b => b.filter(l => /^(DTSTAMP|LAST-MODIFIED):/.test(l))))].sort();
      assert.deepEqual(stamps, [4, 8].includes(number) ? ['DTSTAMP:now', 'LAST-MODIFIED:now'] : ['DTSTAMP:20261225T000000Z'], name);
    }
  });

  it('a call in which nothing differs writes nothing and says so', async () => {
    const day = vevent('DTSTART;VALUE=DATE:20270117', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
    const ended = swapped(SERIES, { DURATION: at('DTEND', '20270107T100000'), RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270228T125959Z;WKST=MO' });
    const times = { start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00' };
    const same: Array<[string, UpdateEventFields]> = [
      [EDITED, { title: 'Planning' }], [EDITED, { clearFields: ['transparency', 'location'] }], [EDITED, { transparency: 'busy' }],
      [EDITED, { reminders: [{ amount: 15, unit: 'minutes' }] }], [EDITED, { recurrenceRule: { frequency: 'weekly' } }], [EDITED, times],
      [record([ended]), times], [record([ended]), { ...times, timeZone: SYDNEY }], [record([ended]), { end: times.end }],
      [record([ended]), { recurrenceRule: { frequency: 'weekly', until: '2027-02-28' } }], [record([day], []), { start: '2027-01-17', end: '2027-01-18' }],
    ];
    for (const [stored, fields] of same) {
      const { client, puts } = makeServer(stored);
      const result = await accepted(client.updateCalendarEvent(UID, { series: true, ...fields }));
      assert.equal(puts.length, 0, JSON.stringify(fields));
      assert.deepEqual(result, { eventId: UID, unchanged: { of: 'series' }, brokenCollections: undefined });
      const plan = await accepted(client.planCalendarUpdate(UID, { series: true, ...fields }));
      assert.deepEqual(plan.unchanged, { of: 'series' }, JSON.stringify(fields));
      assert.ok(plan.series);
      // Said of the series: OWN has another title.
      assert.match(updateCalendarEventContent(result, '')[0].text, /^Nothing was written: the series already has every value passed\. Event ID:/);
    }
  });

  describe('a line moved from the end of the description to the start of the location', () => {
    const moved = { series: true, description: 'Agenda', location: 'Room 2\nLevel 3' };
    const stored = inserted(SERIES, 'DESCRIPTION:Agenda\\nRoom 2', 'LOCATION:Level 3');

    it('is a change', async () => {
      const { client, puts } = makeServer(record([stored]));
      const { unchanged } = await accepted(client.updateCalendarEvent(UID, moved));
      assert.deepEqual([unchanged, puts.length], [undefined, 1]);
      assert.deepEqual(sorted(eventBlocks(puts[0].calendarObject.data as string)),
        sorted([changed(stored, { 'DESCRIPTION:Agenda': 'DESCRIPTION:Agenda', LOCATION: 'LOCATION:Room 2\\nLevel 3' })]));
    });

    it('raises the number and is mailed beside a change of reminders', async () => {
      const { client, puts } = makeServer(record([inserted(stored, OURS, GUEST)]));
      const { scheduling } = await accepted(client.updateCalendarEvent(UID, { ...moved, reminders: [{ amount: 1, unit: 'hours' }], replaceReminders: true, notify: true }));
      const [{ calendarObject, headers }] = puts;
      assert.deepEqual([scheduling, headers?.['Scheduling-Enabled'], eventBlocks(calendarObject.data as string)[0].find(l => l.startsWith('SEQUENCE'))],
        [{ notify: true, source: 'caller', role: 'organised' }, undefined, 'SEQUENCE:4']);
    });
  });

  describe('a text stored with a space or a line break at its end', () => {
    for (const [field, name, text] of [
      ['title', 'SUMMARY', 'Planning '], ['title', 'SUMMARY', 'Planning\\n'],
      ['description', 'DESCRIPTION', 'Bring notes '], ['description', 'DESCRIPTION', 'Bring notes\\n'],
      ['location', 'LOCATION', 'Level 3 '], ['location', 'LOCATION', 'Level 3\\n'],
    ] as const) {
      const stored = inserted(swapped(SERIES, { [`${name}:`]: undefined }), `${name}:${text}`, OURS, GUEST);

      it(`${name}:${text} passed back as a read gives it writes and mails nothing`, async () => {
        const { client, puts } = makeServer(record([stored]));
        const shown = (await client.getCalendarEventById(UID)).event[field];
        assert.equal(shown, text.replace('\\n', '\n'));
        const result = await accepted(client.updateCalendarEvent(UID, { series: true, [field]: shown }));
        assert.deepEqual([result, puts.length], [{ eventId: UID, unchanged: { of: 'series' }, brokenCollections: undefined }, 0]);
      });

      it(`${name}:${text} passed back beside a real change stays as stored`, async () => {
        const { client, puts } = makeServer(record([stored]));
        await accepted(client.updateCalendarEvent(UID, { series: true, [field]: text.replace('\\n', '\n'), transparency: 'free' }));
        const [block] = eventBlocks(puts[0].calendarObject.data as string);
        assert.deepEqual(block.filter(l => l.startsWith(`${name}:`) && l !== 'DESCRIPTION:Reminder' || l.startsWith('SEQUENCE')).sort(), [`${name}:${text}`, 'SEQUENCE:3'].sort());
      });
    }
  });

  it('a description\'s stored trailing space is a difference, and is taken off', async () => {
    const spaced = [SERIES, FOLLOWER, OWN].map(b => inserted(b, 'DESCRIPTION:Bring notes '));
    const { blocks } = await changeAll(record(spaced), { description: 'Bring notes' });
    assert.deepEqual(blocks.map(b => b.filter(l => l.startsWith('DESCRIPTION:B'))), Array(3).fill(['DESCRIPTION:Bring notes']));
  });

  it('a stored timestamp is replaced, not added to', async () => {
    const { blocks } = await changeAll(record([inserted(SERIES, 'LAST-MODIFIED:20270101T000000Z')]), { title });
    assert.deepEqual(blocks[0].filter(l => /^(DTSTAMP|LAST-MODIFIED)/.test(l)).sort(), ['DTSTAMP:now', 'LAST-MODIFIED:now']);
  });

  it('a series whose rule is outside the create menu, or with a floating start, takes one too', async () => {
    const odd = swapped(SERIES, { RRULE: 'RRULE:FREQ=MONTHLY;BYDAY=MO,TU;BYSETPOS=1' });
    assert.deepEqual(sorted((await changeAll(record([odd]), { title })).blocks), sorted([changed(odd, { SUMMARY: 'SUMMARY:New' })]));
    const floating = swapped(SERIES, { DTSTART: 'DTSTART:20270107T090000', EXDATE: 'EXDATE:20270121T090000' });
    assert.deepEqual(sorted((await changeAll(record([floating], []), { title })).blocks), sorted([changed(floating, { SUMMARY: 'SUMMARY:New' })]));
  });
});

describe('update_calendar_event series: a move', () => {
  it('a time move shifts every exclusion and every edited occurrence\'s name, and the start of one still at the series\' time', async () => {
    const list = swapped(SERIES, { EXDATE: at('EXDATE', '20270121T090000,20270304T090000') });
    const { blocks, data, result } = await changeAll(record([list, FOLLOWER, OWN]), { start: '2027-01-07T11:00:00' });
    assert.deepEqual(sorted(blocks), sorted([
      changed(list, { DTSTART: at('DTSTART', '20270107T110000'), EXDATE: at('EXDATE', '20270121T110000,20270304T110000') }),
      changed(FOLLOWER, { DTSTART: at('DTSTART', '20270128T110000'), RECURRENCE: at('RECURRENCE-ID', '20270128T110000') }),
      changed(OWN, { RECURRENCE: at('RECURRENCE-ID', '20270211T110000') }),
    ]));
    assert.equal(definitionOf(data), definitionOf(EDITED));
    assert.equal(result.start?.time, '2027-01-07T11:00:00');
  });

  it('every occurrence moves on the clock, across a daylight-saving change, whatever form its exclusion is in', async () => {
    // Sydney is UTC+11 in January and UTC+10 in July.
    const list = swapped(SERIES, { EXDATE: 'EXDATE:20270120T220000Z,20270630T230000Z' });
    const tokyo = swapped(FOLLOWER, { RECURRENCE: 'RECURRENCE-ID;TZID=Asia/Tokyo:20270708T080000', DTSTART: at('DTSTART', '20270708T090000') });
    const { blocks } = await changeAll(record([list, tokyo]), { start: '2027-01-07T11:00:00' });
    assert.ok(blocks[0].includes('EXDATE:20270121T000000Z,20270701T010000Z'), blocks[0].join('\n'));
    assert.ok(blocks[1].includes('RECURRENCE-ID;TZID=Asia/Tokyo:20270708T100000') && blocks[1].includes(at('DTSTART', '20270708T110000')), blocks[1].join('\n'));
  });

  it('an end stored as an end moves with its start, and a new length reaches the occurrences that had the old one', async () => {
    const series = swapped(SERIES, { DURATION: at('DTEND', '20270107T100000') });
    const follower = swapped(FOLLOWER, { DURATION: at('DTEND', '20270128T100000') });
    const ownStart = swapped(OWN, { DURATION: 'DURATION:PT1H' });
    const ownLength = swapped(FOLLOWER, { DURATION: at('DTEND', '20270218T093000'), RECURRENCE: at('RECURRENCE-ID', '20270218T090000'), DTSTART: at('DTSTART', '20270218T090000') });
    const { blocks, result } = await changeAll(record([series, follower, ownStart, ownLength]), { start: '2027-01-07T11:00:00', end: '2027-01-07T12:30:00' });
    const times = blocks.map(b => b.filter(l => /^(DTSTART|DTEND|DURATION)/.test(l)));
    assert.deepEqual(times, [
      [at('DTSTART', '20270107T110000'), 'DURATION:PT1H30M'],
      [at('DTSTART', '20270128T110000'), 'DURATION:PT1H30M'],
      [at('DTSTART', '20270211T093000'), 'DURATION:PT1H30M'],
      [at('DTSTART', '20270218T110000'), 'DURATION:PT30M'],
    ]);
    assert.equal(result.end?.time, '2027-01-07T12:30:00');
  });

  it('a new end alone changes the length and moves nothing', async () => {
    const { blocks } = await changeAll(EDITED, { end: '2027-01-07T10:30:00' });
    assert.deepEqual(sorted(blocks), sorted([
      changed(SERIES, { DURATION: 'DURATION:PT1H30M' }), changed(FOLLOWER, { DURATION: 'DURATION:PT1H30M' }), renumbered(OWN),
    ]));
  });

  it('a length is the same by how it is stored, whatever daylight saving makes of it on the day', async () => {
    // 4 April 2027 has 25 hours in Sydney.
    const series = swapped(SERIES, { DURATION: 'DURATION:P1D', RRULE: 'RRULE:FREQ=DAILY', EXDATE: undefined });
    const edited = vevent(at('RECURRENCE-ID', '20270403T090000'), at('DTSTART', '20270403T090000'), 'DURATION:P1D', 'SUMMARY:Handover', 'SEQUENCE:3');
    const { blocks } = await changeAll(record([series, edited]), { end: '2027-01-08T08:00:00' });
    assert.ok(blocks[1].includes('DURATION:PT23H'), blocks[1].join('\n'));
  });

  describe('is stored as a start and a length', () => {
    const lengths = (blocks: string[][]) => blocks.map(b => b.filter(l => /^(DTEND|DURATION)/.test(l)));
    const flight = (block: string[], day: string) => swapped(block, { DURATION: `DTEND;TZID=Asia/Tokyo:${day}T170000` });

    it('only where a time changes, and an unchanged length as it was spelled', async () => {
      const ended = swapped(SERIES, { DURATION: at('DTEND', '20270107T100000') });
      assert.deepEqual(lengths((await changeAll(record([ended]), { start: '2027-01-07T11:00:00' })).blocks), [['DURATION:PT1H']], 'a start alone keeps the length');
      assert.deepEqual(lengths((await changeAll(record([ended]), { title, start: '2027-01-07T09:00:00' })).blocks), [[at('DTEND', '20270107T100000')]]);
      const day = swapped(SERIES, { DURATION: 'DURATION:P1D' });
      assert.deepEqual(lengths((await changeAll(record([day]), { start: '2027-01-07T11:00:00' })).blocks), [['DURATION:P1D']]);
      assert.deepEqual(lengths((await changeAll(record([day]), { start: '2027-01-07T11:00:00', end: '2027-01-08T11:00:00' })).blocks), [['DURATION:P1D']]);
      const bare = swapped(SERIES, { DURATION: undefined });
      assert.deepEqual(lengths((await changeAll(record([bare]), { start: '2027-01-07T11:00:00' })).blocks), [[]], 'a block with neither gains none');
      // Unless its length changes, for an edited one that follows it too.
      const follower = swapped(FOLLOWER, { DURATION: undefined });
      assert.deepEqual(lengths((await changeAll(record([bare, follower]), { end: '2027-01-07T10:00:00' })).blocks), [['DURATION:PT1H'], ['DURATION:PT1H']]);
    });

    it('but not on an edited occurrence whose original start alone moves', async () => {
      for (const kept of [flight(OWN, '20270211'), swapped(OWN, { DURATION: at('DTEND', '20270211T113000') })]) {
        const { blocks } = await changeAll(record([SERIES, kept]), { start: '2027-01-07T11:00:00' });
        assert.deepEqual(lengths(blocks)[1], lengths([kept])[0]);
        assert.ok(blocks[1].includes(at('RECURRENCE-ID', '20270211T110000')));
      }
    });

    it('may run across a daylight-saving change, which is said', async () => {
      // 4 April 2027: Sydney has 02:00 to 03:00 twice.
      const night = record([swapped(SERIES, { DTSTART: at('DTSTART', '20270403T230000'), EXDATE: undefined })]);
      const said = (hours: string) => new RegExp(` Each occurrence lasts ${hours}: the first one runs across a daylight-saving change, so others can end at another clock time\\.`);
      const { blocks, result } = await changeAll(night, { end: '2027-04-04T03:00:00' });
      assert.deepEqual(lengths(blocks), [['DURATION:PT5H']]);
      assert.match(updateCalendarEventContent(result, '')[0].text, said('5 hours'));
      const twice = await changeAll(night, { end: '2027-04-04T02:30:00+10:00' });
      assert.deepEqual(lengths(twice.blocks), [['DURATION:PT4H30M']]);
      assert.equal(twice.result.end?.time, '2027-04-04T02:30:00+10:00');
      const crossing = record([swapped(SERIES, { DTSTART: at('DTSTART', '20270403T230000'), DURATION: 'DURATION:PT5H', EXDATE: undefined })]);
      assert.doesNotMatch(updateCalendarEventContent((await changeAll(crossing, { title })).result, '')[0].text, /Each occurrence lasts/, 'no time was given');
      await refusesAll(night, { end: '2027-04-03T23:00:00' }, /^end must be later than start/);
      await refusesAll(crossing, { end: '2027-04-05T01:00:00' }, /the end passed is on another date/);
    });

    it('is not worked out of a date beside a time', async () => {
      const mixed = (block: string[], day: string) => swapped(block, { DURATION: `DTEND;VALUE=DATE:${day}` });
      const series = (from: string, to: string) => new RegExp(`^This event starts on ${from} and ends on ${to}, so it has no length for a repeating event to keep\\. Pass both start and end, as ${from === 'a date' ? 'dates' : 'times'}\\. Nothing was changed\\.$`);
      const stored = record([mixed(SERIES, '20270108')]);
      const day = record([vevent('DTSTART;VALUE=DATE:20270117', at('DTEND', '20270118T100000'), 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3')]);
      await refusesAll(stored, { start: '2027-01-07T11:00:00' }, series('a time', 'a date'));
      await refusesAll(stored, { end: '2027-01-07T11:00:00' }, series('a time', 'a date'));
      await refusesAll(day, { start: '2027-01-18', moveSeriesTo: true }, series('a date', 'a time'));
      const both = await changeAll(stored, { start: '2027-01-07T11:00:00', end: '2027-01-07T12:00:00' });
      assert.deepEqual(lengths(both.blocks), [['DURATION:PT1H']]);
      assert.deepEqual(both.result.series?.length, { before: 'an unreadable length', after: '1 hour' });
      await changeAll(stored, { title });
      await refusesAll(record([SERIES, mixed(FOLLOWER, '20270129')]), { start: '2027-01-07T11:00:00' },
        /^An edited occurrence of this event starts on a time and ends on a date, so it has no length for a repeating event to keep\. Change that occurrence first, passing both start and end\. Nothing was changed\.$/);
      const once = record([swapped(SINGLE, { DTEND: 'DTEND;VALUE=DATE:20270108' })]);
      await refuses(once, { recurrenceRule: { frequency: 'weekly' } }, series('a time', 'a date'));
      await refuses(once, { recurrenceRule: { frequency: 'weekly' }, start: '2027-01-07T11:00:00' }, series('a time', 'a date'));
    });

    it('takes every stored end away', async () => {
      const twice = inserted(swapped(SERIES, { DURATION: at('DTEND', '20270107T100000') }), at('DTEND', '20270107T113000'));
      assert.deepEqual(lengths((await changeAll(record([twice]), { start: '2027-01-07T11:00:00' })).blocks), [['DURATION:PT1H']]);
    });

    it('is refused where one side of a block with two zones would change, and takes both sides', async () => {
      const zones = /^This event starts in time zone "Australia\/Sydney" and ends in "Asia\/Tokyo", and a repeating event keeps a length, which cannot carry the second zone\. Make this change in Fastmail\. Nothing was changed\.$/;
      const stored = record([flight(SERIES, '20270107')]);
      await refusesAll(stored, { start: '2027-01-07T11:00:00' }, zones);
      await refusesAll(stored, { end: '2027-01-07T19:00:00' }, zones);
      await changeAll(stored, { title });
      const both = { start: '2027-01-07T11:00:00', end: '2027-01-07T12:00:00' };
      for (const fields of [both, { ...both, timeZone: SYDNEY }]) assert.deepEqual(lengths((await changeAll(stored, fields)).blocks), [['DURATION:PT1H']]);
      // An edited occurrence that would move, or take the new length, has only its own block to say it in.
      const moves = record([SERIES, flight(FOLLOWER, '20270128')]);
      await refusesAll(moves, { start: '2027-01-07T11:00:00' }, /^An edited occurrence of this event starts in time zone "Australia\/Sydney" and ends in "Asia\/Tokyo"/);
    });
  });

  it('leaves an occurrence edited into the second pass of a repeated hour where it is', async () => {
    // New York has 1:00 to 2:00 twice on 7 November 2027.
    const ny = (name: string, clock: string) => `${name};TZID=America/New_York:${clock}`;
    const daily = vevent(ny('DTSTART', '20271105T013000'), 'DURATION:PT30M', 'RRULE:FREQ=DAILY', 'SEQUENCE:3');
    const edited = (start: string) => vevent(ny('RECURRENCE-ID', '20271107T013000'), start, 'DURATION:PT30M', 'SEQUENCE:3');
    const startsAt = async (start: string, fields: UpdateEventFields) =>
      (await changeAll(record([daily, edited(start)]), { timeZone: 'America/New_York', ...fields })).blocks[1].find(line => line.startsWith('DTSTART'));
    const later = { start: '2027-11-05T03:00:00' };
    const london = { start: '2027-11-05T01:30:00', end: '2027-11-05T02:00:00', timeZone: 'Europe/London' };
    assert.equal(await startsAt('DTSTART:20271107T063000Z', later), 'DTSTART:20271107T063000Z');
    assert.equal(await startsAt('DTSTART:20271107T063000Z', london), 'DTSTART:20271107T063000Z');
    // The first pass is the series' own, which only a new zone at the same clock takes along: a new clock goes by the digits.
    assert.equal(await startsAt('DTSTART:20271107T053000Z', later), 'DTSTART:20271107T053000Z');
    assert.equal(await startsAt('DTSTART:20271107T053000Z', london), 'DTSTART;TZID=Europe/London:20271107T013000');
  });

  it('two exclusion lines, one of them folded, both move', async () => {
    const list = 'EXDATE;TZID=Australia/Sydney:20270121T090000,20270304T090000,20270311T09\r\n 0000,20270318T090000';
    const series = swapped(SERIES, { EXDATE: list });
    const { blocks } = await changeAll(record([inserted(series, at('EXDATE', '20270401T090000'))]), { start: '2027-01-07T11:00:00' });
    assert.deepEqual(blocks[0].filter(l => l.startsWith('EXDATE')), [
      at('EXDATE', '20270121T110000,20270304T110000,20270311T110000,20270318T110000'), at('EXDATE', '20270401T110000'),
    ]);
  });

  it('a date move takes moveSeriesTo, and shifts exclusions and names by the days', async () => {
    const follower = swapped(OWN, { SUMMARY: 'SUMMARY:Planning' });
    const { blocks } = await changeAll(record([SERIES, follower]), { start: '2027-01-08T09:00:00', moveSeriesTo: 'true' });
    assert.deepEqual(sorted(blocks), sorted([
      changed(SERIES, { DTSTART: at('DTSTART', '20270108T090000'), EXDATE: at('EXDATE', '20270122T090000') }),
      // It keeps its own date and time.
      changed(follower, { RECURRENCE: at('RECURRENCE-ID', '20270212T090000') }),
    ]));
  });

  it('an all-day series moves by date, with its exclusions, edited occurrences and ends', async () => {
    const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
    const series = vevent(day('DTSTART', '20270117'), day('DTEND', '20270118'), 'RRULE:FREQ=WEEKLY;INTERVAL=2;COUNT=9', day('EXDATE', '20270131'), 'SUMMARY:Camp', 'SEQUENCE:3');
    const edited = vevent(day('RECURRENCE-ID', '20270214'), day('DTSTART', '20270214'), day('DTEND', '20270215'), 'SUMMARY:Big camp', 'SEQUENCE:3');
    const { blocks } = await changeAll(record([series, edited], []), { start: '2027-01-18', end: '2027-01-20', moveSeriesTo: true });
    assert.deepEqual(sorted(blocks), sorted([
      changed(series, { DTSTART: day('DTSTART', '20270118'), DTEND: 'DURATION:P2D', EXDATE: day('EXDATE', '20270201') }),
      changed(edited, { RECURRENCE: day('RECURRENCE-ID', '20270215'), DTSTART: day('DTSTART', '20270215'), DTEND: 'DURATION:P2D' }),
    ]));
  });

  it('an all-day series that stores a length keeps storing one', async () => {
    const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
    const series = vevent(day('DTSTART', '20270117'), 'DURATION:P1D', 'RRULE:FREQ=DAILY', 'SEQUENCE:3');
    const edited = vevent(day('RECURRENCE-ID', '20270120'), day('DTSTART', '20270120'), 'DURATION:P1D', 'SEQUENCE:3');
    const { blocks } = await changeAll(record([series, edited], []), { start: '2027-01-17', end: '2027-01-19' });
    assert.ok(blocks.every(b => b.includes('DURATION:P2D')), blocks.flat().join('\n'));
  });

  it('a UTC series stays in UTC, and a floating one floating', async () => {
    const utc = vevent('DTSTART:20270106T220000Z', 'DTEND:20270106T230000Z', 'RRULE:FREQ=WEEKLY', 'EXDATE:20270113T220000Z', 'SEQUENCE:3');
    const moved = await changeAll(record([utc], []), { start: '2027-01-07T10:00:00', end: '2027-01-07T10:30:00' });
    assert.deepEqual(sorted(moved.blocks), sorted([changed(utc, { DTSTART: 'DTSTART:20270106T230000Z', DTEND: 'DURATION:PT30M', EXDATE: 'EXDATE:20270113T230000Z' })]));
    const floating = vevent('DTSTART:20270107T090000', 'DTEND:20270107T100000', 'RRULE:FREQ=WEEKLY;UNTIL=20270204T090000', 'EXDATE:20270121T090000', 'SEQUENCE:3');
    const edited = vevent('RECURRENCE-ID:20270128T090000', 'DTSTART:20270128T090000', 'DTEND:20270128T100000', 'SEQUENCE:3');
    const float = await changeAll(record([floating, edited], []), { start: '2027-01-07T11:00:00', end: '2027-01-07T13:00:00' });
    assert.deepEqual(sorted(float.blocks), sorted([
      changed(floating, { DTSTART: 'DTSTART:20270107T110000', DTEND: 'DURATION:PT2H', EXDATE: 'EXDATE:20270121T110000', RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270204T235959Z' }),
      changed(edited, { RECURRENCE: 'RECURRENCE-ID:20270128T110000', DTSTART: 'DTSTART:20270128T110000', DTEND: 'DURATION:PT2H' }),
    ]));
  });

  describe('a floating series', () => {
    const floating = (rule: string, ...lines: string[]) => vevent('DTSTART:20270107T090000', 'DURATION:PT1H', `RRULE:${rule}`, ...lines, 'SUMMARY:Planning', 'SEQUENCE:3');
    const own = { start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00' };

    it('keeps an end that is a whole day\'s, and its own values are no change, with timeZone "floating" or without', async () => {
      for (const until of ['20270204T235959Z', '20270204T235959']) {
        const stored = floating(`FREQ=WEEKLY;UNTIL=${until}`);
        const { blocks, result } = await changeAll(record([stored], []), { start: '2027-01-07T11:00:00' });
        assert.ok(blocks[0].includes(`RRULE:FREQ=WEEKLY;UNTIL=${until}`), blocks[0].join('\n'));
        assert.equal(result.series?.ruleEnd, undefined);
        const { client, puts } = makeServer(record([stored], []));
        const { event } = await accepted(client.getCalendarEventById(UID));
        assert.deepEqual(event.recurrenceRule, { frequency: 'weekly', until: '2027-02-04T23:59:59' });
        for (const timeZone of [undefined, 'floating']) {
          const fields: UpdateEventFields = { series: true, ...own, timeZone, recurrenceRule: event.recurrenceRule };
          assert.deepEqual((await accepted(client.updateCalendarEvent(UID, fields))).unchanged, { of: 'series' });
        }
        assert.equal(puts.length, 0);
      }
    });

    it('moves to another date by the clock, its rule following and its end on its day', async () => {
      const stored = floating('FREQ=WEEKLY;BYDAY=TU,TH;UNTIL=20270204T090000Z', 'EXDATE:20270112T090000');
      const { blocks, result, data } = await changeAll(record([stored], []), { start: '2027-01-08T09:00:00', moveSeriesTo: true });
      assert.deepEqual(sorted(blocks), sorted([changed(stored, { DTSTART: 'DTSTART:20270108T090000', EXDATE: 'EXDATE:20270113T090000', RRULE: 'RRULE:FREQ=WEEKLY;BYDAY=MO,WE,FR;UNTIL=20270204T235959Z' })]));
      assert.ok(!data.includes('VTIMEZONE'));
      assert.deepEqual(result.series?.ruleEnd, { before: '2027-02-04T09:00:00', after: '2027-02-04T23:59:59' });
      assert.equal(result.start?.kind, 'floating');
    });

    it('refuses a time with Z or an offset, and an until with one', async () => {
      const stored = record([floating('FREQ=WEEKLY')], []);
      const none = /its times have no time zone, and the (start|end) passed carries Z or an offset, which would give it one\. Pass start and end with no Z or offset; to give the series a time zone, pass both and timeZone\. Nothing was changed\.$/;
      await refusesAll(stored, { start: '2027-01-06T23:00:00Z' }, none);
      await refusesAll(stored, { end: '2027-01-07T11:00:00+11:00' }, none);
      await refusesAll(stored, { recurrenceRule: { frequency: 'weekly', until: '2027-02-04T09:00:00Z' } }, /^recurrenceRule\.until must be a real date, or a date and time with no Z or offset/);
    });
  });

  it('timeZone "floating" is refused on a series and an event whose times are not', async () => {
    const no = /^timeZone "floating" is taken only by create_calendar_event, or for an event whose times have no time zone already\. This server does not take the time zone off an event\. Nothing was changed\.$/;
    const both = { start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00', timeZone: 'floating' };
    await refusesAll(record([SERIES]), both, no);
    await refusesAll(record([SERIES]), { start: both.start, timeZone: 'Floating' }, no);
    const utc = vevent('DTSTART:20270106T220000Z', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
    await refusesAll(record([utc], []), both, no);
    for (const [name, line] of [['zoned', at('DTSTART', '20270107T090000')], ['UTC', 'DTSTART:20270106T220000Z'], ['all-day', 'DTSTART;VALUE=DATE:20270107']]) {
      const { client, puts } = makeServer(record([vevent(line, 'SUMMARY:One')], []));
      await assert.rejects(client.updateCalendarEvent(UID, both), (err: Error) => no.test(err.message), name);
      assert.equal(puts.length, 0);
    }
    const { client, puts } = makeServer(record([vevent('DTSTART:20270107T090000', 'DTEND:20270107T100000', 'SUMMARY:One')], []));
    await accepted(client.updateCalendarEvent(UID, { ...both, end: '2027-01-07T11:00:00' }));
    assert.match(puts[0].calendarObject.data, /DTSTART:20270107T090000\r?\nDTEND:20270107T110000/);
    await assert.rejects(client.updateCalendarEvent(UID, { title, timeZone: 'floating' }), /timeZone was supplied \('floating'\) but neither start nor end was/);
  });

  it('an exclusion in UTC with the digits of the series\' own clock moves as the moment it is', async () => {
    const { blocks } = await changeAll(record([swapped(SERIES, { EXDATE: 'EXDATE:20270121T090000Z' })]), { start: '2027-01-07T10:00:00' });
    assert.ok(blocks[0].some(line => /^EXDATE.*:20270121T(100000Z|210000)$/.test(line)), blocks[0].join('\n'));
  });

  it('a zone change keeps an exclusion and an edited occurrence on a day the old zone skipped on their own date', async () => {
    // Samoa had no 30 December 2011.
    const apia = (name: string, value: string) => `${name};TZID=Pacific/Apia:${value}`;
    const tokyo = (name: string, value: string) => `${name};TZID=Asia/Tokyo:${value}`;
    const both = { start: '2011-12-23T09:00:00', end: '2011-12-23T10:00:00', timeZone: 'Asia/Tokyo' };
    for (const [rule, clock] of [['WEEKLY', 'T090000'], ['DAILY', 'T090000'], ['DAILY', 'T003000']]) {
      const series = (...lines: string[]) => vevent(apia('DTSTART', `20111223${clock}`), 'DURATION:PT1H', `RRULE:FREQ=${rule}`, ...lines, 'SUMMARY:Planning', 'SEQUENCE:3');
      const excluded = await changeAll(record([series(apia('EXDATE', `20111230${clock}`))], []), both);
      assert.ok(excluded.blocks[0].includes(tokyo('EXDATE', '20111230T090000')), `${rule} ${clock} ${excluded.blocks[0].join()}`);
      const edited = vevent(apia('RECURRENCE-ID', `20111230${clock}`), apia('DTSTART', '20120105T140000'), 'DURATION:PT1H', 'SUMMARY:Own', 'SEQUENCE:3');
      const kept = await changeAll(record([series(), edited], []), both);
      assert.ok(kept.blocks[1].includes(tokyo('RECURRENCE-ID', '20111230T090000')), `${rule} ${clock} ${kept.blocks[1].join()}`);
    }
  });

  describe('a series moved, with an edited occurrence of a day its zone skipped', () => {
    // Samoa had no 30 December 2011. Each record, and what the move leaves, is as the web app stores it.
    const apia = (name: string, clock: string) => `${name};TZID=Pacific/Apia:${clock}`;
    async function timesAfter(seriesClock: string, [start, name]: [string, string], to: UpdateEventFields) {
      const alarm = (text: string) => ['BEGIN:VALARM', 'ACTION:DISPLAY', 'TRIGGER:-PT1H', 'UID:alarm-apia', `DESCRIPTION:${text}`, 'END:VALARM'];
      const block = (title: string, startsAt: string, ...lines: string[]) => vevent(apia('DTSTART', startsAt), 'DURATION:PT1H', ...lines,
        'DESCRIPTION:', 'TRANSP:OPAQUE', 'STATUS:CONFIRMED', 'SEQUENCE:3', `SUMMARY:${title}`, ...alarm(title));
      const stored = [block('Planning', `20111223T${seriesClock}`, 'RRULE:FREQ=WEEKLY'), block('Planning edited', start, apia('RECURRENCE-ID', name))];
      const { blocks } = await changeAll(record(stored, []), { ...to, timeZone: 'Pacific/Apia' });
      return blocks.map(lines => lines.filter(line => /^(DTSTART|RECURRENCE-ID)[;:]/.test(line)).sort());
    }

    it('takes one still at its own start along', async () => {
      assert.deepEqual(await timesAfter('090000', ['20111230T090000', '20111230T090000'], { start: '2011-12-23T10:00:00', end: '2011-12-23T11:00:00' }),
        [[apia('DTSTART', '20111223T100000')], [apia('DTSTART', '20111230T100000'), apia('RECURRENCE-ID', '20111230T100000')]]);
    });

    it('leaves one moved to the next day, at the same moment, where it was put', async () => {
      assert.deepEqual(await timesAfter('100000', ['20111231T100000', '20111230T100000'], { start: '2011-12-23T11:00:00', end: '2011-12-23T12:00:00' }),
        [[apia('DTSTART', '20111223T110000')], [apia('DTSTART', '20111231T100000'), apia('RECURRENCE-ID', '20111230T110000')]]);
    });

    const dayEarlier = { start: '2011-12-22T11:00:00', end: '2011-12-22T12:00:00', moveSeriesTo: true };

    it('takes one still at its own start to the day before with it', async () => {
      assert.deepEqual(await timesAfter('110000', ['20111230T110000', '20111230T110000'], dayEarlier),
        [[apia('DTSTART', '20111222T110000')], [apia('DTSTART', '20111229T110000'), apia('RECURRENCE-ID', '20111229T110000')]]);
    });

    it('leaves one at a time of its own where it was put, when the series goes to the day before', async () => {
      assert.deepEqual(await timesAfter('110000', ['20111231T100000', '20111230T110000'], dayEarlier),
        [[apia('DTSTART', '20111222T110000')], [apia('DTSTART', '20111231T100000'), apia('RECURRENCE-ID', '20111229T110000')]]);
    });
  });

  it('timeZone naming the series\' own zone only says how to read the times, and the stored spelling stays', async () => {
    const auckland = (block: string[]) => block.map(l => l.replace(SYDNEY, 'NZ'));
    const { blocks } = await changeAll(record([auckland(SERIES)], []), { start: '2027-01-07T10:00:00', end: '2027-01-07T11:00:00', timeZone: 'Pacific/Auckland' });
    assert.ok(blocks[0].includes('DTSTART;TZID=NZ:20270107T100000') && blocks[0].includes('EXDATE;TZID=NZ:20270121T100000'), blocks[0].join('\n'));
  });

  const until = (value: string) => swapped(SERIES, { RRULE: `RRULE:FREQ=WEEKLY;UNTIL=${value}` });
  const ruleAfter = async (series: string[], fields: UpdateEventFields) =>
    (await changeAll(record([series]), fields)).blocks[0].find(l => l.startsWith('RRULE'));
  it('a time move keeps a rule end that is the end of its day, and makes any other one that', async () => {
    const start = '2027-01-07T11:00:00';
    assert.equal(await ruleAfter(until('20270205T125959Z'), { start }), 'RRULE:FREQ=WEEKLY;UNTIL=20270205T125959Z');
    // Left by a split at 9:00 on 31 January, in Sydney.
    assert.equal(await ruleAfter(until('20270130T220000Z'), { start }), 'RRULE:FREQ=WEEKLY;UNTIL=20270131T125959Z');
    assert.equal(await ruleAfter(until('99991231T235959Z'), { start }), 'RRULE:FREQ=WEEKLY;UNTIL=99991231T235959Z', 'no later second can be written');
    assert.equal(await ruleAfter(until('20270130T220000Z'), { title }), 'RRULE:FREQ=WEEKLY;UNTIL=20270130T220000Z');
    assert.equal(await ruleAfter(until('20270130T220000Z'), { end: '2027-01-07T11:00:00' }), 'RRULE:FREQ=WEEKLY;UNTIL=20270130T220000Z');
    const odd = swapped(SERIES, { RRULE: 'RRULE:UNTIL=20270130T220000Z;FREQ=WEEKLY;WKST=SU' });
    assert.equal(await ruleAfter(odd, { start }), 'RRULE:UNTIL=20270131T125959Z;FREQ=WEEKLY;WKST=SU');
    const spaced = swapped(SERIES, { RRULE: 'RRULE: UNTIL=20270130T220000Z;FREQ=WEEKLY' });
    assert.equal(await ruleAfter(spaced, { start }), 'RRULE: UNTIL=20270131T125959Z;FREQ=WEEKLY');
    // A bare date on a timed series, and a last day whose end falls in the year 10000 in UTC.
    assert.equal(await ruleAfter(until('20270130'), { start }), 'RRULE:FREQ=WEEKLY;UNTIL=20270130T125959Z');
    const newYork = until('99991231T100000Z').map(l => l.replace(SYDNEY, 'America/New_York'));
    assert.equal(await ruleAfter(newYork, { start: '2027-01-08T01:30:00+00:00', moveSeriesTo: undefined }), 'RRULE:FREQ=WEEKLY;UNTIL=99991231T100000Z');
  });

  it('a rule keeps its count on a move of the time or the date, and its end is judged on the series\' clock', async () => {
    const ruleOf = (blocks: string[][]) => blocks[0].find(l => l.startsWith('RRULE'));
    const counted = 'RRULE:FREQ=WEEKLY;COUNT=9';
    for (const fields of [{ start: '2027-01-07T11:00:00' }, { start: '2027-01-09T11:00:00', moveSeriesTo: true }]) {
      assert.equal(ruleOf((await changeAll(record([swapped(SERIES, { RRULE: counted })]), fields)).blocks), counted);
    }
    // The end is judged on the series' clock: 12:59:59 UTC is the last second of a day in Sydney, and 23:59:59 UTC is not.
    const ends = async (until: string) => ruleOf((await changeAll(record([swapped(SERIES, { RRULE: `RRULE:FREQ=WEEKLY;UNTIL=${until}` })]), { start: '2027-01-07T08:00:00' })).blocks);
    assert.equal(await ends('20270228T125959Z'), 'RRULE:FREQ=WEEKLY;UNTIL=20270228T125959Z');
    assert.equal(await ends('20270228T235959Z'), 'RRULE:FREQ=WEEKLY;UNTIL=20270301T125959Z');
  });

  it('a definition that runs out is made again to reach every block, and one nothing uses goes', async () => {
    const counted = swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;COUNT=4' });
    const unused = DEFINITION.map(l => l.replace(SYDNEY, 'Asia/Tokyo'));
    const { data } = await changeAll(record([counted, OWN], [...unused, ...BOUNDED]), { start: '2027-01-07T11:00:00' });
    assert.deepEqual(definitionOf(data).match(/^TZ(ID|UNTIL):.*$/gm), [`TZID:${SYDNEY}`, 'TZUNTIL:20270211T003000Z'].map(l => l));
    assert.equal(definitionOf((await changeAll(record([counted], BOUNDED), { title })).data), definitionOf(record([counted], BOUNDED)));
    assert.equal(definitionOf((await change(record([inserted(SINGLE, 'LOCATION:Here')], BOUNDED), { title, notify: false })).data), definitionOf(record([counted], BOUNDED)));
    // Longer than a new rule may be, but already stored.
    const long = swapped(SERIES, { RRULE: 'RRULE:FREQ=YEARLY;COUNT=200' });
    assert.doesNotMatch(definitionOf((await changeAll(record([long], BOUNDED), { start: '2027-01-07T11:00:00' })).data), /^TZUNTIL/m, 'made again with no end');
  });
});

const series = (clock: string, rule: string, ...lines: string[]) => vevent(at('DTSTART', clock), 'DURATION:PT1H', `RRULE:${rule}`, ...lines, 'SUMMARY:Planning', 'SEQUENCE:3');

describe('update_calendar_event series: a move to another date', () => {
  const moveTo = async (stored: string[][], day: string, fields: UpdateEventFields = {}) => {
    const call = { start: `${day}T09:00:00`, moveSeriesTo: true, ...fields };
    const { blocks, result, data } = await changeAll(record(stored), call);
    const plan = await accepted(makeServer(record(stored)).client.planCalendarUpdate(UID, { series: true, ...call }));
    const { move, pastEnd } = result.series ?? {};
    assert.deepEqual({ move: plan.series?.move, pastEnd: plan.series?.pastEnd }, { move, pastEnd }, 'the prompt says what the result does');
    return { blocks, move, pastEnd, data, rule: blocks[0].find(l => l.startsWith('RRULE:'))?.slice(6), text: updateCalendarEventContent(result, '')[0].text };
  };

  // Starts are on or after 1 February 2027, a Monday, but for the monthly ones.
  const rules: Array<[what: string, from: string, rule: string, to: string, after: string, words?: [string, string]]> = [
    ['daily', '20270201', 'FREQ=DAILY;INTERVAL=3;COUNT=9', '2027-02-04', 'FREQ=DAILY;INTERVAL=3;COUNT=9'],
    ['yearly', '20270201', 'FREQ=YEARLY', '2027-02-04', 'FREQ=YEARLY'],
    ['weekly with no weekday named', '20270201', 'FREQ=WEEKLY;INTERVAL=2', '2027-01-28', 'FREQ=WEEKLY;INTERVAL=2'],
    ['the second weekly choice', '20270206', 'FREQ=WEEKLY;BYDAY=SA,SU', '2027-01-25', 'FREQ=WEEKLY;BYDAY=MO,WE,FR', ['weekly on Saturday and Sunday', 'weekly on Monday, Wednesday and Friday']],
    ['the second weekly choice, with its other parts', '20270202', 'BYDAY=TU,TH;FREQ=WEEKLY;INTERVAL=2;COUNT=8;WKST=MO', '2027-02-06', 'BYDAY=SA,SU;FREQ=WEEKLY;INTERVAL=2;COUNT=8;WKST=MO',
      ['every 2 weeks on Tuesday and Thursday', 'every 2 weeks on Saturday and Sunday']],
    ['the second weekly choice to one that has the same', '20270201', 'FREQ=WEEKLY;BYDAY=FR,MO,WE', '2027-02-03', 'FREQ=WEEKLY;BYDAY=FR,MO,WE'],
    ['Monday to Friday, to a weekday', '20270201', 'FREQ=WEEKLY;BYDAY=MO,TU,WE,TH,FR', '2027-02-05', 'FREQ=WEEKLY;BYDAY=MO,TU,WE,TH,FR'],
    ['Monday to Friday, to a Saturday', '20270201', 'FREQ=WEEKLY;BYDAY=MO,TU,WE,TH,FR', '2027-02-06', 'FREQ=WEEKLY', ['weekly on Monday, Tuesday, Wednesday, Thursday and Friday', 'weekly']],
    ['the weekend, where the rule names its days first', '20270201', 'BYDAY=MO,TU,WE,TH,FR;FREQ=WEEKLY', '2027-02-06', 'FREQ=WEEKLY', ['weekly on Monday, Tuesday, Wednesday, Thursday and Friday', 'weekly']],
    ['another weekly set', '20270203', 'FREQ=WEEKLY;BYDAY=MO,WE,TH', '2027-02-05', 'FREQ=WEEKLY;BYDAY=MO,WE,TH,FR', ['weekly on Monday, Wednesday and Thursday', 'weekly on Monday, Wednesday, Thursday and Friday']],
    ['one named weekday', '20270202', 'FREQ=WEEKLY;BYDAY=TU', '2027-02-04', 'FREQ=WEEKLY;BYDAY=TU,TH', ['weekly on Tuesday', 'weekly on Tuesday and Thursday']],
    ['monthly on the day of the month', '20270201', 'FREQ=MONTHLY', '2027-02-04', 'FREQ=MONTHLY'],
    ['monthly on the 2nd of a weekday, to a 4th that is the last too', '20270112', 'FREQ=MONTHLY;BYDAY=2TU', '2027-01-26', 'FREQ=MONTHLY;BYDAY=4TU', ['monthly on the 2nd Tuesday', 'monthly on the 4th Tuesday']],
    ['monthly on the 2nd of a weekday, to a 5th', '20270112', 'FREQ=MONTHLY;BYDAY=2TU;COUNT=4', '2027-01-29', 'FREQ=MONTHLY;BYDAY=5FR;COUNT=4', ['monthly on the 2nd Tuesday', 'monthly on the 5th Friday']],
    ['monthly on the last of a weekday, to a last one', '20270126', 'FREQ=MONTHLY;BYDAY=-1TU', '2027-01-28', 'FREQ=MONTHLY;BYDAY=-1TH', ['monthly on the last Tuesday', 'monthly on the last Thursday']],
    ['monthly on the last of a weekday, elsewhere', '20270126', 'FREQ=MONTHLY;BYDAY=-1TU', '2027-01-21', 'FREQ=MONTHLY', ['monthly on the last Tuesday', 'monthly']],
  ];
  for (const [what, from, before, to, after, words] of rules) {
    it(`the rule afterwards: ${what}`, async () => {
      const { rule, move, text } = await moveTo([series(`${from}T090000`, before)], to);
      assert.equal(rule, after);
      const first = `${from.slice(0, 4)}-${from.slice(4, 6)}-${from.slice(6)}T09:00:00`;
      assert.deepEqual(move, { from: first, ...(words ? { rule: { before: words[0], after: words[1] } } : {}) });
      assert.ok(text.includes(`The first start was ${first}. ${words ? `The repeat rule changed from ${words[0]} to ${words[1]}. ` : ''}Start ${to}T09:00:00`), text);
    });
  }

  it('moves to an earlier date with its deleted and edited occurrences, its number raised once and its definition kept', async () => {
    const stored = [series('20270201T090000', 'FREQ=WEEKLY', at('EXDATE', '20270208T090000')),
      vevent(at('RECURRENCE-ID', '20270215T090000'), at('DTSTART', '20270215T090000'), 'DURATION:PT1H', 'SUMMARY:Edited', 'SEQUENCE:3'),
      vevent(at('RECURRENCE-ID', '20270222T090000'), at('DTSTART', '20270222T153000'), 'DURATION:PT2H', 'SUMMARY:Own', 'SEQUENCE:2')];
    const { blocks, data } = await moveTo(stored, '2027-01-29');
    assert.deepEqual(sorted(blocks), sorted([
      changed(stored[0], { DTSTART: at('DTSTART', '20270129T090000'), EXDATE: at('EXDATE', '20270205T090000') }),
      changed(stored[1], { RECURRENCE: at('RECURRENCE-ID', '20270212T090000'), DTSTART: at('DTSTART', '20270212T090000') }),
      changed(stored[2], { RECURRENCE: at('RECURRENCE-ID', '20270219T090000') }),
    ]));
    assert.equal(definitionOf(data), definitionOf(EDITED));
  });

  it('a move of the date and the time in one call moves both, and a new rule in it is used as passed', async () => {
    const stored = [series('20270201T090000', 'FREQ=WEEKLY;BYDAY=MO,WE,FR', at('EXDATE', '20270203T090000'))];
    const both = await moveTo(stored, '2027-02-02', { start: '2027-02-02T10:30:00', end: '2027-02-02T12:00:00' });
    assert.deepEqual(sorted(both.blocks), sorted([changed(stored[0], {
      DTSTART: at('DTSTART', '20270202T103000'), DURATION: 'DURATION:PT1H30M', RRULE: 'RRULE:FREQ=WEEKLY;BYDAY=TU,TH', EXDATE: at('EXDATE', '20270204T103000'),
    })]));
    const passed = await moveTo(stored, '2027-02-02', { recurrenceRule: { frequency: 'weekly', byDay: ['tuesday', 'sunday'] } });
    assert.equal(passed.rule, 'FREQ=WEEKLY;BYDAY=TU,SU');
    assert.equal(passed.move?.rule, undefined, 'the caller named it');
  });

  it('an end date in the rule stays on its day, and is told where it leaves the rule fewer occurrences', async () => {
    const until = '2027-03-01T23:59:59';
    const { rule, move, text } = await moveTo([series('20270201T090000', 'FREQ=WEEKLY;UNTIL=20270301T125959Z')], '2027-02-03');
    assert.equal(rule, 'FREQ=WEEKLY;UNTIL=20270301T125959Z');
    assert.deepEqual(move?.fewer, { before: 5, after: 4, until });
    assert.match(text, /The rule still ends on 2027-03-01T23:59:59, up to which it now gives 4 occurrences, not 5\./);
    assert.deepEqual((await moveTo([series('20270201T090000', 'FREQ=WEEKLY;UNTIL=20270301T125959Z')], '2027-01-29')).move, { from: '2027-02-01T09:00:00' }, 'as many as before');
    const earlier = await moveTo([series('20270105T090000', 'FREQ=WEEKLY;UNTIL=20270202T125959Z')], '2026-12-01');
    assert.deepEqual(earlier.move?.more, { before: 5, after: 10, until: '2027-02-02T23:59:59' });
    assert.match(earlier.text, /The rule still ends on 2027-02-02T23:59:59, up to which it now gives 10 occurrences, not 5\./);
    // A rule passed in the same call is the caller's own.
    const passed = { recurrenceRule: { frequency: 'weekly', until: '2027-03-01' } };
    for (const day of ['2027-02-03', '2027-01-04']) {
      assert.deepEqual((await moveTo([series('20270201T090000', 'FREQ=WEEKLY;UNTIL=20270301T125959Z')], day, passed)).move, { from: '2027-02-01T09:00:00' }, day);
    }
    const split = await moveTo([series('20270201T090000', 'FREQ=WEEKLY;UNTIL=20270228T220000Z')], '2027-02-03');
    assert.equal(split.rule, 'FREQ=WEEKLY;UNTIL=20270301T125959Z', 'an end partway through a day becomes the end of that day');
    const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
    const allDay = vevent(day('DTSTART', '20270201'), 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;UNTIL=20270301T000000Z', day('EXDATE', '20270208'), 'SEQUENCE:3');
    const moved = await moveTo([allDay], '', { start: '2027-02-03' });
    assert.equal(moved.rule, 'FREQ=WEEKLY;UNTIL=20270301T000000Z');
    assert.deepEqual(moved.move, { from: '2027-02-01', fewer: { before: 5, after: 4, until: '2027-03-01' } });
  });

  it('a deletion that no longer matches a date the rule gives is told, with the date it was made on', async () => {
    // 11 February, a Thursday, goes to Saturday the 13th, which the rule does not give; the rule gives the 11th again.
    const stored = series('20270203T090000', 'FREQ=WEEKLY;BYDAY=MO,WE,TH', at('EXDATE', '20270211T090000,20270217T090000,20270211T090000'));
    const { blocks, move, text } = await moveTo([stored], '2027-02-05');
    assert.ok(blocks[0].includes(at('EXDATE', '20270213T090000,20270219T090000,20270213T090000')), blocks[0].join('\n'));
    assert.deepEqual(move?.undeleted, ['2027-02-11T09:00:00']);
    assert.match(text, / 1 deleted occurrence is no longer left out, because its exclusion does not fall on a date the rule now gives: it was deleted from 2027-02-11T09:00:00\./);
    const two = await moveTo([series('20270112T090000', 'FREQ=MONTHLY;BYDAY=2TU', at('EXDATE', '20270209T090000,20270309T090000'))], '2027-01-14');
    assert.deepEqual(two.move?.undeleted, undefined, 'both Thursdays are 2nd ones too');
    const monthly = await moveTo([series('20270126T090000', 'FREQ=MONTHLY;BYDAY=-1TU', at('EXDATE', '20270223T090000,20270330T090000'))], '2027-01-21');
    assert.deepEqual(monthly.move?.undeleted, ['2027-02-23T09:00:00', '2027-03-30T09:00:00']);
    assert.match(monthly.text, / 2 deleted occurrences are no longer left out, because their exclusions do not fall on a date the rule now gives: they were deleted from 2027-02-23T09:00:00, 2027-03-30T09:00:00\./);
  });

  it('a deletion that never matched an occurrence, or that goes past the rule\'s end, is not', async () => {
    const stray = await moveTo([series('20270203T090000', 'FREQ=WEEKLY;BYDAY=MO,WE,TH', at('EXDATE', '20270212T090000'))], '2027-02-05');
    assert.equal(stray.move?.undeleted, undefined);
    const last = await moveTo([series('20270201T090000', 'FREQ=WEEKLY;UNTIL=20270301T125959Z', at('EXDATE', '20270301T090000'))], '2027-02-03');
    assert.equal(last.move?.undeleted, undefined);
    // Past the end, but the rule gives its own date again.
    const again = await moveTo([series('20270203T090000', 'FREQ=WEEKLY;BYDAY=MO,WE,TH;UNTIL=20270212T125959Z', at('EXDATE', '20270211T090000'))], '2027-02-05');
    assert.deepEqual(again.move?.undeleted, ['2027-02-11T09:00:00']);
  });

  it('an edited occurrence that no longer replaces one the rule gives is counted', async () => {
    const edited = (day: string) => vevent(at('RECURRENCE-ID', `${day}T090000`), at('DTSTART', `${day}T090000`), 'DURATION:PT1H', 'SUMMARY:Edited', 'SEQUENCE:3');
    const stored = series('20270203T090000', 'FREQ=WEEKLY;BYDAY=MO,WE,TH');
    const one = await moveTo([stored, edited('20270211'), edited('20270210')], '2027-02-05');
    assert.equal(one.move?.extra, 1);
    assert.match(one.text, / 1 edited occurrence no longer stands in for one the rule gives, so it is an extra one\./);
    const two = await moveTo([stored, edited('20270211'), edited('20270218')], '2027-02-05');
    assert.match(two.text, / 2 edited occurrences no longer stand in for ones the rule gives, so they are extra ones\./);
    // The rule replaced is not one that can be asked, so each is taken for one of its occurrences.
    const hourly = await moveTo([series('20270203T090000', 'FREQ=HOURLY'), edited('20270211')], '2027-02-04', { recurrenceRule: { frequency: 'monthly' } });
    assert.equal(hourly.move?.extra, 1);
  });

  describe('past the rule\'s end', () => {
    const ended = series('20270201T090000', 'FREQ=WEEKLY;UNTIL=20270222T125959Z', at('EXDATE', '20270208T090000'));
    const edited = vevent(at('RECURRENCE-ID', '20270215T090000'), at('DTSTART', '20270315T090000'), 'DURATION:PT1H', 'SUMMARY:Edited', 'SEQUENCE:3');
    const said = (listed: string, shownOnce = ', and Fastmail shows it once, on its first date') => ` The end of the repeat rule, 2027-02-22T23:59:59, is now before the first start. The calendar server lists no occurrence of the series${listed}. `
      + `The series can still be read by its id${shownOnce}.`;

    it('is taken, and what is listed afterwards is told', async () => {
      const { blocks, move, pastEnd, text } = await moveTo([ended, edited], '2027-03-01');
      assert.deepEqual(sorted(blocks), sorted([
        changed(ended, { DTSTART: at('DTSTART', '20270301T090000'), EXDATE: at('EXDATE', '20270308T090000') }),
        changed(edited, { RECURRENCE: at('RECURRENCE-ID', '20270315T090000') }),
      ]));
      assert.deepEqual(move, { from: '2027-02-01T09:00:00' });
      assert.deepEqual(pastEnd, { until: '2027-02-22T23:59:59', edited: 1 });
      assert.ok(text.includes(said(' except its 1 edited one')), text);
      assert.ok((await moveTo([ended], '2027-03-01')).text.includes(said('')));
      const early = await moveTo([ended, swapped(edited, { DTSTART: at('DTSTART', '20270224T090000') })], '2027-03-01');
      assert.ok(early.text.includes(said(' except its 1 edited one')), 'one that itself starts before the first start is listed too');
    });

    it('does not say Fastmail shows it on a first date that is deleted or edited to another start', async () => {
      const deleted = await moveTo([swapped(ended, { EXDATE: at('EXDATE', '20270201T090000') })], '2027-03-01');
      assert.deepEqual(deleted.pastEnd, { until: '2027-02-22T23:59:59', edited: 0, firstGone: true });
      assert.ok(deleted.text.includes(said('', '')), deleted.text);
      const first = vevent(at('RECURRENCE-ID', '20270201T090000'), at('DTSTART', '20270201T090000'), 'DURATION:PT1H', 'SUMMARY:Edited', 'SEQUENCE:3');
      assert.deepEqual((await moveTo([ended, swapped(first, { DTSTART: at('DTSTART', '20270401T090000') })], '2027-03-01')).pastEnd, { until: '2027-02-22T23:59:59', edited: 1, firstGone: true });
      assert.deepEqual((await moveTo([ended, first], '2027-03-01')).pastEnd, { until: '2027-02-22T23:59:59', edited: 1 });
    });

    it('leaves a definition that reaches the first occurrence\'s end, or a later edited one\'s', async () => {
      const ends = async (stored: string[][]) => definitionOf((await changeAll(record(stored, BOUNDED), { start: '2027-03-01T09:00:00', moveSeriesTo: true })).data).match(/^TZUNTIL:.*$/gm);
      assert.deepEqual(await ends([ended]), ['TZUNTIL:20270228T230000Z']);
      assert.deepEqual(await ends([ended, edited]), ['TZUNTIL:20270314T230000Z']);
    });

    it('leaves a series that still takes a field, its own values and a new time, and needs a rule to go to another date', async () => {
      const past = series('20270301T090000', 'FREQ=WEEKLY;UNTIL=20270222T125959Z');
      const follower = vevent(at('RECURRENCE-ID', '20270315T090000'), at('DTSTART', '20270315T090000'), 'DURATION:PT1H', 'SEQUENCE:3');
      assert.deepEqual((await changeAll(record([past, edited]), { title })).result.series, undefined, 'only a move says what is listed');
      const { client, puts } = makeServer(record([past, edited]));
      const same = { start: '2027-03-01T09:00:00', recurrenceRule: { until: '2027-02-22T23:59:59', frequency: 'weekly' } };
      assert.deepEqual((await accepted(client.updateCalendarEvent(UID, { series: true, ...same }))).unchanged, { of: 'series' });
      assert.equal(puts.length, 0);
      const { result, blocks } = await changeAll(record([past, follower]), { start: '2027-03-01T11:00:00' });
      assert.ok(blocks[1].includes(at('DTSTART', '20270315T110000')));
      assert.deepEqual(result.series, { pastEnd: { until: '2027-02-22T23:59:59', edited: 1 } });
      const move = { start: '2027-02-15T09:00:00', moveSeriesTo: true };
      await refusesAll(record([past]), move, /its first occurrence starts at 2027-03-01T09:00:00, and its repeat rule ends before that, so its days cannot be moved with the start\. Pass recurrenceRule too, /);
      await refusesAll(record([past]), { ...move, start: '2027-03-02T09:00:00', recurrenceRule: same.recurrenceRule }, /^recurrenceRule\.until is before the start\.$/);
      assert.ok((await changeAll(record([past]), { ...move, recurrenceRule: { frequency: 'weekly' } })).blocks[0].includes('RRULE:FREQ=WEEKLY'));
    });

    it('may put an edited occurrence on the new first start, and keep two on one', async () => {
      const first = await changeAll(record([ended, edited]), { start: '2027-03-15T09:00:00', moveSeriesTo: true });
      assert.equal(first.result.series?.sharedStarts, 1);
      const two = await changeAll(record([ended, edited, vevent(at('RECURRENCE-ID', '20270222T090000'), at('DTSTART', '20270315T090000'), 'DURATION:PT1H', 'SEQUENCE:3')]),
        { start: '2027-03-01T09:00:00', moveSeriesTo: true });
      assert.equal(two.result.series?.sharedStarts, 1);
    });

    it('leaves a series whose edited occurrences can be read, and which can be read by its id', async () => {
      const past = record([series('20270301T090000', 'FREQ=WEEKLY;UNTIL=20270222T125959Z'), edited]);
      const { event } = await accepted(makeServer(past).client.getCalendarEventById(UID));
      assert.equal(event.start, '2027-03-01T09:00:00');
      assert.deepEqual(event.recurrenceRule, { frequency: 'weekly', until: '2027-02-22T23:59:59' });
    });
  });
});

describe('update_calendar_event series: another time zone', () => {
  const NEW_YORK = 'America/New_York';
  const ny = (name: string, clock: string) => `${name};TZID=${NEW_YORK}:${clock}`;
  const NINE = { start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00', timeZone: NEW_YORK };
  /** Edited to a time in a zone of its own. */
  const TOKYO = vevent(at('RECURRENCE-ID', '20270225T090000'), 'DTSTART;TZID=Asia/Tokyo:20270225T110000', 'DURATION:PT1H', 'SUMMARY:Tokyo', 'SEQUENCE:3');
  const zones = (data: string) => [...definitionOf(data).matchAll(/^TZID:(.*)$/gm)].map(m => m[1].trim()).sort();
  const rezone = async (stored: string, fields: UpdateEventFields = NINE) => {
    const changedTo = await changeAll(stored, fields);
    const plan = await accepted(makeServer(stored).client.planCalendarUpdate(UID, { series: true, ...fields }));
    assert.deepEqual(plan.series?.zone, changedTo.result.series?.zone, 'the prompt says what the result does');
    return { ...changedTo, zone: changedTo.result.series?.zone, text: updateCalendarEventContent(changedTo.result, '')[0].text };
  };

  it('keeps every clock, puts it in the new zone, and leaves an edited start in a third zone', async () => {
    const ruled = swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270304T125959Z' });
    const { blocks, data, zone, text, result } = await rezone(record([ruled, FOLLOWER, OWN, TOKYO]));
    assert.deepEqual(sorted(blocks), sorted([
      // The end stays on 4 March, now New York's.
      changed(ruled, { DTSTART: ny('DTSTART', '20270107T090000'), EXDATE: ny('EXDATE', '20270121T090000'), RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270305T045959Z' }),
      changed(FOLLOWER, { RECURRENCE: ny('RECURRENCE-ID', '20270128T090000'), DTSTART: ny('DTSTART', '20270128T090000') }),
      changed(OWN, { RECURRENCE: ny('RECURRENCE-ID', '20270211T090000'), DTSTART: ny('DTSTART', '20270211T093000') }),
      changed(TOKYO, { RECURRENCE: ny('RECURRENCE-ID', '20270225T090000') }),
    ]));
    assert.deepEqual(zones(data), [NEW_YORK, 'Asia/Tokyo']);
    assert.deepEqual(zone, { before: SYDNEY, after: NEW_YORK, from: '2027-01-07T09:00:00', retimed: [
      { of: '2027-01-28T09:00:00', start: '2027-01-29T01:00:00' }, { of: '2027-02-11T09:00:00', start: '2027-02-12T01:30:00' }], keepStart: 1 });
    assert.deepEqual(result.series?.ruleEnd, { before: '2027-03-04T23:59:59', after: '2027-03-05T15:59:59' });
    assert.equal(result.series?.move, undefined);
    assert.ok(text.includes('The first start was 2027-01-07T09:00:00. The series\' time zone changed from "Australia/Sydney" to "America/New_York". '
      + 'The end of the repeat rule moved from 2027-03-04T23:59:59 to 2027-03-05T15:59:59. '
      + '2 edited occurrences now start at another time: the one of 2027-01-28T09:00:00 at 2027-01-29T01:00:00, the one of 2027-02-11T09:00:00 at 2027-02-12T01:30:00. '
      + '1 edited occurrence keeps its own start, which is not in the series\' old time zone. '
      + 'Start 2027-01-08T01:00:00 (written in zone "America/New_York" as 2027-01-07T09:00:00)'), text);
    assert.match((await rezone(record([SERIES, FOLLOWER]))).text, / 1 edited occurrence now starts at another time: the one of 2027-01-28T09:00:00 at 2027-01-29T01:00:00\./);
  });

  it('at the same clock takes with it an edited occurrence at the series\' own moment, in whatever zone its start is spelled', async () => {
    const titled = (start: string, ...lines: string[]) => vevent(at('RECURRENCE-ID', '20270204T090000'), start, ...lines, 'SUMMARY:Retitled', 'SEQUENCE:3');
    for (const start of ['DTSTART:20270203T220000Z', 'DTSTART;TZID=Asia/Tokyo:20270204T070000']) {
      const { blocks, zone } = await rezone(record([SERIES, titled(start, 'DURATION:PT1H')]));
      assert.deepEqual(blocks[1].filter(line => /^(DTSTART|RECURRENCE-ID)/.test(line)).sort(), [ny('DTSTART', '20270204T090000'), ny('RECURRENCE-ID', '20270204T090000')], start);
      assert.deepEqual(zone?.retimed, [{ of: '2027-02-04T09:00:00', start: '2027-02-05T01:00:00' }]);
      assert.equal(zone?.keepStart, undefined);
    }
    const longer = record([SERIES, titled('DTSTART:20270203T220000Z', 'DTEND:20270204T003000Z')]);
    const same = await rezone(longer);
    assert.ok(same.blocks[1].includes(ny('DTSTART', '20270204T090000')) && same.blocks[1].includes('DURATION:PT2H30M'), same.blocks[1].join('\n'));
    const later = await rezone(longer, { ...NINE, start: '2027-01-07T10:00:00', end: '2027-01-07T11:00:00' });
    assert.ok(later.blocks[1].includes('DTSTART:20270203T220000Z') && later.blocks[1].includes('DTEND:20270204T003000Z'), later.blocks[1].join('\n'));
    // At a moment of its own, half an hour later, it stays.
    const own = await rezone(record([SERIES, titled('DTSTART:20270203T223000Z', 'DURATION:PT1H')]));
    assert.ok(own.blocks[1].includes('DTSTART:20270203T223000Z'));
    assert.deepEqual([own.zone?.retimed, own.zone?.keepStart], [undefined, 1]);
  });

  describe('an edited occurrence at the series\' clock, or not, when the clock or date moves', () => {
    /** The occurrence of 4 February, edited to `start`, after the change. */
    const startAfter = async (start: string, fields: UpdateEventFields, series = SERIES, name = at('RECURRENCE-ID', '20270204T090000')) => {
      const { blocks, result } = await changeAll(record([series, vevent(name, start, 'DURATION:PT1H', 'SUMMARY:Retitled', 'SEQUENCE:3')]), fields);
      return { start: blocks[1].find(line => line.startsWith('DTSTART')), name: blocks[1].find(line => line.startsWith('RECURRENCE-ID')), zone: result.series?.zone };
    };
    const tokyo = (clock: string) => `DTSTART;TZID=Asia/Tokyo:${clock}`;
    const eleven = { start: '2027-01-07T11:00:00' };
    const elevenInNewYork = { ...eleven, end: '2027-01-07T12:00:00', timeZone: NEW_YORK };

    const forms: Array<[string, (clock: string) => string]> = [['another zone', tokyo], ['no zone', clock => `DTSTART:${clock}`], ['UTC', clock => `DTSTART:${clock}Z`]];
    for (const [name, form] of forms) {
      const own = form('20270204T090000');
      it(`goes with the series, still in ${name}, where it has the series' clock digits`, async () => {
        const plain = await startAfter(own, eleven);
        assert.deepEqual([plain.start, plain.name], [form('20270204T110000'), at('RECURRENCE-ID', '20270204T110000')]);
        assert.equal((await startAfter(own, { start: '2027-01-08T09:00:00', moveSeriesTo: true })).start, form('20270205T090000'));
      });

      it(`goes with a series put in another zone too, still in ${name}`, async () => {
        const rezoned = await startAfter(own, elevenInNewYork);
        assert.deepEqual([rezoned.start, rezoned.name], [form('20270204T110000'), ny('RECURRENCE-ID', '20270204T110000')]);
        assert.equal(rezoned.zone?.keepStart, undefined);
      });
    }

    it('stays where it has other digits, the series\' own moment included', async () => {
      // 09:00 in Sydney in February is 07:00 in Tokyo and 22:00 the day before in UTC.
      for (const own of [tokyo('20270204T070000'), 'DTSTART:20270203T220000Z', tokyo('20270204T100000')]) {
        for (const fields of [eleven, elevenInNewYork, { start: '2027-01-08T09:00:00', moveSeriesTo: true }]) assert.equal((await startAfter(own, fields)).start, own);
        assert.equal((await startAfter(own, elevenInNewYork)).zone?.keepStart, 1);
      }
    });

    it('is judged by the clock of its name in the series\' zone, and of a series with no zone', async () => {
      assert.equal((await startAfter(tokyo('20270204T090000'), eleven, SERIES, 'RECURRENCE-ID:20270203T220000Z')).start, tokyo('20270204T110000'));
      const floating = vevent('DTSTART:20270107T090000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
      const name = 'RECURRENCE-ID:20270204T090000';
      assert.equal((await startAfter('DTSTART:20270204T090000Z', eleven, floating, name)).start, 'DTSTART:20270204T110000Z');
      assert.equal((await startAfter('DTSTART:20270203T220000Z', eleven, floating, name)).start, 'DTSTART:20270203T220000Z');
    });

    it('stays where its start and its name are spelled alike in UTC, the name still following the series', async () => {
      assert.deepEqual(await startAfter('DTSTART:20270203T220000Z', eleven, SERIES, 'RECURRENCE-ID:20270203T220000Z'),
        { start: 'DTSTART:20270203T220000Z', name: 'RECURRENCE-ID:20270204T000000Z', zone: undefined });
    });

    it('stays in an all-day series where it is stored as midnight with no zone', async () => {
      const days = vevent('DTSTART;VALUE=DATE:20270107', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
      const { start } = await startAfter('DTSTART:20270204T000000', { start: '2027-01-08', moveSeriesTo: true }, days, 'RECURRENCE-ID;VALUE=DATE:20270204');
      assert.equal(start, 'DTSTART:20270204T000000');
    });

    it('is refused where it goes with the series and ends in a third zone', async () => {
      const two = vevent(at('RECURRENCE-ID', '20270204T090000'), tokyo('20270204T090000'), `DTEND;TZID=${NEW_YORK}:20270203T200000`, 'SEQUENCE:3');
      await refusesAll(record([SERIES, two]), eleven, /^An edited occurrence of this event starts in time zone "Asia\/Tokyo" and ends in "America\/New_York"/);
    });
  });

  it('moves the time in the same call by the difference between the two clocks', async () => {
    const { blocks } = await rezone(record([SERIES, FOLLOWER, OWN]), { start: '2027-01-07T11:00:00', end: '2027-01-07T12:30:00', timeZone: NEW_YORK });
    assert.deepEqual(sorted(blocks), sorted([
      changed(SERIES, { DTSTART: ny('DTSTART', '20270107T110000'), DURATION: 'DURATION:PT1H30M', EXDATE: ny('EXDATE', '20270121T110000') }),
      changed(FOLLOWER, { RECURRENCE: ny('RECURRENCE-ID', '20270128T110000'), DTSTART: ny('DTSTART', '20270128T110000'), DURATION: 'DURATION:PT1H30M' }),
      changed(OWN, { RECURRENCE: ny('RECURRENCE-ID', '20270211T110000'), DTSTART: ny('DTSTART', '20270211T093000') }),
    ]));
  });

  it('is on another date only where the two clocks are, and then follows as any move of the date does', async () => {
    // The moment it had, 9:00 on the 7th in Sydney, is on the 6th in New York.
    const sixth = { start: '2027-01-06T17:00:00', end: '2027-01-06T18:00:00', timeZone: NEW_YORK };
    await refusesAll(record([SERIES]), sixth, /its first occurrence starts at 2027-01-07T09:00:00, and the start passed is on another date on the clock of "America\/New_York" than that start has on the clock of "Australia\/Sydney"\. start and end are/);
    const stored = swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;BYDAY=TU,TH', EXDATE: at('EXDATE', '20270119T090000') });
    const { blocks, result, text } = await rezone(record([stored]), { ...sixth, moveSeriesTo: true });
    assert.deepEqual(sorted(blocks), sorted([changed(stored, {
      DTSTART: ny('DTSTART', '20270106T170000'), EXDATE: ny('EXDATE', '20270118T170000'), RRULE: 'RRULE:FREQ=WEEKLY;BYDAY=MO,WE,FR',
    })]));
    assert.deepEqual(result.series?.move, { from: '2027-01-07T09:00:00', rule: { before: 'weekly on Tuesday and Thursday', after: 'weekly on Monday, Wednesday and Friday' } });
    assert.equal(text.match(/The first start was/g)?.length, 1, text);
  });

  it('gives a zone to a floating series, its edited occurrences and its end', async () => {
    const floating = vevent('DTSTART:20270107T090000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;UNTIL=20270304T235959Z', 'EXDATE:20270121T090000', 'SEQUENCE:3');
    const own = vevent('RECURRENCE-ID:20270211T090000', 'DTSTART:20270211T093000', 'DTEND:20270211T113000', 'SEQUENCE:3');
    const { blocks, data, zone, text } = await rezone(record([floating, own], []));
    assert.deepEqual(sorted(blocks), sorted([
      changed(floating, { DTSTART: ny('DTSTART', '20270107T090000'), EXDATE: ny('EXDATE', '20270121T090000'), RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270305T045959Z' }),
      changed(own, { RECURRENCE: ny('RECURRENCE-ID', '20270211T090000'), DTSTART: ny('DTSTART', '20270211T093000'), DTEND: 'DURATION:PT2H' }),
    ]));
    assert.deepEqual(zones(data), [NEW_YORK]);
    assert.equal(zone?.before, 'floating');
    assert.match(text, /The series' time zone changed from none \(floating\) to "America\/New_York"\./);
    // On the configured clock nothing is at another time, and the zone is still a change.
    const sydney = await rezone(record([floating, own], []), { ...NINE, timeZone: SYDNEY });
    assert.ok(sydney.blocks[0].includes(at('DTSTART', '20270107T090000')));
    assert.deepEqual(sydney.zone, { before: 'floating', after: SYDNEY, from: '2027-01-07T09:00:00' });
  });

  it('with one of the two, says only how to read it', async () => {
    const { blocks, zone } = await rezone(record([SERIES]), { start: '2027-01-06T18:00:00', timeZone: NEW_YORK });
    assert.ok(blocks[0].includes(at('DTSTART', '20270107T100000')), blocks[0].join('\n'));
    assert.equal(zone, undefined);
  });

  it('takes a new rule in the same call on the new zone\'s clock', async () => {
    const { blocks } = await rezone(record([SERIES]), { ...NINE, recurrenceRule: { frequency: 'weekly', until: '2027-02-04' } });
    assert.ok(blocks[0].includes('RRULE:FREQ=WEEKLY;UNTIL=20270205T045959Z'), blocks[0].join('\n'));
  });

  it('tells a deleted occurrence by its date in the zone it was deleted in', async () => {
    // Deleted on Monday the 11th at 9:00 in Sydney, still the 10th in New York; its exclusion goes to Sunday the 10th.
    const stored = series('20270106T090000', 'FREQ=WEEKLY;BYDAY=MO,WE,TH;UNTIL=20270111T125959Z', at('EXDATE', '20270111T090000'));
    const { result } = await rezone(record([stored]), { start: '2027-01-08T09:00:00', end: '2027-01-08T10:00:00', timeZone: NEW_YORK, moveSeriesTo: true });
    assert.deepEqual(result.series?.move?.undeleted, ['2027-01-11T09:00:00']);
  });

  it('is refused on a series in UTC, and on a timed one with an all-day occurrence', async () => {
    const utc = record([vevent('DTSTART:20270106T220000Z', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3')], []);
    await refusesAll(utc, NINE, /its times are stored in UTC, and this server does not put such a series in another time zone\. Make this change in Fastmail\. Nothing was changed\.$/);
    await changeAll(utc, { start: '2027-01-06T23:00:00', end: '2027-01-07T00:00:00', timeZone: 'UTC' });
    const allDay = vevent(at('RECURRENCE-ID', '20270211T090000'), 'DTSTART;VALUE=DATE:20270211', 'DURATION:P1D', 'SEQUENCE:3');
    await refusesAll(record([SERIES, allDay]), NINE,
      /the edited occurrence of 2027-02-11T09:00:00 is all-day, and this server does not change the time zone of a series that has such an occurrence\. Make this change in Fastmail\. Nothing was changed\.$/);
    await changeAll(record([SERIES, allDay]), { start: '2027-01-07T11:00:00' });
  });

  it('says where two occurrences then share a start, and is refused where that cannot be checked', async () => {
    // 18 February, 9:00 in New York, as an occurrence in a third zone.
    const third = swapped(TOKYO, { DTSTART: 'DTSTART;TZID=Asia/Tokyo:20270218T230000' });
    assert.equal((await rezone(record([SERIES, third]))).result.series?.sharedStarts, 1);
    const sundays = swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;WKST=SU' });
    await refusesAll(record([sundays, OWN]), NINE, /whether the move would leave it and another occurrence on one start cannot be checked/);
    assert.ok((await rezone(record([sundays, FOLLOWER]))).blocks[0].includes('RRULE:FREQ=WEEKLY;WKST=SU'));
    await refusesAll(record([swapped(SERIES, { RRULE: 'RRULE:FREQ=DAILY;BYHOUR=9,15' })]), NINE, /its repeat rule sets times of day of its own/);
  });

  it('is refused where an edited occurrence ends in another zone than it starts in', async () => {
    const two = swapped(OWN, { DURATION: 'DTEND;TZID=Asia/Tokyo:20270211T103000' });
    await refusesAll(record([SERIES, two]), NINE, /^An edited occurrence of this event starts in time zone "Australia\/Sydney" and ends in "Asia\/Tokyo"/);
  });

  it('on a series whose rule ended before its start keeps saying so', async () => {
    const { result } = await rezone(record([series('20270301T090000', 'FREQ=WEEKLY;UNTIL=20270222T125959Z')]), { ...NINE, start: '2027-03-01T09:00:00', end: '2027-03-01T10:00:00' });
    assert.deepEqual(result.series?.pastEnd, { until: '2027-02-23T15:59:59', edited: 0 });
  });
});

describe('update_calendar_event series: between all-day and timed', () => {
  const MARK = 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE';
  const [DEFAULTS, OWN_FLAG] = ['TRUE', 'FALSE'].map(value => `X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:${value}`);
  const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
  const alarm = (trigger: string, uid = 'alarm-1', ...more: string[]) => ['BEGIN:VALARM', `UID:${uid}`, `TRIGGER;RELATED=START:${trigger}`, 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', ...more, 'END:VALARM'];
  const times = (block: string[]) => block.filter(l => /^(DTSTART|DTEND|DURATION|SHOW-WITHOUT-TIME|RECURRENCE-ID|RRULE|EXDATE|TRANSP)/.test(l)).sort();
  /** The alarms and the line that says whether the defaults are followed. */
  const reminding = (block: string[]) => block.filter(l => /^(TRIGGER|X-JMAP-USEDEFAULTALERTS)/.test(l));

  // Mondays at 11:00 in Sydney from 18 January, the last on 1 March 2027.
  const TIMED = vevent(at('DTSTART', '20270118T110000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;UNTIL=20270301T125959Z', at('EXDATE', '20270201T110000'), 'SUMMARY:Stocktake', 'SEQUENCE:3', ...alarm('-PT40M'));
  const timed = (named: string, start: string, length: string, ...more: string[]) => vevent(at('RECURRENCE-ID', `${named}T110000`), start, length, 'SEQUENCE:3', ...more);
  const DAYS = vevent(day('DTSTART', '20270118'), 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;UNTIL=20270301T000000Z', day('EXDATE', '20270201'), 'SUMMARY:Stocktake', 'TRANSP:TRANSPARENT', 'SEQUENCE:3', DEFAULTS);
  const dayOf = (named: string, start: string, length: string, ...more: string[]) => vevent(day('RECURRENCE-ID', named), start, length, 'TRANSP:TRANSPARENT', 'SEQUENCE:3', ...more);
  const toDays = { start: '2027-01-18' };
  const toNine = { start: '2027-01-18T09:00:00' };

  it('to all-day: every exclusion and name is a date, each edited occurrence keeps what it had of its own, and one with nothing of its own is a day', async () => {
    const { blocks, data, result } = await changeAll(record([
      TIMED,
      timed('20270125', at('DTSTART', '20270125T110000'), 'DURATION:PT1H', 'SUMMARY:Own title'),
      timed('20270208', at('DTSTART', '20270208T123000'), 'DURATION:PT1H'),
      timed('20270215', at('DTSTART', '20270215T110000'), 'DURATION:PT2H'),
      timed('20270222', at('DTSTART', '20270223T140000'), at('DTEND', '20270223T170000')),
    ]), toDays);
    assert.deepEqual(blocks.map(times), [
      [day('DTSTART', '20270118'), 'DURATION:P1D', day('EXDATE', '20270201'), 'RRULE:FREQ=WEEKLY;UNTIL=20270301T000000Z', 'TRANSP:TRANSPARENT'],
      [day('DTSTART', '20270125'), 'DURATION:P1D', day('RECURRENCE-ID', '20270125'), 'TRANSP:TRANSPARENT'],
      ['DTSTART:20270208T123000', 'DURATION:P1D', day('RECURRENCE-ID', '20270208'), MARK, 'TRANSP:TRANSPARENT'],
      ['DTSTART:20270215T000000', 'DURATION:PT2H', day('RECURRENCE-ID', '20270215'), MARK, 'TRANSP:TRANSPARENT'],
      ['DTSTART:20270223T140000', 'DURATION:PT3H', day('RECURRENCE-ID', '20270222'), MARK, 'TRANSP:TRANSPARENT'],
    ]);
    assert.ok(blocks.every(b => b.includes('SEQUENCE:4') && b.includes('DTSTAMP:now')), 'a switch raises the number');
    assert.ok(!data.includes('VTIMEZONE'), 'nothing names a zone now');
    assert.deepEqual(result.series?.length, { before: '1 hour', after: '1 day', keepOwn: 2 });
    assert.equal(result.series?.ruleEnd, undefined, 'the end is the same date');
    assert.equal(result.series?.zone, undefined);
  });

  it('to timed: every exclusion and name is at the new clock, an edited occurrence\'s own date starts at midnight, and a clock with no zone gets one', async () => {
    const { blocks, data, result } = await changeAll(record([
      DAYS,
      dayOf('20270125', day('DTSTART', '20270125'), 'DURATION:P1D', 'SUMMARY:Own title'),
      dayOf('20270208', day('DTSTART', '20270209'), day('DTEND', '20270210')),
      dayOf('20270215', day('DTSTART', '20270215'), 'DURATION:P2D'),
      dayOf('20270222', 'DTSTART:20270222T123000', 'DURATION:P1D', MARK),
      dayOf('20270301', 'DTSTART:20270301T123000', 'DURATION:PT2H', MARK),
      dayOf('20270308', day('DTSTART', '20270309'), day('DTEND', '20270312')),
    ], []), toNine);
    assert.deepEqual(blocks.map(times), [
      [at('DTSTART', '20270118T090000'), 'DURATION:PT1H', at('EXDATE', '20270201T090000'), 'RRULE:FREQ=WEEKLY;UNTIL=20270301T125959Z', 'TRANSP:OPAQUE'],
      [at('DTSTART', '20270125T090000'), 'DURATION:PT1H', at('RECURRENCE-ID', '20270125T090000'), 'TRANSP:OPAQUE'],
      [at('DTSTART', '20270209T000000'), 'DURATION:PT1H', at('RECURRENCE-ID', '20270208T090000'), 'TRANSP:OPAQUE'],
      [at('DTSTART', '20270215T090000'), 'DURATION:P2D', at('RECURRENCE-ID', '20270215T090000'), 'TRANSP:OPAQUE'],
      [at('DTSTART', '20270222T123000'), 'DURATION:PT1H', at('RECURRENCE-ID', '20270222T090000'), 'TRANSP:OPAQUE'],
      [at('DTSTART', '20270301T123000'), 'DURATION:PT2H', at('RECURRENCE-ID', '20270301T090000'), 'TRANSP:OPAQUE'],
      [at('DTSTART', '20270309T000000'), 'DURATION:P3D', at('RECURRENCE-ID', '20270308T090000'), 'TRANSP:OPAQUE'],
    ]);
    assert.equal(data.match(/^TZID:.*$/gm)?.join(), `TZID:${SYDNEY}`);
    const [said] = updateCalendarEventContent(result, '');
    assert.ok(said.text.includes(' Every occurrence is now timed and shown as busy. The first start was 2027-01-18. The series\' length changed from 1 day to 1 hour. 3 edited occurrences keep their own length. '
      + '2 edited occurrences now start at midnight: the one of 2027-02-08 at 2027-02-09T00:00:00, the one of 2027-03-08 at 2027-03-09T00:00:00. '), said.text);
  });

  it('there and back gives each occurrence its clock again, on the series\' new length unless it had its own', async () => {
    const own = [timed('20270208', at('DTSTART', '20270208T123000'), 'DURATION:PT1H'), timed('20270215', at('DTSTART', '20270216T140000'), 'DURATION:PT3H')];
    const { data } = await changeAll(record([TIMED, ...own]), toDays);
    const { blocks } = await changeAll(data, { start: '2027-01-18T11:00:00' });
    assert.deepEqual(blocks.map(b => times(b).filter(l => !l.startsWith('TRANSP'))), [TIMED, ...own].map(times));
  });

  it('takes the length, the zone and the free/busy the call gives', async () => {
    const edited = dayOf('20270125', day('DTSTART', '20270125'), 'DURATION:P1D');
    const zoned = (clock: string) => `DTSTART;TZID=America/New_York:${clock}`;
    for (const fields of [{ start: '2027-01-18T08:00:00', timeZone: 'America/New_York' }, { start: '2027-01-18T08:00:00', end: '2027-01-18T09:00:00', timeZone: 'America/New_York' }]) {
      const { blocks } = await changeAll(record([DAYS, edited], []), { ...fields, transparency: 'free' });
      assert.ok(blocks[0].includes(zoned('20270118T080000')), blocks[0].join());
      assert.ok(blocks[0].includes('RRULE:FREQ=WEEKLY;UNTIL=20270302T045959Z'), 'the last second of 1 March in New York');
      assert.ok(blocks.every(b => b.includes('TRANSP:TRANSPARENT') && b.includes('DURATION:PT1H')));
    }
    const busy = [inserted(TIMED, 'TRANSP:OPAQUE'), timed('20270125', at('DTSTART', '20270125T110000'), 'DURATION:PT1H', 'TRANSP:TRANSPARENT')];
    const long = await changeAll(record(busy), { ...toDays, end: '2027-01-20', clearFields: ['transparency'] });
    assert.ok(long.blocks.every(b => b.includes('DURATION:P2D') && !b.some(l => l.startsWith('TRANSP'))));
    assert.equal(long.result.series?.switched?.byDefault, undefined);
    const offset = await changeAll(record([DAYS], []), { start: '2027-01-17T23:00:00Z' });
    assert.ok(offset.blocks[0].includes(at('DTSTART', '20270118T100000')), 'a time that names its own instant goes on the configured clock');
    const halfPast = await changeAll(record([DAYS], []), { start: '2027-01-18T09:00:00', end: '2027-01-18T10:30:00' });
    assert.ok(halfPast.blocks[0].includes('DURATION:PT1H30M'));
  });

  it('drops an old length with no meaning on the new kind, whatever form it is in', async () => {
    for (const end of ['DURATION:PT24H', at('DTEND', '20270119T110000'), 'DTEND;TZID=Asia/Tokyo:20270118T120000', day('DTEND', '20270119')]) {
      const { blocks, result } = await changeAll(record([swapped(TIMED, { DURATION: end })]), toDays);
      assert.deepEqual(times(blocks[0]).slice(0, 2), [day('DTSTART', '20270118'), 'DURATION:P1D']);
      assert.equal(result.series?.length?.after, '1 day');
    }
  });

  it('an occurrence in a third zone keeps the date and clock it has there, and one in UTC those a listing shows', async () => {
    // Noon on the ninth in Sydney.
    const { blocks, result } = await changeAll(record([
      TIMED, timed('20270208', 'DTSTART;TZID=America/New_York:20270208T200000', 'DURATION:PT1H'), timed('20270215', 'DTSTART:20270215T230000Z', 'DURATION:PT1H'),
      // The series' own moment, spelled in another zone, is no start of its own.
      timed('20270222', 'DTSTART:20270222T000000Z', 'DURATION:PT1H'),
    ]), toDays);
    assert.deepEqual(blocks.slice(1).map(b => b.find(l => l.startsWith('DTSTART'))), ['DTSTART:20270208T200000', 'DTSTART:20270216T100000', day('DTSTART', '20270222')]);
    assert.match(updateCalendarEventContent(result, '')[0].text, / 1 edited occurrence is now on another date than list_calendar_events showed: the one of 2027-02-08T11:00:00 at 2027-02-08\. /);
    // One that stays on the date it was shown on is not told.
    const { result: same } = await changeAll(record([TIMED, timed('20270208', 'DTSTART;TZID=Asia/Tokyo:20270209T100000', 'DURATION:PT1H')]), toDays);
    assert.doesNotMatch(updateCalendarEventContent(same, '')[0].text, /another date/);
  });

  describe('a series stored in UTC, whose dates are those a listing shows', () => {
    // 09:00 in Sydney from Tuesday 5 January 2027, the day before in UTC.
    const utc = (rule: string, ...more: string[]) => vevent('DTSTART:20270104T220000Z', 'DURATION:PT1H', `RRULE:${rule}`, 'SEQUENCE:3', ...more);
    const lines = (blocks: string[][]) => blocks.map(b => b.filter(l => /^(DTSTART|EXDATE|RECURRENCE-ID|RRULE)/.test(l)));

    it('is moved to another date by another date than the one shown, and only then', async () => {
      const daily = record([utc('FREQ=DAILY;UNTIL=20270114T220000Z', 'EXDATE:20270106T220000Z'), vevent('RECURRENCE-ID:20270108T220000Z', 'DTSTART:20270109T230000Z', 'DURATION:PT1H', 'SEQUENCE:3')], []);
      await refusesAll(daily, { start: '2027-01-04' }, /its first occurrence is on 2027-01-05, as list_calendar_events shows it \(get_calendar_event shows it in UTC\), and the start passed is another date\. To make the series all-day where it is, pass "2027-01-05" as start; to move every occurrence to another date too, pass moveSeriesTo: true as well/);
      const { blocks, result } = await changeAll(daily, { start: '2027-01-05' });
      assert.deepEqual(lines(blocks), [
        [day('DTSTART', '20270105'), 'RRULE:FREQ=DAILY;UNTIL=20270115T000000Z', day('EXDATE', '20270107')], [day('RECURRENCE-ID', '20270109'), 'DTSTART:20270110T100000']]);
      assert.equal(result.series?.move, undefined);
      assert.doesNotMatch(updateCalendarEventContent(result, '')[0].text, /another date|occurrences, not/);
      const moved = await changeAll(daily, { start: '2027-01-04', moveSeriesTo: true });
      assert.deepEqual(lines(moved.blocks)[0], [day('DTSTART', '20270104'), 'RRULE:FREQ=DAILY;UNTIL=20270115T000000Z', day('EXDATE', '20270106')]);
      assert.deepEqual(moved.result.series?.move, { from: '2027-01-05T09:00:00', more: { before: 11, after: 12, until: '2027-01-15' } });
    });

    it('shown on another date once the clocks change, keeps each deletion on the occurrence it is of', async () => {
      // 00:30 on Tuesday 2 March in Sydney, and 23:30 on Monday 12 April.
      const nightly = vevent('DTSTART:20270301T133000Z', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3', 'EXDATE:20270412T133000Z');
      const { blocks, result } = await changeAll(record([nightly], []), { start: '2027-03-02' });
      assert.deepEqual(lines(blocks), [[day('DTSTART', '20270302'), 'RRULE:FREQ=WEEKLY', day('EXDATE', '20270413')]]);
      assert.equal(result.series?.move, undefined);
    });

    const said = (result: UpdateCalendarEventResult) => updateCalendarEventContent(result, '')[0].text;
    const inUtc = (start: string, rule: string, ...more: string[]) => record([vevent(`DTSTART:${start}`, 'DURATION:PT1H', `RRULE:${rule}`, 'SEQUENCE:3', ...more)], []);
    const ruleOf = (blocks: string[][]) => blocks[0].find(l => l.startsWith('RRULE'));

    it('says which occurrences are then on another date than a listing gave, where the clocks change', async () => {
      // Midnight on Mondays from 22 March in Sydney, and 23:00 on Sundays from 4 April.
      const autumn = inUtc('20270321T130000Z', 'FREQ=WEEKLY;COUNT=5');
      const { blocks, result } = await changeAll(autumn, { start: '2027-03-22' });
      assert.equal(ruleOf(blocks), 'RRULE:FREQ=WEEKLY;COUNT=5');
      const listed = '3 occurrences are now on another date than list_calendar_events showed: the one of 2027-04-04 at 2027-04-05, the one of 2027-04-11 at 2027-04-12, the one of 2027-04-18 at 2027-04-19';
      assert.ok(said(result).includes(` ${listed}.`), said(result));
      const plan = await accepted(makeServer(autumn).client.planCalendarUpdate(UID, { series: true, start: '2027-03-22' }));
      assert.equal(describeMoveEffects(plan.series!).otherDates, listed);
      // One deleted is on none, and one with a start of its own is told among the edited ones.
      const own = vevent('RECURRENCE-ID:20270411T130000Z', 'DTSTART:20270413T010000Z', 'DURATION:PT1H', 'SEQUENCE:3');
      const { result: fewer } = await changeAll(record([vevent('DTSTART:20270321T130000Z', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=5', 'EXDATE:20270404T130000Z', 'SEQUENCE:3'), own], []), { start: '2027-03-22' });
      assert.ok(said(fewer).includes(' 1 occurrence is now on another date than list_calendar_events showed: the one of 2027-04-18 at 2027-04-19.'), said(fewer));
      // The list is bounded, and one with no end is not counted.
      const { result: long } = await changeAll(inUtc('20270321T130000Z', 'FREQ=DAILY;COUNT=60'), { start: '2027-03-22' });
      assert.match(said(long), / 46 occurrences are now on another date than list_calendar_events showed: the one of 2027-04-04 at 2027-04-05, .*the one of 2027-04-23 at 2027-04-24, …and 26 more\./);
      const { result: endless } = await changeAll(inUtc('20270321T130000Z', 'FREQ=DAILY'), { start: '2027-03-22' });
      assert.match(said(endless), / At least 20 occurrences are now on another date than list_calendar_events showed: the one of 2027-04-04 at 2027-04-05, .*the one of 2027-04-23 at 2027-04-24, …and later ones\./);
      const { result: moved } = await changeAll(autumn, { start: '2027-03-23', moveSeriesTo: true });
      assert.ok(said(moved).includes(' 3 occurrences moved by another number of days than the first: the one of 2027-04-04 at 2027-04-06, the one of 2027-04-11 at 2027-04-13, the one of 2027-04-18 at 2027-04-20.'), said(moved));
      const { result: same } = await changeAll(inUtc('20270321T010000Z', 'FREQ=WEEKLY;COUNT=5'), { start: '2027-03-21' });
      assert.doesNotMatch(said(same), /another/);
    });

    it('keeps its number of occurrences where the clocks put its last one on another date', async () => {
      for (const [start, rule, first, ends] of [
        ['20270304T133000Z', 'FREQ=WEEKLY;UNTIL=20270408T133000Z', '2027-03-05', '20270409'],
        ['20270930T133000Z', 'FREQ=DAILY;UNTIL=20271007T133000Z', '2027-09-30', '20271007'],
        // To the end of that day in Sydney, and partway through a later one.
        ['20270930T133000Z', 'FREQ=DAILY;UNTIL=20271008T125959Z', '2027-09-30', '20271007'],
        ['20270304T133000Z', 'FREQ=WEEKLY;UNTIL=20270412T050000Z', '2027-03-05', '20270409'],
      ]) {
        const { blocks, result } = await changeAll(inUtc(start, rule), { start: first });
        assert.equal(ruleOf(blocks), `RRULE:${rule.split(';')[0]};UNTIL=${ends}T000000Z`);
        assert.doesNotMatch(said(result), /occurrences, not/);
        assert.ok(result.series?.ruleEnd?.after === `${ends.slice(0, 4)}-${ends.slice(4, 6)}-${ends.slice(6)}`, 'the end is told');
      }
      // Moved as well, the end is where it would be without the move.
      const { blocks } = await changeAll(inUtc('20270304T133000Z', 'FREQ=WEEKLY;UNTIL=20270408T133000Z'), { start: '2027-03-04', moveSeriesTo: true });
      assert.equal(ruleOf(blocks), 'RRULE:FREQ=WEEKLY;UNTIL=20270409T000000Z');
      // With every one on the date a listing gave, an end partway through a later day is on that day.
      const { blocks: partway, result } = await changeAll(inUtc('20270104T220000Z', 'FREQ=DAILY;UNTIL=20270108T210000Z'), { start: '2027-01-05' });
      assert.equal(ruleOf(partway), 'RRULE:FREQ=DAILY;UNTIL=20270109T000000Z');
      assert.match(said(result), /The rule still ends on 2027-01-09, up to which it now gives 5 occurrences, not 4\./);
      // The occurrence on another date counts for the end where it is deleted.
      const { blocks: deleted } = await changeAll(inUtc('20270304T133000Z', 'FREQ=WEEKLY;UNTIL=20270408T133000Z', 'EXDATE:20270408T133000Z'), { start: '2027-03-05' });
      assert.equal(ruleOf(deleted), 'RRULE:FREQ=WEEKLY;UNTIL=20270409T000000Z');
    });

    it('does not say the rule still ends on a date its end was moved to', async () => {
      const thrice = inUtc('20270329T130000Z', 'FREQ=WEEKLY;BYDAY=MO,WE,FR;UNTIL=20270414T130000Z');
      const change = { start: '2027-04-01', moveSeriesTo: true };
      const { result } = await changeAll(thrice, change);
      assert.match(said(result), /The end of the repeat rule moved from 2027-04-14T23:00:00 to 2027-04-15\./);
      const fewer = 'The rule now ends on 2027-04-15, up to which it now gives 7 occurrences, not 8';
      assert.ok(said(result).includes(` ${fewer}.`), said(result));
      const plan = await accepted(makeServer(thrice).client.planCalendarUpdate(UID, { series: true, ...change }));
      assert.equal(describeMoveEffects(plan.series!).fewer, fewer);
    });

    const inZone = async <T>(zone: string, run: () => Promise<T>) => {
      setDefaultTimezone(zone);
      try { return await run(); } finally { setDefaultTimezone(SYDNEY); }
    };

    it('says there are later ones on another date only where there can be', async () => {
      // 23:30 on Sundays in Sao Paulo, and 00:30 on Mondays in the summers up to the last one its clocks changed in.
      const { result } = await inZone('America/Sao_Paulo', () => changeAll(inUtc('20181001T023000Z', 'FREQ=WEEKLY'), { start: '2018-09-30' }));
      assert.match(said(result), / 15 occurrences are now on another date than list_calendar_events showed: the one of 2018-11-05 at 2018-11-04, .*the one of 2019-02-11 at 2019-02-10\./);
      assert.doesNotMatch(said(result), /At least|later ones/);
      // With an end too far off to reach, the same clocks leave none later and Sydney's do.
      const { result: far } = await inZone('America/Sao_Paulo', () => changeAll(inUtc('20181001T023000Z', 'FREQ=DAILY;UNTIL=22000101T023000Z'), { start: '2018-09-30' }));
      assert.doesNotMatch(said(far), /At least|later ones/);
      const { result: on } = await changeAll(inUtc('20270321T130000Z', 'FREQ=DAILY;UNTIL=22000101T130000Z'), { start: '2027-03-22' });
      assert.match(said(on), / At least \d+ occurrences are now on another date .*, …and \d+ more, …and later ones\./);
      // A yearly one, whose date is before the change in some years only.
      const { result: yearly } = await changeAll(inUtc('20270403T133000Z', 'FREQ=YEARLY'), { start: '2027-04-04' });
      assert.match(said(yearly), / At least 20 occurrences are now on another date .*, …and later ones\./);
      // A year earlier there are 33 of them: deletions leave one more than are listed, then as many.
      for (const [deleted, atLeast] of [[12, true], [13, undefined]] as const) {
        const exclusions = Array.from({ length: deleted }, (_, i) => `EXDATE:${new Date(Date.UTC(2017, 9, 16 + 7 * i)).toISOString().slice(0, 10).replaceAll('-', '')}T023000Z`);
        const { result: some } = await inZone('America/Sao_Paulo', () => changeAll(inUtc('20171002T023000Z', 'FREQ=WEEKLY', ...exclusions), { start: '2017-10-01' }));
        const { count, atLeast: more, first } = some.series!.switched!.otherDates!;
        assert.deepEqual([count, more, first.length], [20, atLeast, 20]);
      }
    });

    it('lists the first 20 a moved rule gives, and none that it does not', async () => {
      const fridays = record([
        vevent('DTSTART:20270326T040000Z', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;BYDAY=FR,MO', 'SEQUENCE:3', 'EXDATE:20270426T040000Z', 'EXDATE:20270712T040000Z'),
      ], []);
      const { blocks, result } = await inZone('America/New_York', () => changeAll(fridays, { start: '2027-04-05', moveSeriesTo: true }));
      const { count, atLeast, first } = result.series!.switched!.otherDates!;
      assert.deepEqual([count, atLeast, first.length], [20, true, 20]);
      const days = ruleOf(blocks)!.match(/BYDAY=(.*)/)![1].split(',');
      for (const { start } of first) assert.ok(days.includes(['SU', 'MO', 'TU', 'WE', 'TH', 'FR', 'SA'][new Date(start).getUTCDay()]), `${start} is not on ${days.join()}`);
    });

    it('says the same where the series\' own rule is passed back, and only what a new rule gives', async () => {
      const weekly = inUtc('20270304T133000Z', 'FREQ=WEEKLY');
      const { result: alone } = await changeAll(weekly, { start: '2027-03-05' });
      const { blocks, result } = await changeAll(weekly, { start: '2027-03-05', recurrenceRule: { frequency: 'weekly' } });
      assert.equal(ruleOf(blocks), 'RRULE:FREQ=WEEKLY');
      assert.equal(alone.series!.switched!.otherDates!.count, 20);
      assert.deepEqual(result.series!.switched!.otherDates, alone.series!.switched!.otherDates);
      const other = async (rule: object) => (await changeAll(weekly, { start: '2027-03-05', recurrenceRule: rule })).result.series!.switched!.otherDates;
      assert.equal(await other({ frequency: 'weekly', count: 5 }), undefined);
      const one = { count: 1, first: [{ of: '2027-04-08', start: '2027-04-09' }] };
      assert.deepEqual(await other({ frequency: 'weekly', count: 6 }), one);
      // Counted in full where the new rule ends, though the old one did not.
      const { count, atLeast } = (await other({ frequency: 'weekly', count: 60 }))!;
      assert.deepEqual([count, atLeast], [29, undefined]);
      // Only the ones there were can be on another date, however long the new rule goes on.
      const six = inUtc('20270304T133000Z', 'FREQ=WEEKLY;COUNT=6');
      assert.deepEqual((await changeAll(six, { start: '2027-03-05', recurrenceRule: { frequency: 'weekly' } })).result.series!.switched!.otherDates, one);
      // The new rule is stepped to the limit before the old one ends.
      const { result: far } = await changeAll(inUtc('20270304T133000Z', 'FREQ=WEEKLY;UNTIL=24000101T000000Z'), { start: '2027-03-05', recurrenceRule: { frequency: 'daily' } });
      assert.match(said(far), / At least 2621 occurrences are now on another date /);
    });

    it('counts an edited occurrence that follows the series among those on another date, not one with its own start', async () => {
      const retitled = vevent('RECURRENCE-ID:20270404T130000Z', 'DTSTART:20270404T130000Z', 'DURATION:PT1H', 'SUMMARY:Review', 'SEQUENCE:3');
      const own = vevent('RECURRENCE-ID:20270411T130000Z', 'DTSTART:20270413T010000Z', 'DURATION:PT1H', 'SEQUENCE:3');
      const { result } = await changeAll(record([vevent('DTSTART:20270321T130000Z', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=5', 'SEQUENCE:3'), retitled, own], []), { start: '2027-03-22' });
      assert.deepEqual(result.series!.switched!.otherDates, { count: 2, first: [{ of: '2027-04-04', start: '2027-04-05' }, { of: '2027-04-18', start: '2027-04-19' }] });
    });

    it('at every hour of the day and on both sides of a daylight saving change, keeps its number and says every date that differs', async () => {
      const DAY = 86_400_000;
      const compact = (ms: number) => new Date(ms).toISOString().replace(/[-:]|\.\d{3}/g, '');
      const sydneyDate = new Intl.DateTimeFormat('en-CA', { timeZone: SYDNEY });
      for (const from of [Date.UTC(2027, 2, 31), Date.UTC(2027, 8, 30)]) {
        for (let hour = 0; hour < 24; hour++) {
          for (const [frequency, step] of [['DAILY', DAY], ['WEEKLY', 7 * DAY]] as const) {
            const starts = Array.from({ length: 7 }, (_, i) => from + hour * 3_600_000 + i * step);
            const listed = starts.map(ms => sydneyDate.format(ms));
            const { blocks, result } = await changeAll(inUtc(compact(starts[0]), `FREQ=${frequency};UNTIL=${compact(starts[6])}`), { start: listed[0] });
            const is = starts.map((_, i) => new Date(Date.parse(listed[0]) + i * step).toISOString().slice(0, 10));
            assert.equal(ruleOf(blocks), `RRULE:FREQ=${frequency};UNTIL=${is[6].replaceAll('-', '')}T000000Z`, compact(starts[0]));
            const wanted = listed.flatMap((of, i) => (of === is[i] ? [] : [{ of, start: is[i] }]));
            assert.deepEqual(result.series?.switched?.otherDates?.first ?? [], wanted);
          }
        }
      }
    });

    it('a deletion past the end after a move is told by the date a listing gave', async () => {
      const weekly = inUtc('20270104T220000Z', 'FREQ=WEEKLY;UNTIL=20270125T220000Z', 'EXDATE:20270125T220000Z');
      const { result } = await changeAll(weekly, { start: '2027-01-12', moveSeriesTo: true });
      assert.deepEqual(result.series?.move?.undeleted, ['2027-01-26T09:00:00']);
    });

    it('has the days of its rule go with it, and is refused where that cannot be done', async () => {
      const { blocks, result } = await changeAll(record([utc('FREQ=WEEKLY;BYDAY=MO,TH')], []), { start: '2027-01-05' });
      assert.deepEqual(lines(blocks), [[day('DTSTART', '20270105'), 'RRULE:FREQ=WEEKLY;BYDAY=TU,FR']]);
      assert.match(updateCalendarEventContent(result, '')[0].text, / The repeat rule changed from .*monday.* to .*tuesday.*\. /i);
      for (const rule of ['FREQ=MONTHLY;BYDAY=1MO', 'FREQ=WEEKLY;INTERVAL=2;BYDAY=MO,SU']) {
        await refusesAll(record([utc(rule)], []), { start: '2027-01-05' }, /its repeat rule goes by the dates in UTC, where the first occurrence is on 2027-01-04, not 2027-01-05 as list_calendar_events shows it, and this server cannot work out one rule for the dates listed\. Pass recurrenceRule too/);
      }
      const monthly = (start: string) => record([swapped(utc('FREQ=MONTHLY'), { DTSTART: `DTSTART:${start}T220000Z` })], []);
      assert.deepEqual(lines((await changeAll(monthly('20270104'), { start: '2027-01-05' })).blocks), [[day('DTSTART', '20270105'), 'RRULE:FREQ=MONTHLY']]);
      await refusesAll(monthly('20270128'), { start: '2027-01-29' }, /its repeat rule goes by the dates in UTC/);
      // The 28th is in every month and so is the 1st, but not of the same one.
      await refusesAll(monthly('20270228'), { start: '2027-03-01' }, /its repeat rule goes by the dates in UTC/);
      await changeAll(monthly('20270128'), { start: '2027-01-29', recurrenceRule: { frequency: 'monthly' } });
      // On the same date in both, nothing of the rule changes.
      assert.deepEqual(lines((await changeAll(record([swapped(utc('FREQ=MONTHLY;BYDAY=1MO'), { DTSTART: 'DTSTART:20270104T020000Z' })], []), { start: '2027-01-04' })).blocks), [[day('DTSTART', '20270104'), 'RRULE:FREQ=MONTHLY;BYDAY=1MO']]);
    });
  });

  it('with a move of the date, an occurrence with a start of its own stays on its date and the rest go by days', async () => {
    await refusesAll(record([TIMED]), { start: '2027-01-20' }, /its first occurrence starts at 2027-01-18T11:00:00, and the start passed is on another date on the clock of "Australia\/Sydney"\. .* pass moveSeriesTo: true as well/);
    await refusesAll(record([DAYS], []), { start: '2027-01-20T09:00:00' }, /its first occurrence starts at 2027-01-18, and the start passed is on another date on the clock of "Australia\/Sydney"\. /);
    const { blocks, result } = await changeAll(record([TIMED, timed('20270125', at('DTSTART', '20270125T110000'), 'DURATION:PT1H'), timed('20270208', at('DTSTART', '20270208T123000'), 'DURATION:PT1H')]),
      { start: '2027-01-20', moveSeriesTo: true });
    assert.deepEqual(blocks.map(b => times(b).filter(l => /^(DTSTART|EXDATE|RECURRENCE-ID|RRULE)/.test(l))), [
      [day('DTSTART', '20270120'), day('EXDATE', '20270203'), 'RRULE:FREQ=WEEKLY;UNTIL=20270301T000000Z'],
      [day('DTSTART', '20270127'), day('RECURRENCE-ID', '20270127')],
      ['DTSTART:20270208T123000', day('RECURRENCE-ID', '20270210')],
    ]);
    assert.deepEqual(result.series?.move, { from: '2027-01-18T11:00:00', fewer: { before: 7, after: 6, until: '2027-03-01' } });
  });

  it('tells a rule\'s end only where it was partway through its day, which can let one more occurrence in', async () => {
    const partway = record([swapped(TIMED, { RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270228T220000Z' })]);
    const { blocks, result } = await changeAll(partway, toDays);
    assert.ok(blocks[0].includes('RRULE:FREQ=WEEKLY;UNTIL=20270301T000000Z'));
    assert.deepEqual(result.series?.ruleEnd, { before: '2027-03-01T09:00:00', after: '2027-03-01' });
    const counted = 'The rule still ends on 2027-03-01, up to which it now gives 7 occurrences, not 6';
    assert.ok(updateCalendarEventContent(result, '')[0].text.includes(` ${counted}.`));
    const plan = await accepted(makeServer(partway).client.planCalendarUpdate(UID, { series: true, ...toDays }));
    assert.equal(describeMoveEffects(plan.series!).more, counted);
    assert.doesNotMatch(updateCalendarEventContent((await changeAll(record([TIMED]), toDays)).result, '')[0].text, /occurrences, not/);
    // A new time alone does the same to such an end.
    assert.ok(updateCalendarEventContent((await changeAll(partway, { start: '2027-01-18T12:00:00' })).result, '')[0].text.includes(` ${counted}.`));
    for (const until of ['20270301', '20270301T125959Z']) {
      const back = await changeAll(record([swapped(DAYS, { RRULE: `RRULE:FREQ=WEEKLY;UNTIL=${until}` })], []), toNine);
      assert.ok(back.blocks[0].includes('RRULE:FREQ=WEEKLY;UNTIL=20270301T125959Z'));
      assert.equal(back.result.series?.ruleEnd, undefined);
    }
  });

  describe('its reminders', () => {
    const follower = timed('20270125', at('DTSTART', '20270125T110000'), 'DURATION:PT1H', ...alarm('-PT40M'));
    const own = timed('20270208', at('DTSTART', '20270208T123000'), 'DURATION:PT1H', ...alarm('-PT5H', 'alarm-2'), ...alarm('-PT90S', 'alarm-3'));

    it('go back to the calendar\'s defaults on every block, and the ones replaced are told and returned', async () => {
      const { blocks, result } = await changeAll(record([TIMED, follower, own]), toDays);
      assert.deepEqual(blocks.map(reminding), Array(3).fill([DEFAULTS]));
      assert.ok(blocks.every(b => !b.includes('BEGIN:VALARM')));
      const [said, data] = updateCalendarEventContent(result, '');
      assert.match(said.text, / Every occurrence now has the calendar's default reminders for all-day events \(for timed events on 1 edited occurrence stored with a time\), in place of: pop-up 40 minutes before; pop-up 5 hours before; pop-up reminder this server cannot write \(-PT90S\)\.$/);
      assert.deepEqual(JSON.parse(data.text), { removedReminders: [alarm('-PT40M'), alarm('-PT5H', 'alarm-2'), alarm('-PT90S', 'alarm-3')].map(a => a.join('\r\n')) });
    });

    it('where there were none, or only the defaults, none is called replaced', async () => {
      const marked = inserted(swapped(DAYS, {}), ...alarm('-PT8H', 'alarm-9', 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE'));
      for (const series of [DAYS.filter(l => l !== DEFAULTS), marked]) {
        const { blocks, result } = await changeAll(record([series], []), toNine);
        assert.deepEqual(reminding(blocks[0]), [DEFAULTS]);
        const content = updateCalendarEventContent(result, '');
        assert.equal(content.length, 1);
        assert.match(content[0].text, / Every occurrence now has the calendar's default reminders for timed events\.$/);
      }
    });

    it('passed, replace every block\'s with no flag, counted from the clock a block is stored at', async () => {
      const { blocks, result } = await changeAll(record([TIMED, own]), { ...toDays, reminders: [{ daysBefore: 1, at: '18:00' }] });
      assert.deepEqual(blocks.map(reminding), [[OWN_FLAG, 'TRIGGER;RELATED=START:-PT6H'], [OWN_FLAG, 'TRIGGER;RELATED=START:-PT18H30M']].map(l => l));
      const [said, data] = updateCalendarEventContent(result, '');
      assert.match(said.text, / The reminders replaced were: pop-up 40 minutes before; pop-up 5 hours before; pop-up reminder this server cannot write \(-PT90S\)\.$/);
      assert.equal(JSON.parse(data.text).removedReminders.length, 3);
      const none = await changeAll(record([inserted(DAYS, ...alarm('-PT8H', 'alarm-9', 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE'))], []), { ...toNine, reminders: [] });
      assert.deepEqual(reminding(none.blocks[0]), [OWN_FLAG]);
      assert.match(updateCalendarEventContent(none.result, '')[0].text, / The series no longer follows its calendar's default reminders/);
    });

    it('passed in the old kind\'s form, or as one this server cannot write, are refused', async () => {
      await refusesAll(record([TIMED]), { ...toDays, reminders: [{ amount: 1, unit: 'hours' }] }, /reminders\[0\] gives amount and unit, and this event is all-day/);
      await refusesAll(record([TIMED, own]), { ...toDays, reminders: [{ unsupported: true, trigger: '-PT90S', action: 'display' }] },
        /^reminders\[0\] is marked unsupported, and a series that changes between all-day and timed keeps none of the reminders it had\. Leave it out\. Nothing was changed\.$/);
    });

    it('a stored copy to which the server added the default reminders is the change', async () => {
      const { client } = makeServer(record([TIMED, own]), undefined, (land, sent) => {
        land(sent!.replaceAll('END:VEVENT', [...alarm('-PT8H', 'alarm-9', 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE'), 'END:VEVENT'].join('\r\n')));
        return { status: 204 };
      });
      assert.equal((await accepted(client.updateCalendarEvent(UID, { series: true, ...toDays }))).unconfirmed, undefined);
      const without = makeServer(record([TIMED, own]), undefined, (land, sent) => { land(sent!.replace(DEFAULTS, OWN_FLAG)); return { status: 204 }; });
      assert.match((await accepted(without.client.updateCalendarEvent(UID, { series: true, ...toDays }))).unconfirmed?.failure ?? '', /^Not confirmed/);
    });
  });

  it('is refused where an occurrence is of the other kind already, which the web app cannot make', async () => {
    const mixed = record([TIMED, timed('20270208', day('DTSTART', '20270208'), 'DURATION:P1D')]);
    await refusesAll(mixed, toDays, /the edited occurrence of 2027-02-08T11:00:00 is all-day, and this server does not make a series all-day that has such an occurrence\. Make this change in Fastmail\. Nothing was changed\.$/);
    const other = record([DAYS, dayOf('20270208', at('DTSTART', '20270208T100000'), 'DURATION:PT1H')]);
    await refusesAll(other, toNine, /the edited occurrence of 2027-02-08 is timed, and this server does not make a series timed that has such an occurrence\. /);
    // What a read shows of either, passed back, is no switch.
    for (const [stored, same] of [[mixed, { start: '2027-01-18T11:00:00', end: '2027-01-18T12:00:00' }], [other, { start: '2027-01-18', end: '2027-01-19' }]] as const) {
      assert.deepEqual((await accepted(makeServer(stored).client.updateCalendarEvent(UID, { series: true, ...same }))).unchanged, { of: 'series' });
    }
  });

  it('is refused where an edited occurrence\'s own times cannot be read or put in the new form', async () => {
    const start = at('DTSTART', '20270208T123000');
    await refusesAll(record([TIMED, timed('20270208', start, day('DTEND', '20270209'))]), toDays, /An edited occurrence of this event .*Change that occurrence first, passing both start and end/);
    await refusesAll(record([TIMED, timed('20270208', start, 'DTEND;TZID=Asia/Tokyo:20270208T140000')]), toDays, /An edited occurrence of this event .*zone/);
    await refusesAll(record([TIMED, timed('20270208', start, 'DURATION:soon')]), toDays, /the stored length of the edited occurrence of 2027-02-08T11:00:00 cannot be read\. Change that occurrence first, passing both start and end\./);
  });

  it('an edited occurrence with only a length of its own, stored at midnight with no zone, goes back to midnight in the zone', async () => {
    const { blocks, result } = await changeAll(record([DAYS, dayOf('20270215', 'DTSTART:20270215T000000', 'DURATION:PT2H', MARK)], []), toNine);
    assert.deepEqual(times(blocks[1]), [at('DTSTART', '20270215T000000'), 'DURATION:PT2H', at('RECURRENCE-ID', '20270215T090000'), 'TRANSP:OPAQUE']);
    assert.deepEqual(result.series?.switched?.midnight, [{ of: '2027-02-15', start: '2027-02-15T00:00:00' }]);
    // The other way it has the date it is on, and no time to tell.
    const night = await changeAll(record([TIMED, timed('20270215', at('DTSTART', '20270216T000000'), 'DURATION:PT1H')]), toDays);
    assert.equal(night.result.series?.switched?.midnight, undefined);
  });

  it('the ones that now start at midnight are told on the clock the series is given', async () => {
    const { result } = await changeAll(record([DAYS, dayOf('20270125', day('DTSTART', '20270127'), 'DURATION:P1D')], []), { start: '2027-01-18T08:00:00', timeZone: 'America/New_York' });
    assert.ok(updateCalendarEventContent(result, '')[0].text.includes(' 1 edited occurrence now starts at midnight in time zone "America/New_York": the one of 2027-01-25 at 2027-01-27T00:00:00. '), updateCalendarEventContent(result, '')[0].text);
  });

  describe('and every other change of its times, on a damaged record', () => {
    // Daily at 09:00 in Sydney from 5 January 2027.
    const daily = vevent(at('DTSTART', '20270105T090000'), 'DURATION:PT1H', 'RRULE:FREQ=DAILY;COUNT=9', 'SEQUENCE:3');
    const allDay = vevent(day('DTSTART', '20270105'), 'DURATION:P1D', 'RRULE:FREQ=DAILY;COUNT=9', 'SEQUENCE:3');
    const inUtc = vevent('DTSTART:20270104T220000Z', 'DURATION:PT1H', 'RRULE:FREQ=DAILY;UNTIL=20270112T220000Z', 'SEQUENCE:3');
    const NAME = /a deleted or edited occurrence of it is stored in a form that cannot be moved with the series/;
    const changes = [{ start: '2027-01-05' }, { start: '2027-01-05T10:00:00' }, { start: '2027-01-06T09:00:00', moveSeriesTo: true }, { start: '2027-01-06', moveSeriesTo: true }, { start: '2027-02-06T09:00:00', moveSeriesTo: true },
      { start: '2027-01-03T09:00:00', moveSeriesTo: true }, { start: '2027-01-03', moveSeriesTo: true }];
    const ruleChange = { recurrenceRule: { frequency: 'weekly' } };

    it('is refused where an edited occurrence is named by two dates or an unreadable one', async () => {
      for (const named of [at('RECURRENCE-ID', '20270107T090000,20270108T090000'), at('RECURRENCE-ID', 'soon'), 'RECURRENCE-ID:']) {
        for (const change of changes) await refusesAll(record([daily, vevent(named, at('DTSTART', '20270108T090000'), 'SEQUENCE:3')]), change, NAME);
      }
    });

    it('is refused, back as well as on, where a deleted occurrence is past the last year its date can be written in', async () => {
      for (const start of ['2027-01-06T09:00:00', '2027-01-03T09:00:00']) {
        const { client, puts } = makeServer(record([inserted(daily, 'EXDATE:99991231T235959Z')]));
        const outcome = await client.updateCalendarEvent(UID, { series: true, moveSeriesTo: true, start }).then(() => 'accepted', (err: Error) => err.message);
        assert.match(outcome, NAME, start);
        assert.equal(puts.length, 0);
      }
    });

    it('is refused, or made, but never fails on what is stored', async () => {
      const values = ['', ':', ':soon', ':20270107', ':20270107T090000', ':20270106T220000Z', ':20271332T996199Z', ':00000000T000000', ':99991231T235959Z', ';VALUE=DATE:', ';VALUE=DATE:20270107', ';VALUE=DATE:20270107T000000', ';VALUE=DATE:99991231',
        `;TZID=${SYDNEY}:20270107T090000`, `;TZID=${SYDNEY}:20270107T090000,20270108T090000`, `;TZID=${SYDNEY}:20270107`, ';TZID=America/New_York:99991231T235959', `;TZID=${SYDNEY}:00010101T000000`, ';TZID=Nowhere/Land:20270107T090000', ';TZID=:20270107T090000', ';TZID=AUS Eastern Standard Time:20270107T090000'];
      const lengths = ['DURATION:soon', 'DURATION:-P1D', 'DURATION:P99999999999D', 'DTEND:soon', 'DTEND;VALUE=DATE:20270108', 'DTEND:99991231T235959Z', 'SUMMARY:No length'];
      const rules = ['', 'FREQ=NEVER', 'FREQ=DAILY;UNTIL=soon', 'FREQ=DAILY;UNTIL=99991231T235959Z', 'FREQ=DAILY;UNTIL=00000000', 'FREQ=DAILY;UNTIL=20270107T090000', 'FREQ=DAILY;COUNT=99999999999', 'FREQ=WEEKLY;BYDAY=XX', 'FREQ=YEARLY;INTERVAL=9999'];
      let refused = 0;
      for (const series of [daily, allDay, inUtc]) {
        const edited = (name: string, start: string, length = 'DURATION:PT1H') => vevent(`RECURRENCE-ID${name}`, `DTSTART${start}`, length, 'SEQUENCE:3');
        const good = series === allDay ? ';VALUE=DATE:20270107' : series === daily ? `;TZID=${SYDNEY}:20270107T090000` : ':20270106T220000Z';
        const records = [
          ...values.flatMap(value => [[swapped(series, { DTSTART: `DTSTART${value}` })], [inserted(series, `EXDATE${value}`)], [series, edited(value, good)], [series, edited(good, value)]]),
          ...lengths.flatMap(length => [[swapped(series, { DURATION: length })], [series, edited(good, good, length)]]),
          ...rules.map(rule => [swapped(series, { RRULE: `RRULE:${rule}` })]),
        ];
        for (const blocks of records) {
          for (const change of [...changes, ruleChange, { end: '2027-01-05T11:00:00' }]) {
            const { client } = makeServer(record(blocks));
            await client.updateCalendarEvent(UID, { series: true, ...change }).catch((err: unknown) => {
              refused += 1;
              assert.ok(err instanceof InvalidInputError, `${(err as Error).stack}\n${JSON.stringify(change)}\n${blocks.flat().join('\n')}`);
            });
          }
        }
      }
      assert.ok(refused > 500, `${refused} refused`);
    });
  });

  describe('a floating series', () => {
    const floating = (start: string, rule: string, ...more: string[]) => vevent(`DTSTART:${start}`, 'DURATION:PT1H', `RRULE:${rule}`, 'SUMMARY:Stocktake', 'TRANSP:OPAQUE', 'SEQUENCE:3', ...more);
    const edited = (named: string, start: string, length: string, ...more: string[]) => vevent(`RECURRENCE-ID:${named}T110000`, start, length, 'TRANSP:OPAQUE', 'SEQUENCE:3', ...more);

    it('is made all-day as the web app makes it, on its own dates', async () => {
      const lastMonday = floating('20120625T090000', 'FREQ=MONTHLY;BYDAY=-1MO', DEFAULTS, ...alarm('-PT10M', 'alarm-9', 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE'));
      const { blocks, result } = await changeAll(record([lastMonday], []), { start: '2012-06-25' });
      assert.deepEqual(times(blocks[0]), [day('DTSTART', '20120625'), 'DURATION:P1D', 'RRULE:FREQ=MONTHLY;BYDAY=-1MO', 'TRANSP:TRANSPARENT']);
      assert.deepEqual(reminding(blocks[0]), [DEFAULTS]);
      assert.ok(blocks[0].includes('SEQUENCE:4'));
      const said = updateCalendarEventContent(result, '')[0].text;
      assert.ok(said.includes(' Every occurrence is now all-day and shown as free. The first start was 2012-06-25T09:00:00. The series\' length changed from 1 hour to 1 day. '), said);
      assert.doesNotMatch(said, /time zone|another date|in place of/);
    });

    it('has its deleted and edited occurrences go with it as a zoned series does', async () => {
      const series = floating('20270118T110000', 'FREQ=WEEKLY;UNTIL=20270301T235959Z', 'EXDATE:20270201T110000', ...alarm('-PT40M'));
      const { blocks, result } = await changeAll(record([
        series,
        edited('20270125', 'DTSTART:20270125T110000', 'DURATION:PT1H', 'SUMMARY:Own title'),
        edited('20270208', 'DTSTART:20270209T123000', 'DURATION:PT1H', ...alarm('-PT5H', 'alarm-2')),
        edited('20270215', 'DTSTART:20270215T110000', 'DURATION:PT2H'),
        edited('20270222', 'DTSTART;TZID=America/New_York:20270222T200000', 'DURATION:PT1H'),
      ]), toDays);
      assert.deepEqual(blocks.map(times), [
        [day('DTSTART', '20270118'), 'DURATION:P1D', day('EXDATE', '20270201'), 'RRULE:FREQ=WEEKLY;UNTIL=20270301T000000Z', 'TRANSP:TRANSPARENT'],
        [day('DTSTART', '20270125'), 'DURATION:P1D', day('RECURRENCE-ID', '20270125'), 'TRANSP:TRANSPARENT'],
        ['DTSTART:20270209T123000', 'DURATION:P1D', day('RECURRENCE-ID', '20270208'), MARK, 'TRANSP:TRANSPARENT'],
        ['DTSTART:20270215T000000', 'DURATION:PT2H', day('RECURRENCE-ID', '20270215'), MARK, 'TRANSP:TRANSPARENT'],
        ['DTSTART:20270222T200000', 'DURATION:P1D', day('RECURRENCE-ID', '20270222'), MARK, 'TRANSP:TRANSPARENT'],
      ]);
      assert.deepEqual(blocks.map(reminding), Array(5).fill([DEFAULTS]));
      assert.deepEqual(result.series?.length, { before: '1 hour', after: '1 day', keepOwn: 1 });
      assert.equal(result.series?.ruleEnd, undefined);
      // The one in New York was listed on the next day, on the configured clock.
      assert.deepEqual(result.series?.switched?.redated, [{ of: '2027-02-22T11:00:00', start: '2027-02-22' }]);
      assert.match(updateCalendarEventContent(result, '')[0].text, / in place of: pop-up 40 minutes before; pop-up 5 hours before\./);
    });

    it('puts no occurrence on a neighbouring day, whatever the configured zone and its clocks do', async () => {
      const late = record([floating('20270331T233000', 'FREQ=DAILY;COUNT=9', 'EXDATE:20270404T233000')], []);
      for (const zone of [SYDNEY, 'America/Los_Angeles', 'Pacific/Kiritimati']) {
        setDefaultTimezone(zone);
        try {
          const { blocks, result } = await changeAll(late, { start: '2027-03-31' });
          assert.deepEqual(times(blocks[0]), [day('DTSTART', '20270331'), 'DURATION:P1D', day('EXDATE', '20270404'), 'RRULE:FREQ=DAILY;COUNT=9', 'TRANSP:TRANSPARENT'], zone);
          assert.equal(result.series?.switched?.otherDates, undefined);
        } finally { setDefaultTimezone(SYDNEY); }
      }
    });

    it('goes to another date only with moveSeriesTo, and its refusal names no time zone', async () => {
      const weekly = record([floating('20270118T110000', 'FREQ=WEEKLY;BYDAY=MO', 'EXDATE:20270201T110000')], []);
      await refusesAll(weekly, { start: '2027-01-20' }, /its first occurrence starts at 2027-01-18T11:00:00, and the start passed is on another date\. start and end are/);
      const { blocks, result } = await changeAll(weekly, { start: '2027-01-20', moveSeriesTo: true });
      assert.deepEqual(times(blocks[0]), [day('DTSTART', '20270120'), 'DURATION:P1D', day('EXDATE', '20270203'), 'RRULE:FREQ=WEEKLY;BYDAY=MO,WE', 'TRANSP:TRANSPARENT']);
      assert.equal(result.series?.move?.from, '2027-01-18T11:00:00');
    });
  });

  it('is refused by the end alone, and values passed back are no switch', async () => {
    await refusesAll(record([TIMED]), { end: '2027-01-19' }, /it is timed and the end passed is a date alone\. To make every occurrence all-day, pass start as well\. Nothing/);
    await refusesAll(record([DAYS], []), { end: '2027-01-18T10:00:00' }, /it is all-day and the end passed is a time\. To make every occurrence timed, pass start as well\. Nothing/);
    await refusesAll(record([TIMED]), { ...toDays, end: '2027-01-18T12:00:00' }, /all-day/);
    const floating = record([vevent('DTSTART:20270118T110000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3')], []);
    await refusesAll(floating, { end: '2027-01-19' }, /it is timed and the end passed is a date alone\. To make every occurrence all-day, pass start as well\. Nothing/);
    const same = { start: '2027-01-18T11:00:00', end: '2027-01-18T12:00:00' };
    assert.deepEqual((await accepted(makeServer(floating).client.updateCalendarEvent(UID, { series: true, ...same }))).unchanged, { of: 'series' });
  });

  it('is refused where an exclusion is not at the series\' time of day, which as a date would delete an occurrence', async () => {
    const stray = record([swapped(TIMED, { EXDATE: at('EXDATE', '20270201T150000') })]);
    await refusesAll(stray, toDays, /a deleted or edited occurrence of it is stored in a form that cannot be moved with the series/);
  });

  it('says where two occurrences then share a start, a clock with no zone being that clock in UTC, and is refused where that cannot be checked', async () => {
    const midnight = timed('20270208', at('DTSTART', '20270215T000000'), 'DURATION:PT1H');
    assert.equal((await changeAll(record([TIMED, midnight]), toDays)).result.series?.sharedStarts, 1);
    assert.equal((await changeAll(record([TIMED, timed('20270208', at('DTSTART', '20270215T001000'), 'DURATION:PT1H')]), toDays)).result.series?.sharedStarts, undefined);
    const sundays = swapped(TIMED, { RRULE: 'RRULE:FREQ=WEEKLY;WKST=SU' });
    await refusesAll(record([sundays, midnight]), toDays, /its repeat rule is not one this server can step through/);
    await changeAll(record([sundays]), toDays);
  });

  it('is planned for the approval prompt with its new length, free/busy, reminders and every edited occurrence\'s new start', async () => {
    const own = timed('20270208', at('DTSTART', '20270208T123000'), 'DURATION:PT1H');
    const { client, puts } = makeServer(record([TIMED, own]));
    const plan = await accepted(client.planCalendarUpdate(UID, { series: true, ...toDays }));
    assert.equal(puts.length, 0);
    assert.deepEqual(plan.series, {
      firstStart: { before: '2027-01-18T11:00:00', after: '2027-01-18' }, length: { before: '1 hour', after: '1 day' },
      switched: { to: 'all-day', from: '2027-01-18T11:00:00', transparency: 'free', byDefault: true, edited: [{ of: '2027-02-08T11:00:00', start: '2027-02-08' }] },
    });
    assert.deepEqual(plan.reminders, { added: [], removed: [{ amount: 40, unit: 'minutes', when: 'before', action: 'display' }], defaultsFor: 'all-day', keptTimed: 1 });
  });

  it('from midnight, which leaves the clock as it was, still changes every name and the rule\'s end, and still refuses a rule with times of its own', async () => {
    const midnight = swapped(TIMED, { DTSTART: at('DTSTART', '20270118T000000'), EXDATE: at('EXDATE', '20270201T000000') });
    const { blocks } = await changeAll(record([midnight, vevent(at('RECURRENCE-ID', '20270208T000000'), at('DTSTART', '20270208T000000'), 'DURATION:PT1H', 'SEQUENCE:3')]), toDays);
    assert.deepEqual(blocks.map(times), [
      [day('DTSTART', '20270118'), 'DURATION:P1D', day('EXDATE', '20270201'), 'RRULE:FREQ=WEEKLY;UNTIL=20270301T000000Z', 'TRANSP:TRANSPARENT'],
      [day('DTSTART', '20270208'), 'DURATION:P1D', day('RECURRENCE-ID', '20270208'), 'TRANSP:TRANSPARENT'],
    ]);
    await refusesAll(record([swapped(midnight, { RRULE: 'RRULE:FREQ=WEEKLY;BYHOUR=0,9' })]), toDays, /times of day/);
  });

  it('beside a new title, changes the title only where it was the series\' own', async () => {
    const { blocks } = await changeAll(record([TIMED, timed('20270125', at('DTSTART', '20270125T110000'), 'DURATION:PT1H', 'SUMMARY:Own'), timed('20270208', at('DTSTART', '20270208T110000'), 'DURATION:PT1H', 'SUMMARY:Stocktake')]), { ...toDays, title });
    assert.deepEqual(blocks.map(b => b.find(l => l.startsWith('SUMMARY'))), ['SUMMARY:New', 'SUMMARY:Own', 'SUMMARY:New']);
  });
});

describe('update_calendar_event series: a move that is refused', () => {
  const start = '2027-01-07T11:00:00';

  it('another date without moveSeriesTo, naming the first start', async () => {
    await refusesAll(EDITED, { start: '2027-02-04T11:00:00' }, /its first occurrence starts at 2027-01-07T09:00:00, and the start passed is on another date on the clock of the series' zone, "Australia\/Sydney"\. [\s\S]*pass moveSeriesTo: true as well[\s\S]*Nothing was changed\.$/);
    await refusesAll(EDITED, { start: '2027-02-04T11:00:00', moveSeriesTo: 'false' }, /pass moveSeriesTo: true/);
    await refusesAll(EDITED, { end: '2027-02-04T11:00:00' }, /the end passed is on another date than that occurrence's own end on the clock of the series' zone, "Australia\/Sydney"\. [\s\S]*pass start with it/);
    const overnight = record([swapped(SERIES, { DTSTART: at('DTSTART', '20270107T220000'), DURATION: 'DURATION:PT4H', EXDATE: undefined })]);
    await refusesAll(overnight, { end: '2027-01-07T23:00:00' }, /the end passed is on another date/);
    await changeAll(overnight, { end: '2027-01-08T03:00:00' });
  });

  it('the date is the one in the series\' own zone', async () => {
    // 23:30 on 6 January in New York is 15:30 on 7 January in Sydney.
    const newYork = vevent('DTSTART;TZID=America/New_York:20270106T233000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
    await refusesAll(record([newYork]), { start: '2027-01-07T16:30:00' }, /starts at 2027-01-07T15:30:00, and the start passed is on another date on the clock of the series' zone, "America\/New_York"/);
    assert.equal((await changeAll(record([newYork]), { start: '2027-01-07T16:30:00', moveSeriesTo: true })).blocks[0][3], 'DTSTART;TZID=America/New_York:20270107T003000');
  });

  it('a date move on a rule whose days cannot be moved, unless a new rule comes with it', async () => {
    const move = { start: '2027-01-08T09:00:00', moveSeriesTo: true };
    const outside = /its first occurrence starts at 2027-01-07T09:00:00, and its repeat rule is not one this server can step through, so its days cannot be moved with the start\. Pass recurrenceRule too, with the whole rule the series is to have from the new start\. Nothing was changed\.$/;
    // The last weekday of the month, weeks from Sunday, a start its own rule leaves out, and rules no menu makes.
    for (const rule of ['FREQ=MONTHLY;BYDAY=MO,TU,WE,TH,FR;BYSETPOS=-1', 'FREQ=WEEKLY;WKST=SU', 'FREQ=WEEKLY;BYDAY=MO', 'FREQ=HOURLY', 'FREQ=NEVER']) {
      const stored = record([swapped(SERIES, { RRULE: `RRULE:${rule}`, EXDATE: undefined })]);
      await refusesAll(stored, move, outside);
      const { blocks } = await changeAll(stored, { ...move, recurrenceRule: { frequency: 'weekly' } });
      assert.ok(blocks[0].includes('RRULE:FREQ=WEEKLY'), blocks[0].join('\n'));
    }
    await refusesAll(EDITED, { ...move, recurrenceRule: { frequency: 'weekly', byDay: ['thursday'] } }, /^recurrenceRule\.byDay must include the weekday of the start, a friday/);
  });

  it('moveSeriesTo or series that is not true or false, by its name', async () => {
    await refusesAll(EDITED, { start, moveSeriesTo: 'perhaps' }, /moveSeriesTo/);
    await refuses(EDITED, { title, series: 'perhaps' }, /^series /);
  });

  it('moveSeriesTo without series and a start', async () => {
    const alone = /^moveSeriesTo changes nothing by itself/;
    await refusesAll(EDITED, { title, moveSeriesTo: true }, alone);
    await refuses(EDITED, { start, moveSeriesTo: true }, alone);
    await refuses(EDITED, { start, moveSeriesTo: true, occurrence: '2027-01-28T09:00:00' }, alone);
  });

  it('a start this server cannot place', async () => {
    const unknown = record([SERIES.map(l => l.replace(SYDNEY, 'Nowhere/Land'))], []);
    await refusesAll(unknown, { start }, /time zone "Nowhere\/Land", which this server cannot resolve/);
    assert.ok((await changeAll(unknown, { title })).blocks[0].includes('SUMMARY:New'), 'a title needs no zone');
    await refusesAll(record([swapped(SERIES, { DTSTART: at('DTSTART', 'soon') })]), { start }, /its start cannot be read\./);
    await refusesAll(record([SERIES, swapped(FOLLOWER, { DURATION: at('DTEND', 'soon') })]), { start }, /the stored end of the edited occurrence of 2027-01-28T09:00:00 cannot be read\. Change that occurrence first, passing both start and end\./);
  });

  it('an exclusion or a name that cannot be moved with it, rather than leaving a deleted occurrence to come back', async () => {
    const cannot = /a deleted or edited occurrence of it is stored in a form that cannot be moved with the series\. Nothing was changed\.$/;
    for (const line of ['EXDATE;VALUE=DATE:20270121', 'EXDATE:20270121T090000', 'EXDATE;TZID=Nowhere/Land:20270121T090000', at('EXDATE', '20270121T090000,soon')]) {
      await refusesAll(record([swapped(SERIES, { EXDATE: line })]), { start }, cannot);
      await changeAll(record([swapped(SERIES, { EXDATE: line })]), { title });
    }
    await refusesAll(record([SERIES, swapped(OWN, { RECURRENCE: 'RECURRENCE-ID;VALUE=DATE:20270211' })]), { start }, cannot);
  });

  it('a rule that sets its own times of day', async () => {
    const own = /its repeat rule sets times of day of its own, or cannot be read/;
    for (const rule of ['FREQ=DAILY;BYHOUR=9,15', 'FREQ=DAILY;BYMINUTE=0,30', 'FREQ=DAILY;BYSECOND=0', 'FREQ=HOURLY;INTERVAL=5', 'FREQ=DAILY;X-ODD=1']) {
      const series = record([swapped(SERIES, { RRULE: `RRULE:${rule}` })]);
      await refusesAll(series, { start }, own);
      await changeAll(series, { end: '2027-01-07T10:30:00' });
    }
  });

  describe('two occurrences left on one start', () => {
    /** The occurrence of 11 February, edited to start at `clock`. */
    const ownAt = (clock: string) => swapped(OWN, { DTSTART: at('DTSTART', clock) });
    /** How many starts the result says are shared after the change. */
    const shared = async (stored: string, fields: Parameters<typeof changeAll>[1]) => (await changeAll(stored, fields)).result.series?.sharedStarts;

    it('are told: an edited one and one of the rule, whichever date it is on', async () => {
      const stored = record([SERIES, ownAt('20270218T110000')]);
      const { result } = await changeAll(stored, { start });
      assert.equal(result.series?.sharedStarts, 1);
      assert.match(updateCalendarEventContent(result, '')[0].text, / 1 start now has more than one occurrence\./);
      assert.equal((await accepted(makeServer(stored).client.planCalendarUpdate(UID, { series: true, start }))).series?.sharedStarts, 1);
      assert.equal(await shared(record([SERIES, ownAt('20270107T110000')]), { start }), 1);
      const date = { start: '2027-01-08T09:00:00', moveSeriesTo: true };
      assert.equal(await shared(record([SERIES, ownAt('20270219T090000')]), date), 1);
      const other = vevent(at('RECURRENCE-ID', '20270304T090000'), at('DTSTART', '20270225T110000'), 'DURATION:PT1H', 'SEQUENCE:3');
      const two = await changeAll(record([SERIES, ownAt('20270218T110000'), other]), { start });
      assert.equal(two.result.series?.sharedStarts, 2);
      assert.match(updateCalendarEventContent(two.result, '')[0].text, / 2 starts now have more than one occurrence\./);
      // Another time, another date, and the date the edited one itself then stands for.
      for (const clock of ['20270218T110100', '20270219T110000', '20270211T110000']) assert.equal(await shared(record([SERIES, ownAt(clock)]), { start }), undefined);
      assert.equal(await shared(stored, { title }), undefined);
      assert.equal(await shared(stored, { start: '2027-01-07T09:00:00', title }), undefined);
    });

    describe('where one is on floating time and the other is not', () => {
      const daily = (start: string, ...lines: string[]) => vevent(start, 'DURATION:PT1H', 'RRULE:FREQ=DAILY', 'SEQUENCE:3', ...lines);
      const zoned = daily(at('DTSTART', '20270107T130000'));
      const own = (name: string, start: string) => vevent(name, start, 'DURATION:PT1H', 'SEQUENCE:3');
      const from12 = (start: string) => own(at('RECURRENCE-ID', '20270112T130000'), start);
      const to = (clock: string) => ({ start: `2027-01-07T${clock}:00` });

      it('are not told of one that goes with the series, by the moment it had', async () => {
        assert.equal(await shared(record([zoned, from12('DTSTART:20270112T130000')]), to('00:00')), undefined);
      });

      it('are not told where only the moments are one', async () => {
        // Listed at 14:00 and 01:00: 14:00 UTC is 01:00 the next day in Sydney.
        assert.equal(await shared(record([zoned, from12('DTSTART:20270112T140000')]), to('01:00')), undefined);
        const zonedOne = own(at('RECURRENCE-ID', '20270115T130000'), at('DTSTART', '20270113T013000'));
        assert.equal(await shared(record([zoned, from12('DTSTART:20270112T143000'), zonedOne]), to('15:00')), undefined, 'two edited ones');
      });

      it('are told where a listing shows one clock, in a series with a zone', async () => {
        assert.equal(await shared(record([zoned, from12('DTSTART:20270114T150000')]), to('15:00')), 1);
        const zonedOne = own(at('RECURRENCE-ID', '20270115T130000'), at('DTSTART', '20270116T100000'));
        assert.equal(await shared(record([zoned, from12('DTSTART:20270116T100000'), zonedOne]), to('15:00')), 1, 'two edited ones');
        // Three on one start are one start.
        const third = own(at('RECURRENCE-ID', '20270117T130000'), at('DTSTART', '20270114T150000'));
        assert.equal(await shared(record([zoned, from12('DTSTART:20270114T150000'), third]), to('15:00')), 1);
      });

      it('are told where a listing shows one clock, in a series with none', async () => {
        // 20:00 in Tokyo is 22:00 in Sydney.
        const inTokyo = own('RECURRENCE-ID:20270112T130000', 'DTSTART;TZID=Asia/Tokyo:20270114T200000');
        assert.equal(await shared(record([daily('DTSTART:20270107T130000'), inTokyo]), to('22:00')), 1);
      });

      it('are told in an all-day series, whose dates start at midnight', async () => {
        const days = daily('DTSTART;VALUE=DATE:20270107');
        const midnight = own('RECURRENCE-ID;VALUE=DATE:20270112', 'DTSTART:20270115T000000');
        assert.equal(await shared(record([swapped(days, { DURATION: 'DURATION:P1D' }), midnight]), { start: '2027-01-08', moveSeriesTo: true }), 1);
      });

      it('are not told of one that is deleted, edited away or at a clock the rule gives no occurrence', async () => {
        const deleted = daily(at('DTSTART', '20270107T130000'), at('EXDATE', '20270114T130000'));
        const away = own(at('RECURRENCE-ID', '20270114T130000'), at('DTSTART', '20270114T170000'));
        const there = from12('DTSTART:20270114T150000');
        assert.equal(await shared(record([deleted, there]), to('15:00')), undefined);
        assert.equal(await shared(record([zoned, there, away]), to('15:00')), undefined);
        assert.equal(await shared(record([zoned, there]), to('15:30')), undefined);
      });

      it('are told at a clock that comes twice in the configured zone, and not at one it skips', async () => {
        // The clocks go back at 3:00 on 4 April 2027 and forward at 2:00 on 3 October.
        const ends = (date: string) => own(at('RECURRENCE-ID', '20270112T130000'), `DTSTART:${date}T023000`);
        assert.equal(await shared(record([zoned, ends('20270404')]), to('02:30')), 1);
        const utc = vevent('DTSTART:20270107T130000Z', 'DURATION:PT1H', 'RRULE:FREQ=DAILY', 'SEQUENCE:3');
        // 16:30 UTC on 3 April is the second 2:30 in Sydney.
        const second = own('RECURRENCE-ID:20270112T130000Z', 'DTSTART:20270404T023000');
        assert.equal(await shared(record([utc, second], []), { start: '2027-01-07T16:30:00Z' }), 1);
        assert.equal(await shared(record([zoned, ends('20271003')]), to('02:30')), undefined);
      });
    });

    it('unless the other one is deleted, edited to another start or past the end of the rule', async () => {
      assert.equal(await shared(record([SERIES, ownAt('20270121T110000')]), { start }), undefined);
      const vacates = swapped(FOLLOWER, { DTSTART: at('DTSTART', '20270129T080000') });
      assert.equal(await shared(record([SERIES, vacates, ownAt('20270128T110000')]), { start }), undefined);
      const ended = swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270212T125959Z' });
      assert.equal(await shared(record([ended, ownAt('20270218T110000')]), { start }), undefined);
      assert.equal(await shared(record([ended, ownAt('20270204T110000')]), { start }), 1);
    });

    it('one where another, stored after it, was moved from is stored after that other, so that the server lists it', async () => {
      const vacates = swapped(FOLLOWER, { DTSTART: at('DTSTART', '20270130T080000') });
      const names = (blocks: string[][]) => blocks.slice(1).map(b => b.find(l => l.startsWith('RECURRENCE-ID'))!.slice(-15));
      const { blocks, result } = await changeAll(record([SERIES, ownAt('20270128T110000'), vacates]), { start });
      assert.deepEqual(names(blocks), ['20270128T110000', '20270211T110000']);
      assert.equal(result.series?.sharedStarts, undefined);
      const date = { start: '2027-01-08T09:00:00', moveSeriesTo: true };
      assert.deepEqual(names((await changeAll(record([SERIES, ownAt('20270129T090000'), vacates]), date)).blocks), ['20270129T090000', '20270212T090000']);
      // As they were where neither is there.
      assert.deepEqual(names((await changeAll(record([SERIES, ownAt('20270128T113000'), vacates]), { start })).blocks), ['20270211T110000', '20270128T110000']);
    });

    it('is refused where two edited ones would take each other\'s starts, one of which the server would not list', async () => {
      const to = (named: string, clock: string) => vevent(at('RECURRENCE-ID', `${named}T090000`), at('DTSTART', clock), 'DURATION:PT1H', 'SEQUENCE:3');
      const crossed = record([SERIES, to('20270128', '20270211T110000'), to('20270211', '20270128T110000')]);
      await refusesAll(crossed, { start }, /the edited occurrence of 2027-(01-28|02-11)T09:00:00, which starts at 2027-(02-11|01-28)T11:00:00, and another would then have taken each other's starts, and the calendar server would not list both\. Give that occurrence another start first, with occurrence in place of series\. Nothing was changed\.$/);
      await changeAll(crossed, { start: '2027-01-07T12:00:00' });
      // Crossed already, they part under a new time and stay as they are under a new title.
      const now = record([SERIES, to('20270128', '20270211T090000'), to('20270211', '20270128T090000')]);
      for (const fields of [{ title }, { start }]) await changeAll(now, fields);
    });

    it('is refused so only where no order of them lists all, and stored in one that does, wherever three start and however they are stored', async () => {
      const four = ['20270114', '20270121', '20270128', '20270204'];
      const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
      // Each stands for the date before the one it is on after the move.
      const dayBefore = (value: string) => String(Number(value) - 1);
      const weekly = vevent(day('DTSTART', '20270106'), 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
      const leftEmpty = (edits: string[][]) => {
        const held = new Map<string, boolean>();
        for (const [name, own] of edits) {
          if (name !== own) held.set(name, false);
          held.set(own, true);
        }
        return edits.some(([, own]) => !held.get(own));
      };
      const orders = <T>(list: T[]): T[][] => (list.length < 2 ? [list] : list.flatMap((first, i) => orders(list.filter((_, n) => n !== i)).map(rest => [first, ...rest])));
      const wrong: string[] = [];
      const counts = { stored: 0, refused: 0 };
      // Which three of the four are edited makes no difference to where they are listed.
      for (const starts of four.flatMap(a => four.flatMap(b => four.map(c => [a, b, c])))) {
        const edits = starts.map((own, i) => [four[i], own]);
        const hasOrder = orders(edits).some(order => !leftEmpty(order));
        for (const order of orders(edits)) {
          const { client, puts } = makeServer(record([weekly, ...order.map(([name, own]) => vevent(day('RECURRENCE-ID', dayBefore(name)), day('DTSTART', own), 'DURATION:P1D', 'SEQUENCE:3'))], []));
          const refusal = await client.updateCalendarEvent(UID, { series: true, start: '2027-01-07', moveSeriesTo: true }).then(() => undefined, (err: Error) => err.message);
          counts[refusal === undefined ? 'stored' : 'refused'] += 1;
          const written = puts.length ? eventBlocks(puts[0].calendarObject.data as string).slice(1).map(b => ['RECURRENCE-ID', 'DTSTART'].map(name => b.find(l => l.startsWith(name))!.slice(-8))) : [];
          if ((refusal === undefined) !== hasOrder || (refusal !== undefined && !/taken each other's starts/.test(refusal)) || leftEmpty(written)) wrong.push(`${order.join(' ')}: ${refusal ?? written.join(' ')}`);
        }
      }
      assert.deepEqual(wrong, []);
      assert.ok(counts.stored > 250 && counts.refused > 20, JSON.stringify(counts));
      const timed = [['20270128', '20270211'], ['20270204', '20270211'], ['20270211', '20270128']].map(([name, own]) => vevent(at('RECURRENCE-ID', `${name}T090000`), at('DTSTART', `${own}T130000`), 'DURATION:PT1H', 'SEQUENCE:3'));
      await changeAll(record([SERIES, ...timed]), { start: '2027-01-07T13:00:00' });
    });

    it('under a new rule with the times as they were', async () => {
      const weekly = vevent(at('DTSTART', '20270105T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
      const own = (clock: string) => vevent(at('RECURRENCE-ID', '20270112T090000'), at('DTSTART', clock), 'DURATION:PT1H', 'SEQUENCE:3');
      const daily = { recurrenceRule: { frequency: 'daily', count: 20 } };
      assert.equal(await shared(record([weekly, own('20270115T090000')]), daily), 1);
      assert.equal(await shared(record([weekly, own('20270115T100000')]), daily), undefined);
      await refusesAll(record([weekly, own('25270115T093000')]), { recurrenceRule: { frequency: 'daily' } }, /so whether the new rule would leave it and another occurrence on one start cannot be checked\. Give it another start in Fastmail first\. Nothing was changed\.$/);
      // The rule it has, passed back, changes nothing, though the two share a start.
      assert.equal(await shared(record([weekly, own('20270119T090000')]), { title, recurrenceRule: { frequency: 'weekly', interval: 1 } }), undefined);
    });

    it('that they had already, but for two edited copies of one occurrence, which are refused', async () => {
      const weekly = vevent(at('DTSTART', '20270121T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
      const to = (named: string, clock: string) => vevent(at('RECURRENCE-ID', `${named}T090000`), at('DTSTART', clock), 'DURATION:PT1H', 'SEQUENCE:3');
      const pair = record([weekly, to('20270204', '20270206T150000'), to('20270211', '20270206T150000')]);
      assert.equal(await shared(pair, { start: '2027-01-21T11:00:00' }), 1);
      assert.equal(await shared(pair, { recurrenceRule: { frequency: 'monthly' } }), 1);
      // One of the two is where the series puts it, as a day at midnight UTC.
      const elevens = vevent(at('DTSTART', '20270121T110000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
      const onDay = (named: string) => vevent(at('RECURRENCE-ID', `${named}T110000`), 'DTSTART;VALUE=DATE:20270204', 'DURATION:P1D', 'SEQUENCE:3');
      assert.equal(await shared(record([elevens, onDay('20270204'), onDay('20270211')]), { start: '2027-01-21T12:00:00' }), 1);
      const twice = [weekly, to('20270204', '20270204T090000'), to('20270204', '20270204T090000')];
      const copies = /the edited occurrence of 2027-02-04T09:00:00, which starts at 2027-02-04T09:00:00, is stored in two edited copies, and the calendar server would not show both\. Give it another start in Fastmail first\. Nothing was changed\.$/;
      for (const stored of [record(twice), record([...twice, to('20270211', '20270212T100000')]), record([...twice, to('20270211', '20270218T090000')])]) {
        await refusesAll(stored, { start: '2027-01-21T11:00:00' }, copies);
        await refusesAll(stored, { recurrenceRule: { frequency: 'monthly' } }, copies);
        await changeAll(stored, { title });
      }
      // A move that parts the two is made.
      assert.equal(await shared(record([weekly, to('20270204', '20270211T090000')]), { start: '2027-01-21T11:00:00' }), undefined);
    });

    it('a day and a time, the day being at midnight UTC', async () => {
      const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
      const allDay = vevent(day('DTSTART', '20270105'), 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;COUNT=5', 'SEQUENCE:3');
      const timed = (clock: string) => vevent(day('RECURRENCE-ID', '20270112'), at('DTSTART', clock), 'DURATION:PT1H', 'SEQUENCE:3');
      const next = { start: '2027-01-06', end: '2027-01-07', moveSeriesTo: true };
      assert.equal(await shared(record([allDay, timed('20270120T110000')]), next), 1);
      assert.equal(await shared(record([allDay, timed('20270120T100000')]), next), undefined);

      const daily = vevent(at('DTSTART', '20270105T090000'), 'DURATION:PT30M', 'RRULE:FREQ=DAILY;COUNT=8', 'SEQUENCE:3');
      const onDay = vevent(at('RECURRENCE-ID', '20270107T090000'), day('DTSTART', '20270109'), 'DURATION:P1D', 'SEQUENCE:3');
      assert.equal(await shared(record([daily, onDay]), { start: '2027-01-05T11:00:00', end: '2027-01-05T11:30:00' }), 1);
      assert.equal(await shared(record([daily, onDay]), { start: '2027-01-05T12:00:00', end: '2027-01-05T12:30:00' }), undefined);

      const floating = vevent('DTSTART:20270105T090000', 'DURATION:PT1H', 'RRULE:FREQ=DAILY', 'SEQUENCE:3');
      const floatDay = vevent('RECURRENCE-ID:20270107T090000', day('DTSTART', '20270109'), 'DURATION:P1D', 'SEQUENCE:3');
      assert.equal(await shared(record([floating, floatDay], []), { start: '2027-01-05T00:00:00' }), 1);
      assert.equal(await shared(record([floating, floatDay], []), { start: '2027-01-05T11:00:00' }), undefined);
    });

    it('two edited ones, the one that moves with the series included', async () => {
      assert.equal(await shared(record([SERIES, FOLLOWER, ownAt('20270128T110000')]), { start }), 1);
    });

    it('on an all-day and a floating series too', async () => {
      const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
      const allDay = vevent(day('DTSTART', '20270117'), 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
      const onDay = (value: string) => vevent(day('RECURRENCE-ID', '20270124'), day('DTSTART', value), 'DURATION:P1D', 'SEQUENCE:3');
      const move = { start: '2027-01-18', moveSeriesTo: true };
      assert.equal(await shared(record([allDay, onDay('20270201')], []), move), 1);
      assert.equal(await shared(record([allDay, onDay('20270202')], []), move), undefined);
      const floating = vevent('DTSTART:20270107T090000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
      const floats = (clock: string) => vevent('RECURRENCE-ID:20270114T090000', `DTSTART:${clock}`, 'DURATION:PT1H', 'SEQUENCE:3');
      assert.equal(await shared(record([floating, floats('20270121T110000')], []), { start }), 1);
      assert.equal(await shared(record([floating, floats('20270121T100000')], []), { start }), undefined);
    });

    it('is not checked, and so refused, where the rule or a start cannot be read for it', async () => {
      const cannot = /its repeat rule is not one this server can step through, and the edited occurrence of 2027-02-11T09:00:00 has a start of its own, so whether the move would leave it and another occurrence on one start cannot be checked\. Pass recurrenceRule too, with the whole rule the series is to have\. Nothing was changed\.$/;
      const sundays = swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;WKST=SU' });
      await refusesAll(record([sundays, FOLLOWER, OWN]), { start }, cannot);
      await changeAll(record([sundays, FOLLOWER]), { start });
      await changeAll(record([sundays, OWN]), { title });
      await changeAll(record([sundays, OWN]), { start, recurrenceRule: { frequency: 'weekly' } });
      const unplaced = /the start of the edited occurrence of 2027-02-11T09:00:00 cannot be placed among the series' occurrences, so whether the move would leave it and another occurrence on one start cannot be checked\. Give it another start in Fastmail first\. Nothing was changed\.$/;
      await refusesAll(record([SERIES, swapped(OWN, { DTSTART: 'DTSTART;TZID=Nowhere/Land:20270211T093000' })]), { start }, unplaced);
      // Past the most dates this server steps a daily rule through.
      await refusesAll(record([swapped(SERIES, { RRULE: 'RRULE:FREQ=DAILY' }), ownAt('22270211T093000')]), { start }, unplaced);
    });
  });

  it('times create refuses for a series', async () => {
    // 3 October 2027: Sydney skips 02:00 to 03:00. 4 April 2027: it has them twice.
    const spring = record([swapped(SERIES, { DTSTART: at('DTSTART', '20271003T090000'), EXDATE: undefined })]);
    await refusesAll(spring, { start: '2027-10-03T01:00:00', end: '2027-10-03T02:30:00' }, /^A repeating event cannot end at "2027-10-03T02:30:00": daylight saving skips/);
    const autumn = record([swapped(SERIES, { DTSTART: at('DTSTART', '20270404T090000'), EXDATE: undefined })]);
    await refusesAll(autumn, { start: '2027-04-04T02:30:00+10:00' }, /^A repeating event cannot start in the hour that repeats/);
  });
});

describe('update_calendar_event series: the repeat rule', () => {
  it('a new rule keeps the exclusions and edited occurrences as stored', async () => {
    const { blocks, data } = await changeAll(EDITED, { recurrenceRule: { frequency: 'weekly', interval: 2 } });
    assert.deepEqual(sorted(blocks), sorted([changed(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;INTERVAL=2' }), renumbered(FOLLOWER), renumbered(OWN)]));
    assert.equal(definitionOf(data), definitionOf(EDITED));
  });

  it('the rule a read shows, passed back, is no new rule, however it is stored', async () => {
    const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
    const tuesdays = (rule: string) => vevent(at('DTSTART', '20270105T090000'), 'DURATION:PT1H', `RRULE:${rule}`, 'SUMMARY:Planning', 'SEQUENCE:3');
    const allDay = vevent(day('DTSTART', '20270107'), 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;UNTIL=20270318T115959Z', 'SUMMARY:Planning', 'SEQUENCE:3');
    const onTuesday = (start: string) => vevent(at('RECURRENCE-ID', '20270112T090000'), start, 'DURATION:PT1H', 'SEQUENCE:3');
    const shared = onTuesday(at('DTSTART', '20270119T090000'));
    const cases: Array<[string[][], CalendarRecurrenceRule]> = [
      [[tuesdays('FREQ=WEEKLY;BYDAY=TU'), shared], { frequency: 'weekly', byDay: ['tuesday'] }],
      [[tuesdays('FREQ=WEEKLY;BYDAY=TU'), shared], { frequency: 'weekly', interval: 1 }],
      [[tuesdays('FREQ=WEEKLY;BYDAY=TU;UNTIL=20270302T080000Z'), shared], { frequency: 'weekly', byDay: ['tuesday'], until: '2027-03-02T19:00:00' }],
      [[tuesdays('FREQ=WEEKLY;BYDAY=TU'), onTuesday('DTSTART;TZID=AUS Eastern Standard Time:20270114T090000')], { frequency: 'weekly', byDay: ['tuesday'] }],
      [[allDay], { frequency: 'weekly', until: '2027-03-18' }],
      [[tuesdays('FREQ=DAILY;BYHOUR=9,15')], { frequency: 'daily', byHour: [9, 15] }],
    ];
    for (const [blocks, rule] of cases) {
      const stored = record(blocks);
      const shown = (await accepted(makeServer(stored).client.getCalendarEventById(UID))).event.recurrenceRule;
      if (rule.interval === undefined) assert.deepEqual(shown, rule);
      const { client, puts } = makeServer(stored);
      assert.deepEqual((await accepted(client.updateCalendarEvent(UID, { series: true, recurrenceRule: rule }))).unchanged, { of: 'series' }, JSON.stringify(rule));
      assert.equal(puts.length, 0);
      const titled = await changeAll(stored, { title, recurrenceRule: rule });
      assert.deepEqual(titled.blocks[0].filter(line => line.startsWith('RRULE')), blocks[0].filter(line => line.startsWith('RRULE')));
      assert.ok(titled.blocks[0].includes('SUMMARY:New'));
    }
    // An end that takes in the rest of its day is another rule.
    const longer = await changeAll(record([tuesdays('FREQ=WEEKLY;BYDAY=TU;UNTIL=20270302T080000Z')]), { recurrenceRule: { frequency: 'weekly', until: '2027-03-02' } });
    assert.ok(longer.blocks[0].includes('RRULE:FREQ=WEEKLY;UNTIL=20270302T125959Z'));
  });

  it('in a zone this server cannot resolve is kept or taken off, whatever form its end has, and a move names the zone', async () => {
    for (const zone of ['AUS Eastern Standard Time', 'Made/Up']) {
      for (const ending of ['COUNT=9', 'UNTIL=20270302T120000Z', 'UNTIL=20270302T120000', 'UNTIL=20270302']) {
        const rule = `RRULE:FREQ=DAILY;${ending}`;
        const stored = record([vevent(`DTSTART;TZID=${zone}:20270222T010000`, 'DURATION:PT1H', rule, 'SUMMARY:Planning', 'SEQUENCE:3', ...ALARM)], []);
        const shown = (await accepted(makeServer(stored).client.getCalendarEventById(UID))).event.recurrenceRule!;
        for (const fields of [{ title }, { reminders: [], replaceReminders: true }, { title, recurrenceRule: shown }]) {
          const { blocks } = await changeAll(stored, fields);
          assert.ok(blocks[0].includes(rule), `${zone} ${ending}`);
          await accepted(makeServer(stored).client.planCalendarUpdate(UID, { series: true, ...fields }));
        }
        const { client, puts } = makeServer(stored);
        assert.deepEqual((await accepted(client.updateCalendarEvent(UID, { series: true, recurrenceRule: shown }))).unchanged, { of: 'series' });
        assert.equal(puts.length, 0);
        const { blocks } = await changeAll(stored, { clearFields: ['recurrenceRule'] });
        assert.ok(!blocks[0].some(line => line.startsWith('RRULE')));
        const cannot = new RegExp(`its times are in time zone "${zone}", which this server cannot resolve\\. Nothing was changed\\.$`);
        const both = { start: '2027-02-22T05:00:00', end: '2027-02-22T06:00:00' };
        for (const fields of [{ start: both.start }, { start: '2027-02-24T01:00:00', moveSeriesTo: true }, { ...both, timeZone: 'Asia/Tokyo' }]) await refusesAll(stored, fields, cannot);
      }
    }
  });

  it('is in the plan only where it is a new one, so that the prompt describes no rule the call leaves alone', async () => {
    const planned = async (rule: string, recurrenceRule: CalendarRecurrenceRule) => {
      const stored = record([vevent(at('DTSTART', '20270121T090000'), 'DURATION:PT1H', `RRULE:${rule}`, 'SUMMARY:Planning', 'SEQUENCE:3')]);
      return (await accepted(makeServer(stored).client.planCalendarUpdate(UID, { series: true, title, recurrenceRule }))).repeats;
    };
    assert.equal(await planned('FREQ=DAILY;BYHOUR=9,15', { frequency: 'daily', byHour: [9, 15] }), undefined);
    assert.equal(await planned('FREQ=MONTHLY;BYDAY=TH;BYSETPOS=3', { frequency: 'monthly', byDay: ['thursday'], bySetPosition: [3] }), undefined);
    assert.equal(await planned('FREQ=MONTHLY;BYMONTHDAY=21,25', { frequency: 'monthly', byMonthDay: [21, 25] }), undefined);
    assert.equal(await planned('FREQ=YEARLY;BYMONTH=1,7', { frequency: 'yearly', byMonth: ['january', 'july'] }), undefined);
    assert.equal(await planned('FREQ=WEEKLY;BYDAY=TH', { frequency: 'weekly' }), undefined);
    assert.equal((await planned('FREQ=DAILY;BYHOUR=9,15', { frequency: 'daily' }))?.rule.frequency, 'daily');
  });

  it('a stored end with no Z is on the series\' own clock when a passed one is compared with it', async () => {
    const NEW_YORK = 'America/New_York';
    for (const [configured, zone, otherZ, otherOffset, ownZ] of [
      [SYDNEY, NEW_YORK, '2027-03-02T01:00:00Z', '2027-03-02T12:00:00+11:00', '2027-03-02T17:00:00Z'],
      [NEW_YORK, SYDNEY, '2027-03-02T17:00:00Z', '2027-03-02T12:00:00-05:00', '2027-03-02T01:00:00Z'],
    ]) {
      setDefaultTimezone(configured);
      try {
        const stored = record([vevent(`DTSTART;TZID=${zone}:20270225T090000`, 'DURATION:PT1H', 'RRULE:FREQ=DAILY;UNTIL=20270302T120000', 'SUMMARY:Planning', 'SEQUENCE:3')], []);
        for (const until of [otherZ, otherOffset]) {
          const { blocks } = await changeAll(stored, { recurrenceRule: { frequency: 'daily', until } });
          assert.ok(blocks[0].includes(`RRULE:FREQ=DAILY;UNTIL=${otherZ.replace(/[-:]/g, '')}`), `${zone} ${until}: ${blocks[0].join('\n')}`);
        }
        // The value a read shows, alone or beside a part spelled out, and the moment it is.
        const { event } = await accepted(makeServer(stored).client.getCalendarEventById(UID));
        assert.deepEqual(event.recurrenceRule, { frequency: 'daily', until: '2027-03-02T12:00:00' });
        for (const rule of [event.recurrenceRule!, { ...event.recurrenceRule!, interval: 1 }, { frequency: 'daily', until: ownZ }]) {
          const { client, puts } = makeServer(stored);
          assert.deepEqual((await accepted(client.updateCalendarEvent(UID, { series: true, recurrenceRule: rule }))).unchanged, { of: 'series' }, `${zone} ${rule.until}`);
          assert.equal(puts.length, 0);
        }
      } finally {
        setDefaultTimezone(SYDNEY);
      }
    }
  });

  it('a passed end with the digits of a stored one is a new end where it is another moment', async () => {
    const NEW_YORK = 'America/New_York';
    const weekly = (start: string, end: string) => record([vevent(start, 'DURATION:PT1H', `RRULE:FREQ=WEEKLY;UNTIL=${end}`, 'SUMMARY:Planning', 'SEQUENCE:3')], []);
    const newYork = `DTSTART;TZID=${NEW_YORK}:20270121T090000`;
    const asked = (until: string) => ({ recurrenceRule: { frequency: 'weekly', until } });
    for (const configured of [SYDNEY, NEW_YORK]) {
      setDefaultTimezone(configured);
      try {
        const stored = weekly(newYork, '20270318T093000');
        const { blocks } = await changeAll(stored, asked('2027-03-18T09:30:00Z'));
        assert.ok(blocks[0].includes('RRULE:FREQ=WEEKLY;UNTIL=20270318T093000Z'), blocks[0].join('\n'));
        const plan = await accepted(makeServer(stored).client.planCalendarUpdate(UID, { series: true, ...asked('2027-03-18T09:30:00Z') }));
        assert.equal(plan.unchanged, undefined);
        assert.deepEqual([plan.repeats?.rule.until, plan.repeats?.untilZone], ['2027-03-18T05:30:00', NEW_YORK]);
      } finally {
        setDefaultTimezone(SYDNEY);
      }
    }
    // The same moment, and either form of a floating series' end, is the end it has.
    for (const [stored, until] of [
      [weekly(newYork, '20270318T093000'), '2027-03-18T13:30:00Z'],
      [weekly(newYork, '20270318T133000Z'), '2027-03-18T13:30:00Z'],

      [weekly('DTSTART:20270121T090000', '20270318T093000Z'), '2027-03-18T09:30:00'],
    ]) {
      const plan = await accepted(makeServer(stored).client.planCalendarUpdate(UID, { series: true, ...asked(until) }));
      assert.deepEqual([plan.unchanged, plan.repeats], [{ of: 'series' }, undefined], `${until} ${stored}`);
    }
  });

  it('a write is confirmed where the server stores the new end in another form of the same moment', async () => {
    const newYork = ['DTSTART;TZID=America/New_York:20270121T090000', '2027-03-18T13:30:00Z'];
    const floating = ['DTSTART:20270121T090000', '2027-03-18T13:30:00'];
    for (const [[start, until], to, confirmed] of [
      [newYork, 'UNTIL=20270318T093000', true],
      [newYork, 'UNTIL=20270318T133000', false],
      [floating, 'UNTIL=20270318T133000', true],
      [floating, 'UNTIL=20270318T133000Z', true],
      [floating, 'UNTIL=20270318T093000', false],
    ] as const) {
      const stored = record([vevent(start, 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3')], []);
      const { client } = makeServer(stored, undefined, (land, sent) => {
        assert.match(sent!, /UNTIL=20270318T133000Z?\r/);
        land(sent!.replace(/UNTIL=20270318T133000Z?/, to));
        return { status: 204 };
      });
      const result = await accepted(client.updateCalendarEvent(UID, { series: true, recurrenceRule: { frequency: 'weekly', until } }));
      assert.equal(result.unconfirmed === undefined, confirmed, `${start} ${to}`);
    }
  });

  it('is checked and written against the start this call leaves, whose own end-of-day form it takes', async () => {
    const { blocks } = await changeAll(record([SERIES]), { start: '2027-01-08T09:00:00', moveSeriesTo: true, recurrenceRule: '{"frequency":"weekly","count":5}' });
    assert.ok(blocks[0].includes('RRULE:FREQ=WEEKLY;COUNT=5'));
    const ended = await changeAll(record([SERIES]), { recurrenceRule: { frequency: 'weekly', until: '2027-02-28' }, start: '2027-01-07T11:00:00' });
    assert.ok(ended.blocks[0].includes('RRULE:FREQ=WEEKLY;UNTIL=20270228T125959Z'));
    await refusesAll(EDITED, { recurrenceRule: { frequency: 'weekly', byDay: ['friday'] } }, /recurrenceRule\.byDay must include the weekday of the start/);
    await refusesAll(EDITED, { recurrenceRule: { frequency: 'yearly', count: 200 } }, /runs for more than 36600 days/);
  });

  it('a bounded definition is made again to reach the new rule\'s last occurrence', async () => {
    const { data } = await changeAll(record([swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;COUNT=4' })], BOUNDED), { recurrenceRule: { frequency: 'weekly', count: 10 } });
    assert.match(definitionOf(data), /^TZUNTIL:20270310T230000Z\r$/m);
  });

  it('taken off, leaves one event at the first start and returns the record', async () => {
    const { blocks, data, result } = await changeAll(EDITED, { clearFields: ['recurrenceRule'] });
    assert.deepEqual(sorted(blocks), sorted([changed(SERIES, { RRULE: undefined, EXDATE: undefined })]));
    assert.match(definitionOf(data), /^TZUNTIL:20270106T230000Z\r$/m);
    assert.deepEqual(result.stoppedRepeating, { start: '2027-01-07T09:00:00', dropped: { exclusions: 1, edited: 2 }, previousICalendar: `${EDITED}\r\n` });
    const content = updateCalendarEventContent(result, ' NOTE');
    assert.equal(content[0].text, `Calendar event updated. Event ID: "${UID}". One event is left, starting 2027-01-07T09:00:00. Dropped with the repeat rule: 2 edited occurrences and 1 exclusion for deleted occurrences. NOTE`);
    const unread = await changeAll(record([swapped(SERIES, { DTSTART: at('DTSTART', '20271307T090000') })]), { clearFields: ['recurrenceRule'] });
    assert.match(updateCalendarEventContent(unread.result, '')[0].text, / One event is left, with a start that cannot be read\. Dropped with the repeat rule: /);
    assert.deepEqual(JSON.parse(content[1].text), { previousICalendar: `${EDITED}\r\n` });
    const twice = swapped(SERIES, { EXDATE: at('EXDATE', '20270121T090000,20270304T090000') });
    const counts = await changeAll(record([inserted(twice, 'EXDATE:20270120T220000Z')]), { clearFields: ['recurrenceRule'] });
    assert.deepEqual(counts.result.stoppedRepeating?.dropped, { exclusions: 2, edited: 0 }, 'one occurrence excluded twice is one');
    const bare = await changeAll(record([swapped(SERIES, { EXDATE: undefined })]), { clearFields: ['recurrenceRule'], title });
    assert.ok(bare.blocks[0].includes('SUMMARY:New'));
    assert.match(updateCalendarEventContent(bare.result, '')[0].text, /Dropped with the repeat rule: no edited or deleted occurrences\.$/);
  });

  it('taken off leaves the series\' own first occurrence, though it was deleted or edited, and says so', async () => {
    const clearFields = ['recurrenceRule'];
    const left = sorted([changed(SERIES, { RRULE: undefined, EXDATE: undefined })]);
    const first = at('RECURRENCE-ID', '20270107T090000');
    const cases: Array<[string[][], 'deleted' | 'edited' | 'unknown' | undefined, RegExp]> = [
      [[swapped(SERIES, { EXDATE: 'EXDATE:20270121T220000Z,20270106T220000Z' })], 'deleted', / It is the series' original first occurrence, which had been deleted on its own\.$/],
      [[SERIES, swapped(OWN, { RECURRENCE: first, DTSTART: at('DTSTART', '20270107T140000') })], 'edited', / It is the series' original first occurrence, not the edited one that stood in its place\.$/],
      [[swapped(SERIES, { EXDATE: 'EXDATE;TZID=Nowhere/Land:20270121T090000' })], 'unknown', / An exclusion or edited occurrence was stored in a form that cannot be read, so whether the first occurrence had been deleted or edited is not known\.$/],
      [[SERIES, swapped(OWN, { RECURRENCE: 'RECURRENCE-ID;TZID=Nowhere/Land:20270211T090000' })], 'unknown', / is not known\.$/],
      [[swapped(SERIES, { EXDATE: `EXDATE;TZID=Nowhere/Land:20270121T090000\r\n${at('EXDATE', '20270107T090000')}` })], 'deleted', / which had been deleted on its own\.$/],
      [[SERIES, OWN], undefined, /Dropped with the repeat rule: 1 edited occurrence and 1 exclusion for deleted occurrences\.$/],
    ];
    for (const [blocks, firstWas, said] of cases) {
      const written = await changeAll(record(blocks), { clearFields });
      assert.deepEqual(sorted(written.blocks), left);
      assert.equal(written.result.stoppedRepeating?.dropped.firstWas, firstWas);
      assert.equal(written.result.stoppedRepeating?.previousICalendar, `${record(blocks)}\r\n`);
      assert.match(updateCalendarEventContent(written.result, '')[0].text, said);
      assert.equal((await accepted(makeServer(record(blocks)).client.planCalendarUpdate(UID, { series: true, clearFields }))).series?.dropped?.firstWas, firstWas);
    }
  });

  it('beside a repeat taken off, new reminders are said to end the defaults of the one event left', async () => {
    const { result } = await changeAll(record([inserted(SERIES, 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE')]), { clearFields: ['recurrenceRule'], reminders: [], replaceReminders: true });
    assert.match(updateCalendarEventContent(result, '')[0].text, / The event no longer follows its calendar's default reminders: /);
  });

  it('beside a repeat taken off, an end in the second pass of a repeated hour is refused with a clock start, as on any single event', async () => {
    // Sydney has 02:00 to 03:00 twice on 4 April 2027.
    const times = { start: '2027-04-04T01:30:00', end: '2027-04-04T02:30:00+10:00' };
    const single = makeServer(record([SINGLE]));
    const refusal = await single.client.updateCalendarEvent(UID, times).then(() => 'accepted', (err: Error) => err.message);
    assert.match(refusal, /second pass|repeat/);
    await assert.rejects(() => makeServer(EDITED).client.updateCalendarEvent(UID, { series: true, clearFields: ['recurrenceRule'], ...times }), { message: refusal });
  });

  it('beside a repeat taken off, a change is made as on an event that does not repeat', async () => {
    const off = async (stored: string, fields: UpdateEventFields) => {
      const { blocks, data, result } = await changeAll(stored, { clearFields: ['recurrenceRule'], ...fields });
      assert.equal(blocks.length, 1);
      return { block: blocks[0], data, result, times: blocks[0].filter(l => /^(DTSTART|DTEND|DURATION)/.test(l)) };
    };
    const ended = record([swapped(SERIES, { DURATION: at('DTEND', '20270107T100000') }), OWN]);
    // Another date needs no moveSeriesTo, and passing it changes nothing.
    const later = { start: '2027-01-09T11:00:00', end: '2027-01-09T12:30:00' };
    for (const moveSeriesTo of [undefined, true]) {
      assert.deepEqual((await off(ended, { ...later, moveSeriesTo })).times, [at('DTSTART', '20270109T110000'), at('DTEND', '20270109T123000')]);
    }
    assert.deepEqual((await off(EDITED, { start: later.start })).times, [at('DTSTART', '20270109T110000'), 'DURATION:PT1H']);
    // Another zone, with that zone's definition.
    const tokyo = await off(ended, { ...later, timeZone: 'Asia/Tokyo' });
    assert.deepEqual(tokyo.times, ['DTSTART;TZID=Asia/Tokyo:20270109T110000', 'DTEND;TZID=Asia/Tokyo:20270109T123000']);
    assert.match(definitionOf(tokyo.data), /TZID:Asia\/Tokyo\r/);
    assert.doesNotMatch(definitionOf(tokyo.data), /TZID:Australia/);
    // Timed to all-day and back: free/busy stays.
    const allDay = await off(ended, { start: '2027-01-09', end: '2027-01-11' });
    assert.deepEqual(allDay.times, ['DTSTART;VALUE=DATE:20270109', 'DTEND;VALUE=DATE:20270111']);
    assert.ok(allDay.block.includes('TRANSP:OPAQUE'));
    const day = record([vevent('DTSTART;VALUE=DATE:20270117', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Camp', 'TRANSP:TRANSPARENT')], []);
    const timed = await off(day, later);
    assert.deepEqual(timed.times, [at('DTSTART', '20270109T110000'), at('DTEND', '20270109T123000')]);
    assert.ok(timed.block.includes('TRANSP:TRANSPARENT'));
    await refusesAll(ended, { clearFields: ['recurrenceRule'], start: '2027-01-09', end: '2027-01-11', reminders: [], replaceReminders: true },
      /changes the event between all-day and timed, and reminders are written differently on each/);
    // Nothing of the times is rewritten where none are passed, an end in another zone included.
    const flight = 'DTEND;TZID=Asia/Tokyo:20270107T170000';
    assert.deepEqual((await off(record([swapped(SERIES, { DURATION: flight })]), { title })).times, [at('DTSTART', '20270107T090000'), flight]);
    // A skipped start moves forward, where a series refuses one.
    assert.equal((await off(ended, { start: '2027-10-03T02:30:00', end: '2027-10-03T04:00:00' })).times[0], at('DTSTART', '20271003T033000'));
  });

  it('is still not taken off a series this server cannot change as a whole', async () => {
    const clearFields = ['recurrenceRule'];
    for (const [stored, why] of [
      [record([inserted(SERIES, at('RDATE', '20270110T090000'))]), /it lists extra occurrence dates/],
      [record([inserted(SERIES, 'EXRULE:FREQ=MONTHLY')]), /exclu/],
      [record([SERIES, swapped(OWN, { 'RECURRENCE-ID': `RECURRENCE-ID;RANGE=THISANDFUTURE;TZID=${SYDNEY}:20270211T090000` })]), /every later/],
      [record([inserted(SERIES, 'ORGANIZER:mailto:boss@example.com', GUEST)]), /someone else organises it/], [record([swapped(SERIES, { SEQUENCE: 'SEQUENCE:x' })]), /revision number/],
    ] as Array<[string, RegExp]>) await refusesAll(stored, { clearFields }, why);
  });

  it('is refused both set and cleared, cleared on an event that has none, or passed for one occurrence', async () => {
    const recurrenceRule = { frequency: 'daily' };
    const clearFields = ['recurrenceRule'];
    await refusesAll(EDITED, { recurrenceRule, clearFields }, /cannot both set and clear recurrenceRule/);
    await refuses(record([SINGLE]), { clearFields }, /^"Once" is not a repeating event, so it has no recurrenceRule to clear\./);
    const occurrence = '2027-01-28T09:00:00';
    for (const fields of [{ recurrenceRule }, { clearFields }]) await refuses(EDITED, { occurrence, ...fields }, /^recurrenceRule cannot be passed with occurrence/);
    await refuses(EDITED, { recurrenceRule }, /so the call must say which part of it is changed/);
  });
});

describe('update_calendar_event: making an event repeat', () => {
  const recurrenceRule = { frequency: 'weekly', count: 5 };

  it('sends the default-reminders header only on a write to a stored series', async () => {
    const { client, puts } = makeServer(record([inserted(SINGLE, 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE')]));
    await accepted(client.updateCalendarEvent(UID, { recurrenceRule, reminders: [{ amount: 1, unit: 'hours' }] }));
    assert.equal(puts[0].headers?.['X-Cyrus-rewrite-usedefaultalerts'], undefined);
    assert.ok((puts[0].calendarObject.data as string).includes('X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE'), 'the server ends them itself there');
    const single = makeServer(record([SINGLE]));
    await accepted(single.client.updateCalendarEvent(UID, { title }));
    assert.equal(single.puts[0].headers?.['X-Cyrus-rewrite-usedefaultalerts'], undefined);
  });

  it('adds the rule, raises the number and covers the last occurrence, with no scope', async () => {
    const { blocks, data, result } = await change(record([SINGLE], BOUNDED), { recurrenceRule });
    assert.deepEqual(sorted(blocks), sorted([changed(SINGLE, { DTEND: 'DURATION:PT1H' }, 'RRULE:FREQ=WEEKLY;COUNT=5')]));
    assert.match(definitionOf(data), /^TZUNTIL:20270203T230000Z\r$/m);
    assert.equal(result.scheduling, undefined);
  });

  it('mails nobody on an event of ours, whatever notify says', async () => {
    const own = await change(record([inserted(SINGLE, OURS, `ATTENDEE:mailto:${LOGIN}`)]), { recurrenceRule, notify: true });
    assert.equal(own.result.scheduling?.notify, false);
  });

  it('drops an exclusion left over from before', async () => {
    const { blocks } = await change(record([inserted(SINGLE, at('EXDATE', '20270114T090000'))]), { recurrenceRule });
    assert.deepEqual(sorted(blocks), sorted([changed(SINGLE, { DTEND: 'DURATION:PT1H' }, 'RRULE:FREQ=WEEKLY;COUNT=5')]));
  });

  it('an all-day event, and one whose times change in the same call', async () => {
    const day = vevent('DTSTART;VALUE=DATE:20270117', 'DTEND;VALUE=DATE:20270118', 'SEQUENCE:3');
    assert.ok((await change(record([day], []), { recurrenceRule: { frequency: 'monthly', until: '2027-06-30' } })).blocks[0].includes('RRULE:FREQ=MONTHLY;UNTIL=20270630T000000Z'));
    const days = (...end: string[]) => record([vevent('DTSTART;VALUE=DATE:20270105', ...end, 'SEQUENCE:3')], []);
    const cases: Array<[string, UpdateEventFields, string]> = [
      [days('DTEND;VALUE=DATE:20270106'), {}, 'DURATION:P1D'], [days('DTEND;VALUE=DATE:20270107'), {}, 'DURATION:P2D'],
      [days('DTEND;VALUE=DATE:20270106'), { start: '2027-01-05', end: '2027-01-08' }, 'DURATION:P3D'],
      [days('DURATION:P2D'), { end: '2027-01-09' }, 'DURATION:P4D'], [days(), { end: '2027-01-07' }, 'DURATION:P2D'],
      [days('DTEND;VALUE=DATE:20270107'), { start: '2027-01-12' }, 'DURATION:P2D'],
      [record([SINGLE]), { start: '2027-01-05', end: '2027-01-06' }, 'DURATION:P1D'],
      [days('DTEND;VALUE=DATE:20270106'), { start: '2027-01-05T09:00:00', end: '2027-01-06T10:00:00' }, 'DURATION:PT25H'],
    ];
    for (const [stored, fields, length] of cases) {
      const { blocks } = await change(stored, { recurrenceRule: { frequency: 'weekly' }, ...fields });
      assert.deepEqual(blocks[0].filter(l => /^(DTEND|DURATION)/.test(l)), [length], JSON.stringify(fields));
    }
    const moved = await change(record([SINGLE]), { recurrenceRule: { frequency: 'weekly', byDay: ['friday'] }, start: '2027-01-08T09:00:00', end: '2027-01-08T10:00:00' });
    assert.ok(moved.blocks[0].includes('RRULE:FREQ=WEEKLY') && moved.blocks[0].includes(at('DTSTART', '20270108T090000')));
  });

  it('is refused for times create refuses, stored or passed', async () => {
    const utc = record([vevent('DTSTART:20270106T220000Z', 'DTEND:20270106T230000Z', 'SEQUENCE:3')], []);
    await refuses(utc, { recurrenceRule }, /^This event's times are stored in UTC[\s\S]*Pass a new start or end too, /);
    const passed = await change(utc, { recurrenceRule, start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00' });
    assert.ok(passed.blocks[0].includes(at('DTSTART', '20270107T090000')));
    const stored = (from: string, to: string) => record([vevent(at('DTSTART', from), at('DTEND', to), 'SEQUENCE:3')]);
    await refuses(stored('20271003T010000', '20271003T023000'), { recurrenceRule }, /^A repeating event cannot end at "2027-10-03T02:30:00", as this one is stored: daylight saving skips that time that day in time zone "Australia\/Sydney"\. Pass another end too\. Nothing was changed\.$/);
    // A passed end is judged itself, though it names the moment the skipped one is read as.
    const night = stored('20271002T230000', '20271003T023000');
    const kept = await change(night, { recurrenceRule, end: '2027-10-03T03:30:00' });
    assert.ok(kept.blocks[0].includes('DURATION:PT3H30M'));
    await refuses(night, { recurrenceRule, start: '2027-10-02T23:00:00' }, /^A repeating event cannot end at "2027-10-03T02:30:00", as this one is stored/);
    await refuses(record([SINGLE]), { recurrenceRule: { frequency: 'hourly' } }, /recurrenceRule\.frequency must be/);
    await refuses(record([SINGLE]), { recurrenceRule: { frequency: 'yearly', count: 200 } }, /runs for more than 36600 days/);
  });

  it('stores a length, which a start alone keeps', async () => {
    const lengthOf = async (block: string[], fields: UpdateEventFields = {}) => {
      const { blocks, result } = await change(record([block]), { recurrenceRule, ...fields });
      return [blocks[0].filter(l => /^(DTSTART|DTEND|DURATION)/.test(l)), updateCalendarEventContent(result, '')[0].text] as const;
    };
    assert.deepEqual((await lengthOf(SINGLE, { start: '2027-01-07T09:30:00' }))[0], [at('DTSTART', '20270107T093000'), 'DURATION:PT1H']);
    assert.deepEqual((await lengthOf(SINGLE, { end: '2027-01-07T11:30:00' }))[0], [at('DTSTART', '20270107T090000'), 'DURATION:PT2H30M']);
    for (const kept of ['DURATION:P1D', undefined]) assert.deepEqual((await lengthOf(swapped(SINGLE, { DTEND: kept })))[0], [at('DTSTART', '20270107T090000'), ...(kept ? [kept] : [])]);
    const [night, said] = await lengthOf(swapped(SINGLE, { DTSTART: at('DTSTART', '20270403T230000'), DTEND: at('DTEND', '20270404T030000') }));
    assert.deepEqual(night, [at('DTSTART', '20270403T230000'), 'DURATION:PT5H']);
    assert.match(said, / Each occurrence lasts 5 hours: /);
    // An end in another zone cannot be kept in a length.
    const zones = /^This event starts in time zone "Australia\/Sydney" and ends in "(Asia\/Tokyo|UTC)", and a repeating event keeps a length/;
    for (const end of ['DTEND;TZID=Asia/Tokyo:20270107T170000', 'DTEND:20270106T230000Z']) {
      const flight = swapped(SINGLE, { DTEND: end });
      await refuses(record([flight]), { recurrenceRule }, zones);
      await refuses(record([flight]), { recurrenceRule, start: '2027-01-07T08:00:00' }, zones);
      const both = { start: '2027-01-07T10:00:00', end: '2027-01-07T11:00:00', timeZone: 'Asia/Tokyo' };
      assert.deepEqual((await lengthOf(flight, both))[0], ['DTSTART;TZID=Asia/Tokyo:20270107T100000', 'DURATION:PT1H']);
    }
  });

  it('is refused for an invitation', async () => {
    await refuses(record([inserted(SINGLE, 'ORGANIZER:mailto:boss@example.com', `ATTENDEE:mailto:${LOGIN}`)]), { recurrenceRule }, /is organised by someone else/);
  });
});

describe('a whole series this server will not change or delete', () => {
  it('one that someone else organises, each write with its own words', async () => {
    const received = record([inserted(SERIES, 'ORGANIZER:mailto:boss@example.com', `ATTENDEE:mailto:${LOGIN}`)]);
    const clearFields = ['recurrenceRule'];
    await refusesAll(received, { title }, /^"Planning" is organised by someone else, so only its transparency and reminders can be changed, in a call that passes nothing else\. /);
    await refusesAll(received, { clearFields }, /: someone else organises it, and this server does not stop an invitation repeating\. /);
    const mixed = record([inserted(SERIES, 'ORGANIZER:mailto:boss@example.com'), inserted(OWN, 'ORGANIZER:mailto:other@example.com')]);
    await refusesDelete(mixed, { series: true }, /: someone else organises it, or part of it, and its parts do not all name the same organizer\. /);
    await refusesAll(record([inserted(SERIES, GUEST)]), { title }, /it lists attendees but no organizer/);
  });

  it('one that is more, or less, than a series with one repeat rule', async () => {
    const cases: Array<[string[][], RegExp]> = [
      [[inserted(SERIES, at('RDATE', '20270301T090000'))], /it lists extra occurrence dates, which this server cannot make\./],
      [[inserted(SERIES, 'EXRULE:FREQ=MONTHLY')], /it excludes occurrences by a rule, which this server cannot make\./],
      [[inserted(swapped(SERIES, { RRULE: undefined }), at('RDATE', '20270301T090000'))], /it is not one series with a single repeat rule on one main event\./],
      [[OWN], /it is not one series with a single repeat rule on one main event\./],
      [[inserted(SERIES, 'RRULE:FREQ=DAILY')], /it is not one series with a single repeat rule/],
      [[SERIES, inserted(OWN, 'RRULE:FREQ=DAILY')], /it is not one series with a single repeat rule/],
    ];
    for (const [blocks, pattern] of cases) {
      await refusesAll(record(blocks), { title }, pattern);
      await refusesDelete(record(blocks), { series: true }, pattern);
    }
  });

  it('an update with nothing in it, or a number that cannot be raised, which a delete does not need', async () => {
    await refusesAll(EDITED, { notify: true, recurrenceRule: ' ' }, /^Nothing to change on that series: /);
    const stuck = record([swapped(SERIES, { SEQUENCE: 'SEQUENCE:2147483647' })]);
    for (const fields of [{ title }, { transparency: 'free' }]) await refusesAll(stuck, fields, /the revision number stored on it is not one this server can raise/);
    const { client, deletes } = makeServer(stuck);
    await accepted(client.deleteCalendarEvent(UID, undefined, undefined, { series: true }));
    assert.equal(deletes.length, 1);
  });

  it('one whose people cannot be told while this account\'s addresses cannot be read', async () => {
    const { client, puts, deletes } = makeServer(record([inserted(SERIES, OURS)]), new Error('offline'));
    await assert.rejects(() => client.updateCalendarEvent(UID, { series: true, title }), /^Error: Cannot update: this server could not read/);
    await assert.rejects(() => client.deleteCalendarEvent(UID, undefined, undefined, { series: true }), /^Error: Cannot delete: this server could not read/);
    assert.equal(puts.length + deletes.length, 0);
  });

  it('a write the server refuses is an error', async () => {
    const { client } = makeServer(EDITED);
    for (const name of ['updateCalendarObject', 'deleteCalendarObject']) (client as any).client[name] = async () => ({ status: 412 });
    await assert.rejects(() => client.updateCalendarEvent(UID, { series: true, title }), /server returned 412/);
    await assert.rejects(() => client.deleteCalendarEvent(UID, undefined, undefined, { series: true }), /server returned 412/);
  });
});

describe('delete_calendar_event series', () => {
  const remove = async (stored: string) => {
    const { client, puts, deletes } = makeServer(stored);
    const result = await accepted(client.deleteCalendarEvent(UID, null, true, { series: 'true' }));
    assert.equal(puts.length, 0);
    assert.equal(deletes.length, 1);
    return { result, sent: deletes[0] };
  };

  it('deletes the record with scheduling off, and returns it', async () => {
    const own = record([inserted(SERIES, OURS, `ATTENDEE:mailto:${LOGIN}`), OWN]);
    const { result, sent } = await remove(own);
    assert.equal(sent.calendarObject.url, EVENT_URL);
    assert.equal(sent.calendarObject.etag, '"v0"');
    assert.deepEqual(sent.headers, { 'Scheduling-Enabled': 'F', 'Schedule-Reply': 'F' });
    assert.deepEqual(result, { eventId: UID, url: EVENT_URL, series: { previousICalendar: `${own}\r\n`, remakeable: true }, brokenCollections: undefined });
    const content = deleteCalendarEventContent(result, ' NOTE');
    assert.equal(content[0].text, `Repeating event deleted, every occurrence of it. Event ID: "${UID}", resource url: "${EVENT_URL}". NOTE`);
    assert.deepEqual(JSON.parse(content[1].text), { previousICalendar: `${own}\r\n` });
  });

  it('a rule create could make, its end included, needs no such note', async () => {
    const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
    const allDay = vevent(day('DTSTART', '20270107'), 'RRULE:FREQ=MONTHLY;UNTIL=20270607', 'SEQUENCE:3');
    for (const stored of [record([allDay], []), record([swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270205T125959Z' })])]) {
      assert.equal((await remove(stored)).result.series?.remakeable, true);
    }
  });

  it('says when create could not make the series again', async () => {
    for (const rule of ['FREQ=WEEKLY;WKST=SU', 'FREQ=WEEKLY;BYDAY=FR', 'FREQ=MONTHLY;BYMONTHDAY=7', 'FREQ=NEVER']) {
      const { result } = await remove(record([swapped(SERIES, { RRULE: `RRULE:${rule}` })]));
      assert.equal(result.series?.remakeable, false, rule);
      assert.match(deleteCalendarEventContent(result, '')[0].text, /create_calendar_event cannot make a series with this one's times and repeat rule, so it cannot be made again in full from previousICalendar\.$/);
    }
  });
});

describe('the plan of a whole-series write, for the approval prompt', () => {
  const nobody = { notify: false, role: 'none', ended: false, endKnown: true, guests: [], unreadableGuests: 0 };
  const same = { before: '2027-01-07T09:00:00', after: '2027-01-07T09:00:00' };
  const planned = async (stored: string, fields: UpdateEventFields) => {
    const { client, puts } = makeServer(stored);
    const plan = await accepted(client.planCalendarUpdate(UID, fields));
    assert.equal(puts.length, 0);
    return plan;
  };

  it('states the first start, a move of it, the rule and what is dropped, and writes nothing', async () => {
    assert.deepEqual(await planned(EDITED, { series: true, title }), { ...nobody, series: { firstStart: same } });
    assert.deepEqual(await planned(EDITED, { series: true, start: '2027-01-07T11:00:00' }), { ...nobody, series: { firstStart: { ...same, after: '2027-01-07T11:00:00' } } });
    assert.deepEqual(await planned(EDITED, { series: true, clearFields: ['recurrenceRule'] }),
      { ...nobody, series: { firstStart: same, stopsRepeating: true, dropped: { exclusions: 1, edited: 2 } } });
    const reminding = await planned(EDITED, { series: true, reminders: [{ amount: 15, unit: 'minutes' }, { amount: 1, unit: 'hours' }] });
    assert.equal(reminding.reminders?.added.length, 1);
    const rule = { frequency: 'weekly', byDay: undefined, until: '2027-02-28T09:00:00' };
    assert.deepEqual(await planned(EDITED, { series: true, recurrenceRule: rule }), { ...nobody, series: { firstStart: same }, repeats: { rule, untilZone: SYDNEY } });
    const single = await planned(record([SINGLE]), { recurrenceRule: rule });
    assert.deepEqual(single.repeats, { rule, untilZone: SYDNEY });
    assert.equal(single.series, undefined);
    const { client, deletes } = makeServer(EDITED);
    assert.deepEqual(await accepted(client.planCalendarDelete(UID, undefined, true)), { ...nobody, series: { firstStart: same, dropped: { exclusions: 1, edited: 2 } } });
    assert.equal(deletes.length, 0);
  });

  it('is refused as the write is', async () => {
    await assert.rejects(() => makeServer(EDITED).client.planCalendarUpdate(UID, { series: true, start: '2027-03-04T09:00:00' }), /pass moveSeriesTo: true/);
    await assert.rejects(() => makeServer(EDITED).client.planCalendarDelete(UID, undefined), /so the call must say which part/);
  });
});

describe('a whole-series write judged by what the server then stores', () => {
  const lost: OnWrite = () => { throw new Error('socket hang up'); };
  const lostAfter: OnWrite = (land) => { land(); throw new Error('socket hang up'); };
  const answers = (status: number, applied: boolean): OnWrite => (land) => { if (applied) land(); return { status }; };
  const KEPT = `${EDITED}\r\n`;
  const remove = (onWrite: OnWrite) => makeServer(EDITED, undefined, onWrite).client.deleteCalendarEvent(UID, undefined, undefined, { series: true });
  const UPDATES: UpdateEventFields[] = [{ title }, { start: '2027-01-07T11:00:00', end: '2027-01-07T12:30:00' }, { reminders: [{ amount: 1, unit: 'hours' }], replaceReminders: true },
    { recurrenceRule: { frequency: 'weekly', interval: 2 } }, { clearFields: ['recurrenceRule'] }];
  const update = (fields: UpdateEventFields, onWrite: OnWrite) => makeServer(EDITED, undefined, onWrite).client.updateCalendarEvent(UID, { series: true, ...fields });
  const failsWithRecord = (pattern: RegExp) => (err: unknown) => {
    assert.ok(err instanceof SeriesWriteError, `expected SeriesWriteError, got ${err}`);
    assert.match(err.message, pattern);
    assert.equal(err.previousICalendar, KEPT);
    return true;
  };

  it('one that landed behind an error or a lost answer is the success it is', async () => {
    for (const onWrite of [answers(500, true), lostAfter]) {
      const removed = await accepted(remove(onWrite));
      assert.equal(removed.series?.failure, undefined);
      assert.equal(removed.series?.previousICalendar, KEPT);
      for (const fields of UPDATES) assert.equal((await accepted(update(fields, onWrite))).unconfirmed, undefined, JSON.stringify(fields));
    }
  });

  it('one that failed and changed nothing is the failure, with the record from before', async () => {
    for (const onWrite of [answers(500, false), lost]) {
      const failure = /(returned 500|socket hang up)[\s\S]*The series read as unchanged just afterwards, but the write may still land: check it with list_calendar_events before trying again\.$/;
      await assert.rejects(() => remove(onWrite), failsWithRecord(failure));
      for (const fields of UPDATES) await assert.rejects(() => update(fields, onWrite), failsWithRecord(failure));
    }
    await assert.rejects(() => remove(answers(412, false)), failsWithRecord(/server returned 412/));
    await assert.rejects(() => update({ title }, answers(412, false)), failsWithRecord(/server returned 412/));
  });

  it('a success answer that stored nothing is not reported as done', async () => {
    for (const status of [202, 204, 207]) {
      await assert.rejects(() => remove(answers(status, false)), failsWithRecord(/^The calendar server answered the delete as a success, but "Planning" read as unchanged just afterwards\. The write may still land: check it with list_calendar_events before trying again\.$/));
      for (const fields of UPDATES) await assert.rejects(() => update(fields, answers(status, false)), failsWithRecord(/^The calendar server answered the update as a success, [\s\S]*may still land/));
    }
  });

  it('one the read cannot settle says so, and carries the record', async () => {
    const other = EDITED.replace(/SUMMARY:Planning\r/g, 'SUMMARY:Someone else\r');
    const cases: Array<[OnWrite, RegExp]> = [
      [(land) => { land(other); return { status: 204 }; }, /was sent, and what the calendar server now holds is neither the series as it was nor what was asked for/],
      [(land) => { land(other); throw new Error('socket hang up'); }, /gave an error \(.*socket hang up.*\), and what the calendar server now holds/],
    ];
    for (const [onWrite, why] of cases) {
      // A delete is settled by it: the record is still there.
      await assert.rejects(() => remove(onWrite), failsWithRecord(/ read as still stored \(changed since it was first read\) just afterwards[.,] (but the|The) write may still land/));
      const changedTo = await accepted(update({ clearFields: ['recurrenceRule'] }, onWrite));
      assert.match(changedTo.unconfirmed!.failure, why);
      assert.match(updateCalendarEventContent(changedTo, '')[0].text, /^Not confirmed: the update of every occurrence of "Planning" (?![\s\S]*One event is left)/);
      assert.equal(changedTo.unconfirmed!.previousICalendar, KEPT);
    }
    const unread = () => {
      const { client } = makeServer(EDITED, undefined, (land) => { (client as any).client.fetchCalendarObjects = async () => { throw new Error('offline'); }; land(); return { status: 204 }; });
      return client;
    };
    const removed = await accepted(unread().deleteCalendarEvent(UID, undefined, undefined, { series: true }));
    assert.match(removed.series!.failure!, /^Not confirmed: the delete of every occurrence of "Planning" was sent, and the read that would show it failed, so whether it was done is unknown;/);
    const content = deleteCalendarEventContent(removed, '');
    assert.ok(content[0].text.startsWith('Not confirmed: ') && !content[0].text.includes('deleted, every'), content[0].text);
    assert.deepEqual(JSON.parse(content[1].text), { previousICalendar: KEPT });
    assert.match((await accepted(unread().updateCalendarEvent(UID, { series: true, title }))).unconfirmed!.failure, /was sent, and the read that would show it failed, so whether it was done is unknown; check it with list_calendar_events\.$/);
    assert.match((await accepted(update({ title }, (land) => { land(null as unknown as string); return { status: 500 }; }))).unconfirmed?.failure ?? '', /, and the calendar server no longer holds the event, so whether/);
  });

  it('a stored copy the server spelled its own way still counts as the change', async () => {
    const respell: OnWrite = (land, sent) => {
      land(sent!.replaceAll('DURATION:PT1H30M', 'DURATION:PT5400S').replace('RRULE:FREQ=WEEKLY\r', 'RRULE:WKST=MO;INTERVAL=1;FREQ=WEEKLY\r').replace(/^DTSTAMP:[^\r]*/gm, 'DTSTAMP:20270101T000000Z'));
      return { status: 204 };
    };
    assert.equal((await accepted(update({ end: '2027-01-07T10:30:00' }, respell))).unconfirmed, undefined);
    const dropsExclusion: OnWrite = (land, sent) => { land(sent!.replace(/^EXDATE.*\r\n/m, '')); return { status: 204 }; };
    assert.match((await accepted(update({ title }, dropsExclusion))).unconfirmed?.failure ?? '', /^Not confirmed/);
  });

  const readsAs = async (stored: string, fields: UpdateEventFields, alter: (sent: string) => string) => {
    const { client } = makeServer(stored, undefined, (land, sent) => { land(alter(sent!)); return { status: 204 }; });
    return (await accepted(client.updateCalendarEvent(UID, { series: true, ...fields }))).unconfirmed?.failure;
  };

  it('a stored copy with other occurrences or other people than were sent is not confirmed', async () => {
    const intoMaster = (line: string) => (sent: string) => sent.replace('RRULE:FREQ=WEEKLY\r\n', `RRULE:FREQ=WEEKLY\r\n${line}\r\n`);
    const own = record([inserted(SERIES, OURS, `ATTENDEE;CN="Owner";PARTSTAT=ACCEPTED:mailto:${LOGIN}`), OWN]);
    const cases: Array<[string, string, (sent: string) => string]> = [
      ['an extra date', EDITED, intoMaster(at('RDATE', '20270301T090000'))],
      ['an exclusion rule', EDITED, intoMaster('EXRULE:FREQ=MONTHLY')],
      ['a second rule', EDITED, intoMaster('RRULE:FREQ=DAILY')],
      ['a range', EDITED, sent => sent.replace('RECURRENCE-ID;', 'RECURRENCE-ID;RANGE=THISANDFUTURE;')],
      ['an organizer', EDITED, intoMaster('ORGANIZER:mailto:boss@example.com')],
      ['a guest', EDITED, intoMaster(GUEST)],
      ['another answer from a person', own, sent => sent.replace('PARTSTAT=ACCEPTED', 'PARTSTAT=DECLINED')],
      ['a zone with the same time that day', EDITED, sent => sent.replace(at('DTSTART', '20270107T090000'), 'DTSTART;TZID=Asia/Magadan:20270107T090000')],
    ];
    for (const [name, stored, alter] of cases) {
      assert.match(await readsAs(stored, { title }, alter) ?? 'reported as done', /^Not confirmed/, name);
      assert.equal(await readsAs(stored, { title }, sent => sent), undefined, name);
    }
    // The same person as the server may write them back.
    assert.equal(await readsAs(own, { title }, sent => sent.replace(/ATTENDEE;.*/, `ATTENDEE;PARTSTAT=ACCEPTED;SCHEDULE-STATUS=1.1;CN=Owner:MAILTO:${LOGIN}`)), undefined);
  });

  it('a start that names no instant is compared as it is written', async () => {
    const floating = record([vevent('DTSTART:20270105T090000', 'DTEND:20270105T100000', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3')], []);
    const fields = { start: '2027-01-05T11:00:00', end: '2027-01-05T12:00:00' };
    assert.match(await readsAs(floating, fields, sent => sent.replace('DTSTART:20270105T110000', 'DTSTART:20270105T030000')) ?? 'reported as done', /^Not confirmed/);
    assert.equal(await readsAs(floating, fields, sent => sent), undefined);
  });

  it('a rule\'s weekdays compare in any order, with or without a plus sign', async () => {
    const weekly = record([swapped(SERIES, { RRULE: 'RRULE:FREQ=WEEKLY;BYDAY=TU,TH', EXDATE: undefined })]);
    assert.equal(await readsAs(weekly, { title }, sent => sent.replace('BYDAY=TU,TH', 'BYDAY=TH,TU')), undefined);
    assert.match(await readsAs(weekly, { title }, sent => sent.replace('BYDAY=TU,TH', 'BYDAY=TH,WE')) ?? 'reported as done', /^Not confirmed/);
    const monthly = record([swapped(SERIES, { RRULE: 'RRULE:FREQ=MONTHLY;BYDAY=+1TH', EXDATE: undefined })]);
    assert.equal(await readsAs(monthly, { title }, sent => sent.replace('+1TH', '1TH')), undefined);
    assert.match(await readsAs(monthly, { title }, sent => sent.replace('+1TH', '-1TH')) ?? 'reported as done', /^Not confirmed/);
  });

  it('a series in a time zone this server cannot resolve is judged as any other', async () => {
    const nowhere = record([SERIES.map(l => l.replace(SYDNEY, 'AUS Eastern Standard Time'))], []);
    assert.equal(await readsAs(nowhere, { title }, sent => sent), undefined);
    assert.match(await readsAs(nowhere, { title }, sent => sent.replace('Standard Time:20270107T09', 'Standard Time:20270107T10')) ?? 'reported as done', /^Not confirmed/);
  });

  it('a change of reminders is judged on the reminders, and nothing on the number', async () => {
    const reminders = [{ amount: 1, unit: 'hours' }];
    assert.match(await readsAs(EDITED, { reminders, replaceReminders: true, title }, sent => sent.replace('-PT1H', '-PT2H')) ?? 'reported as done', /^Not confirmed/);
    assert.equal(await readsAs(EDITED, { title }, sent => sent.replace(/SEQUENCE:4/g, 'SEQUENCE:9').replace(/DTSTAMP:\w+/g, 'DTSTAMP:20270101T000000Z')), undefined);
    const mark = 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE';
    const follows = record([SERIES.flatMap(l => (l === 'BEGIN:VALARM' ? ['X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE', l] : l === 'END:VALARM' ? [mark, l] : [l]))]);
    assert.equal(await readsAs(follows, { title }, sent => sent.replace('-PT15M', '-PT30M')), undefined, 'the default alarm is the server\'s own');
    assert.match(await readsAs(follows, { title }, sent => sent.replace('ALERTS;VALUE=BOOLEAN:TRUE', 'ALERTS;VALUE=BOOLEAN:FALSE')) ?? 'reported as done', /^Not confirmed/);
    // A write that moves neither the number nor a stamp is still told from one that stored nothing.
    await assert.rejects(() => readsAs(EDITED, { transparency: 'free' }, () => EDITED), /read as unchanged just afterwards/);
  });

  it('the read after the write is judged on the record it asked for, not on another in the answer', async () => {
    const path = new URL(EVENT_URL).pathname;
    const other = resp(path.replace('series.ics', 'b.ics'), etagProp('"b"') + dataProp(EDITED));
    let sent: string | undefined;
    const store: OnWrite = (land, data) => { land(); sent = data; return { status: 204 }; };
    const back = (body: () => string) => makeServer(EDITED, undefined, store, () => ({ body: multistatus(body()) })).client;
    const updated = await accepted(back(() => other + resp(path, etagProp('"v1"') + dataProp(sent!))).updateCalendarEvent(UID, { series: true, title }));
    assert.equal(updated.unconfirmed, undefined);
    const missing = (at: string) => `<d:response><d:href>${at}</d:href><d:status>HTTP/1.1 404 Not Found</d:status></d:response>`;
    const remove = (body: string) => accepted(back(() => body).deleteCalendarEvent(UID, undefined, undefined, { series: true }));
    assert.equal((await remove(other + missing(path))).series?.failure, undefined, 'its own not-found, beside another record');
    assert.match((await remove(other)).series?.failure ?? '', /^Not confirmed: .*the read that would show it did not return the event/);
    assert.match((await remove(missing(path.replace('series.ics', 'b.ics')))).series?.failure ?? '', /^Not confirmed/, 'the not-found of another record');
    assert.equal((await remove('')).series?.failure, undefined, 'an empty answer holds no record');
  });

  it('a read after the write that itself fails never shows a delete done', async () => {
    for (const status of [404, 410, 503]) {
      const { client } = makeServer(EDITED, undefined, () => ({ status: 204 }), () => ({ status, body: 'no', contentType: 'text/plain' }));
      const removed = await accepted(client.deleteCalendarEvent(UID, undefined, undefined, { series: true }));
      assert.match(removed.series?.failure ?? '', /^Not confirmed: .*the read that would show it failed/, String(status));
    }
  });

  it('the failure\'s result is an error holding the record as data', () => {
    assert.deepEqual(seriesWriteErrorResult('why', new SeriesWriteError('raw', KEPT)),
      { isError: true, content: [{ type: 'text', text: 'why' }, { type: 'text', text: JSON.stringify({ previousICalendar: KEPT }) }] });
  });
});

describe('update_calendar_event series: a new length and an occurrence of the other kind', () => {
  it('a timed series\' length never reaches an all-day occurrence, nor an all-day one\'s a timed occurrence', async () => {
    const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
    const edited = (...end: string[]) => vevent(at('RECURRENCE-ID', '20270114T090000'), day('DTSTART', '20270114'), ...end, 'SEQUENCE:3');
    const timed = swapped(SERIES, { DURATION: 'DURATION:P1D' });
    const ended = swapped(SERIES, { DURATION: at('DTEND', '20270108T090000') });
    const allDay = vevent(day('DTSTART', '20270117'), day('DTEND', '20270118'), 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3');
    const hours = (...end: string[]) => vevent(day('RECURRENCE-ID', '20270124'), at('DTSTART', '20270124T090000'), ...end, 'SEQUENCE:3');
    const dates = [edited('DURATION:P1D'), edited(), edited(day('DTEND', '20270115'))];
    const cases: Array<[string[], string[][], UpdateEventFields]> = [
      [timed, dates, { end: '2027-01-08T08:00:00' }],
      [timed, dates, { end: '2027-01-08T12:00:00' }],
      [timed, dates, { start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00' }],
      [ended, dates, { start: '2027-01-07T10:00:00' }],
      [allDay, [hours('DURATION:P1D'), hours('DURATION:PT24H'), hours(at('DTEND', '20270125T090000'))], { start: '2027-01-17', end: '2027-01-19' }],
    ];
    for (const [series, others, fields] of cases) {
      for (const other of others) {
        const { blocks } = await changeAll(record([series, other]), fields);
        const times = (b: string[]) => b.filter(l => /^(DTSTART|DTEND|DURATION)/.test(l));
        assert.deepEqual(times(blocks[1]), times(other), JSON.stringify(fields));
      }
    }
  });
});

describe('what a whole-series write says and refuses', () => {
  const start = '2027-01-07T11:00:00';
  const until = (value: string) => swapped(SERIES, { RRULE: `RRULE:FREQ=WEEKLY;UNTIL=${value}` });
  const planOf = (stored: string, fields: UpdateEventFields) => accepted(makeServer(stored).client.planCalendarUpdate(UID, { series: true, ...fields }));

  it('a stored start that is not a time is called unreadable, never quoted', async () => {
    const odd = record([swapped(SERIES, { DTSTART: 'DTSTART:20270105T090000 (already cancelled by you)' })]);
    assert.equal((await planOf(odd, { title })).series?.firstStart.before, 'an unreadable start');
    assert.equal((await accepted(makeServer(odd).client.planCalendarDelete(UID, undefined, true))).series?.firstStart.before, 'an unreadable start');
  });

  it('a delete planned with both scopes is refused as the write is', async () => {
    await assert.rejects(() => makeServer(EDITED).client.planCalendarDelete(UID, undefined, true, '2027-01-28T09:00:00'), /^InvalidInputError: series and occurrence were both passed/);
  });

  it('a series whose times create refuses is not called remakeable, before the delete or after', async () => {
    const plain = { EXDATE: undefined };
    const cases: Array<[string, string[], boolean]> = [
      ['a skipped start', swapped(SERIES, { ...plain, DTSTART: at('DTSTART', '20271003T023000') }), true],
      ['a crossing', swapped(SERIES, { ...plain, DTSTART: at('DTSTART', '20271003T013000'), DURATION: at('DTEND', '20271003T043000') }), true],
      ['a crossing stored as a length', swapped(SERIES, { ...plain, DTSTART: at('DTSTART', '20271003T013000'), DURATION: 'DURATION:PT2H' }), true],
      ['an end in the second pass', swapped(SERIES, { ...plain, DTSTART: at('DTSTART', '20270404T013000'), DURATION: 'DURATION:PT2H' }), true],
      ['a skipped end', swapped(SERIES, { ...plain, DTSTART: at('DTSTART', '20271003T013000'), DURATION: at('DTEND', '20271003T023000') }), true],
      ['no end', swapped(SERIES, { ...plain, DURATION: undefined }), false],
      ['floating', swapped(SERIES, { ...plain, DTSTART: 'DTSTART:20270107T090000' }), true],
      // Read in a zone, that end would be before the start.
      ['floating, ending with its first occurrence', swapped(SERIES, { ...plain, DTSTART: 'DTSTART:20270107T090000', RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270107T090000Z' }), true],
      ['an alias of a zone', SERIES.map(l => l.replace(SYDNEY, 'NZ')), true],
      ['plain', SERIES, true],
    ];
    for (const [name, series, remakeable] of cases) {
      const { client } = makeServer(record([series]));
      assert.equal((await accepted(client.planCalendarDelete(UID, undefined, true))).series?.notRemakeable, remakeable ? undefined : true, name);
      assert.equal((await accepted(client.deleteCalendarEvent(UID, undefined, undefined, { series: true }))).series?.remakeable, remakeable, name);
    }
  });

  it('an event with an exclusion rule left on it is not made to repeat', async () => {
    await refuses(record([inserted(SINGLE, 'EXRULE:FREQ=MONTHLY')]), { recurrenceRule: { frequency: 'weekly' } }, /^"Once" cannot be made to repeat here: it excludes occurrences by a rule, which this server cannot make\. Nothing was changed\.$/);
  });

  it('an empty recurrenceRule is refused rather than written as a change', async () => {
    for (const recurrenceRule of ['', '  ']) {
      await refuses(record([SINGLE]), { recurrenceRule }, /^recurrenceRule is empty\. /);
      await refuses(record([SINGLE]), { recurrenceRule, title }, /^recurrenceRule is empty\. /);
      await refusesAll(EDITED, { recurrenceRule, title }, /^recurrenceRule is empty\. /);
    }
  });

  it('a time move is refused where the rule\'s end cannot be placed on the series\' clock', async () => {
    const cannot = /the end of its repeat rule is stored in a form that cannot be moved with the series\. Nothing was changed\.$/;
    await refusesAll(record([until('20270210T090000')]), { start }, cannot);
    await changeAll(record([until('20270210T090000')]), { title });
  });

  it('an exclusion in UTC of an occurrence daylight saving moved keeps to the series\' clock', async () => {
    // 3 October 2027: Sydney skips 02:00 to 03:00, so that day's 02:30 occurrence is at 03:30.
    const sydney = vevent(at('DTSTART', '20270926T023000'), 'DURATION:PT20M', 'RRULE:FREQ=WEEKLY', 'EXDATE:20271002T163000Z', 'SEQUENCE:3');
    const named = vevent('RECURRENCE-ID:20271002T163000Z', at('DTSTART', '20271005T100000'), 'DURATION:PT20M', 'SEQUENCE:3');
    const { blocks } = await changeAll(record([sydney, named]), { start: '2027-09-26T03:30:00' });
    assert.ok(blocks[0].includes('EXDATE:20271002T163000Z'), blocks[0].join('\n'));
    assert.ok(blocks[1].includes('RECURRENCE-ID:20271002T163000Z'), blocks[1].join('\n'));
    // Nuuk skips 23:00 to midnight on 27 March 2027, which puts that occurrence on the next date.
    const nuuk = vevent('DTSTART;TZID=America/Nuuk:20270320T233000', 'DURATION:PT20M', 'RRULE:FREQ=WEEKLY', 'EXDATE:20270328T013000Z', 'SEQUENCE:3');
    const moved = await changeAll(record([nuuk], []), { start: '2027-03-20T22:30:00', end: '2027-03-20T22:50:00', timeZone: 'America/Nuuk' });
    assert.ok(moved.blocks[0].includes('EXDATE:20270328T003000Z'), moved.blocks[0].join('\n'));
  });

  it('a changed length is stated, before and after, by the plan and the result', async () => {
    const daily = record([swapped(SERIES, { RRULE: 'RRULE:FREQ=DAILY' })]);
    const fields = { start: '2027-01-07T09:00:00', end: '2027-01-11T10:30:00' };
    const length = { before: '1 hour', after: '4 days 1 hour 30 minutes' };
    assert.deepEqual((await planOf(daily, fields)).series?.length, length);
    const { result } = await changeAll(daily, fields);
    assert.deepEqual(result.series, { length });
    assert.match(updateCalendarEventContent(result, '')[0].text, /The series' length changed from 1 hour to 4 days 1 hour 30 minutes\.(?! \d+ edited)/);
    assert.equal((await changeAll(daily, { start })).result.series, undefined, 'a move alone changes no length');
  });

  it('a changed length counts the edited occurrences that keep their own, and is the one event\'s where the repeat goes', async () => {
    const longer = swapped(OWN, { DURATION: 'DURATION:PT3H' });
    const length = { before: '1 hour', after: '2 hours' };
    const end = '2027-01-07T11:00:00';
    const allDay = vevent(at('RECURRENCE-ID', '20270218T090000'), 'DTSTART;VALUE=DATE:20270218', 'SEQUENCE:3');
    const textOf = (result: UpdateCalendarEventResult) => updateCalendarEventContent(result, '')[0].text;
    const one = record([SERIES, FOLLOWER, longer]);
    assert.deepEqual((await planOf(one, { end })).series?.length, { ...length, keepOwn: 1 });
    const kept = (await changeAll(one, { end })).result;
    assert.deepEqual(kept.series, { length: { ...length, keepOwn: 1 } });
    assert.match(textOf(kept), /The series' length changed from 1 hour to 2 hours\. 1 edited occurrence keeps its own length\./);
    assert.match(textOf((await changeAll(record([SERIES, FOLLOWER, longer, allDay]), { end })).result), / 2 edited occurrences keep their own length\./);
    const left = (await changeAll(one, { end, clearFields: ['recurrenceRule'] })).result;
    assert.deepEqual(left.series, { length });
    assert.match(textOf(left), /One event is left, [\s\S]*\. The event left runs for 2 hours; the series' occurrences ran for 1 hour\./);
    assert.doesNotMatch(textOf(left), /length changed|keeps its own/);
  });

  it('a rule end a move rewrote is stated, before and after, by the plan and the result', async () => {
    const ruleEnd = { before: '2027-01-31T09:00:00', after: '2027-01-31T23:59:59' };
    const series = record([until('20270130T220000Z')]);
    assert.deepEqual((await planOf(series, { start })).series?.ruleEnd, ruleEnd);
    const { result } = await changeAll(series, { start });
    assert.deepEqual(result.series, { ruleEnd });
    assert.match(updateCalendarEventContent(result, '')[0].text, /The end of the repeat rule moved from 2027-01-31T09:00:00 to 2027-01-31T23:59:59\./);
    assert.equal((await changeAll(record([until('20270205T125959Z')]), { start })).result.series, undefined);
  });

  it('a refusal over the date names the clock the date is on, UTC included', async () => {
    // 09:00 on 7 January in Sydney.
    const utc = record([vevent('DTSTART:20270106T220000Z', 'DTEND:20270106T230000Z', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3')], []);
    await refusesAll(utc, { start: '2027-01-07T11:30:00', end: '2027-01-07T12:30:00' }, /the start passed is on another date on the clock of the series' zone, UTC\. /);
    await refusesAll(utc, { end: '2027-01-07T11:30:00' }, /than that occurrence's own end on the clock of the series' zone, UTC\. /);
    await refusesAll(utc, { recurrenceRule: { frequency: 'weekly', byDay: ['thursday'] } }, /^recurrenceRule\.byDay must include the weekday of the start, a wednesday on the clock of "UTC"\.$/);
  });

  it('a series with an edited occurrence that applies to the later ones too is refused', async () => {
    const onwards = record([SERIES, swapped(OWN, { RECURRENCE: `RECURRENCE-ID;RANGE=THISANDFUTURE;TZID=${SYDNEY}:20270211T090000` })]);
    const reason = /an edited occurrence of it applies to every later one too, which this server cannot make\. /;
    await refusesAll(onwards, { title }, reason);
    await refusesDelete(onwards, { series: true }, /applies to every later one too, which this server cannot make\. Nothing was deleted\.$/);
  });

  it('a rule change with no scope is offered series, and a new rule fromOccurrence too', async () => {
    await refuses(EDITED, { recurrenceRule: { frequency: 'daily' } } as UpdateEventFields, /every later one\. occurrence would be refused: a repeat rule is the whole series', not one occurrence's\. Nothing was changed\./);
    await refuses(EDITED, { clearFields: ['recurrenceRule'] }, /Pass series: true for every occurrence\. occurrence would be refused: a repeat rule is the whole series', not one occurrence's\. fromOccurrence would be refused: it does not take the repeat rule off\. Nothing was changed\./);
  });

  it('an event stored in UTC is made to repeat with a new start, or a new end, alone', async () => {
    const utc = record([vevent('DTSTART:20270106T220000Z', 'DTEND:20270106T230000Z', 'SEQUENCE:3')], []);
    const recurrenceRule = { frequency: 'weekly' };
    const { blocks } = await change(utc, { recurrenceRule, start: '2027-01-07T09:30:00' });
    assert.ok(blocks[0].includes(at('DTSTART', '20270107T093000')) && blocks[0].includes('DURATION:PT1H'), blocks[0].join('\n'));
    assert.ok((await change(utc, { recurrenceRule, end: '2027-01-07T10:30:00' })).blocks[0].includes(at('DTSTART', '20270107T090000')));
  });

  it('steps the rule as often for many edited and deleted occurrences as for few', async () => {
    // Counted back from month 400, so the last one is as far along the rule however many there are.
    const day = (n: number) => new Date(Date.UTC(2027, 400 - n, 7)).toISOString().slice(0, 10).replace(/-/g, '');
    const calls = async (each: number) => {
      const edited = Array.from({ length: each }, (_, i) => vevent(at('RECURRENCE-ID', `${day(2 * i)}T090000`), at('DTSTART', `${day(2 * i)}T100000`), 'DURATION:PT1H', 'SEQUENCE:3'));
      const deleted = Array.from({ length: each }, (_, i) => at('EXDATE', `${day(2 * i + 1)}T090000`));
      // One step of a monthly rule asks the length of one month, which nothing done for an occurrence does.
      const months = mock.method(Date, 'UTC');
      try {
        await planOf(record([vevent(at('DTSTART', '20270107T090000'), 'DURATION:PT1H', 'RRULE:FREQ=MONTHLY;COUNT=600', ...deleted, 'SEQUENCE:3'), ...edited]),
          { start: '2027-01-08T09:00:00', moveSeriesTo: true });
        return months.mock.calls.filter(({ arguments: args }) => args[2] === 0).length;
      } finally {
        months.mock.restore();
      }
    };
    const few = await calls(1);
    assert.ok(few >= 600, `the count sees the steps: ${few}`);
    assert.equal(await calls(200), few);
  });

  it('works out a zone once, however many occurrences were edited', async () => {
    const formatters = async (edited: number) => {
      const others = Array.from({ length: edited }, (_, i) => {
        const date = new Date(Date.UTC(2027, 0, 8 + i)).toISOString().slice(0, 10).replace(/-/g, '');
        return vevent(at('RECURRENCE-ID', `${date}T090000`), at('DTSTART', `${date}T090000`), 'DURATION:PT1H', 'SUMMARY:Planning', 'SEQUENCE:3');
      });
      const counted = mock.method(Intl, 'DateTimeFormat');
      try {
        await planOf(record([swapped(SERIES, { RRULE: 'RRULE:FREQ=DAILY', EXDATE: undefined }), ...others]), { start, title });
        return counted.mock.callCount();
      } finally {
        counted.mock.restore();
      }
    };
    await formatters(1);
    assert.ok(await formatters(60) < 60, 'fewer than one for each edited occurrence');
  });
});

describe('a whole all-day series with an edited occurrence stored as a clock with no zone', () => {
  const alarm = (trigger: string) => ['BEGIN:VALARM', 'UID:alarm-1', `TRIGGER;RELATED=START:${trigger}`, 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
  const CAMP = vevent('DTSTART;VALUE=DATE:20270201', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Camp', 'TRANSP:TRANSPARENT', 'SEQUENCE:3');
  const edited = (clock = '20270208T133000', length = 'P1D', ...more: string[]) =>
    vevent('RECURRENCE-ID;VALUE=DATE:20270208', `DTSTART:${clock}`, `DURATION:${length}`, 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE', 'SUMMARY:Camp', 'TRANSP:TRANSPARENT', 'SEQUENCE:3', ...more);

  it('a move of the dates changes only which occurrence it is, midnight included', async () => {
    for (const clock of ['20270208T133000', '20270208T000000']) {
      const { blocks, data } = await changeAll(record([CAMP, edited(clock)], []), { start: '2027-02-03', moveSeriesTo: true });
      assert.deepEqual(sorted(blocks), sorted([changed(CAMP, { DTSTART: 'DTSTART;VALUE=DATE:20270203' }), changed(edited(clock), { RECURRENCE: 'RECURRENCE-ID;VALUE=DATE:20270210' })]));
      assert.ok(!data.includes('VTIMEZONE'), 'nothing in it is in a time zone');
    }
  });

  it('it takes a new title and length where it had the series\' own', async () => {
    const [, block] = (await changeAll(record([CAMP, edited()], []), { title, start: '2027-02-01', end: '2027-02-03' })).blocks;
    assert.deepEqual([...block].sort(), [...changed(edited(), { DURATION: 'DURATION:P2D', SUMMARY: 'SUMMARY:New' })].sort());
    const own = await changeAll(record([CAMP, edited('20270208T133000', 'PT2H')], []), { start: '2027-02-01', end: '2027-02-03' });
    assert.ok(own.blocks[1].includes('DURATION:PT2H'));
    assert.equal(own.result.series?.length?.keepOwn, 1);
  });

  it('a stored copy without its mark, which would show a time, is not confirmed', async () => {
    const { client } = makeServer(record([CAMP, edited()], []), undefined, (land, sent) => { land(sent!.replace(/^SHOW-WITHOUT-TIME.*\r\n/m, '')); return { status: 204 }; });
    assert.match((await accepted(client.updateCalendarEvent(UID, { series: true, title }))).unconfirmed?.failure ?? '', /^Not confirmed/);
  });

  it('it takes new reminders where its own go off at the series\' day and clock', async () => {
    const triggers = (block: string[]) => block.filter(l => l.startsWith('TRIGGER')).map(l => l.split(':')[1]);
    const run = async (own: string) => (await changeAll(record([inserted(CAMP, ...alarm('-PT15H')), edited('20270208T133000', 'P1D', ...alarm(own))], []),
      { reminders: [{ daysBefore: 0, at: '08:00' }] as any, replaceReminders: true })).blocks.map(triggers);
    assert.deepEqual(await run('-PT28H30M'), [['PT8H'], ['-PT5H30M']]);
    assert.deepEqual(await run('-PT15H'), [['PT8H'], ['-PT15H']]);
  });
});

describe('a series that starts at a time daylight saving skips', () => {
  // 3 October 2027: Sydney skips 02:00 to 03:00, so a start at 02:30 falls at 03:30.
  const SKIPPED = '2027-10-03T02:30:00';
  const FALLS = '2027-10-03T03:30:00';
  const startingAt = (clock: string) => swapped(SERIES, { DTSTART: at('DTSTART', `20271003T${clock}`), EXDATE: at('EXDATE', `20271010T${clock}`) });
  const times = (block: string[]) => block.filter(l => /^(DTSTART|DTEND|DURATION)/.test(l));
  const startText = /Start 2027-10-03T03:30:00 \(written in zone "Australia\/Sydney" as 2027-10-03T02:30:00\)/;
  const said = (result: Parameters<typeof updateCalendarEventContent>[0]) => updateCalendarEventContent(result, '')[0].text;
  const planned = async (stored: string, fields: UpdateEventFields) => (await accepted(makeServer(stored).client.planCalendarUpdate(UID, fields))).skippedStart;
  const TOLD = { falls: FALLS, clock: SKIPPED, zone: SYDNEY };

  it('a new start there is stored as given, whatever it was, and shown where it falls', async () => {
    // From 03:30 it is the same moment that day and another time on every other.
    for (const from of ['090000', '033000']) {
      const { blocks, result } = await changeAll(record([startingAt(from)]), { start: SKIPPED });
      assert.deepEqual(blocks[0].filter(l => /^(DTSTART|DURATION|EXDATE)/.test(l)), [at('DTSTART', '20271003T023000'), 'DURATION:PT1H', at('EXDATE', '20271010T023000')], from);
      assert.match(said(result), startText);
      assert.deepEqual(await planned(record([startingAt(from)]), { series: true, start: SKIPPED }), TOLD);
    }
  });

  it('its end is judged by when it really falls', async () => {
    const { blocks } = await changeAll(record([startingAt('090000')]), { start: SKIPPED, end: '2027-10-03T04:30:00' });
    assert.deepEqual(times(blocks[0]), [at('DTSTART', '20271003T023000'), 'DURATION:PT1H']);
    await refusesAll(record([startingAt('090000')]), { start: SKIPPED, end: FALLS }, /^end must be later than start.*so it falls at 2027-10-03T03:30:00 there/);
  });

  it('the start a read shows is the one stored, and keeps it', async () => {
    const stored = record([startingAt('023000')]);
    for (const start of [SKIPPED, FALLS]) {
      const { client, puts } = makeServer(stored);
      assert.deepEqual((await accepted(client.updateCalendarEvent(UID, { series: true, start }))).unchanged, { of: 'series' });
      assert.equal(puts.length, 0);
    }
    const { blocks } = await changeAll(stored, { start: FALLS, end: '2027-10-03T05:30:00' });
    assert.deepEqual(times(blocks[0]), [at('DTSTART', '20271003T023000'), 'DURATION:PT2H']);
    const elsewhere = await changeAll(stored, { start: '2027-10-03T09:00:00' });
    assert.deepEqual(times(elsewhere.blocks[0]), [at('DTSTART', '20271003T090000'), 'DURATION:PT1H']);
    assert.equal(await planned(stored, { series: true, title }), undefined, 'the call gives no start');
  });

  it('a start skipped in one zone and stored in another is refused, and the zone to give it in is named', async () => {
    const inZone = (line: string) => record([swapped(SERIES, { DTSTART: line, EXDATE: undefined })], []);
    await refusesAll(inZone('DTSTART;TZID=Asia/Tokyo:20271003T090000'), { start: SKIPPED },
      /^A repeating event cannot start at "2027-10-03T02:30:00": daylight saving skips that time that day in time zone "Australia\/Sydney", and the start is stored in time zone "Asia\/Tokyo"\. Give the times passed on that zone's clock, with timeZone: "Asia\/Tokyo"\.$/);
    await refusesAll(inZone('DTSTART:20271003T000000Z'), { start: SKIPPED }, /, and the start is stored in time zone "UTC"\. Give the times passed on that zone's clock, with timeZone: "UTC"\.$/);
    await refusesAll(inZone('DTSTART:20271003T090000'), { start: SKIPPED, timeZone: SYDNEY }, /, and the start is stored with no time zone\. Give the times passed with no timeZone\.$/);
  });

  it('an event made to repeat keeps such a start, passed or stored, and says when it falls', async () => {
    const recurrenceRule = { frequency: 'weekly' };
    const given = await change(record([SINGLE]), { recurrenceRule, start: SKIPPED, end: '2027-10-03T04:30:00' });
    assert.deepEqual(times(given.blocks[0]), [at('DTSTART', '20271003T023000'), 'DURATION:PT1H']);
    assert.match(said(given.result), startText);
    assert.deepEqual(await planned(record([SINGLE]), { recurrenceRule, start: SKIPPED, end: '2027-10-03T04:30:00' }), TOLD);
    const held = record([vevent(at('DTSTART', '20271003T023000'), at('DTEND', '20271003T050000'), 'SEQUENCE:3')]);
    const kept = await change(held, { recurrenceRule });
    assert.deepEqual(times(kept.blocks[0]), [at('DTSTART', '20271003T023000'), 'DURATION:PT1H30M']);
    assert.match(said(kept.result), startText);
    assert.deepEqual(await planned(held, { recurrenceRule }), TOLD);
    assert.equal(await planned(record([SINGLE]), { recurrenceRule }), undefined);
    // Without a rule the start is moved forward.
    const single = await change(record([SINGLE]), { start: SKIPPED, end: '2027-10-03T04:30:00' });
    assert.ok(single.blocks[0].includes(at('DTSTART', '20271003T033000')));
  });

  it('a stored end that is not after when a skipped start really falls is refused, never kept as no length', async () => {
    const recurrenceRule = { frequency: 'weekly' };
    const refusal = (end: string) => new RegExp(`^The stored end "${end}" cannot be kept: daylight saving skips the stored start "2027-10-03T02:30:00" that day in time zone "Australia/Sydney", `
      + 'so the event really starts at 2027-10-03T03:30:00 there, and that end is not after it\\. Pass end too\\. Nothing was changed\\.$');
    for (const clock of ['030000', '033000']) {
      const held = record([vevent(at('DTSTART', '20271003T023000'), at('DTEND', `20271003T${clock}`), 'SEQUENCE:3')]);
      const end = refusal(`2027-10-03T${clock.slice(0, 2)}:${clock.slice(2, 4)}:00`);
      await refuses(held, { recurrenceRule }, end);
      await refuses(held, { recurrenceRule, start: '2027-10-04T09:00:00' }, end);
      const given = await change(held, { recurrenceRule, end: '2027-10-03T04:00:00' });
      assert.deepEqual(times(given.blocks[0]), [at('DTSTART', '20271003T023000'), 'DURATION:PT30M']);
      await refusesAll(record([swapped(startingAt('023000'), { DURATION: at('DTEND', `20271003T${clock}`) })]), { start: '2027-10-03T09:00:00' }, end);
    }
  });

  it('the start a read shows is still no change on a series with such an end, alone or beside another field', async () => {
    for (const clock of ['030000', '033000']) {
      const stored = record([swapped(startingAt('023000'), { DURATION: at('DTEND', `20271003T${clock}`) })]);
      for (const start of [FALLS, SKIPPED]) {
        const { client, puts } = makeServer(stored);
        assert.deepEqual((await accepted(client.updateCalendarEvent(UID, { series: true, start }))).unchanged, { of: 'series' }, `${clock} ${start}`);
        assert.equal(puts.length, 0);
        const { blocks } = await changeAll(stored, { start, title });
        assert.deepEqual(times(blocks[0]), [at('DTSTART', '20271003T023000'), at('DTEND', `20271003T${clock}`)]);
        assert.ok(blocks[0].includes(`SUMMARY:${title}`));
      }
    }
  });

  it('no length is told where the event has none', async () => {
    for (const lines of [[], ['DURATION:PT0S']]) {
      const { result } = await change(record([vevent(at('DTSTART', '20271003T023000'), ...lines, 'SEQUENCE:3')]), { recurrenceRule: { frequency: 'weekly' } });
      assert.match(said(result), startText);
      assert.doesNotMatch(said(result), /Each occurrence lasts/);
    }
  });

  it('a new rule alone on such a series says when the start falls, in the plan and the result', async () => {
    const recurrenceRule = { frequency: 'daily' };
    const { result } = await changeAll(record([startingAt('023000')]), { recurrenceRule });
    assert.match(said(result), startText);
    assert.deepEqual(await planned(record([startingAt('023000')]), { series: true, recurrenceRule }), TOLD);
    assert.equal(await planned(record([startingAt('023000')]), { series: true, recurrenceRule: { frequency: 'weekly' } }), undefined, 'the rule it has');
    assert.equal(await planned(record([startingAt('090000')]), { series: true, recurrenceRule }), undefined);
    assert.equal((await changeAll(record([startingAt('090000')]), { recurrenceRule })).result.start, undefined);
  });
});
