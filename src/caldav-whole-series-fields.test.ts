// Changing and deleting a whole repeating event (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { deleteCalendarEventContent, updateCalendarEventContent } from './caldav-write-text.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import {
  accepted, ALARM, at, changeAll, changed, definitionOf, EDITED, EVENT_URL, eventBlocks, FOLLOWER, GUEST,
  inserted, LOGIN, makeServer, OURS, OWN, record, refuses, refusesAll, refusesDelete, renumbered, SERIES,
  SINGLE, sorted, swapped, SYDNEY, title, UID, vevent,
} from './testing/caldav-whole-series-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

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
