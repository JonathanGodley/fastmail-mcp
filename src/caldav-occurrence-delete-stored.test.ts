// Deleting one occurrence of a repeating event, against a server that lists what is stored (#146).
// Refusals of the series' shape and of the value are tested in
// caldav-client-delete-occurrence-refusals.test.ts.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { SeriesWriteError } from './caldav-record-write.js';
import { deleteCalendarEventContent } from './caldav-write-text.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand, property, valueOf } from './testing/caldav-expansion.js';
import {
  at, deletes, FOURTH, FOURTH_EDITED, inserted, instant, lands, makeServer, record, refuses, SERIES,
  swapped, SYDNEY, THURSDAYS, UID, vevent, type OnPut, type ServerOptions,
} from './testing/caldav-occurrence-delete-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

/** Blocks with their lines in one order, since where a new line lands says nothing about the event. */
const sorted = (blocks: string[][]) => blocks.map(b => [...b].sort());
/** What a block becomes where the write raises the number. */
const raised = (block: string[], sequence: number, ...lines: string[]) => [
  ...block.slice(0, -1).filter(l => !l.startsWith('DTSTAMP') && !l.startsWith('SEQUENCE')), 'DTSTAMP:now', 'LAST-MODIFIED:now', `SEQUENCE:${sequence}`, ...lines, 'END:VEVENT'];

describe('deleting one occurrence: what is stored', () => {
  // Measured in the web app on 26 December 2026.
  it('an edited one: its block goes, and its original start is excluded', async () => {
    const { blocks, text } = await deletes(record(SERIES, FOURTH_EDITED), THURSDAYS, FOURTH);
    assert.deepEqual(sorted(blocks), sorted([raised(SERIES, 2, at('EXDATE', '20270128T090000'))]));
    assert.match(text, /Excluded occurrence: 2027-01-28T09:00:00 \(written in zone "Australia\/Sydney"\)\. It had been edited on its own, and what it had of its own is only in previousICalendar\.$/);
  });

  it('the first one: an exclusion at the series\' start, which stays, as does the count', async () => {
    const { blocks, text } = await deletes(record(SERIES), THURSDAYS, '2027-01-07T09:00:00');
    assert.deepEqual(sorted(blocks), sorted([raised(SERIES, 1, at('EXDATE', '20270107T090000'))]));
    assert.doesNotMatch(text, /edited on its own/);
  });

  it('the number and the stamps move at the first change to one occurrence, and not at a later delete', async () => {
    const once = inserted(SERIES, at('EXDATE', '20270107T090000'));
    const { blocks } = await deletes(record(once), THURSDAYS, FOURTH);
    assert.deepEqual(sorted(blocks), sorted([inserted(once, at('EXDATE', '20270128T090000'))]));
    // Blocks that differ are given one number all the same.
    const levelled = (await deletes(record(SERIES, FOURTH_EDITED), THURSDAYS, '2027-01-14T09:00:00')).blocks;
    assert.deepEqual(sorted(levelled), sorted([inserted(swapped(SERIES, 'SEQUENCE:0', 'SEQUENCE:1'), at('EXDATE', '20270114T090000')), FOURTH_EDITED]));
  });

  const DAYS = ['20270107', '20270114', '20270121', '20270128'];
  const frames: Array<{ of: string; name: (start: string) => string; starts: string[]; own: string; named: (day: number) => string }> = [
    { of: 'a zoned', name: start => `;TZID=${SYDNEY}:${start}`, starts: THURSDAYS, own: 'T140000', named: d => `2027-01-${d}T09:00:00` },
    { of: 'an all-day', name: start => `;VALUE=DATE:${start}`, starts: DAYS, own: '', named: d => `2027-01-${d}` },
    { of: 'a UTC', name: start => `:${start}Z`, starts: THURSDAYS.map(t => `${t}Z`), own: 'T140000', named: d => `2027-01-${d}T09:00:00Z` },
    { of: 'a floating', name: start => `:${start}`, starts: THURSDAYS, own: 'T140000', named: d => `2027-01-${d}T09:00:00` },
  ];
  for (const { of, name, starts, own, named } of frames) {
    it(`any occurrence of ${of} series, in the series' own form, one after another down to the last`, async () => {
      const clock = (day: string) => name(`${day}${of === 'an all-day' ? '' : 'T090000'}`);
      const length = of === 'an all-day' ? 'DURATION:P1D' : 'DURATION:PT1H';
      const series = vevent(`DTSTART${clock('20270107')}`, length, 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Planning', 'SEQUENCE:0');
      const moved = vevent(`RECURRENCE-ID${clock('20270121')}`, `DTSTART${name(`20270123${own}`)}`, length, 'SUMMARY:Own', 'SEQUENCE:0');
      let data = record(series, moved);
      // The first, then the edited one, then an unedited one; one is left, which is not deleted.
      for (const [day, sequence] of [['07', 0], ['21', 1], ['14', 1]] as const) {
        const { sent, result } = await deletes(data, starts, named(day as unknown as number));
        const [master] = eventBlocks(sent);
        assert.ok(master.includes(`EXDATE${clock(`202701${day}`)}`), master.join('\n'));
        assert.ok(master.includes(`SEQUENCE:${sequence}`), master.join('\n'));
        assert.equal(result.occurrence?.wasEdited, day === '21' ? true : undefined);
        data = sent;
      }
      assert.equal(eventBlocks(data).length, 1);
      await refuses(data, starts, named(28), new RegExp(`^occurrence "${named(28)}" is the only occurrence left of "Planning", and this server does not leave a series empty\\. Nothing was deleted\\. To delete the whole series, pass series: true in place of occurrence\\.$`));
    });
  }

  it('a later one, once the first has been deleted or edited', async () => {
    const without = inserted(SERIES, at('EXDATE', '20270107T090000'));
    const editedFirst = vevent(at('RECURRENCE-ID', '20270107T090000'), at('DTSTART', '20270108T140000'), 'DURATION:PT1H', 'SUMMARY:Own', 'SEQUENCE:1');
    for (const [series, ...edited] of [[without], [SERIES, editedFirst]]) {
      const { blocks } = await deletes(record(series, ...edited), THURSDAYS, '2027-01-14T09:00:00');
      assert.ok(blocks[0].includes(at('EXDATE', '20270114T090000')));
      assert.equal(blocks.length, 1 + edited.length);
    }
  });

  it('one the series already excludes, which its own block brought back, gets no second exclusion', async () => {
    const both = inserted(SERIES, at('EXDATE', '20270128T090000'));
    const { blocks } = await deletes(record(both, FOURTH_EDITED), THURSDAYS, FOURTH);
    assert.deepEqual(sorted(blocks), sorted([raised(both, 2)]));
  });

  it('a time zone definition nothing uses any more goes, and the others stay as they are', async () => {
    const definition = (zone: string) => ['BEGIN:VTIMEZONE', `TZID:${zone}`, 'BEGIN:STANDARD', 'DTSTART:19700101T000000', 'TZOFFSETFROM:+0900', 'TZOFFSETTO:+0900', 'END:STANDARD', 'END:VTIMEZONE'];
    const tokyo = swapped(FOURTH_EDITED, `DTSTART;TZID=${SYDNEY}`, 'DTSTART;TZID=Asia/Tokyo');
    const { sent } = await deletes(record(definition(SYDNEY), definition('Asia/Tokyo'), SERIES, tokyo), THURSDAYS, FOURTH);
    assert.ok(!sent.includes('TZID:Asia/Tokyo'));
    assert.ok(sent.includes(definition(SYDNEY).join('\r\n')));
    // One nothing used before is not this call's to take out, whether or not a block goes.
    for (const edited of [[], [FOURTH_EDITED], [tokyo]]) {
      const { sent: kept } = await deletes(record(definition(SYDNEY), definition('Europe/Paris'), definition('Asia/Tokyo'), SERIES, ...edited), THURSDAYS, FOURTH);
      assert.ok(kept.includes(definition('Europe/Paris').join('\r\n')));
      assert.equal(kept.includes('TZID:Asia/Tokyo'), !edited.includes(tokyo));
    }
  });

  it('no block\'s default reminders end', async () => {
    const flag = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE';
    const { blocks, puts } = await deletes(record(inserted(SERIES, flag), inserted(FOURTH_EDITED, flag)), THURSDAYS, '2027-01-14T09:00:00');
    assert.ok(blocks.every(b => b.includes(flag)));
    assert.equal(puts[0].headers?.['X-Cyrus-rewrite-usedefaultalerts'], 'F');
  });

  it('one the clocks push later is named by where it falls, and excluded at the series\' own clock', async () => {
    const nightly = vevent(at('DTSTART', '20270926T023000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=3', 'SUMMARY:Backup', 'SEQUENCE:0');
    const { blocks } = await deletes(record(nightly), ['20270926T023000', '20271003T023000', '20271010T023000'], '2027-10-03T03:30:00');
    assert.ok(blocks[0].includes(at('EXDATE', '20271003T023000')));
  });

  it('an edited one of an all-day series stored as a clock with no zone', async () => {
    const camp = vevent('DTSTART;VALUE=DATE:20270201', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Camp', 'SEQUENCE:0');
    const own = vevent('RECURRENCE-ID;VALUE=DATE:20270208', 'DTSTART:20270208T133000', 'DURATION:P1D', 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE', 'SUMMARY:Stocktake', 'SEQUENCE:0');
    const { blocks } = await deletes(record(camp, own), ['20270201', '20270208', '20270215', '20270222'], '2027-02-08');
    assert.deepEqual(sorted(blocks), sorted([raised(camp, 1, 'EXDATE;VALUE=DATE:20270208')]));
  });
});

describe('deleting one of two occurrences at one start', () => {
  /** The third, moved onto the second's start. */
  const JOINED = vevent(at('RECURRENCE-ID', '20270121T090000'), at('DTSTART', '20270114T090000'), 'DURATION:PT1H', 'SUMMARY:Joined', 'SEQUENCE:1');
  const RENAMED = vevent(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '20270114T090000'), 'DURATION:PT1H', 'SUMMARY:Renamed', 'SEQUENCE:1');
  const [SECOND, THIRD] = ['2027-01-14T09:00:00', '2027-01-21T09:00:00'];
  const titles = (data: string) => expand(data, THURSDAYS, Date.parse('2027-01-01'), Date.parse('2027-02-01')).map(b => `${valueOf(property(b, 'DTSTART')!)} ${valueOf(property(b, 'SUMMARY')!)}`);
  const others = [`${instant('2027-01-06T22:00:00Z')} Planning`, `${instant('2027-01-27T22:00:00Z')} Planning`];
  const second = instant('2027-01-13T22:00:00Z');

  it('the hidden one, not edited, by its original start: the one in front stays', async () => {
    const { sent, blocks } = await deletes(record(SERIES, JOINED), THURSDAYS, SECOND);
    assert.ok(blocks[0].includes(at('EXDATE', '20270114T090000')));
    assert.deepEqual(titles(sent), [others[0], `${second} Joined`, others[1]]);
  });

  it('the hidden one, edited, by its original start: the one in front stays', async () => {
    const stored = record(SERIES, RENAMED, JOINED);
    assert.deepEqual(titles(stored), [others[0], `${second} Joined`, others[1]], 'the premise: the server lists one of the two');
    const { sent, blocks } = await deletes(stored, THURSDAYS, SECOND);
    assert.deepEqual(sorted(blocks), sorted([raised(SERIES, 2, at('EXDATE', '20270114T090000')), raised(JOINED, 2)]));
    assert.deepEqual(titles(sent), [others[0], `${second} Joined`, others[1]]);
  });

  it('the one in front: the one it hid is listed, edited or not', async () => {
    for (const [behind, title] of [[[], 'Planning'], [[RENAMED], 'Renamed']] as const) {
      const { sent } = await deletes(record(SERIES, ...behind, JOINED), THURSDAYS, THIRD);
      assert.deepEqual(titles(sent), [others[0], `${second} ${title}`, others[1]]);
    }
  });

  it('the one in front, where the rule is not one this server can step', async () => {
    const odd = swapped(SERIES, 'FREQ=WEEKLY;COUNT=4', 'FREQ=WEEKLY;BYSETPOS=1;BYDAY=TH;COUNT=4');
    const { sent } = await deletes(record(odd, JOINED), THURSDAYS, THIRD);
    assert.deepEqual(titles(sent), [others[0], `${second} Planning`, others[1]]);
    // The hidden one cannot be told from one that is not there.
    await refuses(record(odd, JOINED), THURSDAYS, SECOND, /another occurrence of the series is stored at the same start, and the calendar server shows only one of them/);
  });

  it('one edited away from a start another took, stored before it: the other is still listed', async () => {
    const away = vevent(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '20270115T140000'), 'DURATION:PT1H', 'SUMMARY:Away', 'SEQUENCE:1');
    const both = vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270114T090000'), 'DURATION:PT1H', 'SUMMARY:Third there', 'SEQUENCE:1');
    // With the last of these gone nothing would be listed at that start, in the order they are stored.
    const { sent } = await deletes(record(SERIES, JOINED, away, both), THURSDAYS, FOURTH);
    assert.deepEqual(titles(sent), [others[0], `${second} Joined`, `${instant('2027-01-15T03:00:00Z')} Away`]);
  });

  it('a hidden one the write did not take is seen, though the server\'s own list never changes', async () => {
    const { client, puts } = makeServer(record(SERIES, JOINED), THURSDAYS, { onPut: () => ({ status: 204 }) });
    await assert.rejects(() => client.deleteCalendarEvent(UID, SECOND), /^SeriesWriteError: Nothing was deleted: .* still lists that occurrence\. The series is stored as it was\.$/);
    assert.equal(puts.length, 1);
  });

  it('is no success where the server then lists nothing and holds the record as it was: the other one is known only from that record', async () => {
    const weekly = swapped(SERIES, ';COUNT=4', '');
    const joined = vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270114T090000'), 'DURATION:PT1H', 'SUMMARY:Joined', 'SEQUENCE:1');
    const silent = (blocks: string[][], puts: number) => (puts === 0 ? blocks : []);
    // The second already excludes it, and only its own block brought it back.
    for (const series of [weekly, inserted(weekly, at('EXDATE', '20270128T090000'))]) {
      const fails = (onPut: OnPut, message: RegExp) => assert.rejects(() => makeServer(record(series, joined), THURSDAYS, { onPut, shows: silent }).client.deleteCalendarEvent(UID, FOURTH), message);
      await fails(() => ({ status: 204 }), /^SeriesWriteError: Nothing was deleted: .* because after the write the calendar server does not hold it as deleted\. The series is stored as it was\.$/);
      await fails(() => ({ status: 412 }), /^SeriesWriteError: .* server returned 412.*\. Nothing was deleted: the series read as unchanged just afterwards\.$/);
      // Stored, the other one is the server's to list, and it lists nothing.
      await fails(lands, /^SeriesWriteError: Nothing was deleted: .* shows another occurrence of the series changed too\. The series was put back as it was\.$/);
    }
  });

  it('the blocks keep their order where none is removed', async () => {
    // In another order the server would list one at 14 January.
    const away = vevent(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '20270115T140000'), 'DURATION:PT1H', 'SUMMARY:Away', 'SEQUENCE:1');
    const { blocks } = await deletes(record(SERIES, JOINED, away), THURSDAYS, '2027-01-07T09:00:00');
    assert.deepEqual(blocks.map(b => property(b, 'SUMMARY')), ['SUMMARY:Planning', 'SUMMARY:Joined', 'SUMMARY:Away']);
  });

  it('one more at the edited one\'s start than the rule gives there is not taken for one it hid', async () => {
    const extra = ['BEGIN:VEVENT', 'DTSTART:20270128T030000Z', 'DTEND:20270128T040000Z', 'RECURRENCE-ID:20270128T030000Z', 'SUMMARY:Planning', 'END:VEVENT'];
    const { client } = makeServer(record(SERIES, FOURTH_EDITED), THURSDAYS, { shows: (blocks, puts) => (puts === 1 ? [...blocks, extra] : blocks) });
    await assert.rejects(() => client.deleteCalendarEvent(UID, FOURTH), /shows another occurrence of the series changed too\. The series was put back as it was\.$/);
  });
});

describe('deleting one occurrence: judged by a reading after the write', () => {
  const STORED = record(SERIES, FOURTH_EDITED);
  const text = 'occurrence "2027-01-28T09:00:00" of "Planning"';
  const reminded = (blocks: string[][]) => blocks.map(b => (b.some(l => l.startsWith('RECURRENCE-ID:20270120')) ? inserted(b, 'BEGIN:VALARM', 'ACTION:DISPLAY', 'TRIGGER:-PT5M', 'DESCRIPTION:x', 'END:VALARM') : b));

  it('another occurrence\'s reminders changed: the earlier record is put back, and the call fails', async () => {
    const { client, held, puts } = makeServer(STORED, THURSDAYS, { shows: (blocks, n) => (n === 0 ? blocks : reminded(blocks)) });
    await assert.rejects(() => client.deleteCalendarEvent(UID, FOURTH),
      { name: 'SeriesWriteError', message: `Nothing was deleted: ${text} could not be deleted as asked, because after the write the calendar server shows another occurrence of the series changed too. The series was put back as it was.` });
    assert.equal(held.data, STORED);
    assert.deepEqual(puts[1].headers, puts[0].headers);
    assert.equal(puts[1].calendarObject.etag, '"v1"', 'only what this call wrote is written over');
  });

  const cases: Array<[string, ServerOptions, string]> = [
    ['still listed, and not put back', { onPut: (land, _, n) => { if (n === 1) land(STORED.replace('SUMMARY:Planning', 'SUMMARY:Elsewhere')); return { status: 204 }; } },
      `Not removed: the calendar server still lists ${text} after the write, and the series was not shown to be put back as it was. It may now carry an exclusion for 2027-01-28T09:00:00 (written in zone "Australia/Sydney"), which may have removed a different occurrence; check the series with list_calendar_events.`],
    ['gone, another one changed, and not put back', { onPut: (land, _, n) => { if (n === 1) land(); return { status: n === 1 ? 204 : 412 }; }, shows: (blocks, n) => (n === 0 ? blocks : reminded(blocks)) },
      `Not confirmed: after the write that deletes ${text} the calendar server shows another occurrence of the series changed too, and the series was not shown to be put back as it was; check it with list_calendar_events.`],
    ['the reading fails', { shows: (blocks, n) => (n === 0 ? blocks : undefined) },
      'Not confirmed: the series "Planning" now carries an exclusion for 2027-01-28T09:00:00 (written in zone "Australia/Sydney"), but the read that would confirm it failed, so whether occurrence "2027-01-28T09:00:00" is gone is unknown; check the series with list_calendar_events.'],
    ['the write gave an error, and the reading fails', { onPut: () => { throw new Error('socket hang up'); }, shows: (blocks, n) => (n === 0 ? blocks : undefined) },
      `Not confirmed: the write that deletes ${text} gave an error (CalDAV request failed: "socket hang up"), and the read that would confirm it failed, so what became of it is unknown; check the series with list_calendar_events.`],
  ];
  for (const [label, options, failure] of cases) {
    it(`${label}: the result leads with that, and carries the record`, async () => {
      const result = await makeServer(STORED, THURSDAYS, options).client.deleteCalendarEvent(UID, FOURTH);
      assert.equal(result.occurrence?.failure, failure);
      const [said, extra] = deleteCalendarEventContent(result, '');
      assert.ok(said.text.startsWith(failure));
      assert.match(said.text, /It had been edited on its own/);
      assert.equal(JSON.parse(extra.text).previousICalendar, `${STORED}\r\n`);
    });
  }

  it('a write that gave an error but was stored is a success, and one that was not is an error carrying the record', async () => {
    await deletes(STORED, THURSDAYS, FOURTH, { onPut: (land) => { land(); return { status: 504 }; } });
    await assert.rejects(() => makeServer(STORED, THURSDAYS, { onPut: () => ({ status: 504 }) }).client.deleteCalendarEvent(UID, FOURTH), (err: unknown) => {
      assert.ok(err instanceof SeriesWriteError);
      assert.match(err.message, /The series read as unchanged just afterwards, but the write may still land/);
      assert.equal(err.previousICalendar, `${STORED}\r\n`);
      return true;
    });
  });

  const recovers = (call: Promise<unknown>, message: RegExp | string) => assert.rejects(call, (err: unknown) => {
    assert.ok(err instanceof SeriesWriteError, `expected SeriesWriteError, got ${err}`);
    if (typeof message === 'string') assert.equal(err.message, message);
    else assert.match(err.message, message);
    assert.equal(err.previousICalendar, `${STORED}\r\n`);
    return true;
  });
  // A request sent twice on its way can be stored the first time and refused the second.
  for (const status of [400, 403, 404, 409, 412, 429]) {
    for (const [which, occurrence] of [['an edited one', FOURTH], ['an unedited one', '2027-01-14T09:00:00']]) {
      it(`a ${status} to ${which}, stored all the same: a success with the record, and a retry says it is already deleted`, async () => {
        const { client, puts } = makeServer(STORED, THURSDAYS, { onPut: (land) => { land(); return { status }; } });
        const result = await client.deleteCalendarEvent(UID, occurrence).catch((err: Error) => assert.fail(`refused: ${err.message}`));
        assert.equal(result.occurrence?.failure, undefined);
        assert.equal(result.occurrence?.previousICalendar, `${STORED}\r\n`);
        await assert.rejects(client.deleteCalendarEvent(UID, occurrence), /is already deleted: the series excludes it\. Nothing was deleted\./);
        assert.equal(puts.length, 1);
      });

      it(`a ${status} to ${which}, not stored: the refusal, with the record`, async () => {
        const { client, puts } = makeServer(STORED, THURSDAYS, { onPut: () => ({ status }) });
        await recovers(client.deleteCalendarEvent(UID, occurrence),
          new RegExp(`^Failed to delete one occurrence: server returned ${status}.*\\. Nothing was deleted: the series read as unchanged just afterwards\\.$`));
        assert.equal(puts.length, 1);
      });

      it(`a ${status} to ${which}, with something else stored: not confirmed, with the record`, async () => {
        const { client, puts } = makeServer(STORED, THURSDAYS, { onPut: (land, sent) => { land(sent.replace(/SUMMARY:Planning/, 'SUMMARY:Elsewhere')); return { status }; } });
        const result = await client.deleteCalendarEvent(UID, occurrence).catch((err: Error) => assert.fail(`refused: ${err.message}`));
        assert.match(result.occurrence?.failure ?? '', new RegExp(`^Not confirmed: the write that deletes .* gave an error \\(.*${status}.*\\), and after it the calendar server shows another occurrence of the series changed too, so what became of it is unknown; `));
        assert.equal(result.occurrence?.previousICalendar, `${STORED}\r\n`);
        assert.equal(puts.length, 1, 'what is stored may not be this call\'s write');
      });
    }
  }

  it('"Nothing was deleted" after the write carries the record, put back or never changed', async () => {
    await recovers(makeServer(STORED, THURSDAYS, { shows: (blocks, n) => (n === 0 ? blocks : reminded(blocks)) }).client.deleteCalendarEvent(UID, FOURTH), /^Nothing was deleted: .* The series was put back as it was\.$/);
    await recovers(makeServer(STORED, THURSDAYS, { onPut: () => ({ status: 204 }) }).client.deleteCalendarEvent(UID, FOURTH), /^Nothing was deleted: .* The series is stored as it was\.$/);
  });
});
