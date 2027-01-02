// Changing one occurrence of a repeating event (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { SeriesWriteError } from './caldav-record-write.js';
import { updateCalendarEventContent } from './caldav-write-text.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { property, without } from './testing/caldav-expansion.js';
import {
  accepted, ALARM, EVENT_URL, FOURTH, makeServer, putCount, putObject, record, SERIES, SYDNEY, THURSDAYS,
  UID, vevent, type ServerOptions,
} from './testing/caldav-occurrence-update-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

describe('update_calendar_event occurrence: the check after the write', () => {
  const data = record([SERIES]);
  const fields = { occurrence: FOURTH, title: 'New' };

  function carriesRecord(err: unknown, from: string) {
    assert.ok(err instanceof SeriesWriteError, `expected SeriesWriteError, got ${err}`);
    assert.equal(err.previousICalendar, `${from}\r\n`);
  }

  async function undone(change: UpdateEventFields, options: ServerOptions, why: RegExp) {
    const { client, dav, stored } = makeServer(data, THURSDAYS, options);
    await assert.rejects(() => client.updateCalendarEvent(UID, change), (err: Error) => {
      carriesRecord(err, data);
      assert.match(err.message, /^Nothing was changed: occurrence "2027-01-28T09:00:00" of "Planning" could not be changed as asked/);
      assert.match(err.message, why);
      assert.match(err.message, /The series was put back as it was\.$/);
      return true;
    });
    assert.equal(putCount(dav), 2);
    const restore = putObject(dav, 1);
    assert.equal(restore.calendarObject.data, data);
    assert.equal(restore.calendarObject.etag, '"v1"');
    assert.equal(restore.headers?.['Scheduling-Enabled'], 'F');
    assert.equal(stored(), data);
  }

  it('undoes a write after which the occurrence does not show the change', async () => {
    const why = /the calendar server does not show the change on it/;
    const dropped = { stores: (_: string, previous: string) => previous };
    for (const change of [
      { title: 'New' }, { description: 'New' }, { location: 'New' }, { transparency: 'free' },
      { start: '2027-01-28T09:30:00' }, { start: '2027-01-28T09:00:00', end: '2027-01-28T11:00:00' },
    ]) await undone({ occurrence: FOURTH, ...change }, dropped, why);
    // The title is right, and the start is not the one it had.
    await undone(fields, { stores: written => written.replace(`DTSTART;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270128T093000`) }, why);
  });

  it('a change of the zone alone, which the expansion cannot show, is judged on the stored record', async () => {
    const zone = { occurrence: FOURTH, start: '2027-01-28T07:00:00', end: '2027-01-28T08:00:00', timeZone: 'Asia/Tokyo' };
    const previous = { stores: (_: string, before: string) => before };
    await undone(zone, previous, /the calendar server does not show the change on it/);
    const { client, stored } = makeServer(data, THURSDAYS);
    assert.equal((await accepted(client.updateCalendarEvent(UID, zone))).unconfirmed, undefined);
    assert.match(stored(), /^DTSTART;TZID=Asia\/Tokyo:20270128T070000\r$/m);
    // Behind an error, the record says which of the two it was.
    const failed = (storesFailed: boolean) => makeServer(data, THURSDAYS, { statuses: [503], storesFailed }).client.updateCalendarEvent(UID, zone);
    assert.equal((await accepted(failed(true))).unconfirmed, undefined);
    await assert.rejects(() => failed(false), /The series read as unchanged just afterwards/);
    // Beside a part the expansion does show, too: a title, and a trailing space it is compared without.
    const keepsZone = (written: string) => written.replace(/^(DTSTART);TZID=Asia\/Tokyo:20270128T07/m, `$1;TZID=${SYDNEY}:20270128T09`);
    const spaced = record([[...SERIES.slice(0, -1), 'DESCRIPTION:Bring notes ', 'END:VEVENT']]);
    const partly: Array<[string, UpdateEventFields, (written: string) => string]> = [
      [data, { ...zone, title: 'New' }, keepsZone],
      [spaced, { occurrence: FOURTH, title: 'New', description: 'Bring notes' }, written => written.replace(/^DESCRIPTION:Bring notes\r$/m, 'DESCRIPTION:Bring notes \r')],
    ];
    for (const [from, change, stores] of partly) {
      assert.equal((await accepted(makeServer(from, THURSDAYS).client.updateCalendarEvent(UID, change))).unconfirmed, undefined);
      const kept = makeServer(from, THURSDAYS, { stores });
      const said = (await accepted(kept.client.updateCalendarEvent(UID, change))).unconfirmed?.failure ?? 'reported as done';
      assert.match(said, /^Not confirmed: .* neither the series as it was nor what was asked for/);
    }
    // Neither one nor the other is not taken for either.
    const other = makeServer(data, THURSDAYS, { stores: written => written.replace(/Asia\/Tokyo:20270128T07/, 'Asia/Seoul:20270128T07') });
    assert.match((await accepted(other.client.updateCalendarEvent(UID, zone))).unconfirmed?.failure ?? '', /^Not confirmed: .* neither the series as it was nor what was asked for/);
    assert.equal(putCount(other.dav), 1);
  });

  it('a series that follows the defaults is not undone where the expansion leaves out the line that says so', async () => {
    const follows = record([SERIES.flatMap(l => (l === 'BEGIN:VALARM' ? ['X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE', l] : l === 'END:VALARM' ? ['X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE', l] : [l]))]);
    const shows = (blocks: string[][]) => blocks.map(b => without(b, 'X-JMAP-USEDEFAULTALERTS'));
    // Reminders passed as they are stored are no change of them.
    for (const change of [fields, { ...fields, reminders: [{ amount: 15, unit: 'minutes' as const }] }]) {
      const { client, dav } = makeServer(follows, THURSDAYS, { shows });
      assert.equal((await accepted(client.updateCalendarEvent(UID, change))).unconfirmed, undefined);
      assert.equal(putCount(dav), 1);
    }
  });

  it('undoes a write after which the occurrence is gone', async () => {
    const why = /the calendar server no longer lists that occurrence/;
    await undone(fields, { stores: (_, previous) => previous.replace(`EXDATE;TZID=${SYDNEY}:20270121T090000`, `EXDATE;TZID=${SYDNEY}:20270128T090000`) }, why);
  });

  it('undoes a write that changed another occurrence, where it was or where it went', async () => {
    const why = /shows another occurrence of the series changed too/;
    const other = vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270204T090000`, `DTSTART;TZID=${SYDNEY}:20270204T090000`, 'DURATION:PT1H', 'SUMMARY:Wrong');
    await undone(beside, { stores: written => written.replace('END:VCALENDAR', [...other, 'END:VCALENDAR'].join('\r\n')) }, why);
    await undone(beside, { stores: written => written.replace('RRULE:FREQ=WEEKLY', `RRULE:FREQ=WEEKLY\r\nEXDATE;TZID=${SYDNEY}:20270204T090000`) }, why);
  });

  // Next to the following occurrence, so that one is in what the check reads.
  const beside = { occurrence: FOURTH, start: '2027-02-04T11:00:00' };
  const wrongTitle = (written: string) => written.replace(/SUMMARY:New/, 'SUMMARY:Wrong');

  it('puts the record back without an etag from the write only once a read shows this call\'s own write', async () => {
    await undone(fields, { noPutEtag: true, shows: blocks => blocks.map(b => b.map(wrongTitle)) }, /does not show the change on it/);
  });

  it('puts back a series that follows its calendar\'s defaults, whose default alarm and flag line the server rewrote', async () => {
    const mark = 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE';
    const flagged = (tag: string) => `X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN${tag}:TRUE`;
    const following = record([SERIES.flatMap(l => (l === 'BEGIN:VALARM' ? [flagged(';X-JMAP-ATAG=one'), l] : l === 'END:VALARM' ? [mark, l] : [l]))]);
    const rewrites = (written: string) => written.replace(/X-JMAP-ATAG=one/g, 'X-JMAP-ATAG=two').replace(/DESCRIPTION:Reminder/g, 'DESCRIPTION:Planning');
    const shows = (blocks: string[][], puts: number) => (puts === 0 ? blocks : blocks.map(b => b.map(wrongTitle)));
    const back = makeServer(following, THURSDAYS, { stores: rewrites, noPutEtag: true, shows });
    await assert.rejects(() => back.client.updateCalendarEvent(UID, fields), /The series was put back as it was\.$/);
    assert.equal(putCount(back.dav), 2);
    assert.equal(putObject(back.dav, 1).headers?.['X-Cyrus-rewrite-usedefaultalerts'], 'F', 'or the undo would end the defaults');
    // Any other difference may be someone else's: an alarm with no mark, another block's flag, another parameter.
    const others: Array<(written: string) => string> = [
      w => rewrites(w).replace(`${mark}\r\n`, ''), w => rewrites(w).replace('VALUE=BOOLEAN;X-JMAP-ATAG=two:TRUE', 'VALUE=BOOLEAN;X-JMAP-ATAG=two:FALSE'),
      w => rewrites(w).replace(`${mark}\r\n`, `${mark}\r\nACKNOWLEDGED:20270107T000000Z\r\n`), w => rewrites(w).replace('X-JMAP-ATAG=two', 'X-OTHER=1'), w => rewrites(w).replace('SEQUENCE:', 'X-THEIRS:1\r\nSEQUENCE:'),
    ];
    for (const stores of others) {
      const left = makeServer(following, THURSDAYS, { stores, noPutEtag: true, shows });
      assert.match((await accepted(left.client.updateCalendarEvent(UID, fields))).unconfirmed?.failure ?? '', /not shown to be put back/);
      assert.equal(putCount(left.dav), 1);
    }
  });

  it('counts the record as put back on what is then stored, not on the answer to that write', async () => {
    await undone(fields, { shows: blocks => blocks.map(b => b.map(wrongTitle)), statuses: [204, 503], storesFailed: true }, /does not show the change on it/);
  });

  it('puts nothing back where the server kept the record as it was', async () => {
    const { client, dav, stored } = makeServer(data, THURSDAYS, { stores: (_, previous) => previous, noPutEtag: true });
    await assert.rejects(() => client.updateCalendarEvent(UID, fields),
      /^SeriesWriteError: Nothing was changed: occurrence "2027-01-28T09:00:00" of "Planning" could not be changed as asked, because after the write the calendar server does not show the change on it\. The series is stored as it was\.$/);
    assert.equal(putCount(dav), 1);
    assert.equal(stored(), data);
  });

  it('never overwrites what another client wrote after it', async () => {
    const theirs: Array<[string, (stored: string) => string]> = [
      ['the same occurrence', stored => stored.replace('20270204T110000', '20270204T113000')],
      ['a neighbour', stored => stored.replace('END:VCALENDAR', [
        ...vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270204T090000`, `DTSTART;TZID=${SYDNEY}:20270204T090000`, 'DURATION:PT1H', 'SUMMARY:Theirs'),
        'END:VCALENDAR'].join('\r\n'))],
      ['the series title', stored => stored.replace('SUMMARY:Planning', 'SUMMARY:Theirs')],
    ];
    for (const [what, other] of theirs) {
      for (const noPutEtag of [false, true]) {
        const { client, dav, stored } = makeServer(data, THURSDAYS, { other, noPutEtag });
        const label = `${what}, ${noPutEtag ? 'no etag' : 'etag'}`;
        const result = await client.updateCalendarEvent(UID, beside).catch((err: Error) => assert.fail(`${label}: ${err.message}`));
        assert.equal(stored(), other(putObject(dav).calendarObject.data as string), label);
        assert.match(result.unconfirmed?.failure ?? '', /^Not as asked: .* was written, but .*was not shown to be put back/, label);
        assert.equal(result.unconfirmed?.previousICalendar, `${data}\r\n`);
        assert.equal(putCount(dav), noPutEtag ? 1 : 2, label);
      }
    }
  });

  it('says the change is still stored when it cannot be undone', async () => {
    const shows = (blocks: string[][]) => blocks.map(b => b.map(wrongTitle));
    const cases: ServerOptions[] = [{ statuses: [204, 503] }, { dropsRestore: 204 }, { dropsRestore: 202 }, { reread: 'fails' }, { noPutEtag: true, reread: 'fails' }, { noPutEtag: true, reread: 'no etag' }];
    for (const options of cases) {
      const { client, dav } = makeServer(data, THURSDAYS, { shows, ...options });
      const { unconfirmed } = await accepted(client.updateCalendarEvent(UID, fields));
      assert.match(unconfirmed!.failure, /^Not as asked: occurrence "2027-01-28T09:00:00" of "Planning" was written, but after the write the calendar server does not show the change on it, and the series was not shown to be put back as it was/);
      assert.equal(unconfirmed!.previousICalendar, `${data}\r\n`);
      assert.equal(putCount(dav), options.noPutEtag ? 1 : 2);
    }
  });

  it('undoes a change of reminders alone that the server dropped', async () => {
    await undone({ occurrence: FOURTH, reminders: [], replaceReminders: true }, { stores: (_, previous) => previous }, /does not show the change on it/);
  });

  it('is judged on the content alone, whatever the number and the stamps', async () => {
    const bare = (blocks: string[][]) => blocks.map(b => without(b, 'SEQUENCE', 'DTSTAMP', 'LAST-MODIFIED'));
    for (const change of [fields, { occurrence: FOURTH, reminders: [], replaceReminders: true }]) {
      assert.equal((await accepted(makeServer(data, THURSDAYS, { shows: bare }).client.updateCalendarEvent(UID, change))).unconfirmed, undefined);
      // The number and stamps say the write was stored, and what it changed does not.
      const renumbers = (_: string, previous: string) => previous.replace('SEQUENCE:3', 'SEQUENCE:4').replace(/DTSTAMP:\w+/, 'DTSTAMP:20991231T000000Z');
      await undone(change, { stores: renumbers }, /does not show the change on it/);
    }
  });

  it('counts the reminders of every occurrence it reads, but for the alarms that are the calendar\'s own', async () => {
    const neighbour = (blocks: string[][], edit: (line: string) => string) => blocks.map(b => (property(b, 'RECURRENCE-ID')?.endsWith('20270203T220000Z') ? b.map(edit) : b));
    const later = (l: string) => l.replace('-PT15M', '-PT20M');
    await undone(beside, { shows: (blocks, puts) => (puts === 1 ? neighbour(blocks, later) : blocks) }, /shows another occurrence of the series changed too/);
    // On a block that follows the defaults the marked alarm is the server's; that it still follows them is compared.
    const follows = [...SERIES.slice(0, SERIES.indexOf('BEGIN:VALARM')), 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE',
      ...ALARM.slice(0, -1), 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE', 'END:VALARM', 'END:VEVENT'];
    const on = (edit: (line: string) => string) => makeServer(record([follows]), THURSDAYS, { shows: (blocks, puts) => (puts === 1 ? blocks.map(b => b.map(edit)) : blocks) })
      .client.updateCalendarEvent(UID, fields);
    assert.equal((await accepted(on(later))).unconfirmed, undefined);
    await assert.rejects(() => on(l => l.replace(/(ALERTS;VALUE=BOOLEAN):TRUE/, '$1:FALSE')), /does not show the change on it/);
  });

  it('confirms nothing by an expansion that holds the occurrence twice', async () => {
    const other = (blocks: string[][]) => blocks.map(b => b.map(l => l.replace('SUMMARY:New', 'SUMMARY:Planning')));
    for (const second of [other, (blocks: string[][]) => blocks]) {
      const { client, dav } = makeServer(data, THURSDAYS, { shows: (blocks, puts) => (puts === 0 ? blocks : [...second(blocks), ...blocks]) });
      assert.match((await accepted(client.updateCalendarEvent(UID, fields))).unconfirmed?.failure ?? '', /^Not confirmed: .* the answer holds one occurrence more than once, so/);
      assert.equal(putCount(dav), 1);
    }
  });

  describe('a write whose answer was an error or was lost', () => {
    for (const status of [503, 'lost'] as const) {
      it(`${status}: is a success where the series then reads as asked`, async () => {
        const { client, dav } = makeServer(data, THURSDAYS, { statuses: [status], storesFailed: true });
        const result = await client.updateCalendarEvent(UID, beside).catch((err: Error) => assert.fail(err.message));
        assert.equal(result.unconfirmed, undefined);
        assert.equal(result.start?.time, '2027-02-04T11:00:00');
        assert.equal(putCount(dav), 1);
      });
      it(`${status}: fails where the series then reads as it did`, async () => {
        for (const change of [fields, beside, { occurrence: FOURTH, reminders: [], replaceReminders: true }]) {
          const { client, dav, windows } = makeServer(data, THURSDAYS, { statuses: [status] });
          await assert.rejects(() => client.updateCalendarEvent(UID, change), (err: Error) => {
            carriesRecord(err, data);
            assert.match(err.message, status === 'lost' ? /socket hang up/ : /^Failed to change one occurrence: server returned 503/);
            assert.match(err.message, /\. The series read as unchanged just afterwards, but the write may still land: check it with list_calendar_events before trying again\.$/);
            return true;
          });
          assert.equal(putCount(dav), 1);
          assert.equal(windows.length, change === beside ? 4 : 2, 'the series was read again');
        }
      });
      it(`${status}: is not confirmed otherwise, and nothing is undone`, async () => {
        const cases: Array<[ServerOptions, RegExp]> = [
          [{ stores: wrongTitle, storesFailed: true }, /the calendar server does not show the change on it/],
          [{ other: stored => stored.replace('SUMMARY:Planning', 'SUMMARY:Theirs') }, /the calendar server does not show the change on it/],
          [{ answers: () => { throw new Error('offline'); } }, /the read that would confirm it failed/],
          [{ answers: () => [{ url: EVENT_URL }] }, /the answer holds the series without any event data/],
        ];
        for (const [options, why] of cases) {
          const { client, dav } = makeServer(data, THURSDAYS, { statuses: [status], ...options });
          const { unconfirmed } = await client.updateCalendarEvent(UID, fields).catch((err: Error) => assert.fail(err.message));
          assert.match(unconfirmed!.failure, /^Not confirmed: the write that changes occurrence "2027-01-28T09:00:00" of "Planning" gave an error \(/);
          assert.match(unconfirmed!.failure, why);
          assert.equal(unconfirmed!.previousICalendar, `${data}\r\n`);
          assert.equal(putCount(dav), 1);
        }
      });
    }
  });

  it('reports a check that could not be made, and undoes nothing', async () => {
    const failures: Array<[ServerOptions['answers'], RegExp]> = [
      [() => { throw new Error('offline'); }, /but the read that would confirm it failed, so/],
      [() => [{ url: EVENT_URL }], /but the answer holds the series without any event data, so/],
    ];
    for (const [answers, why] of failures) {
      const { client, dav } = makeServer(data, THURSDAYS, { answers });
      const result = await client.updateCalendarEvent(UID, fields);
      assert.match(result.unconfirmed!.failure, /^Not confirmed: the change to occurrence "2027-01-28T09:00:00" of "Planning" was written/);
      assert.match(result.unconfirmed!.failure, why);
      assert.equal(putCount(dav), 1);
      const [text, extra] = updateCalendarEventContent(result, ' NOTE');
      assert.equal(text.text, `${result.unconfirmed!.failure} Event ID: "${UID}" NOTE`);
      assert.deepEqual(JSON.parse(extra.text), { previousICalendar: `${data}\r\n` });
    }
  });

  // A request sent twice on its way can be stored the first time and refused the second.
  describe('a write the server refused', () => {
    const both = record([SERIES, vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, `DTSTART;TZID=${SYDNEY}:20270128T140000`, 'DURATION:PT1H', 'SUMMARY:Dentist', 'DESCRIPTION:only copy', 'SEQUENCE:3')]);
    for (const status of [400, 403, 404, 409, 412, 429]) {
      for (const [which, occurrence] of [['an edited one', FOURTH], ['an unedited one', '2027-02-04T09:00:00']]) {
        const retitled = { occurrence, title: 'New' };
        it(`a ${status} to ${which}, stored all the same: a success without the record, and a retry has nothing to write`, async () => {
          const { client, dav } = makeServer(both, THURSDAYS, { statuses: [status], storesFailed: true });
          const result = await accepted(client.updateCalendarEvent(UID, retitled));
          assert.equal(result.unconfirmed, undefined);
          assert.equal(updateCalendarEventContent(result, '').length, 1, 'a success carries no record');
          assert.deepEqual((await client.updateCalendarEvent(UID, retitled)).unchanged, { of: 'occurrence' });
          assert.equal(putCount(dav), 1);
        });

        it(`a ${status} to ${which}, not stored: the refusal, with the record`, async () => {
          const { client, dav } = makeServer(both, THURSDAYS, { statuses: [status] });
          await assert.rejects(() => client.updateCalendarEvent(UID, retitled), (err: Error) => {
            carriesRecord(err, both);
            assert.match(err.message, new RegExp(`^Failed to change one occurrence: server returned ${status}.*\\. Nothing was changed: the series read as unchanged just afterwards\\.$`));
            return true;
          });
          assert.equal(putCount(dav), 1);
        });

        it(`a ${status} to ${which}, with something else stored: not confirmed, with the record`, async () => {
          const { client, dav } = makeServer(both, THURSDAYS, { statuses: [status], storesFailed: true, stores: wrongTitle });
          const { unconfirmed } = await accepted(client.updateCalendarEvent(UID, retitled));
          assert.match(unconfirmed?.failure ?? '', new RegExp(`^Not confirmed: the write that changes .* gave an error \\(.*${status}.*\\), and after it the calendar server does not show the change on it, so whether the change is stored is unknown; `));
          assert.equal(unconfirmed?.previousICalendar, `${both}\r\n`);
          assert.equal(putCount(dav), 1, 'what is stored may not be this call\'s write');
        });
      }
    }
  });

  it('plans an edited occurrence under its own title and current start', async () => {
    const edited = (start: string, summary: string) => vevent(`RECURRENCE-ID;TZID=${SYDNEY}:20270128T090000`, start, 'DURATION:PT1H', summary);
    const plan = async (start: string, summary: string) =>
      (await makeServer(record([SERIES, edited(start, summary)]), THURSDAYS).client.planCalendarUpdate(UID, { occurrence: FOURTH, location: 'x' })).occurrence;
    assert.deepEqual(await plan('DTSTART;TZID=Asia/Tokyo:20270129T140000', 'SUMMARY:Offsite\\, long'), { on: FOURTH, title: 'Offsite, long', now: '2027-01-29T16:00:00' });
    assert.deepEqual(await plan('DTSTART;VALUE=DATE:20270128', 'X-EXAMPLE:1'), { on: FOURTH, title: '', now: '2027-01-28' });
  });

  it('plans a write for the approval preview, and sends none', async () => {
    const { client, dav } = makeServer(data, THURSDAYS);
    const plan = await client.planCalendarUpdate(UID, { occurrence: '2027-01-27T22:00:00Z', reminders: [], replaceReminders: true });
    assert.equal(putCount(dav), 0);
    assert.deepEqual(plan.occurrence, { on: FOURTH, title: 'Planning' });
    assert.equal(plan.notify, false);
    assert.deepEqual(plan.guests, []);
    assert.equal(plan.reminders?.removed.length, 1);
  });
});
