// Repeating events with guests that this account organises: who is on what is stored, which
// requests go with scheduling on, and that nothing is written back once one of those has gone (#146).
// Rewrite `src/testing/series-requests.json` with `npx tsx scripts/series-requests-gen.mts`.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { approvalPreview } from './approval-preview.js';
import { SeriesWriteError } from './caldav-record-write.js';
import { type UpdateEventFields } from './caldav-write-results.js';
import { deleteCalendarEventContent, updateCalendarEventContent } from './caldav-write-text.js';
import { definitionOffsetMs } from './caldav-zone-offset.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { zoneOffsetMsAt } from './coerce.js';
import { generateVTimezone } from './vtimezone.js';
import { eventBlocks } from './testing/caldav-expansion.js';
import {
  EVENT_URL, LOGIN, SYDNEY, UID, at, inserted, lands, makeSeriesServer, peopleOf, record, vevent,
  type OnWrite, type SentWrite, type SeriesServerOptions,
} from './testing/caldav-series-server.js';
import { ANN, CALLS, FOURTH, ORGANIZER, OWN, RECOVERIES, SERIES, SINGLE, SIXTH, THURSDAYS, makeCall } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const recorded = JSON.parse(readFileSync(new URL('./testing/series-requests.json', import.meta.url), 'utf8'));
const PEOPLE = [ORGANIZER, ANN];
const BOB = 'ATTENDEE:mailto:bob@example.com';
const [ann, bob] = [{ email: 'ann@example.com' }, { email: 'bob@example.com' }];
const silent = (line: string) => line.replace('ATTENDEE', 'ATTENDEE;SCHEDULE-AGENT=NONE');
/** A guest's line as this server writes a new one. */
const asNew = (line: string) => line.replace(/(;SCHEDULE-AGENT=NONE)?:mailto/, ';RSVP=TRUE;PARTSTAT=NEEDS-ACTION$1:mailto');
const title = 'New';
const CAN_MAIL_AGAIN = /The guests may already have been mailed about it, and another try can mail them again\.$/;

const isMailing = ({ headers }: SentWrite) => !('Scheduling-Enabled' in headers) && !('Schedule-Reply' in headers);
/** The people on each block of a body, in one order. */
const people = (write: SentWrite) => eventBlocks(write.body!.join('\r\n')).map(block => peopleOf(block).sort());
const sorted = (...lines: string[]) => [...lines].sort();

function server(blocks: string[][], options: Partial<SeriesServerOptions> = {}) {
  return makeSeriesServer(record(blocks), { starts: THURSDAYS, ...options });
}
async function update(blocks: string[][], fields: UpdateEventFields, options: Partial<SeriesServerOptions> = {}) {
  const made = server(blocks, options);
  const result = await made.client.updateCalendarEvent(UID, fields);
  return { ...made, result, text: updateCalendarEventContent(result, '')[0].text };
}
const FOLLOWER = vevent(at('RECURRENCE-ID', '20270204T090000'), at('DTSTART', '20270204T090000'), 'DURATION:PT1H', 'SUMMARY:Planning', 'LOCATION:Room 2', 'SEQUENCE:3', ...PEOPLE);
const WITH_ANN = inserted(SERIES, ...PEOPLE);

describe('a repeating event with guests: what each scope sends', () => {
  for (const [name, call] of Object.entries(CALLS)) {
    it(`${name}: with scheduling on, which the result says`, async () => {
      const { writes, result, error } = await makeCall(call, { people: PEOPLE });
      assert.equal(error, undefined);
      assert.equal(result.unconfirmed, undefined);
      const isRemindersAlone = name === 'whole series, reminders';
      assert.deepEqual(writes.map(isMailing), writes.map(() => !isRemindersAlone));
      assert.deepEqual(writes.map(w => w.method), recorded[name].alone.filter((r: unknown) => typeof r !== 'string').map((w: SentWrite) => w.method));
      const reason = name === 'create' ? 'create' : isRemindersAlone ? 'quiet-fields' : 'mailed-guests';
      assert.deepEqual(result.scheduling, { notify: !isRemindersAlone, source: 'default', reason, role: 'organised', ...(name.endsWith(', time') ? { answersReset: 1 } : {}) });
      const [{ text }] = name.includes('delete') ? deleteCalendarEventContent(result, '') : updateCalendarEventContent({ eventId: UID, ...result }, '');
      assert.match(text, isRemindersAlone ? /Scheduling was suppressed, as always for a change to nothing but the reminders or free\/busy of a repeating event, or of one occurrence \(Scheduling-Enabled: F\)/ : /Scheduling was left on, by default[^:]*: the calendar server decides what to mail\./);
      // Every write to a stored series asks the server to leave its reminders as they are.
      for (const { method, headers } of writes.filter(w => w.method === 'update')) {
        assert.equal(headers['X-Cyrus-rewrite-usedefaultalerts'], name === 'repeat on' ? undefined : 'F', method);
      }
    });
  }

  for (const [name, call] of Object.entries({ ...CALLS, ...RECOVERIES })) {
    it(`${name}: with notify false, the requests of a series with no guests, undone where that one is`, async () => {
      const { requests, error } = await makeCall(call, { people: PEOPLE, notify: false });
      const bare = (list: Array<SentWrite | string>) => list.map(r => (typeof r === 'string' || !r.body ? r : { ...r, body: r.body.filter(line => !line.startsWith('ATTENDEE')) }));
      if (name === 'create') {
        // Create marks such guests silent and turns scheduling off, with a series or without.
        const [sent] = requests.slice(-1) as SentWrite[];
        assert.deepEqual(sent.headers, { 'Scheduling-Enabled': 'F' });
        assert.deepEqual(sent.body!.filter(line => !/^(ORGANIZER|ATTENDEE)/.test(line)), recorded[name].alone[0].body);
        return;
      }
      // An answer that is reset is one the listing cannot show.
      const rereads = name === 'one occurrence, time' ? [`read ${EVENT_URL}`] : [];
      assert.deepEqual(bare(requests), [...bare(recorded[name].organizer), ...rereads]);
      assert.equal(error !== undefined, name in RECOVERIES);
    });
  }

  it('the guests go with every record, the new series of a split included', async () => {
    for (const [name, call] of Object.entries(CALLS)) {
      const { writes } = await makeCall(call, { people: PEOPLE });
      for (const write of writes.filter(w => w.body && name !== 'create')) {
        people(write).forEach((lines, i) => {
          const isMoved = name === 'whole series, time' || (name === 'one occurrence, time' && i === 2);
          assert.deepEqual(lines, sorted(ORGANIZER, isMoved ? 'ATTENDEE;PARTSTAT=NEEDS-ACTION;RSVP=TRUE:mailto:ann@example.com' : ANN), name);
        });
      }
    }
  });
});

describe('nothing is written back once a request that can mail has gone', () => {
  const cases: Record<string, { first: RegExp; writes: string[] }> = {
    'one occurrence, the listing disagrees': {
      writes: ['update'],
      first: /^Not as asked: occurrence "2027-01-28T09:00:00" of "Planning" was written, but after the write the calendar server does not show the change on it\. What was written was left in place, since putting the series back could mail its guests as well; check it with list_calendar_events\. The guests/,
    },
    'one occurrence, delete, the listing disagrees': {
      writes: ['update'],
      first: /^Not confirmed: after the write that deletes occurrence "2027-01-28T09:00:00" of "Planning" the calendar server shows another occurrence of the series changed too\. What was written was left in place, /,
    },
    'from an occurrence, the new series is not stored as sent': {
      writes: ['create'],
      first: /^Not confirmed: the new series for the occurrence of [\s\S]* was sent, and what the calendar server now holds is not what was asked for\. The original series was not changed\. Look for event ID "\S+@fastmail-mcp" with get_calendar_event before trying again: /,
    },
    'from an occurrence, the original is not ended': {
      writes: ['create', 'update'],
      first: /^Not as asked: the new series for the occurrence of 2027-01-28T09:00:00 and every later one of "Planning" is stored, event ID "\S+@fastmail-mcp", but the original series was not ended before the occurrence of 2027-01-28T09:00:00 \(Failed to update calendar event: server returned 412\) and is stored as it was\. The new series was not removed again, because that would mail its guests too\. The occurrences from 2027-01-28T09:00:00 on are listed twice: to finish the change, call delete_calendar_event on the original with fromOccurrence "2027-01-28T09:00:00"; to go back, delete the new series with series: true\./,
    },
  };
  for (const [name, { first, writes: sent }] of Object.entries(cases)) {
    it(name, async () => {
      const { writes, result, error } = await makeCall(RECOVERIES[name], { people: PEOPLE });
      assert.equal(error, undefined);
      assert.deepEqual(writes.map(w => w.method), sent);
      assert.ok(writes.every(isMailing));
      const { failure, previousICalendar } = result.unconfirmed ?? result.occurrence;
      assert.match(failure, first);
      assert.match(failure, CAN_MAIL_AGAIN);
      assert.equal(previousICalendar.trim(), record([WITH_ANN, inserted(OWN, ...PEOPLE)]));
      assert.equal(result.scheduling.notify, true);
    });
  }

  it('an occurrence still listed after its delete stays deleted in the record, and the result says both', async () => {
    const { client, writes } = server([WITH_ANN], { onWrite: () => ({ status: 204 }) });
    const { occurrence } = await client.deleteCalendarEvent(UID, FOURTH);
    assert.equal(writes.length, 1);
    assert.match(occurrence!.failure!, /^Not removed: the calendar server still lists occurrence [\s\S]* after the write\. What was written was left in place, [\s\S]* It may now carry an exclusion for 2027-01-28T09:00:00 \(written in zone "Australia\/Sydney"\), which may have removed a different occurrence\. The guests/);
    assert.match(occurrence!.failure!, CAN_MAIL_AGAIN);
  });

  const lost = (isStored: boolean): OnWrite => (land) => { if (isStored) land(); throw new Error('socket hang up'); };
  const scopes: Record<string, (client: ReturnType<typeof server>['client'], notify?: boolean) => Promise<any>> = {
    'whole series': (client, notify) => client.updateCalendarEvent(UID, { series: true, title, notify }),
    'whole series, delete': (client, notify) => client.deleteCalendarEvent(UID, undefined, notify, { series: true }),
    'one occurrence': (client, notify) => client.updateCalendarEvent(UID, { occurrence: FOURTH, title, notify }),
    'one occurrence, delete': (client, notify) => client.deleteCalendarEvent(UID, FOURTH, notify),
    'from an occurrence, delete': (client, notify) => client.deleteCalendarEvent(UID, undefined, notify, { fromOccurrence: FOURTH }),
  };
  for (const [name, call] of Object.entries(scopes)) {
    it(`${name}: an answer lost with nothing stored says the guests may have been mailed, and only then`, async () => {
      const failure = async (notify?: boolean, onWrite = lost(false)) => {
        const made = server([WITH_ANN], { onWrite });
        const err = await call(made.client, notify).then(() => assert.fail('no error'), (e: Error) => e);
        assert.ok(err instanceof SeriesWriteError, `${err}`);
        assert.equal(made.writes.length, 1);
        return err.message;
      };
      assert.match(await failure(), /may still land: check it with list_calendar_events before trying again\. The guests/);
      assert.match(await failure(), CAN_MAIL_AGAIN);
      assert.doesNotMatch(await failure(false), /guests/);
      // One refused, with a read that shows the series as it was, mailed no one.
      assert.doesNotMatch(await failure(undefined, () => ({ status: 412 })), /guests/);
    });

    it(`${name}: a write that cannot be told done or not done`, async () => {
      const garbles: OnWrite = (land, sent) => { land(sent.replaceAll('DTSTART;TZID=Australia/Sydney:20270107T090000', 'DTSTART;TZID=Australia/Sydney:20270107T100000')); return { status: 204 }; };
      const made = server([WITH_ANN], name === 'whole series, delete' ? { onRead: () => ({ status: 503, body: '' }) } : { onWrite: garbles, shows: (blocks, n) => (n ? blocks.map(b => b.map(l => l.replace('SUMMARY:', 'SUMMARY:x'))) : blocks) });
      const result = await call(made.client).catch((e: Error) => ({ unconfirmed: { failure: e.message } }));
      assert.equal(made.writes.length, 1);
      assert.match((result.unconfirmed ?? result.occurrence ?? result.series ?? result.from).failure, CAN_MAIL_AGAIN);
    });
  }

  it('a refused write that was stored on its first way there is told as done', async () => {
    const { client } = server([WITH_ANN], { onWrite: (land) => { land(); return { status: 412 }; } });
    await assert.doesNotReject(async () => assert.equal((await client.updateCalendarEvent(UID, { series: true, title })).unconfirmed, undefined));
  });

  it('one occurrence: a reading that fails, after a success or an error, says so with the clause', async () => {
    for (const [name, call] of Object.entries(scopes).filter(([scope]) => scope.startsWith('one occurrence'))) {
      for (const onWrite of [lands, lost(true)]) {
        const made = server([WITH_ANN], { onWrite, shows: (blocks, n) => { if (n) throw new Error('offline'); return blocks; } });
        const result = await call(made.client);
        const { failure } = result.unconfirmed ?? result.occurrence;
        assert.match(failure, onWrite === lands ? /^Not confirmed: the (change|series) / : /^Not confirmed: the write that (changes|deletes) .* gave an error/, name);
        assert.match(failure, CAN_MAIL_AGAIN, name);
      }
    }
  });

  describe('an event with guests made to repeat', () => {
    const once = inserted(SINGLE, ...PEOPLE);
    const repeat = (onWrite: OnWrite, options: Partial<SeriesServerOptions> = {}, fields: UpdateEventFields = {}) => update([once], { recurrenceRule: { frequency: 'weekly' }, ...fields }, { onWrite, ...options });
    const mailed = / Its guests may already have been mailed about it, and another try can mail them again: look for it with list_calendar_events first\.$/;
    it('a lost answer is read back: done, still as it was, or not known', async () => {
      await assert.doesNotReject(async () => assert.equal((await repeat(lost(true))).result.scheduling?.notify, true));
      const cases: Array<[OnWrite, Partial<SeriesServerOptions>, RegExp]> = [
        [lost(false), {}, /^CalDAV request failed: "socket hang up"\. The event read as unchanged just afterwards, but the write may still land\./],
        [lost(true), { onRead: () => ({ status: 503, body: '' }) }, /^CalDAV request failed: "socket hang up", and the read that would show it failed, so whether the event is stored as asked is unknown\./],
        [(land, sent) => { land(sent.replace('SUMMARY:Once', 'SUMMARY:Other')); return { status: 502 }; }, {}, /server returned 502, and what the calendar server now holds is neither /],
      ];
      for (const [onWrite, options, pattern] of cases) {
        await assert.rejects(() => repeat(onWrite, options), (err: Error) => {
          assert.ok(err instanceof SeriesWriteError);
          assert.match(err.message, pattern);
          assert.match(err.message, mailed);
          assert.equal(err.previousICalendar.trim(), record([once]));
          return true;
        });
      }
    });
    it('a refusal that left it as it was mailed no one, and with notify false nothing is read', async () => {
      await assert.rejects(() => repeat(() => ({ status: 412 })), /^Error: Failed to update calendar event: server returned 412$/);
      const { requests } = await repeat(lands);
      assert.equal(typeof requests.at(-1), 'object', 'nothing is read after a success');
      await assert.rejects(() => repeat(lost(false), {}, { notify: false }), /^Error: CalDAV request failed: "socket hang up"$/);
    });
  });

  it('a read that fails after the write says so with the clause', async () => {
    const { text, writes } = await update([WITH_ANN], { series: true, title }, { onRead: () => ({ status: 503, body: '' }) });
    assert.equal(writes.length, 1);
    assert.match(text, /^Not confirmed: the update of every occurrence of "Planning" was sent, and the read that would show it failed, so whether it was done is unknown; check it with list_calendar_events\. The guests may already have been mailed about it, and another try can mail them again\. Event ID: "series-146@example\.com"\. Scheduling was left on/);
  });

  it('a split whose original cannot be shown to have ended names both series', async () => {
    const { result, writes } = await update([WITH_ANN], { fromOccurrence: FOURTH, title }, { onWrite: (land, sent, write) => (write.method === 'update' ? lost(false)(land, sent, write) : lands(land, sent, write)) });
    assert.deepEqual(writes.map(w => w.method), ['create', 'update']);
    assert.match(result.unconfirmed!.failure, /^Not confirmed: the new series [\s\S]* is stored, event ID "/);
    assert.match(result.unconfirmed!.failure, CAN_MAIL_AGAIN);
  });
});

describe('what can be known before a write that can mail is checked before it', () => {
  it('a split is not begun where the original has been changed meanwhile, or cannot be read', async () => {
    for (const [data, why] of [[record([inserted(WITH_ANN, 'LOCATION:Room 9')]), /was changed by someone else while this call was made, so nothing was sent\. Make the call again\.$/], [undefined, /could not be read again just before the change, so nothing was sent\.$/]] as const) {
      const made = server([WITH_ANN], { onRead: () => (data === undefined ? { status: 503, body: '' } : undefined) });
      if (data !== undefined) {
        const list = (made.client as any).client.fetchCalendarObjects;
        (made.client as any).client.fetchCalendarObjects = async (p: any) => { if (p.objectUrls) made.held.set(EVENT_URL, { data, etag: '"v9"' }); return list(p); };
      }
      await assert.rejects(() => made.client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, title }), (err: Error) => {
        assert.ok(err instanceof SeriesWriteError);
        assert.match(err.message, /^Nothing was changed: "Planning" /);
        assert.match(err.message, why);
        return true;
      });
      assert.deepEqual(made.writes, []);
    }
  });

  // An offset a whole day out puts the server's occurrences at the same clock on another date.
  const contradicted = (blocks: string[][]) => record(blocks, ['BEGIN:VTIMEZONE', `TZID:${SYDNEY}`, 'BEGIN:STANDARD', 'DTSTART:19700101T000000', 'TZOFFSETFROM:-1300', 'TZOFFSETTO:-1300', 'END:STANDARD', 'END:VTIMEZONE']);
  it('one occurrence of a series whose stored zone definition says another offset is refused, unless no one is mailed', async () => {
    const refusal = /cannot be (changed|deleted) here: the time zone definition stored on it does not agree with "Australia\/Sydney", so the calendar server could take the change for another occurrence and mail its guests about that\. With notify: false it is made, checked, and undone if it went wrong\. Nothing was (changed|deleted)\.$/;
    for (const notify of [undefined, false]) {
      const made = makeSeriesServer(contradicted([WITH_ANN]), { starts: THURSDAYS });
      const calls = [() => made.client.updateCalendarEvent(UID, { occurrence: FOURTH, title, notify }), () => made.client.deleteCalendarEvent(UID, SIXTH, notify)];
      for (const call of calls) await (notify === undefined ? assert.rejects(call, refusal) : call());
      assert.equal(made.writes.length, notify === undefined ? 0 : 2);
    }
    const guestless = makeSeriesServer(contradicted([SERIES]), { starts: THURSDAYS });
    await guestless.client.deleteCalendarEvent(UID, FOURTH);
  });

  it('the offset compared is the one the definition gives on that day', async () => {
    const part = (kind: string, start: string, from: string, to: string, ...rule: string[]) => [`BEGIN:${kind}`, `DTSTART:${start}`, ...rule, `TZOFFSETFROM:${from}`, `TZOFFSETTO:${to}`, `END:${kind}`];
    const definition = (...parts: string[][]) => ['BEGIN:VTIMEZONE', `TZID:${SYDNEY}`, ...parts.flat(), 'END:VTIMEZONE'];
    const isTaken = async (parts: string[], clock = FOURTH, starts = THURSDAYS) => {
      const made = makeSeriesServer(record([WITH_ANN], parts), { starts });
      return made.client.updateCalendarEvent(UID, { occurrence: clock, title }).then(() => true, (err: Error) => { assert.match(err.message, /does not agree with/); assert.deepEqual(made.writes, []); return false; });
    };
    const later = definition(part('STANDARD', '19700101T000000', '-1300', '-1300'), part('STANDARD', '20400101T000000', '-1300', '+1100'));
    assert.equal(await isTaken(later), false);
    // Before 2008 Sydney's clocks went back on the last Sunday of March.
    const old = definition(part('STANDARD', '19700329T030000', '+1100', '+1000', 'RRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=-1SU'), part('DAYLIGHT', '19701025T020000', '+1000', '+1100', 'RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU'));
    const [april, starts] = ['2027-04-01T09:00:00', [...THURSDAYS, '20270401T090000']];
    assert.deepEqual([await isTaken(old), await isTaken(old, april, starts), await isTaken(record([]).split('\r\n').slice(2, -1), april, starts)], [true, false, true]);
    // A rule that cannot be worked out here.
    assert.equal(await isTaken(definition(part('STANDARD', '19700101T000000', '+1100', '+1100', 'RRULE:FREQ=MONTHLY'))), false);
  });

  it('reads every definition this server writes, and the forms other clients do', () => {
    const [from, to] = [Date.UTC(2026, 0, 1), Date.UTC(2032, 0, 1)];
    for (const zone of [SYDNEY, 'America/New_York', 'Europe/London', 'Europe/Dublin', 'Asia/Kolkata', 'Australia/Lord_Howe', 'America/Santiago', 'Africa/Casablanca', 'Asia/Jerusalem', 'Pacific/Auckland', 'America/Nuuk']) {
      for (const endless of [true, false]) {
        const written = generateVTimezone(zone, from, to, '\n', endless);
        for (let ms = from; ms <= to; ms += 5 * 86_400_000 + 3_600_000) assert.equal(definitionOffsetMs(written, ms), zoneOffsetMsAt(ms, zone), `${zone} ${new Date(ms).toISOString()}`);
      }
    }
    const offsetOn = (rule: string, day: string) => definitionOffsetMs(['BEGIN:VTIMEZONE', 'BEGIN:STANDARD', 'DTSTART:20000101T000000', 'TZOFFSETFROM:+0000', 'TZOFFSETTO:+0000', 'END:STANDARD',
      'BEGIN:DAYLIGHT', 'DTSTART:20000312T020000', rule, 'TZOFFSETFROM:+0000', 'TZOFFSETTO:+0100', 'END:DAYLIGHT', 'END:VTIMEZONE'].join('\n'), Date.parse(`${day}T12:00:00Z`));
    assert.deepEqual([offsetOn('RDATE:20050101T000000,20100101T000000', '2000-03-01'), offsetOn('RRULE:FREQ=YEARLY;BYMONTH=3;BYMONTHDAY=8,9,10,11,12,13,14;BYDAY=SU', '2005-01-01')], [0, 3_600_000]);
    for (const rule of ['RRULE:FREQ=YEARLY;BYDAY=20SU', 'RRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=2SU;COUNT=4', 'RRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=SU', 'RDATE;VALUE=PERIOD:x', 'RRULE:FREQ=YEARLY;INTERVAL=2;BYMONTH=3;BYDAY=2SU']) assert.equal(offsetOn(rule, '2027-01-01'), undefined, rule);
    assert.equal(offsetOn('X-A:1', '1999-01-01'), undefined);
  });
});

describe('a server that writes on what it is sent as it mails', () => {
  // Derived from the Cyrus source: `check_changes` and `update_attendee_status` in http_caldav_sched.c.
  const mails: OnWrite = (land, sent) => {
    land(sent.replace(/^SEQUENCE:(\d+)/gm, (_, n) => `SEQUENCE:${Number(n) + 1}`)
      .replace(/^ATTENDEE(?!.*PARTSTAT)(.*):mailto/gm, 'ATTENDEE$1;PARTSTAT=NEEDS-ACTION;SCHEDULE-STATUS="1.1":mailto'));
    return { status: 204 };
  };
  it('has done what was asked', async () => {
    const calls: UpdateEventFields[] = [
      { series: true, title }, { series: true, participants: [ann, bob] }, { occurrence: FOURTH, participants: [ann, bob] },
      { occurrence: FOURTH, title, participants: [bob] }, { fromOccurrence: FOURTH, participants: [bob] },
    ];
    for (const fields of calls) assert.equal((await update([WITH_ANN], fields, { onWrite: mails })).result.unconfirmed, undefined, JSON.stringify(fields));
    assert.equal((await server([WITH_ANN], { onWrite: mails }).client.deleteCalendarEvent(UID, FOURTH)).occurrence?.failure, undefined);
  });
  it('but one that leaves a guest off has not', async () => {
    const drops: OnWrite = (land, sent) => { land(sent.replace(/ATTENDEE[^\r]*bob@example\.com\r\n/g, '')); return { status: 204 }; };
    for (const fields of [{ series: true }, { occurrence: FOURTH }, { occurrence: FOURTH, title }]) {
      assert.match((await update([WITH_ANN], { ...fields, participants: [ann, bob] }, { onWrite: drops })).result.unconfirmed?.failure ?? 'done', /^Not confirmed/);
    }
  });
});

describe('changing who is on a repeating event', () => {
  const numbers = (write: SentWrite) => eventBlocks(write.body!.join('\r\n')).map(b => b.find(l => l.startsWith('SEQUENCE')));

  it('one occurrence gets a list of its own, whoever stays keeping their answer', async () => {
    const { writes: [sent] } = await update([WITH_ANN], { occurrence: FOURTH, participants: [ann, bob] });
    assert.deepEqual(people(sent), [sorted(...PEOPLE), sorted(...PEOPLE, asNew(BOB))]);
    // The series already has an exclusion, so this first edit does not raise the number.
    assert.deepEqual(numbers(sent), ['SEQUENCE:3', 'SEQUENCE:3']);
    assert.ok(isMailing(sent));
  });

  it('on one edited before it raises the number, as any field but reminders does', async () => {
    const { writes: [sent] } = await update([WITH_ANN, inserted(OWN, ...PEOPLE)], { occurrence: SIXTH, participants: [bob] });
    assert.deepEqual(people(sent), [sorted(...PEOPLE), sorted(ORGANIZER, asNew(BOB))]);
    assert.deepEqual(numbers(sent), ['SEQUENCE:4', 'SEQUENCE:4']);
  });

  it('taking every guest off one occurrence leaves its organizer and this account, and no exclusion', async () => {
    const own = `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${LOGIN}`;
    const { writes: [sent] } = await update([inserted(SERIES, ORGANIZER, own, ANN)], { occurrence: FOURTH, participants: [] });
    assert.deepEqual(people(sent)[1], sorted(ORGANIZER, own));
    assert.equal(sent.body!.filter(l => l.startsWith('EXDATE')).length, 1);
  });

  it('a new list of the series reaches the edited occurrences that had the old one', async () => {
    const own = inserted(OWN, ORGANIZER, ANN, 'ATTENDEE:mailto:cat@example.com');
    const { writes: [sent] } = await update([WITH_ANN, FOLLOWER, own], { series: true, participants: [ann, bob] });
    assert.deepEqual(people(sent), [sorted(...PEOPLE, asNew(BOB)), sorted(...PEOPLE, asNew(BOB)), sorted(ORGANIZER, ANN, 'ATTENDEE:mailto:cat@example.com')]);
    assert.deepEqual(numbers(sent), ['SEQUENCE:4', 'SEQUENCE:4', 'SEQUENCE:4']);
    const gone = await update([WITH_ANN, FOLLOWER, own], { series: true, participants: [] });
    assert.deepEqual(people(gone.writes[0]), [[ORGANIZER], [ORGANIZER], sorted(ORGANIZER, ANN, 'ATTENDEE:mailto:cat@example.com')]);
  });

  it('a new list of the series does not reach an edited occurrence with one guest whose address holds a line break between the two', async () => {
    const one = 'ATTENDEE:mailto:ann@example.com%0Abob@example.com';
    const { writes: [sent] } = await update([inserted(WITH_ANN, BOB), inserted(OWN, ORGANIZER, one)], { series: true, participants: [ann], notify: false });
    assert.deepEqual(people(sent), [sorted(...PEOPLE), sorted(ORGANIZER, one)]);
  });

  it('the first guests are invited, with this account as organizer on every block', async () => {
    const [organizer, accepted] = [`ORGANIZER;CN=${LOGIN}:mailto:${LOGIN}`, `ATTENDEE;CN=${LOGIN};PARTSTAT=ACCEPTED:mailto:${LOGIN}`];
    const whole = await update([SERIES, OWN], { series: true, participants: [{ ...bob, name: 'Bob' }] });
    const lines = sorted(organizer, accepted, asNew('ATTENDEE;CN=Bob:mailto:bob@example.com'));
    assert.deepEqual(people(whole.writes[0]), [lines, lines]);
    assert.deepEqual(whole.result.scheduling, { notify: true, source: 'default', reason: 'create', role: 'organised' });
    // The server mails for a record only where its first block names an organizer.
    const one = await update([SERIES, OWN], { occurrence: FOURTH, participants: [bob] });
    assert.deepEqual(people(one.writes[0]), [[organizer], [organizer], sorted(organizer, accepted, asNew(BOB))]);
    assert.ok(isMailing(one.writes[0]));
    const unasked = await update([SERIES], { series: true, participants: [bob], notify: false });
    assert.deepEqual(people(unasked.writes[0]), [sorted(organizer, asNew(silent(BOB)))]);
    const ownLine = await update([inserted(SERIES, ORGANIZER)], { series: true, participants: [bob] });
    assert.deepEqual(people(ownLine.writes[0]), [sorted(ORGANIZER, `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${LOGIN}`, asNew(BOB))]);
  });

  it('a block without the organizer gets it with every write that can mail', async () => {
    const [bare, own] = [SERIES, inserted(OWN, ORGANIZER, ANN)];
    const early = vevent(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '20270114T093000'), 'DURATION:PT1H', 'SUMMARY:x', 'SEQUENCE:3', ORGANIZER, ANN);
    const calls: Array<(client: ReturnType<typeof server>['client'], notify?: boolean) => Promise<unknown>> = [
      (client, notify) => client.updateCalendarEvent(UID, { series: true, title, notify }), (client, notify) => client.updateCalendarEvent(UID, { occurrence: SIXTH, title, notify }),
      (client, notify) => client.deleteCalendarEvent(UID, SIXTH, notify), (client, notify) => client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, title, notify }),
      (client, notify) => client.deleteCalendarEvent(UID, undefined, notify, { fromOccurrence: FOURTH }),
    ];
    for (const [i, call] of calls.entries()) {
      const mailing = server([bare, early, own]);
      await call(mailing.client);
      for (const write of mailing.writes) {
        assert.ok(isMailing(write));
        assert.ok(people(write).every(lines => lines.includes(ORGANIZER)), `call ${i}`);
      }
      const quiet = server([bare, early, own]);
      await call(quiet.client, false);
      assert.deepEqual(people(quiet.writes.at(-1)!)[0], [], `call ${i}, no mail`);
    }
    // A block given a list gets the organizer with it, mail or none.
    const listed = await update([bare, own], { series: true, participants: [bob], notify: false });
    assert.deepEqual(people(listed.writes[0])[0], sorted(ORGANIZER, asNew(silent(BOB))));
  });

  it('a new guest is refused where the login is not an address of this account, or theirs is not an address', async () => {
    const made = server([SERIES], { addresses: ['alias@example.com'] });
    for (const scope of [{ series: true }, { occurrence: FOURTH }, { fromOccurrence: FOURTH }]) {
      await assert.rejects(() => made.client.updateCalendarEvent(UID, { ...scope, participants: [bob] }), /login|calendar addresses/i);
      await assert.rejects(() => update([WITH_ANN], { ...scope, participants: [{ email: 'bob@example.com\r\nX:1' }] }), /InvalidInputError/);
    }
    assert.deepEqual(made.writes, []);
  });

  it('a long guest line is folded', async () => {
    const guest = { email: 'bob@example.com', name: 'Bob '.repeat(30).trim() };
    for (const scope of [{ series: true }, { occurrence: FOURTH }]) {
      const { held } = await update([WITH_ANN], { ...scope, participants: [ann, guest] });
      const lines = held.get(EVENT_URL)!.data.split('\r\n');
      assert.ok(lines.some(line => line.startsWith('ATTENDEE;CN=Bob')));
      assert.ok(lines.every(line => Buffer.byteLength(line) <= 75));
    }
  });

  it('with notify false a new guest is marked silent, and one who was invited is left as stored', async () => {
    const { writes: [sent], result, text } = await update([WITH_ANN, FOLLOWER], { series: true, participants: [ann, bob], notify: false });
    assert.deepEqual(people(sent), Array(2).fill(sorted(...PEOPLE, asNew(silent(BOB)))));
    assert.deepEqual(result.scheduling, { notify: false, source: 'caller', role: 'organised', silentGuests: 1 });
    assert.match(text, /1 guest was written silent, so later changes do not mail them either/);
    assert.equal(sent.headers['Scheduling-Enabled'], 'F');
  });

  it('notify true invites the silent ones of what the call names, and is a change by itself', async () => {
    const quiet = [inserted(SERIES, ORGANIZER, silent(BOB)), inserted(OWN, ORGANIZER, silent(BOB))];
    const whole = await update(quiet, { series: true, notify: true });
    assert.equal(whole.writes.length, 1);
    assert.deepEqual(people(whole.writes[0]), Array(2).fill(sorted(ORGANIZER, BOB)));
    assert.deepEqual(whole.result.scheduling, { notify: true, source: 'caller', role: 'organised', unsilenced: 1 });
    const one = await update(quiet, { occurrence: SIXTH, notify: true });
    assert.deepEqual(people(one.writes[0]), [sorted(ORGANIZER, silent(BOB)), sorted(ORGANIZER, BOB)]);
    assert.deepEqual([whole, one].map(({ writes }) => isMailing(writes[0])), [true, true]);
    // Left out, a series whose guests are all silent mails no one.
    const left = await update(quiet, { series: true, title });
    assert.deepEqual(left.result.scheduling, { notify: false, source: 'default', reason: 'no-mailed-guests', role: 'organised' });
    assert.ok(!isMailing(left.writes[0]));
    for (const fields of [{ series: true, notify: true }, { occurrence: FOURTH, notify: true }]) {
      await assert.rejects(() => update([WITH_ANN], fields), /^InvalidInputError: Nothing to change on that (series|occurrence): pass [\s\S]*participants[\s\S]* notify by itself is a change only when it is true and a guest is marked silent\.$/);
    }
    await assert.rejects(() => update(quiet, { fromOccurrence: FOURTH, notify: true }), /Nothing to change from that occurrence on: .* notify by itself changes nothing here\.$/);
  });

  it('the list as it stands, in any order, writes nothing; another name for a guest does', async () => {
    const stored = [inserted(WITH_ANN, BOB)];
    for (const scope of [{ series: true }, { occurrence: FOURTH }]) {
      const same = await update(stored, { ...scope, participants: [bob, ann, { email: LOGIN }] });
      assert.deepEqual([same.writes.length, same.result.unchanged !== undefined, same.result.scheduling], [0, true, undefined]);
    }
    const { writes: [sent] } = await update(stored, { series: true, participants: [{ ...ann, name: 'Ann' }, bob] });
    assert.deepEqual(people(sent), [sorted(ORGANIZER, 'ATTENDEE;CN=Ann;PARTSTAT=ACCEPTED:mailto:ann@example.com', BOB)]);
  });

  it('lines as the web app writes them, folded, are kept with all that is on them at every scope', async () => {
    const own = `ATTENDEE;CN=Owner;PARTSTAT=ACCEPTED;RSVP=FALSE:mailto:${LOGIN}`;
    const folded = ['ATTENDEE;CN="Guest, With A Long Name";CUTYPE=INDIVIDUAL;PARTSTAT=NEEDS-ACTI', ' ON;RSVP=TRUE;X-NOTE=1:mailto:a.rather.long.address@example.com'];
    const blocks = [inserted(SERIES, ORGANIZER, own, ...folded), inserted(OWN, ORGANIZER, own, ...folded)];
    const listed = { email: 'a.rather.long.address@example.com' };
    const calls: UpdateEventFields[] = [
      { series: true, title }, { series: true, participants: [listed, bob] }, { occurrence: FOURTH, participants: [listed, bob] },
      { occurrence: SIXTH, title }, { fromOccurrence: FOURTH, participants: [listed, bob] }, { series: true, clearFields: ['recurrenceRule'] },
    ];
    for (const fields of calls) {
      const { writes, result } = await update(blocks, fields);
      assert.equal(result.unconfirmed, undefined);
      for (const { body } of writes) {
        const data = body!.join('\r\n');
        assert.equal(data.split(`${folded[0]}${folded[1].slice(1)}`).length, data.split('BEGIN:VEVENT').length, JSON.stringify(fields));
        assert.equal(data.split(own).length, data.split('BEGIN:VEVENT').length);
      }
    }
    for (const call of [[SIXTH], [undefined, undefined, { fromOccurrence: FOURTH }], [undefined, undefined, { series: true }]] as const) {
      const { client, writes } = server(blocks);
      await client.deleteCalendarEvent(UID, ...call);
      assert.deepEqual(writes.map(isMailing), [true]);
    }
  });

  it('goes with an event made to repeat, one that stops, and the later part of a split', async () => {
    const on = await update([SINGLE], { recurrenceRule: { frequency: 'weekly' }, participants: [bob] });
    assert.ok(isMailing(on.writes[0]));
    assert.ok(people(on.writes[0])[0].includes(asNew(BOB)));
    const off = await update([WITH_ANN, OWN], { series: true, clearFields: ['recurrenceRule'], participants: [bob] });
    assert.deepEqual(people(off.writes[0]), [sorted(ORGANIZER, asNew(BOB))]);
    const later = await update([WITH_ANN], { fromOccurrence: FOURTH, participants: [bob] });
    assert.deepEqual(later.writes.map(w => people(w)[0]), [sorted(ORGANIZER, asNew(BOB)), sorted(...PEOPLE)]);
    assert.ok(later.writes.every(isMailing));
    assert.match(later.text, /now ends on 2027-01-27T09:00:00\.[^:]* Scheduling was left on/);
  });

  it('a guest line that cannot be read refuses a new list, and nothing else', async () => {
    const odd = [inserted(SERIES, ORGANIZER, 'ATTENDEE;CN="unclosed:mailto:bob@example.com')];
    for (const scope of [{ series: true }, { occurrence: FOURTH }]) {
      await assert.rejects(() => update(odd, { ...scope, participants: [ann] }), /is stored in a malformed form, so this server will not change it/);
      assert.equal((await update(odd, { ...scope, title })).writes.length, 1);
    }
  });
});

describe('when notify is left out, what the call names decides', () => {
  const day = 86_400_000;
  const after = (clock: string) => Date.parse(`${clock}T00:00:00Z`) + day;
  const COUNTED = inserted(SERIES.map(l => (l.startsWith('RRULE') ? 'RRULE:FREQ=WEEKLY;COUNT=8' : l)), ...PEOPLE);

  it('one occurrence that has ended mails no one, whatever is still to come, and its own end counts', async () => {
    const now = after('2027-01-28');
    for (const [occurrence, blocks, notify] of [[FOURTH, [WITH_ANN], false], [SIXTH, [WITH_ANN], true], [FOURTH, [WITH_ANN, vevent(at('RECURRENCE-ID', '20270128T090000'), at('DTSTART', '20270205T090000'), 'DURATION:PT1H', 'SUMMARY:x', 'SEQUENCE:3', ...PEOPLE)], true]] as const) {
      const changed = await update([...blocks], { occurrence, title }, { now });
      const gone = await server([...blocks], { now }).client.deleteCalendarEvent(UID, occurrence);
      const scheduling = { notify, source: 'default', reason: notify ? 'mailed-guests' : 'occurrence-ended', role: 'organised' };
      assert.deepEqual([changed.result.scheduling, gone.scheduling], [scheduling, scheduling]);
      assert.equal(isMailing(changed.writes[0]), notify);
    }
    // Moved to a time still to come, it is judged there.
    assert.equal((await update([WITH_ANN], { occurrence: FOURTH, start: '2027-02-05T09:00:00', end: '2027-02-05T10:00:00' }, { now })).result.scheduling?.notify, true);
  });

  it('a series has ended once its last occurrence has, and one with no end never has', async () => {
    const late = { now: after('2027-02-25') };
    const whole = { notify: false, source: 'default', reason: 'series-ended', role: 'organised' };
    for (const fields of [{ series: true, title }, { fromOccurrence: FOURTH, title }]) {
      assert.deepEqual((await update([COUNTED], fields, late)).result.scheduling, whole);
      assert.equal((await update([COUNTED], fields, { now: after('2027-02-17') })).result.scheduling?.notify, true);
      assert.equal((await update([WITH_ANN], fields, late)).result.scheduling?.notify, true);
    }
    for (const scope of [{ series: true }, { fromOccurrence: FOURTH }]) {
      const { client, writes } = server([COUNTED], late);
      const { scheduling } = await client.deleteCalendarEvent(UID, undefined, undefined, scope);
      assert.deepEqual(scheduling, whole);
      assert.equal(writes[0].headers['Scheduling-Enabled'], 'F');
      assert.equal((await server([WITH_ANN], late).client.deleteCalendarEvent(UID, undefined, undefined, scope)).scheduling?.notify, true);
    }
    const once = inserted(SINGLE, ...PEOPLE);
    assert.equal((await update([once], { recurrenceRule: { frequency: 'weekly' } }, late)).result.scheduling?.notify, true);
    assert.equal((await update([once], { recurrenceRule: { frequency: 'weekly', count: 2 } }, late)).result.scheduling?.reason, 'ended');
  });

  it('reminders and free/busy alone mail no one, even asked to, so a wrong write of them is still undone', async () => {
    const reminders = [{ amount: 1, unit: 'hours' as const }];
    for (const scope of [{ series: true }, { occurrence: FOURTH }]) {
      for (const fields of [{ reminders }, { transparency: 'free' as const }, { reminders, transparency: 'free' as const }]) {
        for (const notify of [undefined, true]) {
          const { writes, result } = await update([WITH_ANN], { ...scope, ...fields, notify });
          assert.deepEqual([writes.length, isMailing(writes[0]), result.scheduling?.reason], [1, false, 'quiet-fields']);
        }
      }
      assert.ok(isMailing((await update([WITH_ANN], { ...scope, reminders, title })).writes[0]));
    }
    const { client, writes } = server([WITH_ANN], { shows: (blocks, n) => (n === 1 ? blocks.map(b => b.map(l => l.replace('SUMMARY:', 'SUMMARY:x'))) : blocks) });
    await assert.rejects(() => client.updateCalendarEvent(UID, { occurrence: FOURTH, reminders }), /The series was put back as it was\.$/);
    assert.equal(writes.length, 2);
  });

  it('a title or a start is mailed even where it raises no number, on a series with another occurrence edited', async () => {
    for (const fields of [{ title }, { start: '2027-01-28T10:00:00', end: '2027-01-28T11:00:00' }]) {
      const { writes, result } = await update([WITH_ANN, inserted(OWN, ...PEOPLE)], { occurrence: FOURTH, ...fields });
      assert.deepEqual(writes[0].body!.filter(line => line.startsWith('SEQUENCE')), Array(3).fill('SEQUENCE:3'));
      assert.deepEqual([isMailing(writes[0]), result.scheduling?.reason], [true, 'mailed-guests']);
    }
  });

  it('a split is mailed for both series, even for reminders or free/busy alone', async () => {
    for (const fields of [{ reminders: [{ amount: 1, unit: 'hours' as const }] }, { transparency: 'free' as const }]) {
      const { writes, result } = await update([WITH_ANN], { fromOccurrence: FOURTH, ...fields });
      assert.deepEqual([writes.map(isMailing), result.scheduling?.reason], [[true, true], 'mailed-guests']);
    }
  });

  it('a series a call leaves over was running before it, so its guests are told', async () => {
    const now = after('2027-02-01');
    const running = { notify: true, source: 'default', reason: 'was-running', role: 'organised' };
    const recurrenceRule = { frequency: 'weekly', count: 2 };
    for (const fields of [{ clearFields: ['recurrenceRule'] }, { recurrenceRule }]) {
      const { result, writes, text } = await update([WITH_ANN], { series: true, ...fields }, { now });
      assert.deepEqual([result.scheduling, isMailing(writes[0])], [running, true]);
      assert.match(text, /Scheduling was left on, by default, because the event has a guest the server mails and had not ended before this change: /);
    }
    assert.deepEqual((await update([COUNTED], { series: true, clearFields: ['recurrenceRule'] }, { now: after('2027-02-25') })).result.scheduling?.reason, 'series-ended');
    // One that had ended and is given more occurrences has some to come.
    assert.equal((await update([COUNTED], { series: true, recurrenceRule: { frequency: 'weekly' } }, { now: after('2027-02-25') })).result.scheduling?.reason, 'mailed-guests');
    // An event still to come, made to repeat and moved to dates now past.
    const once = inserted(SINGLE.map(l => l.replace('20270107T', '20270301T')), ...PEOPLE);
    const { result } = await update([once], { recurrenceRule, start: '2027-01-04T09:00:00', end: '2027-01-04T10:00:00' }, { now });
    assert.deepEqual(result.scheduling, { ...running, answersReset: 1 });
  });

  it('the result says what has ended', async () => {
    const ended = async (blocks: string[][], fields: UpdateEventFields) => (await update(blocks, fields, { now: after('2027-02-25') })).text;
    assert.match(await ended([COUNTED], { series: true, title }), /Scheduling was suppressed, by default, because the last occurrence has ended \(/);
    assert.match(await ended([COUNTED], { occurrence: FOURTH, title }), /Scheduling was suppressed, by default, because that occurrence has ended \(/);
  });

  it('an occurrence whose end cannot be placed is planned as one with no known end', async () => {
    const endKnown = async (length: string) => {
      const odd = vevent(at('RECURRENCE-ID', '20270211T090000'), at('DTSTART', '20270211T093000'), length, 'SUMMARY:x', 'SEQUENCE:3', ...PEOPLE);
      return (await server([WITH_ANN, odd]).client.planCalendarUpdate(UID, { occurrence: SIXTH, title })).endKnown;
    };
    assert.deepEqual([await endKnown('DURATION:PT2H'), await endKnown('DURATION:P3500000D')], [true, false]);
  });

  it('an occurrence with no guest left on it mails no one when it is changed, though the series has some', async () => {
    const { writes: [sent], result } = await update([WITH_ANN, inserted(OWN, ORGANIZER)], { occurrence: SIXTH, title });
    assert.deepEqual([isMailing(sent), result.scheduling], [false, undefined]);
    // Its delete puts an exclusion on the series, which each guest of that is told of.
    const { client, writes } = server([WITH_ANN, inserted(OWN, ORGANIZER)]);
    await client.deleteCalendarEvent(UID, SIXTH);
    assert.ok(isMailing(writes[0]));
  });
});

describe('the approval prompt for a repeating event with guests', () => {
  const CAT = 'ATTENDEE:mailto:cat@example.com';
  const stored = [WITH_ANN, inserted(OWN, ORGANIZER, CAT)];
  async function prompt(tool: 'update_calendar_event' | 'delete_calendar_event', input: object, blocks = stored, now?: number) {
    const { client, writes } = server(blocks, now === undefined ? {} : { now });
    const unused = () => { throw new Error('not used'); };
    const [{ text }] = await approvalPreview({ tool, input: JSON.stringify({ eventId: UID, ...input }) }, { mail: unused, contacts: unused, calendar: () => client } as any);
    assert.deepEqual(writes, []);
    const { permissionDecision, updatedInput } = JSON.parse(text).hookSpecificOutput;
    return { asks: permissionDecision === 'ask', shown: updatedInput as Record<string, string> };
  }
  const told = (who: string) => `${who}@example.com (may be told of the change; the server decides)`;
  const YES = 'yes by default: a guest is one the server mails and the event has not ended';

  it('asks, naming the scope and who is mailed, at every scope', async () => {
    const cases: Array<[Parameters<typeof prompt>[0], object, RegExp, string]> = [
      ['update_calendar_event', { series: true, title }, /^every occurrence, the first on 2027-01-07T09:00:00$/, `${told('ann')}, ${told('cat')}`],
      ['update_calendar_event', { series: true, clearFields: ['recurrenceRule'] }, /^every occurrence/, `${told('ann')}, cat@example.com (cancelled)`],
      ['update_calendar_event', { occurrence: FOURTH, title }, /^one occurrence, on 2027-01-28T09:00:00$/, told('ann')],
      ['update_calendar_event', { occurrence: SIXTH, title }, /^one occurrence, on 2027-02-11T09:30:00, moved from/, told('cat')],
      ['update_calendar_event', { fromOccurrence: FOURTH, title }, /^this occurrence and every later one, from 2027-01-28T09:00:00$/, `${told('ann')}, ${told('cat')}`],
      ['delete_calendar_event', { series: true }, /^every occurrence/, 'ann@example.com (cancelled), cat@example.com (cancelled)'],
      ['delete_calendar_event', { occurrence: FOURTH }, /^2027-01-28T09:00:00$/, told('ann')],
      ['delete_calendar_event', { occurrence: SIXTH }, /^2027-02-11T09:30:00, moved from/, `cat@example.com (cancelled), ${told('ann')}`],
      ['delete_calendar_event', { fromOccurrence: FOURTH }, /^this occurrence and every later one, from 2027-01-28T09:00:00$/, `${told('ann')}, cat@example.com (cancelled)`],
    ];
    for (const [tool, input, when, guests] of cases) {
      const { asks, shown } = await prompt(tool, input);
      assert.equal(asks, true, JSON.stringify(input));
      assert.match(shown['2_when'], when);
      assert.deepEqual([shown['3_email'], shown['4_guests']], [YES, guests], `${tool} ${JSON.stringify(input)}`);
    }
  });

  it('for a new list says who is invited, told and taken off', async () => {
    const one = (await prompt('update_calendar_event', { occurrence: FOURTH, participants: ['bob@example.com'] })).shown;
    // Ann stays on the series, so she is sent it without this date and not a cancellation.
    assert.deepEqual([one['4_added'], one['4_removed']], ['bob@example.com (invited)', told('ann')]);
    const whole = (await prompt('update_calendar_event', { series: true, participants: ['bob@example.com'] }, [WITH_ANN])).shown;
    assert.deepEqual([whole['4_added'], whole['4_removed']], ['bob@example.com (invited)', 'ann@example.com (cancelled)']);
    const later = (await prompt('update_calendar_event', { fromOccurrence: FOURTH, participants: ['bob@example.com'] }, [WITH_ANN])).shown;
    assert.deepEqual([later['4_added'], later['4_kept'], later['4_removed']], ['bob@example.com (invited)', undefined, told('ann')]);
  });

  it('says that a guest mailed for a removed edited occurrence alone, and silent on what stays, is cancelled', async () => {
    const { shown } = await prompt('update_calendar_event', { series: true, clearFields: ['recurrenceRule'] }, [inserted(SERIES, ORGANIZER, silent(ANN)), inserted(OWN, ORGANIZER, ANN)]);
    assert.equal(shown['4_guests'], 'ann@example.com (cancelled)');
  });

  it('heads each guest by the list the call names, and lists those on other occurrences alone apart', async () => {
    const mixed = [WITH_ANN, inserted(OWN, ...PEOPLE, BOB)];
    const headed = async (input: object, blocks = mixed) => {
      const { shown } = await prompt('update_calendar_event', input, blocks);
      return ['4_added', '4_kept', '4_removed', '4_on_other_occurrences'].map(key => shown[key]);
    };
    assert.deepEqual(await headed({ series: true, participants: [] }), [undefined, undefined, told('ann'), told('bob')]);
    assert.deepEqual(await headed({ series: true, participants: ['ann@example.com', 'bob@example.com'] }), [told('bob'), told('ann'), undefined, undefined]);
    // The earlier part keeps cat's occurrence, and the new series never had her.
    const early = vevent(at('RECURRENCE-ID', '20270114T090000'), at('DTSTART', '20270114T093000'), 'DURATION:PT1H', 'SUMMARY:x', 'SEQUENCE:3', ORGANIZER, CAT);
    assert.deepEqual(await headed({ fromOccurrence: FOURTH, title, participants: ['ann@example.com'] }, [WITH_ANN, early]), [undefined, told('ann'), undefined, told('cat')]);
    assert.equal((await prompt('update_calendar_event', { fromOccurrence: FOURTH, title }, [WITH_ANN, early])).shown['4_guests'], `${told('ann')}, ${told('cat')}`);
  });

  it('a delete of one occurrence that cannot be planned says whether it may mail only where there is a guest', async () => {
    const emails = async (blocks: string[][]) => (await prompt('delete_calendar_event', { occurrence: '2027-01-29T09:00:00' }, blocks)).shown['3_email'];
    const cannotTell = 'cannot tell: the server could not plan this write now';
    assert.deepEqual([await emails([inserted(SERIES, ORGANIZER)]), await emails([WITH_ANN]), await emails([inserted(SERIES, ORGANIZER), inserted(OWN, ORGANIZER, CAT)])], [undefined, cannotTell, cannotTell]);
  });

  it('shows a long list cut short, with how many more', async () => {
    const many = inserted(SERIES, ORGANIZER, ...Array.from({ length: 60 }, (_, i) => `ATTENDEE:mailto:g${i}@example.com`));
    assert.match((await prompt('update_calendar_event', { series: true, title }, [many])).shown['4_guests'], /g0@example\.com .*\d+ more/);
  });

  it('leaves one occurrence to the client\'s own rules where no one is mailed', async () => {
    for (const input of [{ title, notify: false }, { reminders: [{ amount: 1, unit: 'hours' }] }, { title: 'Planning' }]) {
      assert.equal((await prompt('update_calendar_event', { occurrence: FOURTH, ...input })).asks, false, JSON.stringify(input));
    }
    const ended = await prompt('update_calendar_event', { occurrence: FOURTH, title }, stored, Date.parse('2027-02-01T00:00:00Z'));
    assert.deepEqual([ended.asks, ended.shown['3_email']], [false, 'no by default: that occurrence has ended']);
    // A write to more than one occurrence always asks.
    assert.equal((await prompt('update_calendar_event', { series: true, title, notify: false })).asks, true);
    assert.equal((await prompt('update_calendar_event', { series: true, reminders: [{ amount: 1, unit: 'hours' }] })).shown['3_email'], 'no by default: nothing but reminders or free/busy changes');
    assert.equal((await prompt('update_calendar_event', { occurrence: FOURTH, transparency: 'free' })).asks, false);
    const over = await prompt('update_calendar_event', { series: true, clearFields: ['recurrenceRule'] }, [WITH_ANN], Date.parse('2027-02-01T00:00:00Z'));
    assert.equal(over.shown['3_email'], 'yes by default: a guest is one the server mails and the event had not ended before this change');
    const counted = WITH_ANN.map(l => (l.startsWith('RRULE') ? 'RRULE:FREQ=WEEKLY;COUNT=2' : l));
    assert.equal((await prompt('update_calendar_event', { series: true, title }, [counted], Date.parse('2027-02-01T00:00:00Z'))).shown['3_email'], 'no by default: its last occurrence has ended');
  });

  it('an event made to repeat', async () => {
    const { asks, shown } = await prompt('update_calendar_event', { recurrenceRule: { frequency: 'weekly' } }, [inserted(SINGLE, ...PEOPLE)]);
    assert.deepEqual([asks, shown['2_when'], shown['3_email'], shown['4_guests']], [true, '2027-01-07T09:00:00 to 2027-01-07T10:00:00, has not ended', YES, told('ann')]);
  });
});
