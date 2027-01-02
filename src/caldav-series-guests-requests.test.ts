// Repeating events with guests that this account organises: who is on what is stored, which
// requests go with scheduling on, and that nothing is written back once one of those has gone (#146).
// Rewrite `src/testing/series-requests.json` with `npx tsx scripts/series-requests-gen.mts`.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { SeriesWriteError } from './caldav-record-write.js';
import { type UpdateEventFields } from './caldav-write-results.js';
import { deleteCalendarEventContent, updateCalendarEventContent } from './caldav-write-text.js';
import { definitionOffsetMs } from './caldav-zone-offset.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { zoneOffsetMsAt } from './coerce.js';
import { generateVTimezone } from './vtimezone.js';
import {
  EVENT_URL, SYDNEY, UID, inserted, lands, makeSeriesServer, record, type OnWrite, type SentWrite,
  type SeriesServerOptions,
} from './testing/caldav-series-server.js';
import { ANN, CALLS, FOURTH, ORGANIZER, OWN, RECOVERIES, SERIES, SINGLE, SIXTH, THURSDAYS, makeCall } from './testing/series-calls.js';
import {
  ann, bob, isMailing, people, PEOPLE, server, sorted, title, update, WITH_ANN,
} from './testing/caldav-series-guests-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const recorded = JSON.parse(readFileSync(new URL('./testing/series-requests.json', import.meta.url), 'utf8'));
const CAN_MAIL_AGAIN = /The guests may already have been mailed about it, and another try can mail them again\.$/;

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
