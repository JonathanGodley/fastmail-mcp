// A write of one event that is a create or can send mail, and then fails: what the caller is told
// of whether it was done, and of who may have been mailed (#304).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { type CalDAVCalendarClient } from './caldav-client.js';
import { SeriesWriteError } from './caldav-record-write.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { CAL_URL, EVENT_URL, SYDNEY, UID, LOGIN, inserted, lands, makeSeriesServer, record, type OnWrite, type SeriesServerOptions } from './testing/caldav-series-server.js';
import { ANN, ORGANIZER, SERIES, SINGLE, THURSDAYS } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const STORED = record([inserted(SINGLE, ORGANIZER, ANN)]);
const GUESTS = [{ email: 'ann@example.com' }];
type Call = (client: CalDAVCalendarClient, notify?: boolean) => Promise<{ eventId: string }>;
const create: Call = (client, notify) => client.createCalendarEvent({ calendarId: CAL_URL, title: 'Once', start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00', participants: GUESTS, notify });
const updates: Record<string, { call: Call; stored?: string }> = {
  'a title': { call: (client, notify) => client.updateCalendarEvent(UID, { title: 'New', notify }) },
  'the first guest': { call: (client, notify) => client.updateCalendarEvent(UID, { participants: GUESTS, notify }), stored: record([SINGLE]) },
  'the last guest taken off': { call: (client, notify) => client.updateCalendarEvent(UID, { participants: [], notify }) },
};
const unread: Partial<SeriesServerOptions> = { onRead: () => ({ status: 503, body: '' }) };
const lost = (isStored: boolean): OnWrite => (land) => { if (isStored) land(); throw new Error('socket hang up'); };
const failure = async (call: Call, onWrite: OnWrite, { stored = STORED, notify, ...options }: Partial<SeriesServerOptions> & { stored?: string; notify?: boolean } = {}) => {
  const made = makeSeriesServer(stored, { starts: THURSDAYS, onWrite, ...options });
  return { ...made, err: await call(made.client, notify).then(() => undefined, (err: Error) => err) };
};

describe('a create that fails', () => {
  const again = / Its guests may already have been mailed about it, and another try would make a second event and mail them again: look for event ID "\S+@fastmail-mcp" with get_calendar_event first\.$/;
  it('is a success where the event reads as sent', async () => {
    assert.equal((await failure(create, lost(true))).err, undefined);
    assert.equal((await failure(create, (land) => { land(); return { status: 412 }; })).err, undefined);
  });
  it('says what was read of it, and that its guests may have been mailed', async () => {
    const absent = await failure(create, lost(false));
    assert.match(absent.err!.message, /^CalDAV request failed: "socket hang up"\. The event read as not stored just afterwards, but the write may still land\. /);
    const unknown = await failure(create, lost(true), unread);
    assert.match(unknown.err!.message, /^CalDAV request failed: "socket hang up", and the read that would show it failed, so whether the event is stored as asked is unknown\. /);
    for (const { err, writes } of [absent, unknown]) {
      assert.match(err!.message, again);
      assert.equal(writes.length, 1);
    }
  });
  it('gives the server\'s own error where it was refused and is not there', async () => {
    assert.equal((await failure(create, () => ({ status: 403 }))).err!.message, 'Failed to create calendar event: server returned 403');
  });
  it('is read back where it could mail no one too, and then speaks of no guest', async () => {
    const alone: Call = client => client.createCalendarEvent({ calendarId: CAL_URL, title: 'Once', start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00' });
    for (const call of [alone, (client => create(client, false)) as Call]) {
      const stored = await failure(call, lost(true));
      assert.equal(stored.err, undefined);
      const rest = / Another try would make a second event: look for event ID "\S+@fastmail-mcp" with get_calendar_event first\.$/;
      for (const [onWrite, options, start] of [[lost(false), {}, /"\. The event read as not stored just afterwards, but the write may still land\. Another/], [lost(true), unread, /so whether the event is stored as asked is unknown\. Another/]] as const) {
        const { err } = await failure(call, onWrite, options);
        assert.match(err!.message, start);
        assert.match(err!.message, rest);
      }
    }
  });
});

describe('an update of an event that does not repeat, which can mail and fails', () => {
  const again = / Its guests may already have been mailed about it, and another try can mail them again: look for it with list_calendar_events first\.$/;
  for (const [name, { call, stored = STORED }] of Object.entries(updates)) {
    it(`${name}: is told by what is read back`, async () => {
      assert.equal((await failure(call, lost(true), { stored })).err, undefined);
      const [unchanged, unknown] = [await failure(call, lost(false), { stored }), await failure(call, lost(true), { stored, ...unread })];
      assert.match(unchanged.err!.message, /The event read as unchanged just afterwards, but the write may still land\. /);
      assert.match(unknown.err!.message, /so whether the event is stored as asked is unknown\. /);
      for (const { err, writes } of [unchanged, unknown]) {
        assert.match(err!.message, again);
        assert.ok(err instanceof SeriesWriteError);
        assert.equal(err.previousICalendar.trim(), stored);
        assert.equal(writes.length, 1);
      }
      assert.equal((await failure(call, () => ({ status: 412 }), { stored })).err!.message, 'Failed to update calendar event: server returned 412');
      assert.equal((await failure(call, lost(false), { stored, notify: false })).err!.message, 'CalDAV request failed: "socket hang up"');
    });
  }
  it('is called an event where something else is stored', async () => {
    const other: OnWrite = (land, sent) => { land(sent.replace('SUMMARY:New', 'SUMMARY:Other')); return { status: 502 }; };
    assert.match((await failure(updates['a title'].call, other)).err!.message, / now holds is neither the event as it was nor what was asked for, so whether/);
  });
  it('with no guest is not read back, whatever notify says', async () => {
    for (const stored of [record([SINGLE]), record([inserted(SINGLE, ORGANIZER)])]) {
      const { err, requests } = await failure(updates['a title'].call, lost(false), { stored, notify: true });
      assert.equal(err!.message, 'CalDAV request failed: "socket hang up"');
      assert.equal(typeof requests.at(-1), 'object');
    }
  });
  it('nothing is read after a success', async () => {
    for (const call of [create, updates['a title'].call]) assert.equal(typeof (await failure(call, lands)).requests.at(-1), 'object');
  });
});

describe('a delete of an event that does not repeat, which can mail and fails', () => {
  const RECEIVED = record([inserted(SINGLE, 'ORGANIZER:mailto:boss@example.com', `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${LOGIN}`)]);
  const remove: Call = (client, notify) => client.deleteCalendarEvent(UID, undefined, notify);
  const cases: Array<[name: string, stored: string, mailed: string]> = [
    ['one it organises', STORED, 'Its guests may already have been mailed a cancellation'],
    ['an invitation it received', RECEIVED, 'Its organizer may already have been mailed a decline'],
  ];
  for (const [name, stored, mailed] of cases) {
    it(`${name}: is told by what is read back`, async () => {
      const gone = await failure(remove, lost(true), { stored });
      assert.equal(gone.err, undefined);
      assert.equal(gone.held.size, 0);
      const [unchanged, unknown] = [await failure(remove, lost(false), { stored }), await failure(remove, lost(true), { stored, ...unread })];
      const rest = ` ${mailed}: look for it with list_calendar_events before trying again.`;
      assert.equal(unchanged.err!.message, `CalDAV request failed: "socket hang up". The event read as unchanged just afterwards, but the delete may still land.${rest}`);
      assert.equal(unknown.err!.message, `CalDAV request failed: "socket hang up", and the read that would show it failed, so whether the event is deleted is unknown.${rest}`);
      for (const { err, writes } of [unchanged, unknown]) {
        assert.ok(err instanceof SeriesWriteError);
        assert.equal(err.previousICalendar.trim(), stored);
        assert.equal(writes.length, 1);
      }
      assert.equal((await failure(remove, () => ({ status: 403 }), { stored })).err!.message, 'Failed to delete calendar event: server returned 403');
      assert.equal(typeof (await failure(remove, lands, { stored })).requests.at(-1), 'object');
    });
  }
  /** The delete's error where another client had changed the record, which the server then still holds. */
  const overChanged = async (stored: string, answer: () => unknown, scope?: { series: true }) => {
    const { client, held } = makeSeriesServer(stored, { starts: THURSDAYS, onWrite: () => {
      held.set(EVENT_URL, { data: stored.replace(/SUMMARY:.*/, 'SUMMARY:Edited'), etag: '"v9"' });
      return answer();
    } });
    return client.deleteCalendarEvent(UID, undefined, undefined, scope).then(({ series }) => `returned: ${series?.failure}`, (err: Error) => err.message);
  };
  const drops = () => { throw new Error('socket hang up'); };
  it('was not done where the event is still there, changed since it was read', async () => {
    for (const [name, stored, mailed] of cases) {
      assert.equal(await overChanged(stored, () => ({ status: 412 })), 'Failed to delete calendar event: server returned 412. The event has changed since it was first read, and nothing was deleted.', name);
      for (const [answer, error] of [[drops, 'CalDAV request failed: "socket hang up"'], [() => ({ status: 502 }), 'Failed to delete calendar event: server returned 502']] as const) {
        assert.equal(await overChanged(stored, answer), `${error}. The event read as still stored (changed since it was first read) just afterwards, but the delete may still land. ${mailed}: look for it with list_calendar_events before trying again.`, name);
      }
    }
  });
  it('and so for a whole series', async () => {
    const [stored, series] = [record([inserted(SERIES, ORGANIZER, ANN)]), { series: true } as const];
    const rest = ' read as still stored (changed since it was first read) just afterwards';
    const land = 'may still land: check it with list_calendar_events before trying again. The guests may already have been mailed about it, and another try can mail them again.';
    assert.equal(await overChanged(stored, () => ({ status: 412 }), series), 'Failed to delete calendar event: server returned 412. The series has changed since it was first read, and nothing was deleted.');
    assert.equal(await overChanged(stored, drops, series), `CalDAV request failed: "socket hang up". The series${rest}, but the write ${land}`);
    assert.equal(await overChanged(stored, () => ({ status: 204 }), series), `The calendar server answered the delete as a success, but "Planning"${rest}. The write ${land}`);
  });
  it('is not read back where no one is mailed', async () => {
    const silent = record([inserted(SINGLE, ORGANIZER, ANN.replace('ATTENDEE', 'ATTENDEE;SCHEDULE-AGENT=NONE'))]);
    const elsewhere = RECEIVED.replace('ORGANIZER', 'ORGANIZER;SCHEDULE-AGENT=CLIENT');
    for (const [stored, notify] of [[STORED, false], [RECEIVED, false], [silent, true], [elsewhere, true], [record([SINGLE]), true]] as const) {
      const { err, requests } = await failure(remove, lost(false), { stored, notify });
      assert.equal(err!.message, 'CalDAV request failed: "socket hang up"');
      assert.equal(typeof requests.at(-1), 'object');
    }
  });
});
