// Which repeating events a change or a delete of all of one, or of an occurrence and every later
// one, is made to, and what its result and its plan hold (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { CALENDAR_MAX_OCCURRENCES_PER_SERIES } from './caldav-window.js';
import { type UpdateEventFields } from './caldav-write-results.js';
import { deleteCalendarEventContent } from './caldav-write-text.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, property, stamp } from './testing/caldav-expansion.js';
import { multistatus, resp } from './testing/caldav-fake-server.js';
import { CAL_URL, EVENT_URL, LOGIN, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent, type SeriesServerOptions } from './testing/caldav-series-server.js';
import { ANN, FOURTH, ORGANIZER, OWN, SERIES, SINGLE, THURSDAYS } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const title = 'New';
const HOST = 'ORGANIZER:mailto:host@example.com';
const ME = `ATTENDEE:mailto:${LOGIN}`;
/** `block` with the lines that start as a key does replaced. */
const swapped = (block: string[], changes: Record<string, string>) =>
  block.map(line => Object.entries(changes).find(([start]) => line.startsWith(start))?.[1] ?? line);
const server = (blocks: string[][], options: Partial<SeriesServerOptions> = {}) => makeSeriesServer(record(blocks), { starts: THURSDAYS, ...options });

/** The words of a refusal, with nothing written. */
async function refusal(blocks: string[][], fields: UpdateEventFields, options: Partial<SeriesServerOptions> = {}): Promise<string> {
  const { client, writes } = server(blocks, options);
  const message = await client.updateCalendarEvent(UID, fields).then(() => assert.fail('accepted'), (err: Error) => err.message);
  assert.deepEqual(writes, []);
  return message;
}

const HOME_URL = new URL('..', CAL_URL).href;
const BROKEN_URL = `${HOME_URL}wobbly/`;
/** The account given a second calendar, which its server fails to list. */
function withBrokenCalendar(client: CalDAVCalendarClient): void {
  const dav = (client as any).client;
  const { fetchCalendars, fetchOverride } = dav;
  const failed = resp(new URL(BROKEN_URL).pathname, '<d:resourcetype/><d:displayname/>', '403 Forbidden');
  dav.account.homeUrl = HOME_URL;
  dav.fetchOverride = async (url: string, init?: RequestInit) => (url === HOME_URL
    ? new Response(multistatus(failed), { status: 207, headers: { 'content-type': 'application/xml; charset=utf-8' } }) : fetchOverride(url, init));
  dav.fetchCalendars = async (p: { fetch: typeof globalThis.fetch }) => { await p.fetch(HOME_URL); return fetchCalendars(); };
}

describe('a write named by the record\'s url', () => {
  it('answers with the event\'s own id', async () => {
    const updates: UpdateEventFields[] = [{ series: true, title }, { fromOccurrence: FOURTH, title }, { occurrence: FOURTH, title }];
    for (const fields of updates) assert.equal((await server([SERIES]).client.updateCalendarEvent(EVENT_URL, fields)).eventId, UID, JSON.stringify(fields));
    for (const scope of [{ series: true }, { fromOccurrence: FOURTH }]) {
      assert.equal((await server([SERIES]).client.deleteCalendarEvent(EVENT_URL, undefined, undefined, scope)).eventId, UID, JSON.stringify(scope));
    }
  });
});

describe('a change or a delete from an occurrence on', () => {
  const ODD_RULE = { RRULE: 'RRULE:FREQ=WEEKLY;WKST=SU' };

  it('of an invitation is refused for being one, whatever its rule', async () => {
    assert.match(await refusal([inserted(swapped(SERIES, ODD_RULE), HOST, ME)], { fromOccurrence: FOURTH, title }), /cannot be changed here: someone else organises it, and one occurrence and every later one of an invitation cannot be changed/);
  });

  it('of a series in a time zone that cannot be resolved is refused for that', async () => {
    const elsewhere = swapped(SERIES, { DTSTART: 'DTSTART;TZID=Nowhere Time:20270107T090000', EXDATE: 'EXDATE;TZID=Nowhere Time:20270121T090000' });
    assert.match(await refusal([elsewhere], { fromOccurrence: FOURTH, title }), /cannot be changed here: its start's time zone "Nowhere Time" is not one this server can resolve\./);
  });

  it('is not offered where the rule is not one this server can step through', async () => {
    const message = await refusal([swapped(SERIES, ODD_RULE)], { title });
    assert.match(message, /fromOccurrence would be refused: its repeat rule is not one create_calendar_event could make, so this server cannot work out where to cut the series\./);
  });

  it('is refused where the series itself has a blank id, though an edited occurrence has one', async () => {
    assert.match(await refusal([OWN, swapped(SERIES, { UID: 'UID:  ' })], { fromOccurrence: FOURTH, title }), /cannot be changed here: it is stored without an id\./);
  });

  it('names a calendar that could not be searched for another copy', async () => {
    for (const [fields, unchanged] of [[{ title }, false], [{ title: 'Planning' }, true]] as const) {
      const { client } = server([SERIES]);
      withBrokenCalendar(client);
      const result = await client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, ...fields });
      assert.equal(result.unchanged !== undefined, unchanged);
      assert.deepEqual(result.brokenCollections, [BROKEN_URL]);
    }
  });

  it('answers a delete with where the series ends, what went and the record from before', async () => {
    const { client } = server([SERIES, OWN]);
    const [said, data, ...more] = deleteCalendarEventContent(await client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence: FOURTH }), '');
    assert.equal(said.text, `Deleted the occurrence of ${FOURTH} and every later one from a repeating event. Event ID: "${UID}", resource url: "${EVENT_URL}". `
      + 'The series now ends on 2027-01-27T09:00:00. Edited and deleted occurrences dropped with them: 1 edited occurrence.');
    assert.deepEqual([JSON.parse(data.text), more], [{ previousICalendar: `${record([SERIES, OWN])}\r\n` }, []]);
  });

  describe('its plan', () => {
    const planned = async (fields: UpdateEventFields) => server([SERIES]).client.planCalendarUpdate(UID, { fromOccurrence: FOURTH, ...fields });
    /** The rule the plan gives, without the parts that are not set. */
    const ruleOf = async (fields: UpdateEventFields) => JSON.parse(JSON.stringify((await planned(fields)).repeats));
    it('gives a new rule, and the stored one passed back with a new date as it was passed', async () => {
      assert.deepEqual(await ruleOf({ recurrenceRule: { frequency: 'weekly', count: 4 } }), { rule: { frequency: 'weekly', count: 4 } });
      assert.deepEqual(await ruleOf({ recurrenceRule: { frequency: 'weekly' }, start: '2027-01-29T09:00:00' }), { rule: { frequency: 'weekly' } });
    });
    it('gives the reminders it adds', async () => {
      const { reminders } = await planned({ reminders: [{ amount: 1, unit: 'hours' }] });
      assert.equal(reminders?.added.length, 1);
      assert.deepEqual(reminders?.removed, []);
    });
  });

  it('leaves a new series alone that is stored only after a read has shown it missing', async () => {
    let land: (() => void) | undefined;
    const { client, writes, held } = server([SERIES], {
      onWrite: (lands) => { land = lands; return { status: 500 }; },
      onRead: (sent) => { if (sent.length > 0) land?.(); return undefined; },
    });
    const { unconfirmed } = await client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, title });
    assert.match(unconfirmed?.failure ?? '', /^Not confirmed: .* gave an error \(.*\), and it read as not stored just afterwards, though it may still be stored\. The original series was not changed\./);
    assert.deepEqual(writes.map(({ method }) => method), ['create']);
    assert.equal(held.size, 2);
  });
});

describe('a series with extra dates', () => {
  it('that only repeat its rule\'s is still refused where it is no invitation', async () => {
    const repeated = inserted(SERIES, at('RDATE', '20270128T090000'));
    for (const people of [[], [ORGANIZER, ANN]]) {
      assert.match(await refusal([inserted(repeated, ...people)], { series: true, title }), /all of it cannot be changed here in one call: it lists extra occurrence dates, which this server cannot make\./);
    }
  });
  it('is refused as one where it cannot be told whether it is an invitation', async () => {
    const { client } = server([inserted(SERIES, at('RDATE', '20270128T090000'), HOST, ME)]);
    (client as any).client.propfind = async () => { throw new Error('offline'); };
    await assert.rejects(client.updateCalendarEvent(UID, { series: true, title }), /it lists extra occurrence dates, which this server cannot make/);
  });
});

describe('a delete of a whole series', () => {
  it('is planned as one with a start that cannot be read, where what is stored is in no form of a time or on no day', async () => {
    for (const start of ['2027-01-07T09:00', '2027-01-07T09:00:00', '2027-01-07', '20271307T090000', '20270107T250000', 'soon']) {
      const { client } = server([swapped(SERIES, { DTSTART: `DTSTART;TZID=Asia/Tokyo:${start}` })]);
      const { series } = await client.planCalendarDelete(UID, undefined, true);
      assert.equal(series?.firstStart.before, 'an unreadable start', start);
    }
    // Two real clocks whose moment falls outside the years 0000 to 9999: by the configured clock, and by UTC.
    for (const start of ['DTSTART;TZID=America/New_York:99991231T235959', 'DTSTART;TZID=Australia/Sydney:00000101T000000']) {
      const { series } = await server([swapped(SERIES, { DTSTART: start })]).client.planCalendarDelete(UID, undefined, true);
      assert.equal(series?.firstStart.before, 'an unreadable start', start);
    }
    // A read still gives what is stored.
    const { event } = await server([swapped(SERIES, { DTSTART: 'DTSTART;TZID=Asia/Tokyo:2027-01-07T09:00' })]).client.getCalendarEventById(UID);
    assert.equal(event.start, '2027-01-07T09:00');
  });
});

describe('guests put on a series', () => {
  const participants = [{ email: 'ann@example.com' }];

  it('are taken where one of this account\'s addresses other than the login organises it', async () => {
    const alias = 'alias@example.com';
    const { client, writes } = server([inserted(SERIES, `ORGANIZER:mailto:${alias}`, `ATTENDEE:mailto:${alias}`)], { addresses: [alias] });
    await client.updateCalendarEvent(UID, { series: true, participants });
    assert.deepEqual(writes[0].body!.filter(line => line.startsWith('ATTENDEE')), [`ATTENDEE:mailto:${alias}`, 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:ann@example.com']);
  });

  it('are refused where this account\'s addresses cannot be read, naming the change', async () => {
    const { client, writes } = server([SERIES]);
    (client as any).client.propfind = async () => { throw new Error('offline'); };
    await assert.rejects(client.updateCalendarEvent(UID, { series: true, participants }), /^Error: Cannot update: this server could not read this account's calendar addresses/);
    assert.deepEqual(writes, []);
  });

  it('are refused where the login is no address that could organise it', async () => {
    const { client, writes } = server([SERIES]);
    const unaddressed = new CalDAVCalendarClient({ username: 'owner', password: 'x' });
    (unaddressed as any).client = (client as any).client;
    await assert.rejects(unaddressed.updateCalendarEvent(UID, { series: true, participants }), /The configured CalDAV username is not usable as the organizer's address\./);
    assert.deepEqual(writes, []);
  });

  it('for one occurrence and without mail still give every part of the series its organizer', async () => {
    const { client, writes } = server([SERIES, OWN]);
    await client.updateCalendarEvent(UID, { occurrence: FOURTH, participants, notify: false });
    const blocks = eventBlocks(writes[0].body!.join('\r\n'));
    assert.deepEqual(blocks.map(block => /:mailto:(.*)/.exec(property(block, 'ORGANIZER') ?? '')?.[1]), [LOGIN, LOGIN, LOGIN]);
  });
});

describe('an email reminder where the login is no address one could go to', () => {
  const reminders = [{ amount: 1, unit: 'hours', action: 'email' }];
  const unaddressed = (blocks: string[][]) => {
    const { client, writes } = server(blocks);
    const own = new CalDAVCalendarClient({ username: 'owner', password: 'x' });
    (own as any).client = (client as any).client;
    return { own, writes };
  };

  it('is refused for a new event and for a stored one, repeating or not, in words about the reminder', async () => {
    const { own, writes } = unaddressed([SERIES]);
    const single = unaddressed([SINGLE]);
    const calls = [
      own.createCalendarEvent({ calendarId: CAL_URL, title, start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00', reminders }),
      own.updateCalendarEvent(UID, { series: true, reminders } as UpdateEventFields),
      // From all-day to timed, which gives every occurrence its reminders anew.
      unaddressed([swapped(SERIES, { DTSTART: 'DTSTART;VALUE=DATE:20270107', DURATION: 'DURATION:P1D', EXDATE: 'EXDATE;VALUE=DATE:20270121' })]).own
        .updateCalendarEvent(UID, { series: true, start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00', reminders } as UpdateEventFields),
      single.own.updateCalendarEvent(UID, { reminders } as UpdateEventFields),
    ];
    for (const call of calls) {
      await assert.rejects(call, (err: Error) => {
        assert.equal(err.message, 'The configured CalDAV username is not usable as the address an email reminder goes to. Invalid participant email: "owner"');
        assert.equal(err.name, 'Error');
        return true;
      });
    }
    assert.deepEqual([...writes, ...single.writes], []);
  });
});

describe('a listing of a series whose occurrences share starts', () => {
  const moved = (from: string, to: string) => vevent(at('RECURRENCE-ID', `${from}T090000`), at('DTSTART', `${to}T090000`), 'DURATION:PT1H', 'SUMMARY:Moved');

  /** A listing of January to March, for a server that lists `shown` of what it stores. */
  async function listing(blocks: string[][], shows?: SeriesServerOptions['shows']) {
    const { client } = server(blocks, { shows });
    (client as any).client.calendarMultiGet = async ({ objectUrls }: { objectUrls: string[] }) =>
      objectUrls.map(href => ({ href, props: { getetag: '"v0"', calendarData: record(blocks) } }));
    return (await client.getCalendarEvents(undefined, CALENDAR_MAX_OCCURRENCES_PER_SERIES, '2027-01-01', '2027-03-01')).events;
  }

  it('holds both occurrences at each start, the first one of the series among them', async () => {
    const events = await listing([SERIES, moved('20270211', '20270107'), moved('20270218', '20270128')]);
    const startingAt = (start: string) => events.filter(e => e.start === start).map(e => e.title).sort();
    assert.deepEqual([startingAt('2027-01-07T09:00:00'), startingAt(FOURTH)], [['Moved', 'Planning'], ['Moved', 'Planning']]);
  });

  it('is given with as many as one series may have, the one the server leaves out counted', async () => {
    // The expansion holds one fewer than the most there may be, and the record adds the one hidden behind the moved one.
    const fill = Array.from({ length: CALENDAR_MAX_OCCURRENCES_PER_SERIES - 2 }, (_, i) => {
      const start = stamp(Date.UTC(2027, 1, 1) + i * 60_000);
      return ['BEGIN:VEVENT', `DTSTART:${start}`, `DTEND:${start}`, `RECURRENCE-ID:${start}`, 'END:VEVENT'];
    });
    const stored = [SERIES, moved('20270218', '20270128')];
    const over = (blocks: string[][]) => blocks.filter(block => property(block, 'SUMMARY') === 'SUMMARY:Moved');
    assert.equal((await listing(stored, blocks => [...over(blocks), ...fill])).length, CALENDAR_MAX_OCCURRENCES_PER_SERIES);
    await assert.rejects(listing(stored, blocks => [...over(blocks), ...fill, swapped(fill[0], { 'DTSTART': 'DTSTART:20270201T000030Z', 'DTEND': 'DTEND:20270201T000030Z', 'RECURRENCE-ID': 'RECURRENCE-ID:20270201T000030Z' })]),
      new RegExp(`expands to ${CALENDAR_MAX_OCCURRENCES_PER_SERIES + 1} occurrences`));
  });
});
