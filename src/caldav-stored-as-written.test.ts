// What a write to a repeating event takes the record read back for: the one it sent, the one that
// was there before, or neither. The server respells what it stores, so both are judged by meaning (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { InvalidInputError } from './coerce.js';
import { SeriesWriteError } from './caldav-record-write.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { etagProp, multistatus, resp } from './testing/caldav-fake-server.js';
import { EVENT_URL, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent, type SeriesServerOptions } from './testing/caldav-series-server.js';
import { ANN, FOURTH, ORGANIZER, OWN, SERIES, THURSDAYS } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

type Respell = (sent: string) => string;
const replacing = (from: string, to: string): Respell => sent => sent.replace(from, to);
/** `block` with the line starting `start` replaced. */
const with_ = (block: string[], start: string, ...lines: string[]) => block.flatMap(line => (line.startsWith(start) ? lines : [line]));

/** Rename the whole series; the server stores what `respell` makes of the record sent. Gives why the change is not confirmed, if it is not. */
async function unconfirmed(blocks: string[][], respell: Respell, fields: UpdateEventFields = { title: 'New' }): Promise<string | undefined> {
  const { client } = makeSeriesServer(record(blocks), {
    starts: THURSDAYS,
    onWrite: (land, sent) => {
      assert.notEqual(respell(sent), sent, 'the server stores it as sent');
      land(respell(sent));
      return { status: 204 };
    },
  });
  return (await client.updateCalendarEvent(UID, { series: true, ...fields })).unconfirmed?.failure;
}

const UTC = vevent('DTSTART:20270106T220000Z', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;UNTIL=20270225T090000', 'SUMMARY:Planning', 'SEQUENCE:3');
const FLOATING = with_(UTC, 'DTSTART', 'DTSTART:20270107T090000');
const PEOPLED = inserted(SERIES, ORGANIZER, ANN);
const rule = (block: string[], value: string) => with_(block, 'RRULE:', `RRULE:${value}`);

/** An email reminder to someone who is not the account holder, which this server cannot write. */
const EMAILED = ['BEGIN:VALARM', 'UID:mail-1', 'TRIGGER;RELATED=START:-PT1H', 'ACTION:EMAIL', 'ATTENDEE:mailto:ann@example.com', 'SUMMARY:Soon', 'DESCRIPTION:Bring notes', 'END:VALARM'];
const DEFAULTED = inserted(SERIES, 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE', ...inserted(EMAILED, 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE').slice(0, -1), 'END:VALARM');

describe('a change to a whole series is taken as stored', () => {
  const second = at('EXDATE', '20270204T090000');
  const same: Record<string, [string[][], Respell, UpdateEventFields?]> = {
    'with a parameter that says the default on its start': [[SERIES], replacing('DTSTART;TZID', 'DTSTART;VALUE=DATE-TIME;TZID')],
    'with its deleted occurrences in another order': [[inserted(SERIES, second)], sent => sent.replace(`${second}\r\n`, '').replace(at('EXDATE', '20270121'), `${second}\r\n${at('EXDATE', '20270121')}`)],
    'with a Z on the end of a rule of a series in UTC': [[UTC], replacing('UNTIL=20270225T090000', 'UNTIL=20270225T090000Z')],
    'without the space after a rule': [[rule(SERIES, 'FREQ=WEEKLY ')], replacing('FREQ=WEEKLY ', 'FREQ=WEEKLY')],
    'with an equals sign on a part of a rule that has no value': [[rule(SERIES, 'FREQ=WEEKLY;X-NOTE')], replacing('X-NOTE', 'X-NOTE=')],
    'with a property name in capitals': [[with_(PEOPLED, ANN, ANN.replace('ATTENDEE', 'attendee'))], replacing('attendee;', 'ATTENDEE;'), { title: 'New', notify: false }],
    'with a reminder this server cannot write folded elsewhere': [[inserted(SERIES, ...EMAILED)], replacing('DESCRIPTION:Bring notes', 'DESCRIPTION:Bring\r\n  notes')],
    'with such a reminder dismissed since': [[inserted(SERIES, ...EMAILED)], replacing('SUMMARY:Soon', 'ACKNOWLEDGED:20270106T000000Z\r\nSUMMARY:Soon')],
    'with such a reminder under another id': [[inserted(SERIES, ...EMAILED)], replacing('UID:mail-1', 'UID:mail-2')],
    'with such a reminder under another id, a space after the name of its line': [[inserted(SERIES, ...with_(EMAILED, 'UID', 'UID :mail-1'))], replacing('UID :mail-1', 'UID :mail-2')],
    'with such a reminder written anew where the server supplies it': [[DEFAULTED], replacing('DESCRIPTION:Bring notes', 'DESCRIPTION:New')],
    'with its edited occurrence first': [[SERIES, OWN], (sent) => {
      const [head, series, own] = sent.split('BEGIN:VEVENT\r\n');
      return [head, own.replace('END:VCALENDAR', ''), `${series}END:VCALENDAR`].join('BEGIN:VEVENT\r\n').replace('END:VEVENTBEGIN', 'END:VEVENT\r\nBEGIN');
    }],
  };
  for (const [name, [blocks, respell, fields]] of Object.entries(same)) {
    it(name, async () => assert.equal(await unconfirmed(blocks, respell, fields), undefined));
  }
});

describe('a change to a whole series is not confirmed', () => {
  const ending = (block: string[], line: string) => with_(block, 'DURATION', line);
  // 13,600,000 ms long in Etc/GMT+1, held as 3,600,000 ms in Etc/GMT+11: the digits run together are the same.
  const longEnd = ending(SERIES, 'DTEND;TZID=Etc/GMT+1:20270107T004640');
  /** One edited occurrence, which repeats; its description reads as the rest of its own state and the start of the series', were each written a part to a line. */
  const seriesInDescription = () => record([inserted(OWN,
    `DESCRIPTION:${['', '', 'busy', 'false', 'false', '', 'false', `zoned:${SYDNEY}:20270107T090000`, `zoned:${SYDNEY}`, '3600000', 'New', ''].join('\\n')}`, 'RRULE:FREQ=WEEKLY', at('EXDATE', '20270121T090000'))]);
  const differs: Record<string, [string[][], Respell, UpdateEventFields?]> = {
    'where an edited occurrence stands for another one': [[SERIES, OWN], replacing(at('RECURRENCE-ID', '20270211'), at('RECURRENCE-ID', '20270204'))],
    'where an end is in another time zone, at the same moment': [[ending(SERIES, at('DTEND', '20270107T100000'))], replacing(at('DTEND', '20270107T100000'), 'DTEND;TZID=Australia/Brisbane:20270107T090000')],
    'where the zone and the length of an end are both others, and read as one text the same': [[longEnd], replacing('Etc/GMT+1:20270107T004640', 'Etc/GMT+11:20270106T120000')],
    'where a length that cannot be read is another': [[ending(SERIES, 'DURATION:SHORT')], replacing('DURATION:SHORT', 'DURATION:LONG')],
    'where the end of the title is at the start of the description': [[inserted(SERIES, 'DESCRIPTION:Agenda')], sent => sent.replace('SUMMARY:New', 'SUMMARY:NewAg').replace('DESCRIPTION:Agenda', 'DESCRIPTION:enda')],
    'where the parts of a rule run together': [[rule(SERIES, 'FREQ=WEEKLY;WKST=SU')], replacing('FREQ=WEEKLY;WKST', 'FREQ=WEEK;LYWKST')],
    'where a guest\'s quoted name holds what reads as another parameter, and is not quoted': [[with_(PEOPLED, ANN, 'ATTENDEE;CN="Ann;ROLE=CHAIR":mailto:ann@example.com')], replacing('"Ann;ROLE=CHAIR"', 'Ann;ROLE=CHAIR'), { title: 'New', notify: false }],
    'where the end of the time zone of a start is at the start of its value': [[with_(ending(SERIES, 'DTEND;TZID=A:X'), 'DTSTART', 'DTSTART;TZID="A:B":C')], replacing('TZID="A:B":C', 'TZID=A:B:C')],
    'where a part of a rule has another text after a second equals sign': [[rule(SERIES, 'FREQ=WEEKLY;X-A=1=2')], replacing('X-A=1=2', 'X-A=1=3')],
    'where the parameters of a guest run together': [[with_(PEOPLED, ANN, 'ATTENDEE;CN=Ann;ROLE=CHAIR:mailto:ann@example.com')], replacing('Ann;ROLE', 'AnnROLE'), { title: 'New', notify: false }],
    'where the end of a rule that cannot be read has lost a letter': [[rule(FLOATING, 'FREQ=WEEKLY;UNTIL=Z20270225T235959')], replacing('UNTIL=Z', 'UNTIL=')],
    'where the end of a rule was a day that does not exist and is one that does': [[rule(UTC, 'FREQ=WEEKLY;UNTIL=20270230T090000Z')], replacing('20270230', '20270302')],
    'where the end of a rule had a stray character before it': [[rule(UTC, 'FREQ=WEEKLY;UNTIL=\r20270225T090000')], replacing('UNTIL=\r', 'UNTIL=')],
    'where a day of a rule that cannot be read is one that can': [[rule(SERIES, 'FREQ=MONTHLY;BYDAY=1+TH')], replacing('1+TH', '1TH')],
    'where one name that cannot be read is two': [[SERIES, with_(OWN, 'RECURRENCE-ID', 'RECURRENCE-ID:aRECURRENCE-ID RECURRENCE-ID:b')], replacing('RECURRENCE-ID:aRECURRENCE-ID RECURRENCE-ID:b', 'RECURRENCE-ID:a\r\nRECURRENCE-ID:b')],
    'where a reminder this server cannot write goes to someone else': [[inserted(SERIES, ...EMAILED)], replacing('mailto:ann@', 'mailto:bob@')],
    'where a component inside such a reminder is another': [[inserted(SERIES, ...EMAILED.slice(0, -1), 'BEGIN:X-PART', 'X-A:1', 'END:X-PART', 'END:VALARM')], replacing('X-A:1', 'X-A:2')],
    'where the series is gone, and an edited occurrence repeats and has the times and title of the series in its description': [[SERIES, OWN], seriesInDescription],
  };
  for (const [name, [blocks, respell, fields]] of Object.entries(differs)) {
    it(name, async () => assert.match(await unconfirmed(blocks, respell, fields) ?? 'confirmed', /neither the series as it was nor what was asked for/));
  }

  it('where a series that has no start is stored with one', async () => {
    const noStart = with_(SERIES, 'DTSTART');
    assert.equal(await unconfirmed([noStart], replacing('SEQUENCE:4', 'SEQUENCE:5')), undefined);
    assert.match(await unconfirmed([noStart], replacing('SUMMARY:New', `${at('DTSTART', '20270107T090000')}\r\nSUMMARY:New`)) ?? 'confirmed', /neither the series as it was/);
  });
});

describe('a change no listing shows, after which the record is not as asked', () => {
  const SPACED = inserted(SERIES, 'LOCATION:Room 2 ');
  const FOLLOWS = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE';
  const supplied = (uid: string, description = 'Reminder') => ['BEGIN:VALARM', `UID:${uid}`, 'TRIGGER;RELATED=START:-PT10M', 'ACTION:DISPLAY', 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE', `DESCRIPTION:${description}`, 'END:VALARM'];
  const own = ['BEGIN:VALARM', 'UID:own-1', 'TRIGGER;RELATED=START:-PT1H', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'ACKNOWLEDGED:20261201T000000Z', 'END:VALARM'];

  /** Take the space off the end of one occurrence's location, which the server answers as done while it stores `held`. */
  async function outcome(stored: string[], held: string[], options: Partial<SeriesServerOptions> = {}): Promise<string> {
    const { client } = makeSeriesServer(record([stored]), {
      starts: THURSDAYS, onWrite: (land) => { land(record([held])); return { status: 204 }; }, ...options,
    });
    try {
      return (await client.updateCalendarEvent(UID, { occurrence: FOURTH, location: 'Room 2' })).unconfirmed?.failure ?? 'done';
    } catch (err) {
      assert.ok(err instanceof SeriesWriteError, `expected SeriesWriteError, got ${err}`);
      return err.message;
    }
  }

  const asItWas: Record<string, [string[], string[]]> = {
    'the reminders the server supplies are written anew, beside one dismissed': [inserted(SPACED, FOLLOWS, ...supplied('d-1'), ...own), inserted(SPACED, FOLLOWS, ...own, ...supplied('d-2', 'Soon'))],
    'one of them no longer mentions a dismissal in its text': [inserted(SPACED, FOLLOWS, ...supplied('d-1', 'Not acknowledged: call')), inserted(SPACED, FOLLOWS, ...supplied('d-2'))],
    'they have another tag': [inserted(SPACED, FOLLOWS.replace(';', ';X-JMAP-ATAG=a;'), ...supplied('d-1')), inserted(SPACED, FOLLOWS.replace(';', ';X-JMAP-ATAG=b;'), ...supplied('d-1'))],
  };
  for (const [name, [stored, held]] of Object.entries(asItWas)) {
    it(`is not made where ${name}`, async () => assert.match(await outcome(stored, held), /^Nothing was changed: .* The series is stored as it was\.$/));
  }

  const neither: Record<string, [string[], string[]]> = {
    'reminders of its own have another tag': [inserted(SPACED, 'X-JMAP-USEDEFAULTALERTS;X-JMAP-ATAG=a:FALSE'), inserted(SPACED, 'X-JMAP-USEDEFAULTALERTS;X-JMAP-ATAG=b:FALSE')],
    'the parameters of the mark for them run together': [inserted(SPACED, 'X-JMAP-USEDEFAULTALERTS;X-A=1;X-B=2:TRUE'), inserted(SPACED, 'X-JMAP-USEDEFAULTALERTS;X-A=1X-B=2:TRUE')],
    'two of its lines run together': [inserted(SPACED, 'X-A:1', 'X-B:2'), inserted(SPACED, 'X-A:1X-B:2')],
  };
  for (const [name, [stored, held]] of Object.entries(neither)) {
    it(`is not confirmed where ${name}`, async () => assert.match(await outcome(stored, held), /what the calendar server now holds is neither the series as it was nor what was asked for/));
  }

  it('is not confirmed where the record is read back without its text', async () => {
    const { pathname } = new URL(EVENT_URL);
    assert.match(await outcome(SPACED, SPACED, { onRead: () => ({ body: multistatus(resp(pathname, etagProp('"v1"'))) }) }), /what the calendar server now holds is neither/);
  });
});

describe('a change that mails guests from one occurrence on', () => {
  it('is not sent where the record, read again just before, comes without its text', async () => {
    const { pathname } = new URL(EVENT_URL);
    const { client, writes } = makeSeriesServer(record([PEOPLED]), { starts: THURSDAYS, onRead: () => ({ body: multistatus(resp(pathname, etagProp('"v1"'))) }) });
    await assert.rejects(client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, title: 'New', notify: true }), (err: unknown) => {
      assert.ok(err instanceof SeriesWriteError && !(err instanceof InvalidInputError), `expected SeriesWriteError, got ${err}`);
      assert.match(err.message, /"Planning" was changed by someone else while this call was made, so nothing was sent\. Make the call again\./);
      return true;
    });
    assert.deepEqual(writes, []);
  });
});

describe('a deleted series', () => {
  it('is handed back with the one line ending its record had', async () => {
    const stored = `${record([SERIES])}\r\n`;
    const { client } = makeSeriesServer(stored, { starts: THURSDAYS });
    const { series } = await client.deleteCalendarEvent(UID, undefined, undefined, { series: true });
    assert.equal(series?.previousICalendar, stored);
  });
});
