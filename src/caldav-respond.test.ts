// respond_to_calendar_event (#198): the PARTSTAT rewrite, and every refusal the method raises
// before it writes. Hosts and addresses are synthetic (`example.com`, `.invalid`).

import { after, before, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { fetchCalendarUserAddresses as tsdavFetchCalendarUserAddresses, propfind as tsdavPropfind } from 'tsdav';
import type { DAVAccount, DAVClient } from 'tsdav';
import { CalDAVCalendarClient } from './caldav-client.js';
import { addressCollisionError } from './caldav-event-errors.js';
import { setAttendeePartstat } from './ical-attendees.js';
import { callArguments } from './testing/mock-calls.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { echoCallerText } from './coerce.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';

type FetchObjectsParams = Parameters<DAVClient['fetchCalendarObjects']>[0];
type UpdateObjectParams = Parameters<DAVClient['updateCalendarObject']>[0];

const ME = 'me@example.com';
const ALIAS = 'alias@example.com';
const ORGANISER = 'olive@example.invalid';
const ETAG = '"etag-1"';
const URL = '/cal/personal/inv1.ics';

const isMine = (address: string) => address === ME || address === ALIAS;

function invite(overrides: { attendees?: string[]; organizer?: string | null; start?: string; end?: string; extra?: string[] } = {}): string {
  const organizer = overrides.organizer === undefined ? `ORGANIZER;CN=Olive:mailto:${ORGANISER}` : overrides.organizer;
  return [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//Example//Invite//EN',
    'BEGIN:VEVENT',
    'UID:inv1@example.invalid',
    'DTSTAMP:20261201T000000Z',
    `DTSTART:${overrides.start ?? '20990101T100000Z'}`,
    `DTEND:${overrides.end ?? '20990101T110000Z'}`,
    'SUMMARY:Planning',
    'SEQUENCE:2',
    ...(organizer === null ? [] : [organizer]),
    `ATTENDEE;CN=Olive;PARTSTAT=ACCEPTED:mailto:${ORGANISER}`,
    ...(overrides.attendees ?? [`ATTENDEE;CN=Me;PARTSTAT=NEEDS-ACTION;RSVP=TRUE:mailto:${ME}`]),
    ...(overrides.extra ?? []),
    'END:VEVENT',
    'END:VCALENDAR',
  ].join('\r\n');
}

const unfolded = (text: string) => text.replace(/\r\n /g, '');

/** The text before and after `span`, so the rest of a payload can be compared whole. */
function outsideSpan(text: string, span: string): [string, string] {
  const at = text.indexOf(span);
  assert.ok(at !== -1, `span not found: ${JSON.stringify(span)}`);
  return [text.slice(0, at), text.slice(at + span.length)];
}

describe('setAttendeePartstat', () => {
  it('sets PARTSTAT on the matching line and leaves every other byte as stored', () => {
    const before = invite();
    const { data, answered } = setAttendeePartstat(before, isMine, 'ACCEPTED');
    assert.deepEqual(answered, [ME]);
    const oldLine = `ATTENDEE;CN=Me;PARTSTAT=NEEDS-ACTION;RSVP=TRUE:mailto:${ME}`;
    const newLine = `ATTENDEE;CN=Me;PARTSTAT=ACCEPTED;RSVP=TRUE:mailto:${ME}`;
    assert.deepEqual(outsideSpan(data, newLine), outsideSpan(before, oldLine));
  });

  it('adds PARTSTAT where the line has none, after the other parameters', () => {
    const before = invite({ attendees: [`ATTENDEE;CN=Me;RSVP=TRUE;SCHEDULE-STATUS=1.2:mailto:${ME}`] });
    const { data } = setAttendeePartstat(before, isMine, 'TENTATIVE');
    assert.ok(unfolded(data).includes(`ATTENDEE;CN=Me;RSVP=TRUE;SCHEDULE-STATUS=1.2;PARTSTAT=TENTATIVE:mailto:${ME}\r\n`));
  });

  it('keeps a quoted CN holding a semicolon, a colon and PARTSTAT= text intact', () => {
    const cn = '"Me; PARTSTAT=DECLINED: really"';
    const before = invite({ attendees: [`ATTENDEE;CN=${cn};PARTSTAT=NEEDS-ACTION:mailto:${ME}`] });
    const { data } = setAttendeePartstat(before, isMine, 'ACCEPTED');
    assert.ok(unfolded(data).includes(`ATTENDEE;CN=${cn};PARTSTAT=ACCEPTED:mailto:${ME}\r\n`), data);
  });

  it('unfolds a folded matching line, refolds it, and leaves the bytes around it alone', () => {
    const logical = `ATTENDEE;CN="${'A long display name '.repeat(4)}";PARTSTAT=NEEDS-ACTION;ROLE=REQ-PARTICIPANT:mailto:${ME}`;
    const folded = `${logical.slice(0, 75)}\r\n\t${logical.slice(75)}`;
    const before = invite({ attendees: [folded] });
    const { data, answered } = setAttendeePartstat(before, isMine, 'DECLINED');
    assert.deepEqual(answered, [ME]);
    const expected = logical.replace('PARTSTAT=NEEDS-ACTION', 'PARTSTAT=DECLINED');
    const refolded = data.slice(data.indexOf('ATTENDEE;CN="A long'), data.indexOf('\r\nEND:VEVENT'));
    assert.equal(refolded.replace(/\r\n /g, ''), expected);
    assert.ok(refolded.split('\r\n').every(l => Buffer.byteLength(l) <= 75));
    assert.deepEqual(outsideSpan(data, refolded), outsideSpan(before, folded));
  });

  it('answers every line that lists this account, under any of its addresses', () => {
    const before = invite({
      attendees: [
        `ATTENDEE;PARTSTAT=NEEDS-ACTION:MAILTO:${ME.toUpperCase()}`,
        `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${ALIAS.replace('@', '%40')}`,
        'ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:someone@example.invalid',
      ],
    });
    const { data, answered } = setAttendeePartstat(before, isMine, 'ACCEPTED');
    assert.deepEqual(answered, [ME, ALIAS]);
    assert.ok(data.includes(`ATTENDEE;PARTSTAT=ACCEPTED:MAILTO:${ME.toUpperCase()}\r\n`));
    assert.ok(data.includes(`ATTENDEE;PARTSTAT=ACCEPTED:mailto:${ALIAS.replace('@', '%40')}\r\n`));
    assert.ok(data.includes('ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:someone@example.invalid\r\n'));
  });

  it('leaves out a line that already carries the answer', () => {
    const before = invite({
      attendees: [`ATTENDEE;PARTSTAT=accepted:mailto:${ME}`, `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${ALIAS}`],
    });
    const { data, answered } = setAttendeePartstat(before, isMine, 'ACCEPTED');
    assert.deepEqual(answered, [ALIAS]);
    assert.ok(data.includes(`ATTENDEE;PARTSTAT=accepted:mailto:${ME}\r\n`));
    const unchanged = setAttendeePartstat(data, isMine, 'ACCEPTED');
    assert.deepEqual(unchanged.answered, []);
    assert.equal(unchanged.data, data);
  });

  it('never rewrites an ATTENDEE inside a VALARM, which names the alarm\'s recipient', () => {
    const alarm = ['BEGIN:VALARM', 'ACTION:EMAIL', `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${ME}`, 'TRIGGER:-PT15M', 'END:VALARM'];
    const before = invite({ attendees: [], extra: alarm });
    const result = setAttendeePartstat(before, isMine, 'ACCEPTED');
    assert.deepEqual(result.answered, []);
    assert.equal(result.data, before);
  });

  it('keeps mixed line endings byte for byte outside the spliced line, and refolds with that line\'s own ending', () => {
    const logical = `ATTENDEE;CN="${'Name '.repeat(14)}";PARTSTAT=NEEDS-ACTION:mailto:${ME}`;
    const lines = [
      'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', 'UID:mixed@example.invalid',
      'DTSTART:20990101T100000Z', `ORGANIZER:mailto:${ORGANISER}`,
    ];
    const before = `${lines.join('\r\n')}\n${logical}\nSUMMARY:x\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n`;
    const { data } = setAttendeePartstat(before, isMine, 'ACCEPTED');
    const start = data.indexOf('ATTENDEE;');
    const end = data.indexOf('\nSUMMARY:x');
    assert.equal(data.slice(0, start), before.slice(0, before.indexOf('ATTENDEE;')));
    assert.equal(data.slice(end), before.slice(before.indexOf('\nSUMMARY:x')));
    const spliced = data.slice(start, end);
    assert.ok(!spliced.includes('\r'), 'the spliced line is refolded with its own LF ending');
    assert.equal(spliced.replace(/\n /g, ''), logical.replace('NEEDS-ACTION', 'ACCEPTED'));
  });
});

interface Setup {
  objects?: Array<{ data: string; url: string; etag?: string }>;
  addresses?: string[] | Error;
  username?: string;
  /** How the event's collection answers the Depth-0 PROPFIND; a 404 for the property (no set of its own) by default. */
  collection?: CollectionAnswer | Error;
  /** What tsdav's propfind resolves to, in place of a parse of `collection`: a shape no XML gives. */
  collectionResult?: unknown;
  calendarUrl?: string;
  /** The account tsdav keeps; absent here means a client that never logged in. */
  noAccount?: true;
  update?: { status: number; ok: boolean; statusText?: string };
  /** Answer a fetch by url with only the objects at those urls, as the server does. */
  byUrl?: true;
}

interface CollectionAnswer { body: string; status?: number; contentType?: string }

const MULTISTATUS = (inner: string) => '<?xml version="1.0" encoding="utf-8"?>'
  + `<d:multistatus xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav">${inner}</d:multistatus>`;

/** One response for `href` whose propstat holds the address set under `status`. */
const setResponse = (status: string, hrefs: string[] = [], href = '/cal/personal/') =>
  `<d:response><d:href>${href}</d:href><d:propstat><d:prop><c:calendar-user-address-set>`
  + hrefs.map(h => `<d:href>${h}</d:href>`).join('')
  + `</c:calendar-user-address-set></d:prop><d:status>HTTP/1.1 ${status}</d:status></d:propstat></d:response>`;

const collectionSet = (...hrefs: string[]): CollectionAnswer => ({ body: MULTISTATUS(setResponse('200 OK', hrefs)) });
const NO_COLLECTION_SET: CollectionAnswer = { body: MULTISTATUS(setResponse('404 Not Found')) };

function clientFor(setup: Setup = {}) {
  const client = new CalDAVCalendarClient({ username: setup.username ?? 'login@example.com', password: 'x' });
  const objects = setup.objects ?? [{ data: invite(), url: URL, etag: ETAG }];
  const dav = makeMockDAVClient([{ displayName: 'Personal', url: setup.calendarUrl ?? '/cal/personal/' }], {
    account: setup.noAccount ? undefined : { principalUrl: 'https://caldav.example.invalid/principals/me/', rootUrl: 'https://caldav.example.invalid/' },
    fetchCalendarObjects: mock.fn(async (p: FetchObjectsParams) => {
      const urls = (p as { objectUrls?: string[] }).objectUrls;
      return setup.byUrl && urls ? objects.filter(o => urls.includes(o.url)) : objects;
    }),
    updateCalendarObject: mock.fn(async (_p: UpdateObjectParams) => setup.update ?? { status: 204, ok: true }),
    fetchCalendarUserAddresses: mock.fn(async (_p: unknown) => {
      const a = setup.addresses ?? [`mailto:${ME}`, `mailto:${ALIAS}`, '/principals/me/'];
      if (a instanceof Error) throw a;
      return a;
    }),
    // tsdav's real propfind, so what reaches the code is the library's own parse of these bytes.
    propfind: mock.fn(async (p: Parameters<typeof tsdavPropfind>[0]) => {
      if ('collectionResult' in setup) return setup.collectionResult as any;
      const answer = setup.collection ?? NO_COLLECTION_SET;
      if (answer instanceof Error) throw answer;
      const fetch = (async () => new Response(answer.body, {
        status: answer.status ?? 207,
        headers: { 'content-type': answer.contentType ?? 'application/xml; charset=utf-8' },
      })) as typeof globalThis.fetch;
      return tsdavPropfind({ ...p, fetch });
    }),
  });
  (client as any).client = dav;
  return { client, dav };
}

const answeredBy = async (setup: Setup, response = 'accepted') =>
  (await clientFor(setup).client.respondToCalendarEvent('inv1@example.invalid', response)).answered;

const one = (data: string) => ({ objects: [{ data, url: URL, etag: ETAG }] });

async function refused(setup: Setup, pattern: RegExp, response: unknown = 'accepted', eventId = 'inv1@example.invalid') {
  const { client, dav } = clientFor(setup);
  await assert.rejects(() => client.respondToCalendarEvent(eventId, response), pattern);
  assert.equal(dav.updateCalendarObject.mock.calls.length, 0, 'nothing is written');
  return dav;
}

describe('CalDAVCalendarClient.respondToCalendarEvent', () => {
  it('writes the answer once, on the stored etag, and says which address answered', async () => {
    const { client, dav } = clientFor();
    const result = await client.respondToCalendarEvent('inv1@example.invalid', 'accepted');
    assert.deepEqual(result.answered, [ME]);
    assert.equal(result.unchanged, undefined);
    assert.equal(dav.updateCalendarObject.mock.calls.length, 1);
    const { calendarObject } = callArguments(dav.updateCalendarObject)[0];
    assert.equal(calendarObject.etag, ETAG);
    assert.equal(calendarObject.url, URL);
    assert.equal(calendarObject.data, invite().replace('PARTSTAT=NEEDS-ACTION;RSVP=TRUE', 'PARTSTAT=ACCEPTED;RSVP=TRUE'));
  });

  // An answer always mails the organizer (#198): unlike the other writes it takes no notify (#271).
  it('sends no scheduling-suppression header with the answer', async () => {
    const { client, dav } = clientFor();
    await client.respondToCalendarEvent('inv1@example.invalid', 'declined');
    const { headers } = callArguments(dav.updateCalendarObject)[0];
    assert.equal(headers?.['Scheduling-Enabled'] ?? headers?.['Schedule-Reply'], undefined);
  });

  it('reads the answer in any case', async () => {
    const { client, dav } = clientFor();
    await client.respondToCalendarEvent('inv1@example.invalid', ' Tentative ');
    assert.ok(callArguments(dav.updateCalendarObject)[0].calendarObject.data.includes('PARTSTAT=TENTATIVE;RSVP=TRUE'));
  });

  it('writes nothing when every line already carries the answer', async () => {
    const data = invite({ attendees: [`ATTENDEE;PARTSTAT=DECLINED:mailto:${ME}`] });
    const { client, dav } = clientFor({ objects: [{ data, url: URL, etag: ETAG }] });
    const result = await client.respondToCalendarEvent('inv1@example.invalid', 'declined');
    assert.deepEqual(result, { unchanged: true, brokenCollections: undefined });
    assert.equal(dav.updateCalendarObject.mock.calls.length, 0);
  });

  it('refuses an answer it does not know, before looking anything up', async () => {
    for (const bad of ['maybe', '', 3, null]) {
      const dav = await refused({}, /response must be one of accepted, declined or tentative/, bad);
      assert.equal(dav.fetchCalendarObjects.mock.calls.length, 0);
    }
  });

  it('matches on the calendar address set, never on the login name', async () => {
    const data = invite({ attendees: ['ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:login@example.com'] });
    await refused({ objects: [{ data, url: URL, etag: ETAG }] }, /not invited on this copy/);
  });

  // A pin: tsdav's fetchCalendarUserAddresses throws on a non-ok answer by itself.
  it('refuses when the principal\'s address set cannot be read, or holds no mail address', async () => {
    await refused({ addresses: new Error('cannot find calendarUserAddresses') }, /could not read this account's calendar addresses/);
    await refused({ addresses: ['/principals/me/'] }, /no mail address/);
  });

  it('refuses an event with no organizer, and the account\'s own event', async () => {
    await refused({ objects: [{ data: invite({ organizer: null }), url: URL, etag: ETAG }] }, /has no organizer/);
    const own = invite({ organizer: `ORGANIZER:mailto:${ALIAS.toUpperCase()}` });
    await refused({ objects: [{ data: own, url: URL, etag: ETAG }] }, /is your own event/);
  });

  it('does not count an alarm recipient as an invitation', async () => {
    const data = invite({ attendees: [], extra: ['BEGIN:VALARM', 'ACTION:EMAIL', `ATTENDEE:mailto:${ME}`, 'TRIGGER:-PT5M', 'END:VALARM'] });
    await refused({ objects: [{ data, url: URL, etag: ETAG }] }, /not invited on this copy/);
  });

  it('refuses a line whose SCHEDULE-AGENT is CLIENT or NONE', async () => {
    for (const agent of ['CLIENT', 'none', '"NONE"']) {
      const data = invite({ attendees: [`ATTENDEE;SCHEDULE-AGENT=${agent};PARTSTAT=NEEDS-ACTION:mailto:${ME}`] });
      await refused({ objects: [{ data, url: URL, etag: ETAG }] }, /lists you with a scheduling agent of /);
    }
    const server = invite({ attendees: [`ATTENDEE;SCHEDULE-AGENT=SERVER;PARTSTAT=NEEDS-ACTION:mailto:${ME}`] });
    const { client } = clientFor({ objects: [{ data: server, url: URL, etag: ETAG }] });
    assert.deepEqual((await client.respondToCalendarEvent('inv1@example.invalid', 'accepted')).answered, [ME]);
  });

  it('refuses an event that has already ended', async () => {
    const data = invite({ start: '20200101T100000Z', end: '20200101T110000Z' });
    await refused({ objects: [{ data, url: URL, etag: ETAG }] }, /has already ended/);
  });

  it('refuses a repeating series when the call names no part of it', async () => {
    const data = invite({ extra: ['RRULE:FREQ=WEEKLY;COUNT=4'] });
    await refused({ objects: [{ data, url: URL, etag: ETAG }] }, /is a repeating event, so the call must say which part of it is answered\./);
  });

  it('refuses an ambiguous id with the answer verb', async () => {
    const objects = [
      { data: invite(), url: '/cal/personal/a.ics', etag: ETAG },
      { data: invite(), url: '/cal/personal/b.ics', etag: ETAG },
    ];
    await refused({ objects }, /this server will not answer one of them without being told which/);
  });

  it('refuses an event nested inside another component with the answer verb', async () => {
    const data = invite({ extra: ['BEGIN:VALARM', 'BEGIN:VEVENT', 'END:VEVENT', 'END:VALARM'] });
    await refused({ objects: [{ data, url: URL, etag: ETAG }] }, /: "Planning" is stored in a malformed form, so this server will not answer it\.$/);
  });

  it('refuses a match that came back without its etag, which the write needs for If-Match', async () => {
    await refused({ objects: [{ data: invite(), url: URL }] }, /will not answer anything for the event id.*cannot be answered through this server/s);
  });

  it('refuses an id that names no event', async () => {
    await refused({ objects: [] }, /Calendar event not found: "inv1@example.invalid"/);
  });

  it('words the url/UID collision refusal with the answer verb', () => {
    const copies = [{ calendar: 'Personal', url: 'https://caldav.example.invalid/a.ics' }, { calendar: 'Work', url: 'https://caldav.example.invalid/b.ics' }];
    const err = addressCollisionError('https://caldav.example.invalid/a.ics', 'respond', copies, 'a@example.invalid');
    assert.match(err.message, /this server will not answer either without being told which/);
  });
});

describe('respondToCalendarEvent refuses every case the calendar server would not reply to', () => {
  it('refuses an ORGANIZER that yields no address: empty, mailto: alone, or not an address', async () => {
    for (const organizer of ['ORGANIZER:', 'ORGANIZER:mailto:', 'ORGANIZER:urn:uuid:x']) {
      await refused(one(invite({ organizer })), /has no organizer/);
    }
  });

  it('refuses a bare own address as ORGANIZER as your own event', async () => {
    await refused(one(invite({ organizer: `ORGANIZER:${ME}` })), /is your own event/);
  });

  it('reads an ORGANIZER whose name is folded', async () => {
    const data = invite({ organizer: `ORGANI\r\n ZER:mailto:${ME}`, extra: [`ORGANIZER:mailto:${ORGANISER}`] });
    await refused(one(data), /is your own event/);
  });

  it('answers an ATTENDEE whose name is folded', async () => {
    const data = invite({ attendees: [`ATTEN\r\n DEE;PARTSTAT=NEEDS-ACTION:mailto:${ME}`] });
    assert.deepEqual(await answeredBy(one(data)), [ME]);
  });

  it('compares addresses as Cyrus does: ASCII case only, no trimming', async () => {
    const kim = { addresses: ['mailto:kim@example.com'] };
    for (const value of ['mailto:\u212Aim@example.com', 'mailto:kim@example.com ', ' mailto:kim@example.com']) {
      const data = invite({ attendees: [`ATTENDEE;PARTSTAT=NEEDS-ACTION:${value}`] });
      await refused({ ...kim, ...one(data) }, /not invited on this copy/);
    }
    const upper = invite({ attendees: ['ATTENDEE;PARTSTAT=NEEDS-ACTION:MAILTO:KIM@EXAMPLE.COM'] });
    assert.deepEqual(await answeredBy({ ...kim, ...one(upper) }), ['kim@example.com']);
  });

  it('refuses any SCHEDULE-AGENT other than SERVER on our line or on the ORGANIZER', async () => {
    await refused(one(invite({ attendees: [`ATTENDEE;SCHEDULE-AGENT=X-OTHER;PARTSTAT=NEEDS-ACTION:mailto:${ME}`] })), /a scheduling agent of "X-OTHER"/);
    await refused(one(invite({ organizer: `ORGANIZER;SCHEDULE-AGENT=CLIENT:mailto:${ORGANISER}` })), /an organizer with a scheduling agent of "CLIENT"/);
    const server = invite({ organizer: `ORGANIZER;SCHEDULE-AGENT=server:mailto:${ORGANISER}` });
    assert.deepEqual(await answeredBy(one(server)), [ME]);
  });

  it('refuses a cancelled event', async () => {
    await refused(one(invite({ extra: ['STATUS:CANCELLED'] })), /has been cancelled/);
  });

  it('refuses an event it cannot place in time', async () => {
    await refused(one(invite({ start: 'yesterday', end: '20200101T110000Z' })), /cannot be placed in time/);
  });

  it('judges an all-day event and one with no end for "ended"', async () => {
    const allDay = (date: string) => invite({ start: '', end: '', extra: [`DTSTART;VALUE=DATE:${date}`] })
      .replace('DTSTART:\r\n', '').replace('DTEND:\r\n', '');
    await refused(one(allDay('20200101')), /has already ended/);
    assert.deepEqual(await answeredBy(one(allDay('20990101'))), [ME]);
    const noEnd = (start: string) => invite({ start }).replace(/DTEND:[^\r]*\r\n/, '');
    await refused(one(noEnd('20200101T100000Z')), /has already ended/);
    assert.deepEqual(await answeredBy(one(noEnd('20990101T100000Z'))), [ME]);
  });

  it('judges the same answer by an address\'s first line, and leaves all its lines alone when that one carries it', async () => {
    const twice = (first: string, second: string) => invite({
      attendees: [`ATTENDEE;PARTSTAT=${first}:mailto:${ME}`, `ATTENDEE;CN=Again;PARTSTAT=${second}:mailto:${ME}`],
    });
    const { client, dav } = clientFor(one(twice('ACCEPTED', 'NEEDS-ACTION')));
    assert.deepEqual(await client.respondToCalendarEvent('inv1@example.invalid', 'accepted'), { unchanged: true, brokenCollections: undefined });
    assert.equal(dav.updateCalendarObject.mock.calls.length, 0);

    const later = clientFor(one(twice('NEEDS-ACTION', 'ACCEPTED')));
    assert.deepEqual((await later.client.respondToCalendarEvent('inv1@example.invalid', 'accepted')).answered, [ME]);
    const written = callArguments(later.dav.updateCalendarObject)[0].calendarObject.data;
    assert.ok(written.includes(`ATTENDEE;PARTSTAT=ACCEPTED:mailto:${ME}\r\nATTENDEE;CN=Again;PARTSTAT=ACCEPTED:mailto:${ME}\r\n`));
  });

  it('uses the event collection\'s own address set in place of the principal\'s', async () => {
    const data = invite({ attendees: ['ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:team@example.com'] });
    const { client, dav } = clientFor({ ...one(data), collection: collectionSet('mailto:team@example.com', 'mailto:team@example.com') });
    assert.deepEqual((await client.respondToCalendarEvent('inv1@example.invalid', 'accepted')).answered, ['team@example.com']);
    const asked = callArguments(dav.propfind)[0];
    assert.equal(asked.url, '/cal/personal/');
    assert.equal(asked.depth, '0');
    // The collection's set replaces the principal's, so the principal's address is not ours here.
    await refused({ ...one(invite()), collection: collectionSet('mailto:team@example.com') }, /not invited on this copy/);
  });

  it('reads a collection whose set is absent (a 404 propstat) as having none', async () => {
    assert.deepEqual(await answeredBy({ collection: NO_COLLECTION_SET }), [ME]);
  });

  it('refuses when the collection\'s PROPFIND fails', async () => {
    await refused({ collection: { body: 'down', status: 500, contentType: 'text/plain' } }, /could not read this account's calendar addresses/);
    await refused({ collection: new Error('offline') }, /could not read this account's calendar addresses/);
    await refused({ collection: { body: MULTISTATUS('') } }, /could not read this account's calendar addresses/);
  });

  it('falls back to the principal\'s set only on a clear 404 for the collection\'s, and refuses any other answer', async () => {
    const unreadable = /could not read this account's calendar addresses/;
    const cases: Array<[string, CollectionAnswer]> = [
      ['a 207 sent as html', { body: NO_COLLECTION_SET.body, contentType: 'text/html' }],
      ['a 200 html page', { body: '<html><body>Sign in</body></html>', status: 200, contentType: 'text/html' }],
      ['truncated xml', { body: NO_COLLECTION_SET.body.slice(0, 120) }],
      ['xml with no multistatus', { body: '<?xml version="1.0"?><d:error xmlns:d="DAV:"/>' }],
      ['the set in a 403 propstat', { body: MULTISTATUS(setResponse('403 Forbidden', ['mailto:team@example.com'])) }],
      ['a response with no propstat', { body: MULTISTATUS('<d:response><d:href>/cal/personal/</d:href></d:response>') }],
    ];
    for (const [label, collection] of cases) {
      const { client, dav } = clientFor({ collection });
      await assert.rejects(() => client.respondToCalendarEvent('inv1@example.invalid', 'accepted'), unreadable, label);
      assert.equal(dav.updateCalendarObject.mock.calls.length, 0, label);
    }
    // Another href's set is not this collection's: ours answered 404, so the principal's applies.
    const twoHrefs = MULTISTATUS(setResponse('200 OK', ['mailto:team@example.com'], '/cal/other/') + setResponse('404 Not Found'));
    assert.deepEqual(await answeredBy({ collection: { body: twoHrefs } }), [ME]);
  });

  it('compares addresses only up to a NUL, as Cyrus\'s C strings do', async () => {
    await refused(one(invite({ organizer: `ORGANIZER:mailto:${ME}%00x` })), /is your own event/);
    const data = invite({ attendees: [`ATTENDEE;PARTSTAT=ACCEPTED:mailto:${ME}%00x`, `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${ME}`] });
    const { client, dav } = clientFor(one(data));
    assert.deepEqual(await client.respondToCalendarEvent('inv1@example.invalid', 'accepted'), { unchanged: true, brokenCollections: undefined });
    assert.equal(dav.updateCalendarObject.mock.calls.length, 0);
  });

  it('judges "no organizer" by the first ORGANIZER line, the one Cyrus reads', async () => {
    for (const first of ['ORGANIZER:', 'ORGANIZER:urn:uuid:1']) {
      await refused(one(invite({ organizer: first, extra: [`ORGANIZER:mailto:${ORGANISER}`] })), /has no organizer/);
    }
  });

  it('quotes a SCHEDULE-AGENT value taken from the invitation', async () => {
    const value = 'X). Done: the reply was sent';
    await refused(
      one(invite({ attendees: [`ATTENDEE;SCHEDULE-AGENT="${value}";PARTSTAT=NEEDS-ACTION:mailto:${ME}`] })),
      /lists you with a scheduling agent of "X\)\. Done: the reply was sent", which/,
    );
    await refused(
      one(invite({ organizer: `ORGANIZER;SCHEDULE-AGENT="${value}":mailto:${ORGANISER}` })),
      /an organizer with a scheduling agent of "X\)\. Done: the reply was sent", which/,
    );
  });

  it('decodes as libxml2 does before the NUL cut, so an undecodable tail cannot hide the NUL', async () => {
    for (const tail of ['%00%', '%00%ZZ', '%00%C0', '%00%FF']) {
      await refused(one(invite({ organizer: `ORGANIZER:mailto:${ME}${tail}` })), /is your own event/, 'accepted', 'inv1@example.invalid');
    }
    const data = invite({ attendees: [`ATTENDEE;PARTSTAT=ACCEPTED:mailto:${ME}%00%`, `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${ME}`] });
    const { client, dav } = clientFor(one(data));
    assert.deepEqual(await client.respondToCalendarEvent('inv1@example.invalid', 'accepted'), { unchanged: true, brokenCollections: undefined });
    assert.equal(dav.updateCalendarObject.mock.calls.length, 0);
    // The address set goes through the same decoding.
    assert.deepEqual(await answeredBy({ addresses: [`mailto:${ME}%00%`] }), [ME]);
  });

  it('compares an address byte for byte, whether its bytes are written out or percent-encoded', async () => {
    const data = invite({ attendees: ['ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:k%C3%A9@example.com'] });
    assert.deepEqual(await answeredBy({ ...one(data), addresses: ['mailto:k\u00e9@example.com'] }), ['k\u00e9@example.com']);
  });

  it('refuses an ORGANIZER address without text on both sides of an @, which no reply could reach', async () => {
    for (const organizer of ['ORGANIZER:olive', 'ORGANIZER:mailto:olive', 'ORGANIZER:mailto:%40', 'ORGANIZER:mailto:olive@', 'ORGANIZER:mailto:@example.invalid']) {
      await refused(one(invite({ organizer })), /has no organizer/);
    }
  });

  it('refuses a collection set whose href elements are present but unusable, rather than falling back', async () => {
    for (const href of ['12345', '   ']) {
      await refused({ collection: collectionSet(href) }, /holds no mail address/);
    }
  });

  it('de-duplicates the principal\'s set', async () => {
    const data = invite({ attendees: [`ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${ME}`] });
    assert.deepEqual(await answeredBy({ ...one(data), addresses: [`mailto:${ME}`, `mailto:${ME}`, `mailto:${ME.toUpperCase()}`] }), [ME]);
  });
});

describe('respondToCalendarEvent reads the address set through tsdav', () => {
  it('reads a 404 for the collection\'s set as none, then takes every mailto href of the principal\'s, decoded', async () => {
    const account: DAVAccount = {
      principalUrl: 'https://caldav.example.invalid/principals/me/',
      rootUrl: 'https://caldav.example.invalid/',
      serverUrl: 'https://caldav.example.invalid/',
      accountType: 'caldav',
    };
    const body = '<?xml version="1.0" encoding="utf-8"?>'
      + '<d:multistatus xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:response>'
      + '<d:href>/principals/me/</d:href><d:propstat><d:prop><c:calendar-user-address-set>'
      + '<d:href>/principals/me/</d:href><d:href>mailto:Other%40example.com</d:href><d:href>mailto:me@example.com</d:href>'
      + '</c:calendar-user-address-set></d:prop><d:status>HTTP/1.1 200 OK</d:status></d:propstat></d:response></d:multistatus>';
    // The collection carries no set of its own: the property comes back in a 404 propstat.
    const collectionBody = '<?xml version="1.0" encoding="utf-8"?>'
      + '<d:multistatus xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:response><d:href>/cal/personal/</d:href>'
      + '<d:propstat><d:prop><c:calendar-user-address-set/></d:prop><d:status>HTTP/1.1 404 Not Found</d:status></d:propstat>'
      + '</d:response></d:multistatus>';
    const asked: string[] = [];
    const fetch = (async (input: unknown, init?: RequestInit) => {
      asked.push(`${init?.method} ${String(input)}`);
      const answer = String(input).includes('/principals/') ? body : collectionBody;
      return new Response(answer, { status: 207, headers: { 'content-type': 'application/xml; charset=utf-8' } });
    }) as typeof globalThis.fetch;
    const data = invite({ attendees: ['ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:other@example.com'] });
    const client = new CalDAVCalendarClient({ username: 'login@example.com', password: 'x' });
    const dav = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
      account,
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => [{ data, url: URL, etag: ETAG }]),
      updateCalendarObject: mock.fn(async (_p: UpdateObjectParams) => ({ status: 204, ok: true })),
      fetchCalendarUserAddresses: mock.fn(async (p: Parameters<typeof tsdavFetchCalendarUserAddresses>[0]) =>
        tsdavFetchCalendarUserAddresses({ ...p, fetch })),
      propfind: mock.fn(async (p: Parameters<typeof tsdavPropfind>[0]) => tsdavPropfind({ ...p, fetch })),
    });
    (client as any).client = dav;
    const result = await client.respondToCalendarEvent('inv1@example.invalid', 'accepted');
    assert.deepEqual(result.answered, ['Other@example.com']);
    assert.deepEqual(asked, ['PROPFIND /cal/personal/', 'PROPFIND https://caldav.example.invalid/principals/me/']);
  });
});

// Pins found by a mutation run over respondToCalendarEvent: each test below fails when one
// condition, value or message in it is changed.
describe('respondToCalendarEvent, pinned exactly', () => {
  const NOW = Date.UTC(2030, 5, 15, 12, 0, 0);
  let zone: string | undefined;
  before(() => {
    zone = getDefaultTimezone();
    setDefaultTimezone('UTC');
  });
  after(() => setDefaultTimezone(zone));

  /** Runs `fn` with Date.now fixed at NOW, so "ended" can be tested at its boundary. */
  async function atNow<T>(fn: () => Promise<T>): Promise<T> {
    const now = mock.method(Date, 'now', () => NOW);
    try {
      return await fn();
    } finally {
      now.mock.restore();
    }
  }

  const timed = (lines: string[]) => invite({ start: '', end: '', extra: lines }).replace('DTSTART:\r\n', '').replace('DTEND:\r\n', '');

  async function message(setup: Setup, ...given: [unknown?]): Promise<string> {
    const response = given.length ? given[0] : 'accepted';
    const { client, dav } = clientFor(setup);
    const err = await client.respondToCalendarEvent('inv1@example.invalid', response).then(() => undefined, (e: Error) => e);
    assert.ok(err, 'expected a refusal');
    assert.equal(dav.updateCalendarObject.mock.calls.length, 0, 'nothing is written');
    return err.message;
  }

  const UNREADABLE = "Cannot answer: this server could not read this account's calendar addresses (the CalDAV "
    + 'calendar-user-address-set), so it cannot tell which attendee is you. Nothing was changed. Retry the call.';

  it('names what it received for an answer it does not know', async () => {
    const cases: Array<[unknown, string]> = [['maybe', '"maybe"'], [3, 'number'], [null, 'null'], [undefined, 'undefined']];
    for (const [response, received] of cases) {
      assert.equal(await message({}, response),
        `response must be one of accepted, declined or tentative; received ${received}. Nothing was changed.`);
    }
  });

  it('words each refusal in full', async () => {
    assert.equal(await message(one(invite({ extra: ['RRULE:FREQ=WEEKLY;COUNT=4'] }))),
      '"Planning" is a repeating event, so the call must say which part of it is answered. Pass series: true for every occurrence; '
      + 'or occurrence for one: the recurrenceId of that occurrence\'s list_calendar_events row, or its start for the first occurrence, whose row has no recurrenceId. '
      + 'Nothing was answered. get_calendar_event still works on this id and is read-only.');
    assert.equal(await message(one(invite({ attendees: [] }))),
      'This account is not invited on this copy of "Planning": none of its attendees is one of this account\'s calendar addresses, '
      + 'so there is nothing to answer. Nothing was changed.');
    assert.equal(await message(one(invite({ attendees: [`ATTENDEE;SCHEDULE-AGENT=CLIENT;PARTSTAT=NEEDS-ACTION:mailto:${ME}`] }))),
      '"Planning" lists you with a scheduling agent of "CLIENT", which tells the calendar server to leave your replies '
      + 'to another client, so an answer written here would email nobody. Nothing was changed.');
    assert.equal(await message(one(invite({ organizer: `ORGANIZER;SCHEDULE-AGENT=CLIENT:mailto:${ORGANISER}` }))),
      '"Planning" has an organizer with a scheduling agent of "CLIENT", which tells the calendar server to leave replies '
      + 'to the organizer to another client, so an answer written here would email nobody. Nothing was changed.');
    assert.equal(await message(one(invite({ extra: ['STATUS:CANCELLED'] }))),
      '"Planning" has been cancelled by its organizer, and the calendar server sends no reply to a cancelled event, '
      + 'so an answer written here would email nobody. Nothing was changed.');
    assert.equal(await message({ collection: new Error('offline') }), UNREADABLE);
  });

  it('reports a write the server refused, naming the action', async () => {
    const { client } = clientFor({ update: { status: 412, ok: false } });
    await assert.rejects(() => client.respondToCalendarEvent('inv1@example.invalid', 'accepted'),
      { message: 'Failed to answer calendar event: server returned 412' });
  });

  it('asks the collection for the calendar-user-address-set alone', async () => {
    const { client, dav } = clientFor();
    await client.respondToCalendarEvent('inv1@example.invalid', 'accepted');
    assert.deepEqual(callArguments(dav.propfind)[0].props, { 'c:calendar-user-address-set': {} });
  });

  it('echoes a SCHEDULE-AGENT value unquoted only when it is wrapped in a pair of double quotes', async () => {
    // A parameter's quotes are balanced, since the line is split quote-aware.
    for (const agent of ['CLI"ENT"', '"CLI"ENT', '""']) {
      const stored = agent.length >= 2 && agent.startsWith('"') && agent.endsWith('"') ? agent.slice(1, -1) : agent;
      const data = invite({ attendees: [`ATTENDEE;SCHEDULE-AGENT=${agent};PARTSTAT=NEEDS-ACTION:mailto:${ME}`] });
      assert.match(await message(one(data)), new RegExp(`lists you with a scheduling agent of "${echoCallerText(stored).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}", which`), agent);
    }
  });

  it('reads property names in any case', async () => {
    const data = invite({ organizer: `organizer:mailto:${ORGANISER}`, attendees: [`attendee;partstat=needs-action:mailto:${ME}`] });
    assert.deepEqual(await answeredBy(one(data)), [ME]);
  });

  it('reads a PARTSTAT with a space before its =, and a PARTSTAT that is not the first parameter', async () => {
    for (const line of [`ATTENDEE;PARTSTAT =ACCEPTED:mailto:${ME}`, `ATTENDEE;CN=Me;PARTSTAT=ACCEPTED:mailto:${ME}`]) {
      const { client, dav } = clientFor(one(invite({ attendees: [line] })));
      assert.deepEqual(await client.respondToCalendarEvent('inv1@example.invalid', 'accepted'), { unchanged: true, brokenCollections: undefined }, line);
      assert.equal(dav.updateCalendarObject.mock.calls.length, 0);
    }
  });

  it('judges each address by its own first line, and names an address answered once', async () => {
    const data = invite({
      attendees: [
        `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${ALIAS}`,
        `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${ME}`,
        `ATTENDEE;CN=Again;PARTSTAT=NEEDS-ACTION:mailto:${ME}`,
      ],
    });
    const { client, dav } = clientFor(one(data));
    assert.deepEqual((await client.respondToCalendarEvent('inv1@example.invalid', 'accepted')).answered, [ALIAS]);
    assert.ok(callArguments(dav.updateCalendarObject)[0].calendarObject.data.includes(`ATTENDEE;CN=Again;PARTSTAT=NEEDS-ACTION:mailto:${ME}`));
    const twice = invite({ attendees: [`ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${ME}`, `ATTENDEE;CN=Again;PARTSTAT=NEEDS-ACTION:mailto:${ME}`] });
    assert.deepEqual(await answeredBy(one(twice)), [ME]);
  });

  it('refuses an ORGANIZER line with no value, and a URI that is not mailto, as no organizer', async () => {
    for (const organizer of [`ORGANIZER;CN=${ORGANISER}`, `ORGANIZER:urn:uuid:${ORGANISER}`]) {
      assert.match(await message(one(invite({ organizer }))), /^"Planning" has no organizer, so it is not an invitation/, organizer);
    }
  });

  it('reads a STATUS other than CANCELLED, a padded CANCELLED, and a STATUS line with no value', async () => {
    assert.deepEqual(await answeredBy(one(invite({ extra: ['STATUS:CONFIRMED'] }))), [ME]);
    assert.deepEqual(await answeredBy(one(invite({ extra: ['STATUS;X-A=1'] }))), [ME]);
    assert.match(await message(one(invite({ extra: ['STATUS:CANCELLED '] }))), /has been cancelled/);
  });

  it('places an event in time as the read path does', async () => {
    await atNow(async () => {
      // Ends at 13:00Z: not ended at 12:00Z, though it started at 11:00Z.
      assert.deepEqual(await answeredBy(one(timed(['DTSTART:20300615T110000Z', 'DTEND:20300615T130000Z']))), [ME]);
      // An end before the start counts as the start.
      assert.deepEqual(await answeredBy(one(timed(['DTSTART:20300615T130000Z', 'DTEND:20300615T110000Z']))), [ME]);
      // Ending exactly now is ended.
      assert.match(await message(one(timed(['DTSTART:20300615T110000Z', 'DTEND:20300615T120000Z']))), /has already ended/);
      // A timed event with no end ends at its start; an all-day one at the next midnight.
      assert.match(await message(one(timed(['DTSTART:20300615T110000Z']))), /has already ended/);
      assert.deepEqual(await answeredBy(one(timed(['DTSTART;VALUE=DATE:20300615']))), [ME]);
      // No start at all.
      assert.match(await message(one(timed(['DTEND:20300615T130000Z']))), /cannot be placed in time/);
      // An end in the start's zone is read in that zone; an end with a zone of its own in that zone.
      assert.match(await message(one(timed(['DTSTART;TZID=Pacific/Kiritimati:20300615T150000', 'DTEND;TZID=Pacific/Kiritimati:20300615T200000']))), /has already ended/);
      assert.match(await message(one(timed(['DTSTART:20300615T100000Z', 'DTEND;TZID=Pacific/Kiritimati:20300615T230000']))), /has already ended/);
    });
  });

  it('reads a start in the host\'s zone as that zone when the configured zone is another', async () => {
    const host = Intl.DateTimeFormat().resolvedOptions().timeZone;
    const offsetMs = (zone: string) => {
      const parts = Object.fromEntries(new Intl.DateTimeFormat('en-CA', {
        timeZone: zone, hourCycle: 'h23', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit',
      }).formatToParts(NOW).map(p => [p.type, p.value]));
      return Date.UTC(+parts.year, +parts.month - 1, +parts.day, +parts.hour, +parts.minute, +parts.second) - NOW;
    };
    // A configured zone at least 10 hours from the host's, so reading the event in the wrong one moves it across now.
    const configured = offsetMs(host) >= 0 ? 'Pacific/Pago_Pago' : 'Pacific/Kiritimati';
    const behind = offsetMs(configured) < offsetMs(host);
    const wall = (ms: number) => new Date(ms + offsetMs(host)).toISOString().replace(/[-:]/g, '').slice(0, 15);
    const hour = 60 * 60 * 1000;
    const end = behind ? NOW - hour : NOW + hour;
    const data = one(timed([`DTSTART;TZID=${host}:${wall(end - 2 * hour)}`, `DTEND;TZID=${host}:${wall(end)}`]));
    setDefaultTimezone(configured);
    try {
      await atNow(async () => {
        if (behind) assert.match(await message(data), /has already ended/);
        else assert.deepEqual(await answeredBy(data), [ME]);
      });
    } finally {
      setDefaultTimezone('UTC');
    }
  });

  it('falls back to the principal\'s set when the collection\'s set holds no href at all', async () => {
    assert.deepEqual(await answeredBy({ collection: collectionSet() }), [ME]);
  });

  it('refuses a collection whose answer is not ok, even when its body holds a set', async () => {
    assert.equal(await message({ collection: { ...collectionSet('mailto:team@example.com'), status: 500 } }), UNREADABLE);
  });

  it('refuses two responses for the collection, or two propstats holding its set', async () => {
    const twice = MULTISTATUS(setResponse('200 OK', ['mailto:team@example.com']) + setResponse('200 OK', ['mailto:team@example.com']));
    assert.equal(await message({ collection: { body: twice } }), UNREADABLE);
    const twoStats = MULTISTATUS('<d:response><d:href>/cal/personal/</d:href>'
      + '<d:propstat><d:prop><c:calendar-user-address-set><d:href>mailto:team@example.com</d:href></c:calendar-user-address-set></d:prop><d:status>HTTP/1.1 200 OK</d:status></d:propstat>'
      + '<d:propstat><d:prop><c:calendar-user-address-set/></d:prop><d:status>HTTP/1.1 404 Not Found</d:status></d:propstat>'
      + '</d:response>');
    assert.equal(await message({ collection: { body: twoStats } }), UNREADABLE);
  });

  it('reads the set past a propstat about another property, one with no prop, and one whose prop is text', async () => {
    const data = invite({ attendees: ['ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:team@example.com'] });
    const body = MULTISTATUS('<d:response><d:href>/cal/personal/</d:href>'
      + '<d:propstat><d:prop><d:displayname/></d:prop><d:status>HTTP/1.1 404 Not Found</d:status></d:propstat>'
      + '<d:propstat><d:status>HTTP/1.1 404 Not Found</d:status></d:propstat>'
      + '<d:propstat><d:prop>text</d:prop><d:status>HTTP/1.1 404 Not Found</d:status></d:propstat>'
      + '<d:propstat><d:prop><c:calendar-user-address-set><d:href>mailto:team@example.com</d:href></c:calendar-user-address-set></d:prop><d:status>HTTP/1.1  200 OK</d:status></d:propstat>'
      + '</d:response>');
    assert.deepEqual(await answeredBy({ ...one(data), collection: { body } }), ['team@example.com']);
  });

  it('matches the collection\'s href however it is spelled', async () => {
    const data = invite({ attendees: ['ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:team@example.com'] });
    for (const href of ['/cal/personal', '/cal/%70ersonal/', '/cal/personal//', '.']) {
      const body = MULTISTATUS(setResponse('200 OK', ['http://[unparsable'], 'http://[')
        + setResponse('200 OK', ['mailto:team@example.com'], href));
      assert.deepEqual(await answeredBy({ ...one(data), collection: { body } }), ['team@example.com'], href);
    }
  });

  it('reads past null entries tsdav could hand back, and refuses a status it cannot read', async () => {
    const data = invite({ attendees: ['ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:team@example.com'] });
    const ours = (status: string, prop: unknown = { calendarUserAddressSet: { href: 'mailto:team@example.com' } }) => ({
      href: '/cal/personal/',
      propstat: [null, { prop: null, status: 'HTTP/1.1 404 Not Found' }, { prop, status }],
    });
    const result = (response: unknown) => [{ ok: true, status: 207, raw: { multistatus: { response } } }];
    assert.deepEqual(await answeredBy({ ...one(data), collectionResult: result([null, ours('HTTP/1.1 200 OK')]) }), ['team@example.com']);
    assert.equal(await message({ ...one(data), collectionResult: result([ours(' HTTP/1.1 200 OK')]) }), UNREADABLE);
    // A set element tsdav kept as null, or one whose href is null, is no set: the principal's applies.
    assert.deepEqual(await answeredBy({ collectionResult: result([ours('HTTP/1.1 200 OK', { calendarUserAddressSet: null })]) }), [ME]);
    assert.deepEqual(await answeredBy({ collectionResult: result([ours('HTTP/1.1 200 OK', { calendarUserAddressSet: { href: null } })]) }), [ME]);
  });

  it('refuses a collection answer tsdav marks not ok, alone or beside one that is', async () => {
    const data = invite({ attendees: ['ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:team@example.com'] });
    const answer = (ok: boolean) => ({
      ok, status: ok ? 207 : 500,
      raw: { multistatus: { response: [{ href: '/cal/personal/', propstat: [{ prop: { calendarUserAddressSet: { href: 'mailto:team@example.com' } }, status: 'HTTP/1.1 200 OK' }] }] } },
    });
    assert.deepEqual(await answeredBy({ ...one(data), collectionResult: [answer(true)] }), ['team@example.com']);
    assert.equal(await message({ ...one(data), collectionResult: [answer(false)] }), UNREADABLE);
    assert.equal(await message({ ...one(data), collectionResult: [answer(true), answer(false)] }), UNREADABLE);
  });

  it('compares hrefs as written when the collection url itself cannot be parsed, and answers nothing in such a collection', async () => {
    const collectionResult = [{
      ok: true, status: 207,
      raw: { multistatus: { response: [{ href: 'http://[', propstat: [{ prop: { calendarUserAddressSet: { href: 'mailto:team@example.com' } }, status: 'HTTP/1.1 200 OK' }] }] } },
    }];
    const setup = { calendarUrl: 'http://[', collectionResult };
    // Create's guest list reads the same address set, without a lookup of an event first.
    const guest = { email: 'guest@example.com' };
    assert.deepEqual(await clientFor(setup).client.planCalendarCreate('Personal', [{ email: 'team@example.com' }, guest]), [guest]);
    await refused(setup, /with a record at an address that was not asked for or is not inside that calendar/);
  });

  it('refuses when no set is found and the client has no account to ask for the principal\'s', async () => {
    assert.equal(await message({ noAccount: true }), UNREADABLE);
  });

  it('takes only hrefs that start with mailto: from the principal\'s set', async () => {
    assert.match(await message({ addresses: [`/principals/mailto:${ME}`] }), /holds no mail address/);
  });
});

describe('setAttendeePartstat, pinned exactly', () => {
  it('skips a continuation line at the very start', () => {
    assert.deepEqual(setAttendeePartstat(` stray\r\n${invite()}`, isMine, 'ACCEPTED').answered, [ME]);
  });

  it('reads BEGIN only at the start of a line, and leaves an alarm when its END is read', () => {
    const alarmFirst = invite({
      attendees: [],
      extra: ['BEGIN:VALARM', 'X-NOTE:BEGIN:VEVENT', `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${ALIAS}`, 'END:VALARM', `ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:${ME}`],
    });
    assert.deepEqual(setAttendeePartstat(alarmFirst, isMine, 'ACCEPTED').answered, [ME]);
  });

  it('unfolds a name split across three lines', () => {
    const data = invite({ attendees: [`ATTEN\r\n DE\r\n E;PARTSTAT=NEEDS-ACTION:mailto:${ME}`] });
    assert.deepEqual(setAttendeePartstat(data, isMine, 'ACCEPTED').answered, [ME]);
  });

  it('refolds a last line with no ending in the document\'s own line ending', () => {
    const logical = `ATTENDEE;CN="${'Name '.repeat(14)}";PARTSTAT=NEEDS-ACTION:mailto:${ME}`;
    const { data } = setAttendeePartstat(`BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\n${logical}`, isMine, 'ACCEPTED');
    const spliced = data.slice(data.indexOf('ATTENDEE;'));
    assert.ok(spliced.includes('\r\n '), 'refolded with CRLF');
    assert.equal(spliced.replace(/\r\n /g, ''), logical.replace('NEEDS-ACTION', 'ACCEPTED'));
  });
});

describe('respondToCalendarEvent on an id that is both a url and another record\'s UID', () => {
  it('refuses with the collision refusal, naming the answer verb', async () => {
    const real = 'https://caldav.example.invalid/cal/personal/real.ics';
    const decoy = invite().replace('UID:inv1@example.invalid', `UID:${real}`);
    const { client, dav } = clientFor({
      byUrl: true,
      calendarUrl: 'https://caldav.example.invalid/cal/personal/',
      objects: [{ data: invite(), url: real, etag: ETAG }, { data: decoy, url: 'https://caldav.example.invalid/cal/personal/decoy.ics', etag: ETAG }],
    });
    await assert.rejects(() => client.respondToCalendarEvent(real, 'accepted'), /this server will not answer either without being told which/);
    assert.equal(dav.updateCalendarObject.mock.calls.length, 0);
  });
});
