// The CalDAV client against tsdav's real request and parse code, behind a fake server answering
// raw multistatus XML (src/testing/caldav-fake-server.ts). The caldav-client-*.test.ts files stub what
// tsdav returns; these tests cover what tsdav makes of the bytes a server sends.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import {
  multistatus, resp, type FakeOverride, type FakeRequest, type FakeResource,
} from './testing/caldav-fake-server.js';
import {
  daily, expandedAs, HOME, homeSetup, ical, outcomeOf, PERSONAL, sentBy, setup,
} from './testing/caldav-wire-helpers.js';

describe('the record a write hands back (#146)', () => {
  it('is the stored bytes, its final line ending included, which the library\'s read trims', async () => {
    const master = ['DTSTART:20260401T100000Z', 'DTEND:20260401T110000Z', 'RRULE:FREQ=DAILY'];
    const stored = `${['BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', 'UID:s@fm', ...master, 'SUMMARY:Daily', 'END:VEVENT', 'END:VCALENDAR'].join('\r\n')}\r\n`;
    const resource: FakeResource = { href: `${PERSONAL}s.ics`, data: stored, etag: '"e1"' };
    const store = { [PERSONAL]: [resource] };
    const { client, dav } = setup(store);
    (dav as any).updateCalendarObject = async (p: any) => { resource.data = p.calendarObject.data; return { ok: true, status: 204, headers: new Headers() }; };
    (dav as any).deleteCalendarObject = async () => { store[PERSONAL] = []; return { ok: true, status: 204, headers: new Headers() }; };
    const collapsed = await client.updateCalendarEvent('s@fm', { series: true, clearFields: ['recurrenceRule'] });
    assert.equal(collapsed.stoppedRepeating?.previousICalendar, stored);
    resource.data = stored;
    const deleted = await client.deleteCalendarEvent('s@fm', undefined, undefined, { series: true });
    assert.equal(deleted.series?.previousICalendar, stored);
    assert.equal(deleted.series?.failure, undefined, 'the library\'s own not-found shows the record gone');
  });
});

describe('a new event goes inside its calendar (#347)', () => {
  const NOSLASH = `${HOME}noslash`;
  const noSlashSetup = (resources: FakeResource[], override?: (request: FakeRequest) => FakeOverride | undefined, query = '') =>
    homeSetup({ [NOSLASH]: resources }, [[`${NOSLASH}${query}`, 'No slash']], override);
  const create = (client: CalDAVCalendarClient) =>
    client.createCalendarEvent({ calendarId: 'No slash', title: 'New', start: '2036-01-01T10:00:00', end: '2036-01-01T11:00:00' });

  for (const query of ['', '?x=1']) {
    it(`a new event is stored inside a calendar whose address has no last slash${query && ', and a query'}`, async () => {
      const { client, server, store } = noSlashSetup([], undefined, query);
      const { eventId } = await create(client);
      assert.deepEqual(sentBy(server.requests), [`put ${NOSLASH}/${eventId}.ics`]);
      assert.deepEqual(store[NOSLASH].map(r => r.href), [`${NOSLASH}/${eventId}.ics`]);
    });
  }

  it('a new event whose write gave an error is read back at the address it was sent to', async () => {
    const { client, server } = noSlashSetup([], ({ kind }) => (kind === 'put' ? { status: 500 } : undefined));
    const { value, message } = await outcomeOf(create(client));
    const made = server.requests.find(r => r.kind === 'put')!.url;
    assert.equal(new URL('.', made).href, `${NOSLASH}/`);
    assert.deepEqual(server.requests.filter(r => r.kind === 'multiget').map(r => r.hrefs), [[new URL(made).pathname]]);
    assert.equal(made, `${NOSLASH}/${value?.eventId}.ics`, `${message}`);
  });

  const series = (): FakeResource => ({ href: `${NOSLASH}/s.ics`, data: daily('s@fm'), etag: '"e1"' });
  const split = (client: CalDAVCalendarClient) => client.updateCalendarEvent('s@fm', { fromOccurrence: '2036-04-02T10:00:00Z', title: 'Later' });

  for (const query of ['', '?x=1']) {
    it(`a series split in a calendar whose address has no last slash${query && ', and a query,'} puts the new series inside it, and reads it there`, async () => {
      const { client, server, store } = noSlashSetup([series()], r => (r.range ? expandedAs(`${NOSLASH}/s.ics`, store[NOSLASH][0], r) : undefined), query);
      const { value, message } = await outcomeOf(split(client));
      const made = server.requests.find(r => r.kind === 'put')?.url;
      assert.equal(made && new URL('.', made).href, `${NOSLASH}/`, `${message}`);
      assert.equal(made, `${NOSLASH}/${value?.split?.newEventId}.ics`, `${message}`);
      assert.deepEqual(sentBy(server.requests), [`put ${made}`, `put ${NOSLASH}/s.ics`]);
      assert.ok(server.requests.some(r => r.kind === 'multiget' && r.hrefs[0] === new URL(made!).pathname));
    });
  }

  it('a split that cannot end the original removes the new series from where it was stored', async () => {
    const { client, server, store } = noSlashSetup([series()], (r) => {
      if (r.range) return expandedAs(`${NOSLASH}/s.ics`, store[NOSLASH][0], r);
      if (r.kind !== 'put' || !r.ifMatch) return undefined;
      store[NOSLASH][0] = series();
      return { status: 412 };
    });
    const { message } = await outcomeOf(split(client));
    const made = server.requests.find(r => r.kind === 'put')?.url;
    assert.equal(made && new URL('.', made).href, `${NOSLASH}/`, `${message}`);
    assert.deepEqual(sentBy(server.requests), [`put ${made}`, `put ${NOSLASH}/s.ics`, `delete ${made}`]);
    assert.deepEqual(store[NOSLASH], [series()]);
  });
});

describe('a calendar\'s own address set is read from the answer at its own address (#359)', () => {
  const addressSetAt = (path: string, address: string) =>
    resp(`${new URL(HOME).pathname}${path}`, `<c:calendar-user-address-set><d:href>mailto:${address}</d:href></c:calendar-user-address-set>`);
  /** The one calendar, at `path`; every read of its properties, discovery's included, is answered with `answers`. */
  const calendarAt = (path: string, answers: string[], records: FakeResource[] = []) =>
    homeSetup({ [`${HOME}${path}`]: records }, [[`${HOME}${path}`, 'Own']], ({ kind, url }) =>
      (kind === 'propfind' && url !== HOME ? { body: multistatus(answers.join('')) } : undefined));

  it('an event with a guest is deleted from a calendar at c%FF/me%40x/ answered as c%FF/me@x/', async () => {
    const event: FakeResource = { href: `${HOME}c%FF/me%40x/e.ics`, etag: '"e1"', data: ical('e@fm', 'Lunch',
      ['ORGANIZER:mailto:me@example.com', 'ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:guest@example.com']) };
    const { client, server } = calendarAt('c%FF/me%40x/', [addressSetAt('c%FF/me@x/', 'me@example.com')], [event]);
    const { message } = await outcomeOf(client.deleteCalendarEvent('e@fm'));
    assert.deepEqual({ message, sent: sentBy(server.requests) }, { message: undefined, sent: [`delete ${event.href}`] });
  });

  const [me, other, guest] = ['me@example.com', 'other@example.com', 'guest@example.com'].map(email => ({ email }));
  const lookAlikes = [['c%FF/', 'c%25FF/'], ['c%2Fd/', 'c/d/'], ['c%2F/', 'c/'], ['c//d/', 'c/d/']];
  for (const [own, lookAlike] of lookAlikes.flatMap(([a, b]) => [[a, b], [b, a]])) {
    // The guests a create would write leave out the addresses it reads as this account's.
    const guestsOf = (answers: string[]) => outcomeOf(calendarAt(own, answers).client.planCalendarCreate('Own', [me, other, guest]));

    it(`a set answered only at ${lookAlike} is not that of the calendar at ${own}`, async () => {
      assert.deepEqual(await guestsOf([addressSetAt(lookAlike, other.email)]), {
        value: undefined,
        message: 'Error: Cannot create: this server could not read this account\'s calendar addresses, '
          + 'so it cannot tell whether the CalDAV login is one of them. Nothing was changed. Retry the call.',
      });
    });

    it(`the calendar at ${own} keeps its own set beside one answered at ${lookAlike}`, async () => {
      assert.deepEqual(await guestsOf([addressSetAt(lookAlike, other.email), addressSetAt(own, me.email)]), { value: [other, guest], message: undefined });
    });
  }
});
