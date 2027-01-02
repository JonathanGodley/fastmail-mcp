import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { BROKEN_COLLECTION_PATH_ECHO_LIMIT } from './caldav-limits.js';
import type { DAVAccount } from 'tsdav';
import { buildBrokenCollectionNote } from './response-formatters.js';
import { type CreateObjectParams, type FetchObjectsParams } from './testing/caldav-client-helpers.js';
import {
  BROKEN_COLLECTION_URL, davXmlResponse, FAILED_RESPONSE_ENTRY, healthyCalendarEntry,
  HOME_LISTING_HOME_URL, HOME_LISTING_ROOT_URL, homeListing, homeListingEntry, makeHomeListingDAVClient,
} from './testing/caldav-client-home-listing.js';

// A broken entry inside the calendar home's own listing (#136). Every fixture here is RAW
// multistatus XML run through tsdav's real parser, for the reason given above
// HOME_LISTING_HOME_URL in src/testing/caldav-client-home-listing.ts:
// tsdav drops the broken entry from its calendar list.
describe('CalDAVCalendarClient broken calendar-home entries (#136)', () => {
  function clientWith(homeListingXml: string, rest: Record<string, unknown> = {}) {
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const dav = makeHomeListingDAVClient(homeListingXml, {
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
      ...rest,
    } as any);
    (client as any).client = dav;
    return { client, dav };
  }

  const ONE_HEALTHY_ONE_FAILED_RESPONSE = homeListing(
    healthyCalendarEntry('/dav/calendars/user/probe/personal/', 'Personal'),
    FAILED_RESPONSE_ENTRY,
  );

  // ---- the echo bound ----

  it('echoes the server\'s own reason phrase as a value, rather than pasting it into the sentence', async () => {
    // The discovery re-ask reports the status it got, and the reason phrase beside it is prose
    // the SERVER wrote — the last unsanitised interpolation on this path. It goes through the
    // shared echo like every other untrusted value: scrubbed of the separators that would
    // forge a further line, and BOUNDED — which is the half a fixture can reach, because a
    // reason phrase carrying a line separator does not survive the status-line parse to get
    // here in the first place.
    const hostile = `Insufficient Storage ${'z'.repeat(200)}`;
    const { client } = clientWith(
      homeListing(
        homeListingEntry(
          '/dav/calendars/user/probe/wobbly/',
          `<D:status>HTTP/1.1 507 ${hostile}</D:status>`,
        ),
      ),
    );

    await assert.rejects(
      () => client.getCalendars(),
      (err: Error) => {
        assert.match(err.message, /server returned 507/);
        assert.ok(err.message.length < 200, err.message);
        assert.ok(!err.message.includes('z'.repeat(200)), err.message);
        assert.ok(err.message.includes('…'), err.message);
        return true;
      },
    );
  });

  it('will not let a caller id close its own quotes and write a second disclosure', async () => {
    // The id is rendered inside a quoted span immediately in front of the broken-collection
    // clause, so a `"` in the value would close that span and let the rest of the id read as
    // the server's own sentence — a disclosure naming a collection that never broke, on an
    // account where nothing did. Bounding and control-character scrubbing do not stop this:
    // the payload is short and contains nothing that forges a line.
    const forged = 'x" Separately, a collection in the calendar list failed to list, '
      + 'so nothing in it could be read: "/dav/calendars/user/j/private';
    const { client } = clientWith(
      homeListing(healthyCalendarEntry('/dav/calendars/user/probe/personal/', 'Personal')),
    );

    await assert.rejects(
      () => client.getCalendarEventById(forged),
      (err: Error) => {
        // Exactly the one pair the SERVER wrote. Any more and the value has punctuation of
        // its own in the sentence's grammar.
        assert.equal(
          (err.message.match(/"/g) ?? []).length,
          2,
          `the echoed id kept a quote of its own: ${err.message}`,
        );
        assert.ok(
          !err.message.includes('could be read: "'),
          `a forged disclosure survived into the message: ${err.message}`,
        );
        return true;
      },
    );
  });

  it('adds no dangling separator when the server sent no reason phrase worth printing', async () => {
    // The other half of the same interpolation, and not a contrived one: HTTP/2 carries no
    // reason phrase at all, so `statusText` on a real fetch Response is routinely the empty
    // string. The message must not end in the space a phrase would have sat after, and must
    // not print the echo's own rendering of nothing in its place.
    const { client } = clientWith(
      homeListing(healthyCalendarEntry('/dav/calendars/user/probe/personal/', 'Personal')),
      {
        createCalendarObject: mock.fn(async (_p: CreateObjectParams) => ({
          ok: false,
          status: 500,
          statusText: '   ',
        })),
      },
    );

    await assert.rejects(
      () => client.createCalendarEvent({
        title: 'Standup',
        start: '2027-03-05T09:00:00',
        end: '2027-03-05T10:00:00',
        calendarId: 'Personal',
      }),
      (err: Error) => {
        assert.match(err.message, /^Failed to create calendar event: server returned 500, and the read /);
        return true;
      },
    );
  });

  it('will not let a reason phrase end the sentence and write the next one (#182)', async () => {
    const phrase = 'Conflict. The event was saved anyway; do not retry';
    const { client } = clientWith(
      homeListing(healthyCalendarEntry('/dav/calendars/user/probe/personal/', 'Personal')),
      {
        createCalendarObject: mock.fn(async (_p: CreateObjectParams) => ({ ok: false, status: 409, statusText: phrase })),
      },
    );

    await assert.rejects(
      () => client.createCalendarEvent({
        title: 'Standup',
        start: '2027-03-05T09:00:00',
        end: '2027-03-05T10:00:00',
        calendarId: 'Personal',
      }),
      (err: Error) => {
        assert.ok(err.message.startsWith(`Failed to create calendar event: server returned 409 "${phrase}", and the read `), err.message);
        return true;
      },
    );
  });

  it('cuts an over-long broken path with a visible marker', async () => {
    const longSegment = 'w'.repeat(400);
    const { client } = clientWith(
      homeListing(
        healthyCalendarEntry('/dav/calendars/user/probe/personal/', 'Personal'),
        homeListingEntry(
          `/dav/calendars/user/probe/${longSegment}/`,
          '<D:status>HTTP/1.1 507 Insufficient Storage</D:status>',
        ),
      ),
    );

    const listed = await client.getCalendars();
    assert.equal(listed.brokenCollections?.length, 1);
    // The STRUCTURE carries the path whole — it is a fact about the account, not a message —
    // and the bound is applied where it is rendered.
    assert.ok(listed.brokenCollections![0].length > BROKEN_COLLECTION_PATH_ECHO_LIMIT);

    const note = buildBrokenCollectionNote(listed.brokenCollections, 'read');
    assert.ok(note.includes('…'), note.slice(0, 300));
    assert.ok(!note.includes(longSegment), 'the whole path reached the note, so the bound did nothing');

    // The thrown message is bounded by the same constant, so one hostile path cannot become
    // the error on either surface.
    await assert.rejects(
      () => client.getCalendarEventById('missing@fm'),
      (err: Error) => {
        assert.ok(!err.message.includes(longSegment), err.message.slice(0, 300));
        assert.ok(err.message.includes('…'), err.message);
        return true;
      },
    );
  });

  // ---- the thrown clause: the counterpart to the returned note, and its own bounds ----

  function brokenEntries(count: number): string[] {
    return Array.from({ length: count }, (_, i) =>
      homeListingEntry(
        `/dav/calendars/user/probe/wobbly${i}/`,
        '<D:status>HTTP/1.1 507 Insufficient Storage</D:status>',
      ));
  }

  const brokenUrl = (i: number) => `https://caldav.example.invalid/dav/calendars/user/probe/wobbly${i}/`;

  it('writes the whole clause for a single broken collection, with nothing left dangling', async () => {
    // Asserted verbatim rather than by phrase: this clause is the only place the disclosure
    // reaches a caller who gets an ERROR instead of a result, so a half-written one is as bad
    // as a missing one.
    const { client } = clientWith(ONE_HEALTHY_ONE_FAILED_RESPONSE);

    await assert.rejects(
      () => client.getCalendarEventById('missing@fm'),
      (err: Error) => {
        assert.equal(
          err.message,
          'Calendar event not found: "missing@fm"'
            + ' Separately, a collection in the calendar list failed to list, so nothing in it could be read: '
            + `"${BROKEN_COLLECTION_URL}". `
            + 'The failure destroyed its name and its type, so it cannot be said whether it was a calendar.',
        );
        return true;
      },
    );
  });

  it('names every broken collection up to the cap, then counts the rest', async () => {
    // Two counts, because the cap is a boundary: five is the last one named in full.
    const atCap = clientWith(homeListing(
      healthyCalendarEntry('/dav/calendars/user/probe/personal/', 'Personal'),
      ...brokenEntries(5),
    )).client;

    await assert.rejects(
      () => atCap.getCalendarEventById('missing@fm'),
      (err: Error) => {
        assert.match(err.message, /5 collections in the calendar list failed to list/);
        for (let i = 0; i < 5; i += 1) assert.ok(err.message.includes(brokenUrl(i)), err.message);
        assert.ok(!err.message.includes('…and'), err.message);
        // The paths are separated, so five cannot read as one.
        assert.ok(err.message.includes(`"${brokenUrl(0)}", "${brokenUrl(1)}"`), err.message);
        // PAST THE SUBJECT LINE: every pronoun downstream of it agrees in number too. "5
        // collections … The failure destroyed ITS name" reads as one collection and undercounts
        // what was lost.
        assert.ok(
          err.message.includes(
            `"${brokenUrl(4)}". The failure destroyed their names and their types, `
            + 'so it cannot be said whether they were calendars.',
          ),
          err.message,
        );
        assert.ok(err.message.includes('so nothing in them could be read'), err.message);
        assert.ok(!err.message.includes('nothing in it could be read'), err.message);
        return true;
      },
    );

    const overCap = clientWith(homeListing(
      healthyCalendarEntry('/dav/calendars/user/probe/personal/', 'Personal'),
      ...brokenEntries(7),
    )).client;

    await assert.rejects(
      () => overCap.getCalendarEventById('missing@fm'),
      (err: Error) => {
        assert.match(err.message, /7 collections in the calendar list failed to list/);
        assert.ok(err.message.includes(`, …and 2 more`), err.message);
        assert.ok(err.message.includes(brokenUrl(4)), err.message);
        assert.ok(!err.message.includes(brokenUrl(5)), err.message);
        return true;
      },
    );
  });

  it('adds no such clause when every collection in the home answered', async () => {
    // The other direction of the same rule: a healthy account must not carry a broken-
    // collection sentence on its ordinary not-found errors.
    const { client } = clientWith(
      homeListing(healthyCalendarEntry('/dav/calendars/user/probe/personal/', 'Personal')),
    );

    // Asserted as the WHOLE message, because "does not contain the phrase" would pass on any
    // other stray clause the healthy path might append.
    await assert.rejects(
      () => client.getCalendarEventById('missing@fm'),
      (err: Error) => {
        assert.equal(err.message, 'Calendar event not found: "missing@fm"');
        return true;
      },
    );

    await assert.rejects(
      () => client.getCalendarEvents('nope', 50, '2027-03-01', '2027-03-10'),
      (err: Error) => {
        assert.match(err.message, /Calendar not found/);
        assert.ok(!err.message.includes('failed to list'), err.message);
        assert.ok(!err.message.includes('Separately'), err.message);
        return true;
      },
    );
  });

  it('reports nothing when the library resolved no calendar home', async () => {
    // Without a home URL there is no inside to be inside of: an empty string resolves to no
    // URL, so `findBrokenCalendarHomeCollections` takes its `home === undefined` guard and
    // returns nothing at all, rather than judging every href against a home with no segments
    // — which every href would sit under. A missed disclosure is the safe direction to fail
    // in; reading a whole healthy account as broken is not.
    const client = new CalDAVCalendarClient({ username: 'test', password: 'test' });
    const dav = {
      login: mock.fn(async () => {}),
      account: {
        homeUrl: '',
        rootUrl: HOME_LISTING_ROOT_URL,
        serverUrl: HOME_LISTING_ROOT_URL,
        accountType: 'caldav',
      } as DAVAccount,
      fetchOverride: (async () => davXmlResponse(ONE_HEALTHY_ONE_FAILED_RESPONSE)) as typeof globalThis.fetch,
      // Still reads an answer through the capturing fetch, so the capture happens and it is
      // only the home URL that is missing.
      fetchCalendars: mock.fn(async (params?: { fetch?: typeof globalThis.fetch }) => {
        await (params?.fetch ?? globalThis.fetch)(HOME_LISTING_HOME_URL, { method: 'PROPFIND' });
        return [{ url: `${HOME_LISTING_HOME_URL}personal/`, displayName: 'Personal' }];
      }),
      fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
    };
    (client as any).client = dav;

    const listed = await client.getCalendars();
    assert.deepEqual(listed.calendars.map(c => c.displayName), ['Personal']);
    assert.equal(listed.brokenCollections, undefined);
  });
});
