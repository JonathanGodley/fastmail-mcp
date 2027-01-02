import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { unwrapDisplayName } from './caldav-calendar-target.js';
import { CalDAVCalendarClient } from './caldav-client.js';
import { resolveDisplayName } from './caldav-types.js';
import { callArguments } from './testing/mock-calls.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import { type CreateObjectParams, type FetchObjectsParams } from './testing/caldav-client-helpers.js';

describe('resolveDisplayName', () => {
  it('uses the env value when it is a real string', () => {
    assert.equal(resolveDisplayName('Sam Organiser', 'fallback@example.com'), 'Sam Organiser');
  });
  it('falls back when unset or blank', () => {
    assert.equal(resolveDisplayName(undefined, 'fb'), 'fb');
    assert.equal(resolveDisplayName('   ', 'fb'), 'fb');
  });
  it('falls back on an unresolved DXT config placeholder', () => {
    assert.equal(resolveDisplayName('${user_config.fastmail_caldav_display_name}', 'fb'), 'fb');
  });
});

describe('calendarNotFoundError lists only calendars a caller can name', () => {
  it('does not advertise the hidden task collection on the create path', async () => {
    // The read path filtered it out before calling the shared helper and the write path did
    // not, so a mistyped id on a create named a calendar list_calendars never shows.
    const client = new CalDAVCalendarClient({ username: 'me@example.com', password: 'test' });
    (client as any).client = makeMockDAVClient(
      [
        { displayName: 'Personal', url: '/cal/personal/' },
        { displayName: 'DEFAULT_TASK_CALENDAR_NAME', url: '/cal/tasks/' },
      ],
      { createCalendarObject: mock.fn(async (_params: CreateObjectParams) => ({ status: 200 })) },
    );

    await assert.rejects(
      () => client.createCalendarEvent({
        calendarId: 'personal',
        title: 'T',
        start: '2026-04-07T14:00:00Z',
        end: '2026-04-07T15:00:00Z',
      }),
      (err: Error) => {
        assert.match(err.message, /"Personal"/);
        assert.ok(!err.message.includes('DEFAULT_TASK_CALENDAR_NAME'), err.message);
        return true;
      },
    );
  });
});

describe('unwrapDisplayName', () => {
  // The shapes below are the ones tsdav 2.3.1 can hand back for a calendar's `displayname`,
  // measured against xml-js under tsdav's own parser options rather than assumed. tsdav reads
  // the property as `props?.displayname?._cdata ?? props?.displayname` and passes it through
  // with no string guard, so its `displayName: string` typing is a claim, not a fact.

  it('returns a plain string name, trimmed', () => {
    assert.equal(unwrapDisplayName('Work'), 'Work');
    assert.equal(unwrapDisplayName('  Work  '), 'Work');
  });

  it('returns undefined for the empty-element shape', () => {
    // `<displayname/>` and `<displayname></displayname>` both parse to a bare `{}`: xml-js
    // compact mode, and tsdav's `textFn` only fires when the element HAS text. A
    // whitespace-only body is the same case, because tsdav parses with `trim: true`.
    assert.equal(unwrapDisplayName({}), undefined);
  });

  it('returns undefined for the attribute-typed shape', () => {
    // `<D:displayname xml:lang="en"/>` — no text, so the compact form keeps only its
    // attributes. tsdav's `attributesFn` strips a bare `xmlns` but not a prefixed one.
    assert.equal(unwrapDisplayName({ _attributes: { 'xml:lang': 'en' } }), undefined);
    assert.equal(unwrapDisplayName({ _attributes: { 'xmlns:d': 'DAV:' } }), undefined);
  });

  it('returns undefined for an absent property', () => {
    assert.equal(unwrapDisplayName(undefined), undefined);
    assert.equal(unwrapDisplayName(null), undefined);
  });

  it('drops a duplicated displayname rather than joining it into a name', () => {
    // Two `<displayname>` elements parse to an array. That collection is malformed and has no
    // name; the old code rendered "A,B" as though it did. The fallback is the degrade.
    assert.equal(unwrapDisplayName(['A', 'B']), undefined);
  });

  it('keeps a name tsdav typed away from string', () => {
    // tsdav's `nativeType` coerces element text that looks numeric or reads true/false, so a
    // calendar called "2026" arrives as the NUMBER 2026. It is still its name.
    assert.equal(unwrapDisplayName(2026), '2026');
    assert.equal(unwrapDisplayName(true), 'true');
    // Lossy BEFORE we see it: `<displayname>1e3</displayname>` is already the number 1000 by
    // the time tsdav hands it over, so "1000" is the only name that can be reported. What
    // survives is the invariant that matters — the reported name resolves as a calendarId.
    assert.equal(unwrapDisplayName(1000), '1000');
  });

  // DEFENSIVE ONLY — these two shapes cannot arrive from tsdav 2.3.1. It flattens `_cdata`
  // itself (`props?.displayname?._cdata ?? props?.displayname`) and its `textFn` replaces an
  // element with its text, so neither key survives to reach this function. They are covered
  // because the helper handles them if that read ever changes, NOT as evidence that a server
  // can produce them.
  it('unwraps the CDATA and text-node shapes if tsdav ever stops flattening them', () => {
    assert.equal(unwrapDisplayName({ _attributes: { 'xmlns:d': 'DAV:' }, _cdata: 'Shared' }), 'Shared');
    assert.equal(unwrapDisplayName({ _text: 'Shared' }), 'Shared');
    // Empty text is a name that is not there, not a name of "".
    assert.equal(unwrapDisplayName({ _cdata: '   ' }), undefined);
  });
});

describe('calendar display names that are not strings', () => {
  it('never renders [object Object] as a calendar name, and lets the fallback fire', async () => {
    // The defect: `String({})` is "[object Object]" — a TRUTHY string, so the `|| 'Unnamed'`
    // fallback was dead on the exact input it existed for, and the marker reached the caller.
    const client = new CalDAVCalendarClient({ username: 'me@example.invalid', password: 'test' });
    const mockDAVClient = makeMockDAVClient(
      [
        { displayName: 'Personal', url: '/cal/personal/' },
        // An empty <displayname/>, as parsed.
        { displayName: {}, url: '/cal/nameless/' },
        // An attribute-typed one.
        { displayName: { _attributes: { 'xml:lang': 'en' } }, url: '/cal/typed/' },
      ],
      { fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []) },
    );
    (client as any).client = mockDAVClient;

    const { calendars } = await client.getCalendars();

    assert.equal(calendars.length, 3);
    for (const cal of calendars) {
      assert.ok(!cal.displayName.includes('[object Object]'), `leaked marker: ${cal.displayName}`);
    }
    assert.equal(calendars.find(c => c.id === '/cal/personal/')!.displayName, 'Personal');
    assert.equal(calendars.find(c => c.id === '/cal/nameless/')!.displayName, 'Unnamed');
    assert.equal(calendars.find(c => c.id === '/cal/typed/')!.displayName, 'Unnamed');
  });

  it('omits a nameless calendar\'s colour rather than emitting an object for it', async () => {
    // The identical defect one field over: tsdav guards `description` with a string check but
    // passes `calendarColor` through raw, so an empty `<calendar-color/>` parses to `{}` —
    // truthy, so the `|| undefined` beside it never fired and an object went out as a colour.
    const client = new CalDAVCalendarClient({ username: 'me@example.invalid', password: 'test' });
    (client as any).client = makeMockDAVClient(
      [
        { displayName: 'Personal', url: '/cal/personal/', calendarColor: {} },
        { displayName: 'Work', url: '/cal/work/', calendarColor: '#aabbcc' },
      ],
      { fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []) },
    );

    const { calendars } = await client.getCalendars();

    assert.equal(calendars.find(c => c.id === '/cal/personal/')!.color, undefined);
    assert.equal(calendars.find(c => c.id === '/cal/work/')!.color, '#aabbcc');
  });

  it('still hides the task collection, which the unwrap must not disturb', async () => {
    // A regression guard, not a bug fix: no reachable input makes the raw comparison and the
    // unwrapped one disagree here. The hidden name arrives as a plain string, every other shape
    // tsdav can produce ({}, {_attributes}, a number, a boolean, an array) fails to equal it
    // either way, and xml-js's `trim: true` rules out a padded name. The unwrap is here for
    // consistency with every other read of the field.
    const client = new CalDAVCalendarClient({ username: 'me@example.invalid', password: 'test' });
    (client as any).client = makeMockDAVClient(
      [
        { displayName: 'Personal', url: '/cal/personal/' },
        { displayName: 'DEFAULT_TASK_CALENDAR_NAME', url: '/cal/tasks/' },
        // A nameless collection is NOT the hidden one and must survive the filter.
        { displayName: {}, url: '/cal/nameless/' },
      ],
      { fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []) },
    );

    const { calendars } = await client.getCalendars();

    assert.deepEqual(calendars.map(c => c.id), ['/cal/personal/', '/cal/nameless/']);
  });

  it('matches a numeric calendarId against a calendar tsdav typed as a number', async () => {
    // Normalising only the STORED side broke this: `<displayname>2026</displayname>` arrives
    // as the number 2026, a caller passing the JSON number 2026 matched it by raw equality
    // before, and `"2026" === 2026` does not. Both sides go through the one normaliser now.
    const client = new CalDAVCalendarClient({ username: 'me@example.invalid', password: 'test' });
    const fetchCalendarObjects = mock.fn(async (_p: FetchObjectsParams) => []);
    (client as any).client = makeMockDAVClient(
      [
        { displayName: 2026, url: '/cal/year/' },
        { displayName: 'Personal', url: '/cal/personal/' },
      ],
      { fetchCalendarObjects },
    );

    const result = await client.getCalendarEvents(2026 as unknown as string, 50, '2026-04-01', '2026-04-30');

    assert.equal(result.events.length, 0);
    assert.equal(fetchCalendarObjects.mock.calls.length, 1);
    const [params] = callArguments(fetchCalendarObjects, 0);
    assert.equal(params.calendar.url, '/cal/year/');
    // And the name it reports back is one that resolves, which is the invariant the
    // stringifying half of the helper exists to keep.
    const { calendars: listed } = await client.getCalendars();
    assert.equal(listed.find(c => c.id === '/cal/year/')!.displayName, '2026');
  });

  it('finds a numerically-named calendar on the write path too', async () => {
    // The create/find path resolves `calendarId` by its own copy of the comparison, so it
    // needed the same normalisation. Diverging here would put an event in the wrong
    // collection, or refuse a calendar the read path accepts.
    const client = new CalDAVCalendarClient({ username: 'me@example.invalid', password: 'test' });
    const createCalendarObject = mock.fn(async (_p: CreateObjectParams) => ({ ok: true, status: 200 }));
    (client as any).client = makeMockDAVClient(
      [
        { displayName: 2026, url: '/cal/year/' },
        { displayName: 'Personal', url: '/cal/personal/' },
      ],
      {
        fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []),
        createCalendarObject,
      },
    );

    await client.createCalendarEvent({
      calendarId: 2026 as unknown as string,
      title: 'Planning',
      start: '2026-04-07T14:00:00Z',
      end: '2026-04-07T15:00:00Z',
    });

    assert.equal(createCalendarObject.mock.calls.length, 1);
    const [params] = callArguments(createCalendarObject, 0);
    assert.equal(params.calendar.url, '/cal/year/');
  });

  it('names a nameless calendar by its URL in the not-found error, WHOLE', async () => {
    // A nameless calendar is listed by its URL, so the message names every calendar the caller
    // can pass. The fixture is a full-length URL because the default 60-character echo limit
    // truncates every real Fastmail collection URL — the prefix alone is 47 characters — and a
    // truncated URL pasted back earns the same error again with nothing saying it was cut.
    const namelessUrl = 'https://caldav.fastmail.com/dav/calendars/user/user@example.invalid/a1b2c3d4e5f6/';
    assert.ok(namelessUrl.length > 60, 'fixture must exceed the default echo limit to test it');

    const client = new CalDAVCalendarClient({ username: 'me@example.invalid', password: 'test' });
    (client as any).client = makeMockDAVClient(
      [
        { displayName: 'Personal', url: 'https://caldav.fastmail.com/dav/calendars/user/user@example.invalid/personal/' },
        { displayName: {}, url: namelessUrl },
      ],
      { fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []) },
    );

    await assert.rejects(
      () => client.getCalendarEvents('Nope', 50, '2026-04-01', '2026-04-30'),
      (err: Error) => {
        assert.match(err.message, /"Personal"/);
        // Whole and unelided — `echoCallerText` marks a truncation with an ellipsis.
        assert.ok(err.message.includes(`"${namelessUrl}"`), err.message);
        assert.ok(!err.message.includes('…'), `URL was truncated: ${err.message}`);
        assert.ok(!err.message.includes('[object Object]'), err.message);
        return true;
      },
    );
  });

  it('bounds an offered URL at 200 and a name at 60, and echoes a rejected URL whole', async () => {
    // Pins the two limits against each other, because they are easy to collapse into one and
    // the whole point is that they differ. A URL is offered to be PASTED BACK, so it gets
    // room; a name is offered to be RECOGNISED, so it keeps the shared default. And the
    // REJECTED value gets the URL bound too — the caller who lands here is often one who
    // mistyped a URL, and 60 characters cuts inside the fixed prefix, where two different
    // wrong URLs render identically.
    const prefix = 'https://caldav.fastmail.com/dav/calendars/user/user@example.invalid/';
    const overlongUrl = `${prefix}${'a'.repeat(260 - prefix.length)}/`;
    const overlongName = `Team ${'x'.repeat(80)}`;
    const rejectedUrl = `${prefix}typo-but-realistic-collection-id/`;
    assert.ok(overlongUrl.length > 200, 'URL fixture must exceed the URL bound');
    assert.ok(overlongName.length > 60, 'name fixture must exceed the default bound');
    assert.ok(rejectedUrl.length > 60, 'rejected fixture must exceed the default bound');

    const client = new CalDAVCalendarClient({ username: 'me@example.invalid', password: 'test' });
    (client as any).client = makeMockDAVClient(
      [
        { displayName: overlongName, url: '/cal/long-name/' },
        { displayName: {}, url: overlongUrl },
      ],
      { fetchCalendarObjects: mock.fn(async (_p: FetchObjectsParams) => []) },
    );

    await assert.rejects(
      () => client.getCalendarEvents(rejectedUrl, 50, '2026-04-01', '2026-04-30'),
      (err: Error) => {
        // The rejected value survives intact, so the caller can see WHICH URL missed.
        assert.ok(err.message.includes(`Calendar not found: "${rejectedUrl}"`), err.message);
        // An offered URL past the bound is cut AT the bound, and says so with the ellipsis.
        assert.ok(err.message.includes(`"${overlongUrl.slice(0, 200)}…"`), err.message);
        assert.ok(!err.message.includes(overlongUrl), 'a 260-char URL must not appear whole');
        // A name past 60 keeps the shared default rather than inheriting the URL bound.
        assert.ok(err.message.includes(`"${overlongName.slice(0, 60)}…"`), err.message);
        return true;
      },
    );
  });

  it('matches a calendarId of "true" against a calendar tsdav typed as a boolean', async () => {
    // The number is not the only coercion `nativeType` performs: `<displayname>true</displayname>`
    // arrives as the BOOLEAN true. Same regression, same fix, and worth its own case because
    // the boolean branch of the helper is otherwise only unit-tested.
    const client = new CalDAVCalendarClient({ username: 'me@example.invalid', password: 'test' });
    const fetchCalendarObjects = mock.fn(async (_p: FetchObjectsParams) => []);
    (client as any).client = makeMockDAVClient(
      [
        { displayName: true, url: '/cal/boolish/' },
        { displayName: 'Personal', url: '/cal/personal/' },
      ],
      { fetchCalendarObjects },
    );

    const result = await client.getCalendarEvents('true', 50, '2026-04-01', '2026-04-30');

    assert.equal(result.events.length, 0);
    assert.equal(fetchCalendarObjects.mock.calls.length, 1);
    const [params] = callArguments(fetchCalendarObjects, 0);
    assert.equal(params.calendar.url, '/cal/boolish/');
    // And it is listed under the name that resolves it.
    const { calendars: listed } = await client.getCalendars();
    assert.equal(listed.find(c => c.id === '/cal/boolish/')!.displayName, 'true');
  });
});
