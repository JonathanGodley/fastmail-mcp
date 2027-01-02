import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { findBrokenCalendarHomeCollections } from './caldav-collections.js';
import { isBrokenCalendarHomeEntry } from './caldav-urls.js';
import type { DAVResponse } from 'tsdav';

// The predicate on its own, because through discovery both failure forms arrive with their
// properties already gone — so the status half of the rule is never the sole reason an entry
// is flagged there, and a fixture cannot reach the boundaries at all (#136).
describe('isBrokenCalendarHomeEntry', () => {
  const RESOURCETYPE = { collection: '', calendar: '' };
  const entry = (over: Record<string, unknown>) => over as unknown as DAVResponse;

  it('flags a non-2xx entry even when it still carries a resourcetype', () => {
    // The status half standing alone: this entry describes itself perfectly well and the
    // server still said it failed.
    assert.equal(isBrokenCalendarHomeEntry(entry({ status: 507, props: { resourcetype: RESOURCETYPE } })), true);
  });

  it('accepts a 200 entry that describes itself', () => {
    assert.equal(isBrokenCalendarHomeEntry(entry({ status: 200, props: { resourcetype: RESOURCETYPE } })), false);
  });

  it('flags a 1xx entry: a provisional status is not an answer', () => {
    assert.equal(isBrokenCalendarHomeEntry(entry({ status: 199, props: { resourcetype: RESOURCETYPE } })), true);
  });

  it('flags 300, the first code that is not success', () => {
    assert.equal(isBrokenCalendarHomeEntry(entry({ status: 300, props: { resourcetype: RESOURCETYPE } })), true);
  });

  it('flags an entry nothing observed a status for', () => {
    assert.equal(isBrokenCalendarHomeEntry(entry({ props: { resourcetype: RESOURCETYPE } })), true);
    assert.equal(isBrokenCalendarHomeEntry(entry({ status: '207', props: { resourcetype: RESOURCETYPE } })), true);
  });

  it('flags a malformed entry rather than throwing inside a disclosure', () => {
    assert.equal(isBrokenCalendarHomeEntry(undefined as unknown as DAVResponse), true);
  });

  it('flags a 2xx entry whose properties are gone', () => {
    // The failed-propstat form: healthy at the response level, described by nothing.
    assert.equal(isBrokenCalendarHomeEntry(entry({ status: 207 })), true);
    assert.equal(isBrokenCalendarHomeEntry(entry({ status: 207, props: {} })), true);
  });

  it('reads an EMPTY resourcetype as an answer, not an absence', () => {
    // `<resourcetype/>` is a real answer — an ordinary non-collection resource — and flagging
    // it would put a note on every healthy account.
    assert.equal(isBrokenCalendarHomeEntry(entry({ status: 207, props: { resourcetype: {} } })), false);
  });
});

// The positional half of the rule, which decides what counts as being INSIDE the calendar home
// — the part that keeps a request-level failure out of the list (#136).
describe('findBrokenCalendarHomeCollections', () => {
  const HOME = 'https://caldav.example.invalid/dav/calendars/user/probe/';
  const broken = (href: string) => ({ href, status: 507 }) as unknown as DAVResponse;

  it('never reports the calendar home itself', () => {
    // A home that failed is a whole-discovery failure, reported by the empty-list guard — not
    // one broken child among healthy ones.
    assert.deepEqual(findBrokenCalendarHomeCollections([broken('/dav/calendars/user/probe/')], HOME), []);
    assert.deepEqual(findBrokenCalendarHomeCollections([broken(HOME)], HOME), []);
  });

  it('ignores a broken collection that sits outside the calendar home', () => {
    assert.deepEqual(
      findBrokenCalendarHomeCollections([broken('/dav/addressbooks/user/probe/cards/')], HOME),
      [],
    );
  });

  it('does not read a sibling as being inside a home URL written without a trailing slash', () => {
    // Both sides are compared as SEGMENT ARRAYS for exactly this: "probes" is not "probe", so
    // the sibling is excluded on the segment that differs, and whether either URL happened to
    // carry a trailing slash never enters into it. A prefix test over the joined paths would
    // have swallowed every sibling whose name merely starts with the home's.
    const slashless = 'https://caldav.example.invalid/dav/calendars/user/probe';
    assert.deepEqual(
      findBrokenCalendarHomeCollections([broken('/dav/calendars/user/probes/')], slashless),
      [],
    );
    assert.deepEqual(
      findBrokenCalendarHomeCollections([broken('/dav/calendars/user/probe/wobbly/')], slashless),
      ['https://caldav.example.invalid/dav/calendars/user/probe/wobbly/'],
    );
  });

  it('skips an entry with no href at all, rather than inventing a path for it', () => {
    // The null-response-element shape. There is nothing to name, and naming the home would
    // report a request-level failure as a broken child.
    assert.deepEqual(findBrokenCalendarHomeCollections([{ status: 507 } as unknown as DAVResponse], HOME), []);
    assert.deepEqual(findBrokenCalendarHomeCollections([undefined as unknown as DAVResponse], HOME), []);
    assert.deepEqual(findBrokenCalendarHomeCollections([broken('   ')], HOME), []);
    // And an href no URL parser can make sense of is skipped rather than thrown on: a
    // disclosure must not become an exception of its own.
    assert.deepEqual(findBrokenCalendarHomeCollections([broken('http://[')], HOME), []);
  });

  it('does not carry whitespace around an href into the path it reports', () => {
    // A non-breaking space survives URL parsing, so without the trim it would become part of
    // the collection path and name somewhere that does not exist.
    assert.deepEqual(
      findBrokenCalendarHomeCollections([broken('/dav/calendars/user/probe/wobbly/ ')], HOME),
      ['https://caldav.example.invalid/dav/calendars/user/probe/wobbly/'],
    );
  });

  it('names a repeated collection once', () => {
    assert.deepEqual(
      findBrokenCalendarHomeCollections(
        [broken('/dav/calendars/user/probe/wobbly/'), broken('/dav/calendars/user/probe/wobbly/')],
        HOME,
      ),
      ['https://caldav.example.invalid/dav/calendars/user/probe/wobbly/'],
    );
  });

  it('ignores an absolute href on a FOREIGN host, however well its path lines up', () => {
    // A multistatus href may be an absolute URL on any host — legal, and how a server points
    // at a collection it does not itself hold. Judged on the path alone it reads as a
    // collection inside this account, and the note then echoes a stranger's URL back to the
    // caller as one of their own.
    assert.deepEqual(
      findBrokenCalendarHomeCollections(
        [broken('https://elsewhere.example.invalid/dav/calendars/user/probe/wobbly/')],
        HOME,
      ),
      [],
    );
    // Same path, this account's host: reported, so the origin is what made the difference.
    assert.deepEqual(
      findBrokenCalendarHomeCollections(
        [broken('https://caldav.example.invalid/dav/calendars/user/probe/wobbly/')],
        HOME,
      ),
      ['https://caldav.example.invalid/dav/calendars/user/probe/wobbly/'],
    );
  });

  it('does not read an encoded slash inside one segment as a path separator', () => {
    // `%2F` decodes to a character that was never a separator here. Decoded whole, this href
    // reads as `/dav/calendars/user/probe/wobbly/` — a child of the home — when the collection
    // it names is a sibling of it with an odd name.
    assert.deepEqual(
      findBrokenCalendarHomeCollections([broken('/dav/calendars/user/probe%2Fwobbly/')], HOME),
      [],
    );
  });

  it('matches the two sides through their percent-encoding, not their spelling', () => {
    // The home URL is the one tsdav resolved at login; each href is whatever the server wrote.
    // Fastmail's home path carries an email address, so one side spelling `@` as `%40` would
    // put every child somewhere else.
    const encodedHome = 'https://caldav.example.invalid/dav/calendars/user/probe%40example.invalid/';
    assert.deepEqual(
      findBrokenCalendarHomeCollections(
        [broken('/dav/calendars/user/probe@example.invalid/wobbly/')],
        encodedHome,
      ),
      ['https://caldav.example.invalid/dav/calendars/user/probe@example.invalid/wobbly/'],
    );
  });

  it('reports nothing when every collection inside the home answered', () => {
    const healthy = { href: '/dav/calendars/user/probe/personal/', status: 200, props: { resourcetype: {} } };
    assert.deepEqual(findBrokenCalendarHomeCollections([healthy as unknown as DAVResponse], HOME), []);
  });
});
