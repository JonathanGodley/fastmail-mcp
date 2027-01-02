import { describe, it, beforeEach } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { InvalidInputError } from './coerce.js';
import { callArguments } from './testing/mock-calls.js';
import { EMAIL_SORT_VALUES } from './jmap-email-filters.js';
import { ACCOUNT_ID, stubMakeRequest, stubRequests } from './testing/jmap-client-request-helpers.js';
import { makeClient, queryResponse, stubMailboxes } from './testing/jmap-client-mailbox-helpers.js';

// ---------- getEmails ----------

describe('getEmails', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('refuses a blank mailbox before any query, rather than listing the whole account', async () => {
    stubMailboxes(client);
    const makeReq = stubRequests(client, async () => queryResponse({ ids: [], list: [], total: 0 }));
    for (const blank of ['', '   ']) {
      await assert.rejects(
        () => client.getEmails({ mailbox: blank, limit: 5 }),
        (err: Error) => {
          assert.ok(err instanceof InvalidInputError);
          assert.match(err.message, /^mailbox cannot be blank; omit it to read every mailbox\.$/);
          return true;
        },
      );
    }
    assert.equal(makeReq.mock.callCount(), 0);
  });

  it('refuses a blank mailbox on search too', async () => {
    stubMailboxes(client);
    const makeReq = stubRequests(client, async () => queryResponse({ ids: [], list: [], total: 0 }));
    await assert.rejects(() => client.searchEmails({ mailbox: ' ', limit: 5 }), /mailbox cannot be blank/);
    assert.equal(makeReq.mock.callCount(), 0);
  });

  it('returns emails scoped to an explicit mailbox (no exclusion, no count query)', async () => {
    stubMailboxes(client);
    const makeReq = stubRequests(client, async () =>
      queryResponse({ ids: ['e1'], list: [{ id: 'e1', subject: 'Filtered' }], total: 1 }),
    );

    const result = await client.getEmails({ mailbox: 'mb-inbox', limit: 5 });
    assert.equal(result.items.length, 1);

    const batch = callArguments(makeReq)[0].methodCalls;
    const filter = batch[0][1].filter;
    assert.equal(filter.inMailbox, 'mb-inbox');
    assert.equal(filter.inMailboxOtherThan, undefined);
    assert.equal(batch.length, 2);
    assert.equal(result.exclusion, undefined);
  });

  it('default (no mailbox) excludes Trash + Spam via inMailboxOtherThan and runs a count query', async () => {
    stubMailboxes(client);
    const makeReq = stubRequests(client, async () =>
      queryResponse({ ids: ['e1'], list: [{ id: 'e1', subject: 'All' }], total: 8, broaderTotal: 11 }),
    );

    const result = await client.getEmails({ limit: 10 });
    assert.equal(result.items.length, 1);

    const batch = callArguments(makeReq)[0].methodCalls;
    const filter = batch[0][1].filter;
    assert.deepEqual([...filter.inMailboxOtherThan].sort(), ['mb-junk', 'mb-trash']);
    assert.equal(batch.length, 3);
    assert.equal(batch[2][1].filter.inMailboxOtherThan, undefined);
    // hidden = broaderTotal - visibleTotal = 11 - 8 = 3.
    assert.equal(result.exclusion?.hidden, 3);
    assert.deepEqual(result.exclusion?.excludedRoles, ['Trash', 'Spam']);
    assert.deepEqual(result.exclusion?.unresolvedRoles, []);
  });

  it('includeTrash + includeSpam disable the exclusion entirely', async () => {
    stubMailboxes(client);
    const makeReq = stubRequests(client, async () =>
      queryResponse({ ids: ['e1'], list: [{ id: 'e1' }], total: 1 }),
    );

    const result = await client.getEmails({ includeTrash: true, includeSpam: true });
    const batch = callArguments(makeReq)[0].methodCalls;
    assert.equal(batch[0][1].filter.inMailboxOtherThan, undefined);
    assert.equal(batch.length, 2);
    assert.equal(result.exclusion, undefined);
  });

  it('excludeDrafts adds notKeyword $draft, AND-wrapped with the default exclusion', async () => {
    stubMailboxes(client);
    const makeReq = stubRequests(client, async () =>
      queryResponse({ ids: [], list: [], total: 0, broaderTotal: 0 }),
    );

    await client.getEmails({ excludeDrafts: true });
    const batch = callArguments(makeReq)[0].methodCalls;
    const filter = batch[0][1].filter;
    assert.equal(filter.operator, 'AND');
    const hasExclusion = filter.conditions.some((c: any) => c.inMailboxOtherThan);
    const hasDraft = filter.conditions.some((c: any) => c.notKeyword === '$draft');
    assert.ok(hasExclusion && hasDraft);
    const countFilter = batch[2][1].filter;
    assert.equal(countFilter.notKeyword, '$draft');
    assert.equal(countFilter.inMailboxOtherThan, undefined);
  });

  it('the four keyword flags come before $draft, each its own condition', async () => {
    stubMailboxes(client);
    const makeReq = stubRequests(client, async () =>
      queryResponse({ ids: [], list: [], total: 0 }),
    );

    await client.getEmails({
      isUnread: true, isPinned: false, isAnswered: false, isForwarded: true, excludeDrafts: true,
      includeTrash: true, includeSpam: true,
    });
    const filter = callArguments(makeReq)[0].methodCalls[0][1].filter;
    assert.deepEqual(filter, {
      operator: 'AND',
      conditions: [
        { notKeyword: '$seen' }, { notKeyword: '$flagged' }, { notKeyword: '$answered' },
        { hasKeyword: '$forwarded' }, { notKeyword: '$draft' },
      ],
    });
  });

  // Otherwise the withheld count would describe a wider set than the results.
  it('the hidden-count query narrows by the keyword flags', async () => {
    stubMailboxes(client);
    const makeReq = stubRequests(client, async () =>
      queryResponse({ ids: [], list: [], total: 0, broaderTotal: 0 }),
    );

    await client.getEmails({ isUnread: true });
    const batch = callArguments(makeReq)[0].methodCalls;
    assert.equal(batch.length, 3);
    assert.deepEqual(batch[0][1].filter, {
      operator: 'AND',
      conditions: [{ inMailboxOtherThan: ['mb-trash', 'mb-junk'] }, { notKeyword: '$seen' }],
    });
    assert.deepEqual(batch[2][1].filter, { notKeyword: '$seen' });
  });

  it('a keyword flag with mailbox ANDs with inMailbox and runs no count query', async () => {
    stubMailboxes(client);
    const makeReq = stubRequests(client, async () =>
      queryResponse({ ids: [], list: [], total: 0 }),
    );

    await client.getEmails({ mailbox: 'inbox', isAnswered: false });
    const batch = callArguments(makeReq)[0].methodCalls;
    assert.equal(batch.length, 2);
    assert.deepEqual(batch[0][1].filter, {
      operator: 'AND',
      conditions: [{ inMailbox: 'mb-inbox' }, { notKeyword: '$answered' }],
    });
  });

  // getEmails does not clamp: the callers that need a bound (list_emails) apply clampLimit
  // themselves before calling in, so the client must forward whatever limit it is given.
  it('passes the limit through to JMAP unclamped', async () => {
    stubMailboxes(client);
    const makeReq = stubRequests(client, async () =>
      queryResponse({ ids: [], list: [], total: 0, broaderTotal: 0 }),
    );

    await client.getEmails({ limit: 999 });
    assert.equal(callArguments(makeReq)[0].methodCalls[0][1].limit, 999);
  });
});

// ---------- paging (#51) ----------

describe('paging with position', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    stubMailboxes(client);
  });

  const emailQuery = (makeReq: ReturnType<typeof stubRequests>) =>
    callArguments(makeReq)[0].methodCalls[0][1];

  it('getEmails sends the requested position to Email/query', async () => {
    const makeReq = stubRequests(client, async () =>
      queryResponse({ ids: ['e1'], list: [{ id: 'e1' }], total: 137, broaderTotal: 137, position: 40 }),
    );

    const result = await client.getEmails({ limit: 20, position: 40 });
    assert.equal(emailQuery(makeReq).position, 40);
    assert.equal(result.position, 40);
    assert.equal(result.total, 137);
  });

  // 0 is the JMAP default, so the paging parameter must not change the request the
  // non-paging callers have always sent.
  it('getEmails sends no position for position 0', async () => {
    const makeReq = stubRequests(client, async () =>
      queryResponse({ ids: [], list: [], total: 0, broaderTotal: 0 }),
    );

    await client.getEmails({ limit: 20, position: 0 });
    assert.equal('position' in emailQuery(makeReq), false);
  });

  it('getEmails sends no position when none is asked for', async () => {
    const makeReq = stubRequests(client, async () =>
      queryResponse({ ids: [], list: [], total: 0, broaderTotal: 0 }),
    );

    await client.getEmails({ limit: 20 });
    assert.equal('position' in emailQuery(makeReq), false);
  });

  // The Trash/Spam exclusion lives inside the JMAP filter, so it applies to whichever
  // page is served — and the hidden count still describes the whole match set.
  it('getEmails keeps the Trash/Spam exclusion and its hidden count on a later page', async () => {
    const makeReq = stubRequests(client, async () =>
      queryResponse({ ids: ['e1'], list: [{ id: 'e1' }], total: 8, broaderTotal: 11, position: 40 }),
    );

    const result = await client.getEmails({ limit: 20, position: 40 });
    const batch = callArguments(makeReq)[0].methodCalls;
    assert.deepEqual([...batch[0][1].filter.inMailboxOtherThan].sort(), ['mb-junk', 'mb-trash']);
    // The hidden-count query is a count, not a page: it carries no position.
    assert.equal('position' in batch[2][1], false);
    assert.equal(result.exclusion?.hidden, 3);
  });

  // RFC 8620 section 5.5 has the server report the position it actually served, and
  // a request past the end is clamped there rather than erroring.
  it('getEmails reports the server position over the requested one', async () => {
    stubRequests(client, async () =>
      queryResponse({ ids: [], list: [], total: 137, broaderTotal: 137, position: 137 }),
    );

    const result = await client.getEmails({ limit: 20, position: 500 });
    assert.deepEqual(result.items, []);
    assert.equal(result.position, 137);
    assert.equal(result.total, 137);
  });

  it('getEmails falls back to the requested position when the response omits it', async () => {
    stubRequests(client, async () =>
      queryResponse({ ids: ['e1'], list: [{ id: 'e1' }], total: 137, broaderTotal: 137 }),
    );

    const result = await client.getEmails({ limit: 20, position: 40 });
    assert.equal(result.position, 40);
  });

  it('searchEmails sends the requested position to Email/query', async () => {
    const makeReq = stubRequests(client, async () =>
      queryResponse({ ids: ['e1'], list: [{ id: 'e1' }], total: 137, broaderTotal: 137, position: 100 }),
    );

    const result = await client.searchEmails({ query: 'invoice', limit: 100, position: 100 });
    assert.equal(emailQuery(makeReq).position, 100);
    assert.equal(result.position, 100);
    assert.equal(result.total, 137);
  });

});

// ---------- ascending sort parameter ----------

describe('ascending sort parameter', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  const QUERY_GET_RESPONSE = {
    methodResponses: [
      ['Email/query', { ids: ['e1'] }, 'query'],
      ['Email/get', { list: [{ id: 'e1', subject: 'Test' }] }, 'emails'],
    ],
  };

  describe('getEmails', () => {
    it('defaults to isAscending: false', async () => {
      stubMailboxes(client);
      const makeReq = stubRequests(client, async () => QUERY_GET_RESPONSE);

      await client.getEmails({ mailbox: 'mb-inbox', limit: 5 });

      const sort = callArguments(makeReq)[0].methodCalls[0][1].sort;
      assert.deepEqual(sort, [{ property: 'receivedAt', isAscending: false }]);
    });

    it('passes ascending=true as isAscending: true', async () => {
      stubMailboxes(client);
      const makeReq = stubRequests(client, async () => QUERY_GET_RESPONSE);

      await client.getEmails({ mailbox: 'mb-inbox', limit: 5, ascending: true });

      const sort = callArguments(makeReq)[0].methodCalls[0][1].sort;
      assert.deepEqual(sort, [{ property: 'receivedAt', isAscending: true }]);
    });
  });

  describe('searchEmails', () => {
    it('defaults to isAscending: false', async () => {
      stubMailboxes(client);
      const makeReq = stubRequests(client, async () => QUERY_GET_RESPONSE);

      await client.searchEmails({ query: 'test', limit: 10 });

      const sort = callArguments(makeReq)[0].methodCalls[0][1].sort;
      assert.deepEqual(sort, [{ property: 'receivedAt', isAscending: false }]);
    });

    it('passes ascending=true as isAscending: true', async () => {
      stubMailboxes(client);
      const makeReq = stubRequests(client, async () => QUERY_GET_RESPONSE);

      await client.searchEmails({ query: 'test', limit: 10, ascending: true });

      const sort = callArguments(makeReq)[0].methodCalls[0][1].sort;
      assert.deepEqual(sort, [{ property: 'receivedAt', isAscending: true }]);
    });
  });

  describe('getEmails sortBy (#223)', () => {
    const visibleQuery = async (opts: Record<string, unknown>) => {
      stubMailboxes(client);
      const makeReq = stubRequests(client, async () => QUERY_GET_RESPONSE);
      await client.getEmails({ mailbox: 'mb-inbox', limit: 5, ...opts });
      return callArguments(makeReq)[0].methodCalls[0][1];
    };

    for (const sortBy of [undefined, 'date'] as const) {
      it(`sortBy ${sortBy ?? 'omitted'} sends exactly today's visible query`, async () => {
        const q = await visibleQuery({ sortBy });
        assert.deepEqual(q, {
          accountId: ACCOUNT_ID,
          filter: { inMailbox: 'mb-inbox' },
          sort: [{ property: 'receivedAt', isAscending: false }],
          limit: 5,
          calculateTotal: true,
        });
      });
    }

    for (const sortBy of ['sentAt', 'size', 'from', 'to', 'subject'] as const) {
      for (const ascending of [false, true]) {
        it(`sortBy ${sortBy}, ascending ${ascending} => [${sortBy}, receivedAt desc]`, async () => {
          const q = await visibleQuery({ sortBy, ascending });
          assert.deepEqual(q.sort, [
            { property: sortBy, isAscending: ascending },
            { property: 'receivedAt', isAscending: false },
          ]);
        });
      }
    }
  });

  describe('searchEmails sortBy (#223)', () => {
    const visibleQuery = async (opts: Record<string, unknown>) => {
      stubMailboxes(client);
      const makeReq = stubRequests(client, async () => QUERY_GET_RESPONSE);
      await client.searchEmails({ query: 'test', limit: 10, ...opts });
      return callArguments(makeReq)[0].methodCalls;
    };

    for (const sortBy of [undefined, 'date'] as const) {
      it(`sortBy ${sortBy ?? 'omitted'} sends exactly today's visible query`, async () => {
        const q = (await visibleQuery({ sortBy }))[0][1];
        assert.deepEqual({ ...q, filter: 'F' }, {
          accountId: ACCOUNT_ID,
          filter: 'F',
          sort: [{ property: 'receivedAt', isAscending: false }],
          limit: 10,
          calculateTotal: true,
        });
      });
    }

    for (const sortBy of ['sentAt', 'size', 'from', 'to', 'subject'] as const) {
      for (const ascending of [false, true]) {
        it(`sortBy ${sortBy}, ascending ${ascending} => [${sortBy}, receivedAt desc]`, async () => {
          const q = (await visibleQuery({ sortBy, ascending }))[0][1];
          assert.deepEqual(q.sort, [
            { property: sortBy, isAscending: ascending },
            { property: 'receivedAt', isAscending: false },
          ]);
        });
      }
    }

    it('the hidden-count query stays unsorted', async () => {
      stubMailboxes(client);
      const makeReq = stubRequests(client, async () => ({
        methodResponses: [
          ['Email/query', { ids: [], total: 0 }, 'query'],
          ['Email/get', { list: [] }, 'emails'],
          ['Email/query', { ids: [], total: 0 }, 'count'],
        ],
      }));
      await client.searchEmails({ query: 'test', sortBy: 'size' });
      const batch = callArguments(makeReq)[0].methodCalls;
      assert.equal(batch.length, 3);
      assert.equal(batch[2][1].sort, undefined);
    });

    // The set is what scripts/probes/sort-properties.probe.mjs verified Fastmail accepts
    // and orders; a value outside it has not been measured.
    it('offers exactly the six probe-verified sort values', () => {
      assert.deepEqual([...EMAIL_SORT_VALUES], ['date', 'sentAt', 'size', 'from', 'to', 'subject']);
    });
  });

});

// ---------- total result count (calculateTotal / QueryResult) ----------

// These pin the QueryResult contract itself: the query always asks the server to count
// the full match set, the reported total rides alongside the fetched page, and an absent
// server total leaves the key OFF rather than inventing a 0 (which would read as "no
// matches"). An explicit mailbox is used throughout so the default Trash/Spam exclusion
// and its extra count query stay out of the picture — those have their own coverage.
describe('query total result count', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    stubMailboxes(client);
  });

  it('getEmails requests calculateTotal on Email/query', async () => {
    const makeReq = stubRequests(client, async () => queryResponse({}));

    await client.getEmails({ mailbox: 'mb-inbox', limit: 5 });

    assert.equal(callArguments(makeReq)[0].methodCalls[0][1].calculateTotal, true);
  });

  it('surfaces the server-reported total alongside the items', async () => {
    stubMakeRequest(client, queryResponse({
      ids: ['e1'],
      list: [{ id: 'e1', subject: 'Only one fetched' }],
      total: 42,
    }));

    const result = await client.getEmails({ mailbox: 'mb-inbox', limit: 1 });
    assert.equal(result.total, 42);
    assert.equal(result.items.length, 1);
  });

  it('omits total when the server does not report one', async () => {
    stubMakeRequest(client, queryResponse({ ids: ['e1'], list: [{ id: 'e1' }] }));

    const result = await client.getEmails({ mailbox: 'mb-inbox', limit: 1 });
    assert.equal('total' in result, false);
    assert.equal(result.items.length, 1);
  });
});
