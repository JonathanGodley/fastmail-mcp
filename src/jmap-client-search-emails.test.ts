import { describe, it, beforeEach, mock } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { setDefaultTimezone } from './email-formatter.js';
import { FastmailAuth } from './auth.js';
import { InvalidInputError } from './coerce.js';
import { callArguments } from './testing/mock-calls.js';
import { ACCOUNT_ID, stubMakeRequest, stubRequests } from './testing/jmap-client-request-helpers.js';
import { DRAFTS_MAILBOX } from './testing/jmap-client-mailbox-helpers.js';
import { makeClient } from './testing/jmap-client-draft-helpers.js';

// ---------- searchEmails ----------

describe('searchEmails', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  // makeClient() stubs getMailboxes -> [DRAFTS_MAILBOX] (no trash/junk role), so the
  // default Trash/Spam exclusion resolves nothing here: no inMailboxOtherThan key and no
  // count query are added, and getMailboxes is mocked (not via makeRequest), so the
  // Email/query batch stays makeRequest.calls[0].
  it('returns email list on success', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/query', { ids: ['e1'], total: 1 }, 'query'],
        ['Email/get', { list: [{ id: 'e1', subject: 'Test' }] }, 'emails'],
      ],
    });
    const results = await client.searchEmails({ query: 'test', limit: 10 });
    assert.equal(results.items.length, 1);
    assert.equal(results.items[0].subject, 'Test');
  });

  it('returns empty array when no results', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/query', { ids: [], total: 0 }, 'query'],
        ['Email/get', { list: [] }, 'emails'],
      ],
    });
    const results = await client.searchEmails({ query: 'nonexistent' });
    assert.deepEqual(results.items, []);
  });

  it('throws on JMAP error in query', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['error', { type: 'invalidArguments', description: 'bad filter' }, 'query'],
        ['error', { type: 'invalidArguments', description: 'bad filter' }, 'emails'],
      ],
    });
    await assert.rejects(
      () => client.searchEmails({ query: 'test' }),
      (err: Error) => {
        assert.match(err.message, /invalidArguments/);
        return true;
      },
    );
  });

  it('excludeDrafts adds a notKeyword $draft condition (AND-wrapped with the query)', async () => {
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [
        ['Email/query', { ids: [], total: 0 }, 'query'],
        ['Email/get', { list: [] }, 'emails'],
      ],
    }));
    await client.searchEmails({ query: 'quarterly', limit: 10, excludeDrafts: true });
    const filter = callArguments(makeReq)[0].methodCalls[0][1].filter;
    assert.equal(filter.operator, 'AND');
    assert.ok(filter.conditions.some((c: any) => c.text === 'quarterly'));
    assert.ok(filter.conditions.some((c: any) => c.notKeyword === '$draft'));
  });

  it('includes drafts by default (no notKeyword; flat text filter)', async () => {
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [
        ['Email/query', { ids: [], total: 0 }, 'query'],
        ['Email/get', { list: [] }, 'emails'],
      ],
    }));
    await client.searchEmails({ query: 'quarterly', limit: 10 });
    const filter = callArguments(makeReq)[0].methodCalls[0][1].filter;
    assert.equal(filter.text, 'quarterly');
    assert.equal(filter.notKeyword, undefined);
  });

  // The JMAP filter takes a UTCDate; a bare date reaches the server as invalidArguments
  // unless it is expanded first (#70).
  it('names the bound in a refused search date', async () => {
    await assert.rejects(
      () => client.searchEmails({ after: '20 July 2026', limit: 10 }),
      (err: Error) => { assert.ok(err.message.startsWith('after '), err.message); return true; },
    );
  });

  it('normalises date-only and offset date bounds into the JMAP UTCDate shape', async () => {
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [
        ['Email/query', { ids: [], total: 0 }, 'query'],
        ['Email/get', { list: [] }, 'emails'],
      ],
    }));
    setDefaultTimezone('UTC');
    try {
      await client.searchEmails({ after: '2026-07-20', before: '2026-07-25T09:00:00+02:00', limit: 10 });
    } finally {
      setDefaultTimezone(undefined);
    }
    const filter = callArguments(makeReq)[0].methodCalls[0][1].filter;
    assert.equal(filter.after, '2026-07-20T00:00:00Z');
    assert.equal(filter.before, '2026-07-25T07:00:00Z');
  });

  it('reads a zoneless date bound in the configured zone, the one the calendar tools use', async () => {
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [
        ['Email/query', { ids: [], total: 0 }, 'query'],
        ['Email/get', { list: [] }, 'emails'],
      ],
    }));
    setDefaultTimezone('Australia/Sydney');
    try {
      await client.searchEmails({ after: '2026-07-20', before: '2026-07-20T18:00:00', limit: 10 });
    } finally {
      setDefaultTimezone(undefined);
    }
    const filter = callArguments(makeReq)[0].methodCalls[0][1].filter;
    assert.equal(filter.after, '2026-07-19T14:00:00Z');
    assert.equal(filter.before, '2026-07-20T08:00:00Z');
  });

  it('rejects an unparseable date bound before making any request', async () => {
    const makeReq = stubRequests(client, async () => ({ methodResponses: [] }));
    await assert.rejects(
      () => client.searchEmails({ before: 'last week' }),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /^before is not a valid date/);
        return true;
      },
    );
    assert.equal(makeReq.mock.calls.length, 0);
  });

  it('resolves relative bounds against the injected clock and carries what they became (#269)', async () => {
    const auth = new FastmailAuth({ apiToken: 'fake-token' });
    // 01:00 on 1 April in Sydney (+11): the local date is not the UTC one.
    const clocked = new JmapClient(auth, () => Date.UTC(2026, 2, 31, 14, 0, 0));
    mock.method(clocked, 'getSession', async () => ({ apiUrl: 'https://api.example.com/jmap/api/', accountId: ACCOUNT_ID, capabilities: {} }));
    mock.method(clocked, 'getMailboxes', async () => [DRAFTS_MAILBOX]);
    const makeReq = stubRequests(clocked, async () => ({
      methodResponses: [
        ['Email/query', { ids: [], total: 0 }, 'query'],
        ['Email/get', { list: [] }, 'emails'],
      ],
    }));
    setDefaultTimezone('Australia/Sydney');
    let result;
    try {
      result = await clocked.searchEmails({ after: '7d', before: 'today', limit: 10 });
    } finally {
      setDefaultTimezone(undefined);
    }
    const filter = callArguments(makeReq)[0].methodCalls[0][1].filter;
    // Seven local days back from 1 April, and the start of 1 April.
    assert.equal(filter.after, '2026-03-24T13:00:00Z');
    assert.equal(filter.before, '2026-03-31T13:00:00Z');
    assert.deepEqual(result.relativeDates, [
      { param: 'after', form: '7d', date: '2026-03-25', resolved: '2026-03-24T13:00:00Z' },
      { param: 'before', form: 'today', date: '2026-04-01', resolved: '2026-03-31T13:00:00Z' },
    ]);
  });

  it('carries no relative dates when every bound is absolute', async () => {
    stubRequests(client, async () => ({
      methodResponses: [
        ['Email/query', { ids: [], total: 0 }, 'query'],
        ['Email/get', { list: [] }, 'emails'],
      ],
    }));
    const result = await client.searchEmails({ after: '2026-03-25T13:00:00Z', limit: 10 });
    assert.equal('relativeDates' in result, false);
  });
});
