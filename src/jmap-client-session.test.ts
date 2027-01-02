import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { FastmailAuth } from './auth.js';
import { callArguments } from './testing/mock-calls.js';
import { ACCOUNT_ID } from './testing/jmap-client-request-helpers.js';

// ---------- session/API calls: token-bearing request discipline ----------

// getSession and makeRequest both send the bearer token to a URL that has already been
// checked against the host allowlist (the base URL at construction, session.apiUrl inside
// getSession), so a redirect on either can only point off-allowlist. Both therefore pass
// redirect: 'error'. A grep proves the string is in the file; only reading the options
// off the fetch call proves it reaches fetch, which is what these two cover.
describe('session and API request discipline', () => {
  const AUTH_HEADERS = {
    'Authorization': 'Bearer fake-token',
    'Content-Type': 'application/json',
  };

  it('getSession refuses to follow redirects on the token-bearing session GET', async () => {
    const client = new JmapClient(new FastmailAuth({ apiToken: 'fake-token' }));
    const fetchMock = mock.method(globalThis, 'fetch', async () => new Response(
      JSON.stringify({
        apiUrl: 'https://api.fastmail.com/jmap/api/',
        primaryAccounts: { 'urn:ietf:params:jmap:mail': ACCOUNT_ID },
        accounts: { [ACCOUNT_ID]: {} },
        capabilities: {},
      }),
      { status: 200 },
    ));
    try {
      const session = await client.getSession();
      assert.equal(session.accountId, ACCOUNT_ID);
      const [url, opts] = callArguments(fetchMock) as [string, any];
      assert.equal(url, 'https://api.fastmail.com/jmap/session');
      // Whole option surface, not just the redirect key: the token is in these headers,
      // and a 3xx must fail rather than replay it to whatever host the redirect names.
      assert.deepEqual(opts, {
        method: 'GET',
        headers: AUTH_HEADERS,
        redirect: 'error',
      });
    } finally {
      fetchMock.mock.restore();
    }
  });

  it('makeRequest refuses to follow redirects on the token-bearing API POST', async () => {
    const client = new JmapClient(new FastmailAuth({ apiToken: 'fake-token' }));
    mock.method(client, 'getSession', async () => ({
      apiUrl: 'https://api.fastmail.com/jmap/api/',
      accountId: ACCOUNT_ID,
      capabilities: {},
    }));
    const fetchMock = mock.method(globalThis, 'fetch', async () => new Response(
      JSON.stringify({ methodResponses: [] }), { status: 200 },
    ));
    const request = { using: ['urn:ietf:params:jmap:core'], methodCalls: [] };
    try {
      const out = await client.makeRequest(request as any);
      assert.deepEqual(out.methodResponses, []);
      const [url, opts] = callArguments(fetchMock) as [string, any];
      assert.equal(url, 'https://api.fastmail.com/jmap/api/');
      assert.deepEqual(opts, {
        method: 'POST',
        headers: AUTH_HEADERS,
        body: JSON.stringify(request),
        redirect: 'error',
      });
    } finally {
      fetchMock.mock.restore();
    }
  });
});

// set_email_memo's From is the session's username, so it must survive getSession and reach
// memoAccess; every memo.test.ts case injects it directly.
describe('memoAccess (#266)', () => {
  function sessionFetch(username: unknown, ...given: [unknown?]) {
    const capabilities = given.length ? given[0] : { 'urn:ietf:params:jmap:core': { maxObjectsInGet: 20 } };
    return mock.method(globalThis, 'fetch', async (_url: string, init: any) => new Response(
      init?.method === 'POST'
        ? JSON.stringify({ methodResponses: [['Mailbox/get', { list: [] }, 'm']], sessionState: 's' })
        : JSON.stringify({
          apiUrl: 'https://api.fastmail.com/jmap/api/',
          primaryAccounts: { 'urn:ietf:params:jmap:mail': ACCOUNT_ID },
          accounts: { [ACCOUNT_ID]: {} },
          capabilities,
          username,
        }),
      { status: 200 },
    ));
  }

  it('carries the session username, account and maxObjectsInGet, and returns the methodResponses of a call', async () => {
    const fetchMock = sessionFetch('me@example.com');
    try {
      const access = await new JmapClient(new FastmailAuth({ apiToken: 'fake-token' })).memoAccess();
      assert.equal(access.username, 'me@example.com');
      assert.equal(access.accountId, ACCOUNT_ID);
      assert.equal(access.maxObjectsInGet, 20, 'the lookup chunks its member fetch by this');
      assert.deepEqual(await access.call([['Mailbox/get', {}, 'm']]), [['Mailbox/get', { list: [] }, 'm']]);
      const [, post] = fetchMock.mock.calls[1].arguments as [string, any];
      assert.deepEqual(JSON.parse(post.body), {
        using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'], methodCalls: [['Mailbox/get', {}, 'm']],
      });
    } finally {
      fetchMock.mock.restore();
    }
  });

  it('reports no maxObjectsInGet when the session has no core capability, or no capabilities', async () => {
    for (const capabilities of [{}, undefined]) {
      const fetchMock = sessionFetch('me@example.com', capabilities);
      try {
        const access = await new JmapClient(new FastmailAuth({ apiToken: 'fake-token' })).memoAccess();
        assert.equal(access.maxObjectsInGet, undefined, String(JSON.stringify(capabilities)));
      } finally {
        fetchMock.mock.restore();
      }
    }
  });

  it('drops a username that is not a string', async () => {
    const fetchMock = sessionFetch(42);
    try {
      const access = await new JmapClient(new FastmailAuth({ apiToken: 'fake-token' })).memoAccess();
      assert.equal(access.username, undefined);
    } finally {
      fetchMock.mock.restore();
    }
  });
});
