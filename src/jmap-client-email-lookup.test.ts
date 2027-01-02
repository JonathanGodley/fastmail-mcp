import { describe, it, beforeEach } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { callArguments } from './testing/mock-calls.js';
import { readSourceReferences } from './jmap-source-references.js';
import { ACCOUNT_ID, stubMakeRequest, stubRequests } from './testing/jmap-client-request-helpers.js';
import { makeClient } from './testing/jmap-client-mailbox-helpers.js';

describe('getEmailSummaries', () => {
  it('asks for the named emails and returns what the server holds', async () => {
    const client = makeClient();
    const held = [{ id: 'e2', subject: 'Hi' }];
    const requests = stubRequests(client, async () => ({ methodResponses: [['Email/get', { list: held, notFound: ['e1'] }, 'g']] }));
    assert.deepEqual(await client.getEmailSummaries(['e1', 'e2']), held);
    const { using, methodCalls } = requests.mock.calls[0].arguments[0];
    assert.deepEqual(using, ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail']);
    const [method, args] = methodCalls[0];
    assert.equal(method, 'Email/get');
    assert.deepEqual(args, { accountId: ACCOUNT_ID, ids: ['e1', 'e2'], properties: ['id', 'from', 'subject', 'receivedAt'] });
  });
});

// ---------- getEmailById ----------

describe('getEmailById', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('returns email on valid response', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/get', { list: [{ id: 'e1', subject: 'Found' }] }, 'email'],
      ],
    });

    const email = await client.getEmailById('e1');
    assert.equal(email.id, 'e1');
    assert.equal(email.subject, 'Found');
  });

  it('throws when email is not found (empty list)', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/get', { list: [] }, 'email'],
      ],
    });

    await assert.rejects(
      () => client.getEmailById('missing'),
      (err: Error) => {
        assert.match(err.message, /not found/);
        // a bad id is caller-fixable input → InvalidInputError → InvalidParams (#41)
        assert.equal(err.name, 'InvalidInputError');
        return true;
      },
    );
  });

  it('throws when email is in notFound list', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/get', { list: [], notFound: ['gone'] }, 'email'],
      ],
    });

    await assert.rejects(
      () => client.getEmailById('gone'),
      (err: Error) => {
        assert.match(err.message, /not found/);
        assert.equal(err.name, 'InvalidInputError');
        return true;
      },
    );
  });
});

// ---------- draft provenance + Message-ID lookup (#60) ----------

describe('readSourceReferences', () => {
  it('reads the reply and forward provenance headers off a raw Email', () => {
    assert.deepEqual(
      readSourceReferences({
        id: 'd1',
        inReplyTo: ['orig@example.com'],
        'header:X-Forwarded-Message-Id:asMessageIds': ['fwd@example.com'],
      }),
      { inReplyTo: ['orig@example.com'], forwardedMessageId: ['fwd@example.com'] },
    );
  });

  it('normalises missing headers to empty arrays', () => {
    assert.deepEqual(readSourceReferences({ id: 'd1' }), { inReplyTo: [], forwardedMessageId: [] });
    assert.deepEqual(readSourceReferences(undefined), { inReplyTo: [], forwardedMessageId: [] });
  });
});

describe('findEmailIdsByMessageId', () => {
  function stubLookup(client: JmapClient, list: any[]) {
    return stubRequests(client, async () => ({
      methodResponses: [
        ['Email/query', { ids: list.map(e => e.id) }, 'query'],
        ['Email/get', { list }, 'emails'],
      ],
    }));
  }

  it('queries the BARE Message-ID and keeps only messages that own it', async () => {
    const client = makeClient();
    const makeReq = stubLookup(client, [
      { id: 'orig-1', messageId: ['orig@example.com'] },   // the message itself
      { id: 'reply-1', messageId: ['reply@example.com'] }, // merely references or quotes it
    ]);

    assert.deepEqual(await client.findEmailIdsByMessageId('orig@example.com'), ['orig-1']);
    const query = (callArguments(makeReq)[0] as any).methodCalls[0][1];
    assert.deepEqual(query.filter, { text: 'orig@example.com' });
    assert.equal(query.filter.inMailboxOtherThan, undefined); // Trash/Spam are NOT excluded
  });

  it('sorts oldest-first so the message that owns the id can never fall off the capped page', async () => {
    const client = makeClient();
    const makeReq = stubLookup(client, [{ id: 'orig-1', messageId: ['orig@example.com'] }]);
    await client.findEmailIdsByMessageId('orig@example.com');
    const query = (callArguments(makeReq)[0] as any).methodCalls[0][1];
    // Every message that references or quotes an id postdates the message that owns it,
    // so oldest-first puts the owner on the first page regardless of the limit.
    assert.deepEqual(query.sort, [{ property: 'receivedAt', isAscending: true }]);
    assert.equal(typeof query.limit, 'number');
  });

  it('runs in linear time on a long run of > inside the Message-ID', async () => {
    const client = makeClient();
    stubLookup(client, []);
    const n = 100_000;
    const started = performance.now();
    await client.findEmailIdsByMessageId(`a${'>'.repeat(n)}x`);
    const elapsed = performance.now() - started;
    assert.ok(elapsed < 1000, `took ${Math.round(elapsed)} ms`);
  });

  it('strips angle brackets before querying (the bracketed form matches nothing)', async () => {
    const client = makeClient();
    const makeReq = stubLookup(client, [{ id: 'orig-1', messageId: ['orig@example.com'] }]);
    assert.deepEqual(await client.findEmailIdsByMessageId('<orig@example.com>'), ['orig-1']);
    const query = (callArguments(makeReq)[0] as any).methodCalls[0][1];
    assert.deepEqual(query.filter, { text: 'orig@example.com' });
  });

  it('strips every leading < and trailing >, and the space inside them, but not a < within', async () => {
    for (const [given, bare] of [
      ['<<orig@example.com>>', 'orig@example.com'],
      ['< orig@example.com >', 'orig@example.com'],
      ['or<ig@example.com', 'or<ig@example.com'],
    ]) {
      const client = makeClient();
      const makeReq = stubLookup(client, []);
      await client.findEmailIdsByMessageId(given);
      assert.deepEqual((callArguments(makeReq)[0] as any).methodCalls[0][1].filter, { text: bare }, given);
    }
  });

  it('makes no request for a missing Message-ID', async () => {
    const client = makeClient();
    const makeReq = stubLookup(client, []);
    assert.deepEqual(await client.findEmailIdsByMessageId(undefined as any), []);
    assert.equal(makeReq.mock.calls.length, 0);
  });

  it('returns every id when more than one stored message carries it (the caller decides)', async () => {
    const client = makeClient();
    stubLookup(client, [
      { id: 'copy-1', messageId: ['dupe@example.com'] },
      { id: 'copy-2', messageId: ['dupe@example.com'] },
    ]);
    assert.deepEqual(await client.findEmailIdsByMessageId('dupe@example.com'), ['copy-1', 'copy-2']);
  });

  it('returns [] when nothing owns the id', async () => {
    const client = makeClient();
    stubLookup(client, [{ id: 'other-1', messageId: ['other@example.com'] }]);
    assert.deepEqual(await client.findEmailIdsByMessageId('orig@example.com'), []);
  });

  it('makes no request for a blank Message-ID', async () => {
    const client = makeClient();
    const makeReq = stubLookup(client, []);
    assert.deepEqual(await client.findEmailIdsByMessageId('  <>  '), []);
    assert.equal(makeReq.mock.calls.length, 0);
  });
});
