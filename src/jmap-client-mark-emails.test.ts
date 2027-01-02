import { describe, it, beforeEach } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { InvalidInputError } from './coerce.js';
import { callArguments } from './testing/mock-calls.js';
import { stubMakeRequest, stubRequests } from './testing/jmap-client-request-helpers.js';
import { makeClient } from './testing/jmap-client-mailbox-helpers.js';

// ---------- markEmailRead ----------

describe('markEmailRead', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('marks email as read', async () => {
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [
        ['Email/set', { updated: { 'e1': null } }, 'updateEmail'],
      ],
    }));

    await client.markEmailRead('e1', true);

    const update = callArguments(makeReq)[0].methodCalls[0][1].update;
    assert.deepEqual(update['e1'], { 'keywords/$seen': true });
  });

  it('marks email as unread', async () => {
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [
        ['Email/set', { updated: { 'e1': null } }, 'updateEmail'],
      ],
    }));

    await client.markEmailRead('e1', false);

    const update = callArguments(makeReq)[0].methodCalls[0][1].update;
    assert.deepEqual(update['e1'], { 'keywords/$seen': null });
  });

  it('throws when update fails', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/set', { notUpdated: { 'e1': { type: 'notFound' } } }, 'updateEmail'],
      ],
    });

    await assert.rejects(
      () => client.markEmailRead('e1'),
      (err: Error) => {
        assert.match(err.message, /Failed to mark/);
        return true;
      },
    );
  });
});

// ---------- addKeywords ----------

describe('addKeywords', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('emits an additive keywords/<k>:true patch for each keyword', async () => {
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [
        ['Email/set', { updated: { 'e1': null } }, 'addKeywords'],
      ],
    }));

    await client.addKeywords('e1', ['$answered', '$seen']);

    const update = callArguments(makeReq)[0].methodCalls[0][1].update;
    assert.deepEqual(update['e1'], { 'keywords/$answered': true, 'keywords/$seen': true });
  });

  it('routes a notUpdated entry through throwSingleSetError', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/set', { notUpdated: { 'e1': { type: 'notFound' } } }, 'addKeywords'],
      ],
    });

    await assert.rejects(
      () => client.addKeywords('e1', ['$answered']),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /Failed to add keywords to email/);
        return true;
      },
    );
  });
});

// ---------- bulkMarkRead ----------

describe('bulkMarkRead', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('marks multiple emails as read in one request', async () => {
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [
        ['Email/set', { updated: { 'e1': null, 'e2': null, 'e3': null } }, 'bulkUpdate'],
      ],
    }));

    await client.bulkMarkRead(['e1', 'e2', 'e3'], true);

    const update = callArguments(makeReq)[0].methodCalls[0][1].update;
    assert.deepEqual(update['e1'], { 'keywords/$seen': true });
    assert.deepEqual(update['e2'], { 'keywords/$seen': true });
    assert.deepEqual(update['e3'], { 'keywords/$seen': true });
  });

  it('marks multiple emails as unread', async () => {
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [
        ['Email/set', { updated: { 'e1': null, 'e2': null } }, 'bulkUpdate'],
      ],
    }));

    await client.bulkMarkRead(['e1', 'e2'], false);

    const update = callArguments(makeReq)[0].methodCalls[0][1].update;
    assert.deepEqual(update['e1'], { 'keywords/$seen': null });
    assert.deepEqual(update['e2'], { 'keywords/$seen': null });
  });

  it('throws when some emails fail to update, surfacing counts + failing ids + reason (#22)', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        // updated carries e1 explicitly: the success count comes from what the server
        // acknowledged, not from total - failCount, so a stub that omits it would
        // (correctly) report e1 as having no reported outcome instead of as a success.
        ['Email/set', { updated: { 'e1': null }, notUpdated: { 'e2': { type: 'notFound' } } }, 'bulkUpdate'],
      ],
    });

    await assert.rejects(
      () => client.bulkMarkRead(['e1', 'e2']),
      (err: Error) => {
        assert.match(err.message, /Failed to mark as read 1 of 2 emails \(1 succeeded\)/);
        assert.match(err.message, /notFound: e2/);
        // every failure is notFound (a bad id) → caller-fixable → InvalidInputError (#41)
        assert.equal(err.name, 'InvalidInputError');
        return true;
      },
    );
  });

  it('reports a notUpdated entry the server left null as a failure, instead of crashing', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/set', { updated: { 'e1': null }, notUpdated: { 'e2': null, 'e3': { description: 'x' } } }, 'bulkUpdate'],
      ],
    });
    await assert.rejects(
      () => client.bulkMarkRead(['e1', 'e2', 'e3']),
      (err: Error) => {
        assert.match(err.message, /Failed to mark as read 2 of 3 emails \(1 succeeded\)/);
        assert.match(err.message, /unknown - the server gave no error details: e2, e3/);
        assert.notEqual(err.name, 'InvalidInputError');
        return true;
      },
    );
  });

  it('names the action as "unread" (not "read") when a mark-as-unread call partially fails', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/set', { updated: { 'e1': null }, notUpdated: { 'e2': { type: 'notFound' } } }, 'bulkUpdate'],
      ],
    });
    await assert.rejects(
      () => client.bulkMarkRead(['e1', 'e2'], false),
      (err: Error) => { assert.match(err.message, /Failed to mark as unread/); return true; },
    );
  });
});
