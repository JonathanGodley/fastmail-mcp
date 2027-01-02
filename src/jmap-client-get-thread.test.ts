import { describe, it, beforeEach } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import type { JmapRequest } from './jmap-protocol.js';
import { callArguments } from './testing/mock-calls.js';
import { EMAIL_BODY_PROPERTIES } from './jmap-email-properties.js';
import { stubRequests } from './testing/jmap-client-request-helpers.js';
import { makeClient } from './testing/jmap-client-mailbox-helpers.js';

// ---------- getThread ----------

describe('getThread', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('requests compact properties by default (no body data)', async () => {
    let callCount = 0;
    const makeReq = stubRequests(client, async () => {
      callCount++;
      if (callCount === 1) {
        return {
          methodResponses: [
            ['Email/get', { list: [{ threadId: 'thread-1' }] }, 'checkEmail'],
          ],
        };
      }
      return {
        methodResponses: [
          ['Thread/get', { list: [{ id: 'thread-1', emailIds: ['e1'] }] }, 'getThread'],
          ['Email/get', { list: [{ id: 'e1', subject: 'Test' }] }, 'emails'],
        ],
      };
    });

    await client.getThread('e1');

    const emailGetArgs = callArguments(makeReq, 1)[0].methodCalls[1][1];
    assert.ok(emailGetArgs.properties.includes('preview'), 'should request preview');
    assert.ok(emailGetArgs.properties.includes('inReplyTo'), 'should request inReplyTo');
    // textBody *structure* is requested for the bodyTextSize hint (#59), but no body
    // *content*: bodyValues / fetchTextBodyValues are absent, so this stays "no bodies".
    assert.ok(emailGetArgs.properties.includes('textBody'), 'should request textBody structure');
    assert.ok(!emailGetArgs.properties.includes('bodyValues'), 'should NOT request bodyValues');
    assert.ok(!emailGetArgs.properties.includes('htmlBody'), 'should NOT request htmlBody');
    assert.ok(!emailGetArgs.properties.includes('attachments'), 'should NOT request attachments');
    assert.equal(emailGetArgs.fetchTextBodyValues, undefined);
    assert.equal(emailGetArgs.fetchHTMLBodyValues, undefined);
    assert.equal(emailGetArgs.bodyProperties, undefined);
  });

  it('fetches text body values (and only those) when includeBodies is set', async () => {
    let callCount = 0;
    const makeReq = stubRequests(client, async () => {
      callCount++;
      if (callCount === 1) {
        return {
          methodResponses: [
            ['Email/get', { list: [{ threadId: 'thread-1' }] }, 'checkEmail'],
          ],
        };
      }
      return {
        methodResponses: [
          ['Thread/get', { list: [{ id: 'thread-1', emailIds: ['e1'] }] }, 'getThread'],
          ['Email/get', { list: [{ id: 'e1', subject: 'Test' }] }, 'emails'],
        ],
      };
    });

    await client.getThread('e1', false, true);

    const emailGetArgs = callArguments(makeReq, 1)[0].methodCalls[1][1];
    // The defined VERBOSE superset, not a third ad-hoc property list.
    assert.ok(emailGetArgs.properties.includes('bodyValues'), 'should request bodyValues');
    assert.ok(emailGetArgs.properties.includes('textBody'), 'should request textBody structure');
    assert.equal(emailGetArgs.fetchTextBodyValues, true);
    // The html alternative is the expensive half of a thread read: this request never asks for it.
    assert.equal(emailGetArgs.fetchHTMLBodyValues, undefined);
    assert.ok(Array.isArray(emailGetArgs.bodyProperties), 'should request body properties');
  });

  it('throws InvalidInputError when the thread is not found (a bad id is caller-fixable input, #41)', async () => {
    let callCount = 0;
    stubRequests(client, async () => {
      callCount++;
      if (callCount === 1) {
        return { methodResponses: [['Email/get', { list: [{ threadId: 'thread-gone' }] }, 'checkEmail']] };
      }
      return { methodResponses: [['Thread/get', { list: [], notFound: ['thread-gone'] }, 'getThread']] };
    });

    await assert.rejects(
      () => client.getThread('e1'),
      (err: Error) => {
        assert.match(err.message, /Thread with ID "thread-gone" not found/);
        // the get_thread index local catch re-raises this BARE so the top-level maps it to InvalidParams
        assert.equal(err.name, 'InvalidInputError');
        return true;
      },
    );
  });

  // A thread containing a normal email plus an in-progress draft reply.
  const threadWithDraftResponse = () => {
    let callCount = 0;
    return stubRequests(client, async () => {
      callCount++;
      if (callCount === 1) {
        return {
          methodResponses: [
            ['Email/get', { list: [{ threadId: 'thread-1' }] }, 'checkEmail'],
          ],
        };
      }
      return {
        methodResponses: [
          ['Thread/get', { list: [{ id: 'thread-1', emailIds: ['e1', 'e2'] }] }, 'getThread'],
          ['Email/get', { list: [
            { id: 'e1', subject: 'Sent message', keywords: { $seen: true } },
            { id: 'e2', subject: 'Draft reply', keywords: { $draft: true } },
          ] }, 'emails'],
        ],
      };
    });
  };

  it('excludes draft messages by default and reports the hidden count', async () => {
    threadWithDraftResponse();
    const { emails, hiddenDraftCount } = await client.getThread('e1');
    assert.equal(emails.length, 1);
    assert.equal(emails[0].id, 'e1');
    assert.equal(hiddenDraftCount, 1);
  });

  it('includes drafts when includeDrafts is true (count 0)', async () => {
    threadWithDraftResponse();
    const { emails, hiddenDraftCount } = await client.getThread('e1', true);
    assert.equal(emails.length, 2);
    assert.deepEqual(emails.map((e: any) => e.id), ['e1', 'e2']);
    assert.equal(hiddenDraftCount, 0);
  });

  // A thread carrying an active draft reply plus a draft that now lives only in Trash,
  // since a deleted draft keeps its $draft keyword. `mailboxes` is what the batch's
  // trailing Mailbox/get returns.
  const threadWithTrashedDraftResponse = (mailboxes: any[]) => {
    let callCount = 0;
    return stubRequests(client, async () => {
      callCount++;
      if (callCount === 1) {
        return { methodResponses: [['Email/get', { list: [{ threadId: 'thread-1' }] }, 'checkEmail']] };
      }
      return {
        methodResponses: [
          ['Thread/get', { list: [{ id: 'thread-1', emailIds: ['e1', 'e2', 'e3'] }] }, 'getThread'],
          ['Email/get', { list: [
            { id: 'e1', subject: 'Sent message', keywords: { $seen: true }, mailboxIds: { 'mb-inbox': true } },
            { id: 'e2', subject: 'Active draft reply', keywords: { $draft: true }, mailboxIds: { 'mb-drafts': true } },
            { id: 'e3', subject: 'Deleted draft', keywords: { $draft: true }, mailboxIds: { 'mb-trash': true } },
          ] }, 'emails'],
          ['Mailbox/get', { list: mailboxes }, 'mailboxes'],
        ],
      };
    });
  };

  const THREAD_MAILBOXES = [
    { id: 'mb-inbox', name: 'Inbox', role: 'inbox' },
    { id: 'mb-drafts', name: 'Drafts', role: 'drafts' },
    { id: 'mb-trash', name: 'Trash', role: 'trash' },
  ];

  it('does not count a draft that now lives only in Trash', async () => {
    threadWithTrashedDraftResponse(THREAD_MAILBOXES);
    const { emails, hiddenDraftCount } = await client.getThread('e1');
    assert.deepEqual(emails.map((e: any) => e.id), ['e1']); // both drafts stay hidden
    assert.equal(hiddenDraftCount, 1);                      // only the active one is counted
  });

  it('still counts a draft that is in Trash AND another mailbox', async () => {
    let callCount = 0;
    stubRequests(client, async () => {
      callCount++;
      if (callCount === 1) {
        return { methodResponses: [['Email/get', { list: [{ threadId: 'thread-1' }] }, 'checkEmail']] };
      }
      return {
        methodResponses: [
          ['Thread/get', { list: [{ id: 'thread-1', emailIds: ['e1'] }] }, 'getThread'],
          ['Email/get', { list: [
            { id: 'e1', subject: 'Draft filed in two places', keywords: { $draft: true }, mailboxIds: { 'mb-trash': true, 'mb-drafts': true } },
          ] }, 'emails'],
          ['Mailbox/get', { list: THREAD_MAILBOXES }, 'mailboxes'],
        ],
      };
    });
    const { hiddenDraftCount } = await client.getThread('e1');
    assert.equal(hiddenDraftCount, 1);
  });

  it('counts every draft when the trash role cannot be resolved (fails toward over-warning)', async () => {
    // Same thread, but no mailbox carries the trash role — a folder merely NAMED "Trash"
    // must not be treated as one.
    threadWithTrashedDraftResponse([
      { id: 'mb-drafts', name: 'Drafts', role: 'drafts' },
      { id: 'mb-trash', name: 'Trash', role: null },
    ]);
    const { hiddenDraftCount } = await client.getThread('e1');
    assert.equal(hiddenDraftCount, 2);
  });

  it('drops a hidden draft together with its body when bodies are fetched', async () => {
    let callCount = 0;
    stubRequests(client, async () => {
      callCount++;
      if (callCount === 1) {
        return { methodResponses: [['Email/get', { list: [{ threadId: 'thread-1' }] }, 'checkEmail']] };
      }
      return {
        methodResponses: [
          ['Thread/get', { list: [{ id: 'thread-1', emailIds: ['e1', 'e2'] }] }, 'getThread'],
          ['Email/get', { list: [
            {
              id: 'e1', subject: 'Sent message', keywords: { $seen: true },
              textBody: [{ partId: 't1', type: 'text/plain' }],
              bodyValues: { t1: { value: 'the sent text' } },
            },
            {
              id: 'e2', subject: 'Draft reply', keywords: { $draft: true },
              textBody: [{ partId: 't2', type: 'text/plain' }],
              bodyValues: { t2: { value: 'unsent words nobody should read yet' } },
            },
          ] }, 'emails'],
        ],
      };
    });

    const { emails, hiddenDraftCount } = await client.getThread('e1', false, true);

    assert.equal(hiddenDraftCount, 1);
    assert.deepEqual(emails.map((e: any) => e.id), ['e1']);
    assert.ok(
      !JSON.stringify(emails).includes('unsent words nobody should read yet'),
      "a hidden draft's body must not reach the caller",
    );
  });

  it('reports hiddenDraftCount 0 for a thread with no drafts', async () => {
    let callCount = 0;
    stubRequests(client, async () => {
      callCount++;
      if (callCount === 1) {
        return { methodResponses: [['Email/get', { list: [{ threadId: 'thread-1' }] }, 'checkEmail']] };
      }
      return {
        methodResponses: [
          ['Thread/get', { list: [{ id: 'thread-1', emailIds: ['e1'] }] }, 'getThread'],
          ['Email/get', { list: [{ id: 'e1', subject: 'Only message', keywords: { $seen: true } }] }, 'emails'],
        ],
      };
    });
    const { emails, hiddenDraftCount } = await client.getThread('e1');
    assert.equal(emails.length, 1);
    assert.equal(hiddenDraftCount, 0);
  });
});

// ---------- getThread: HTML values a thread read did not fetch (#250) ----------

describe('getThread — missing HTML values (#250)', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  // An empty text/plain alternative beside a text/html part: the thread read fetches
  // textBody values only, so the HTML value is absent.
  const emptyPlainAlt = (id: string, over: any = {}) => ({
    id, subject: `Message ${id}`, keywords: { $seen: true },
    textBody: [{ partId: `t-${id}`, type: 'text/plain', size: 0 }],
    htmlBody: [{ partId: `h-${id}`, type: 'text/html', size: 400 }],
    bodyValues: { [`t-${id}`]: { value: '' } },
    ...over,
  });
  const plain = (id: string) => ({
    id, subject: `Message ${id}`, keywords: { $seen: true },
    textBody: [{ partId: `t-${id}`, type: 'text/plain', size: 5 }],
    htmlBody: [{ partId: `h-${id}`, type: 'text/html', size: 40 }],
    bodyValues: { [`t-${id}`]: { value: 'Plain' } },
  });

  function stubThread(emails: any[], extra?: (request: JmapRequest) => Promise<any>) {
    let callCount = 0;
    return stubRequests(client, async (request) => {
      callCount++;
      if (callCount === 1) {
        return { methodResponses: [['Email/get', { list: [{ threadId: 'thread-1' }] }, 'checkEmail']] };
      }
      if (callCount === 2) {
        return {
          methodResponses: [
            ['Thread/get', { list: [{ id: 'thread-1', emailIds: emails.map((e) => e.id) }] }, 'getThread'],
            ['Email/get', { list: emails }, 'emails'],
          ],
        };
      }
      if (!extra) throw new Error('unexpected request');
      return extra(request);
    });
  }

  it('fetches the missing HTML once, for only the returned non-draft messages that lack it, and merges it in', async () => {
    const draft = emptyPlainAlt('e3', { keywords: { $draft: true } });
    // Answers under whatever call id the request used, as a server does.
    const makeReq = stubThread([emptyPlainAlt('e1'), plain('e2'), draft], async (request) => ({
      methodResponses: [
        ['Email/get', { list: [{ id: 'e1', bodyValues: { 'h-e1': { value: '<p>Hello</p>' } } }] }, request.methodCalls[0][2]],
      ],
    }));

    const { emails } = await client.getThread('e1', true, true, true);

    assert.equal(makeReq.mock.callCount(), 3);
    assert.deepEqual(callArguments(makeReq, 2)[0].using, ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail']);
    const [method, args] = callArguments(makeReq, 2)[0].methodCalls[0];
    assert.equal(method, 'Email/get');
    assert.deepEqual(args.ids, ['e1']);
    assert.deepEqual(args.properties, ['id', 'bodyValues']);
    assert.deepEqual(args.bodyProperties, [...EMAIL_BODY_PROPERTIES]);
    assert.equal(args.fetchHTMLBodyValues, true);
    assert.equal(args.fetchTextBodyValues, false);
    assert.deepEqual(emails[0].bodyValues, { 't-e1': { value: '' }, 'h-e1': { value: '<p>Hello</p>' } });
    assert.equal(emails[2].bodyValues['h-e3'], undefined, 'a draft is never converted, so its HTML is not fetched');
  });

  it('makes no extra request when every message has its body', async () => {
    const makeReq = stubThread([plain('e1')]);
    await client.getThread('e1', false, true, true);
    assert.equal(makeReq.mock.callCount(), 2);
  });

  it('makes no extra request unless the caller asks for it', async () => {
    const makeReq = stubThread([emptyPlainAlt('e1')]);
    const { emails } = await client.getThread('e1', false, true);
    assert.equal(makeReq.mock.callCount(), 2);
    assert.equal(emails[0].bodyValues['h-e1'], undefined);
  });

  it('makes no extra request with drafts included unless the caller asks, or without bodies', async () => {
    for (const [includeBodies, fetchMissingHtml] of [[true, false], [false, true]]) {
      client = makeClient();
      const makeReq = stubThread([emptyPlainAlt('e1')]);
      await client.getThread('e1', true, includeBodies, fetchMissingHtml);
      assert.equal(makeReq.mock.callCount(), 2, `includeBodies ${includeBodies}, fetchMissingHtml ${fetchMissingHtml}`);
    }
  });

  it('makes no extra request without bodies when drafts are hidden', async () => {
    const makeReq = stubThread([emptyPlainAlt('e1')]);
    await client.getThread('e1', false, false, true);
    assert.equal(makeReq.mock.callCount(), 2);
  });

  it('fetches and merges when drafts are hidden too', async () => {
    stubThread([emptyPlainAlt('e1')], async (request) => ({
      methodResponses: [
        ['Email/get', { list: [{ id: 'e1', bodyValues: { 'h-e1': { value: '<p>Hello</p>' } } }] }, request.methodCalls[0][2]],
      ],
    }));
    const { emails } = await client.getThread('e1', false, true, true);
    assert.deepEqual(emails[0].bodyValues['h-e1'], { value: '<p>Hello</p>' });
  });

  it('never overwrites a value the thread read already holds', async () => {
    stubThread([emptyPlainAlt('e1')], async () => ({
      methodResponses: [
        ['Email/get', { list: [{ id: 'e1', bodyValues: { 't-e1': { value: 'other' }, 'h-e1': { value: '<p>Hi</p>' } } }] }, 'missingHtml'],
      ],
    }));
    const { emails } = await client.getThread('e1', false, true, true);
    assert.deepEqual(emails[0].bodyValues, { 't-e1': { value: '' }, 'h-e1': { value: '<p>Hi</p>' } });
  });

  it('skips malformed entries in the extra result without failing the read', async () => {
    stubThread([emptyPlainAlt('e1'), emptyPlainAlt('e2'), emptyPlainAlt('e3')], async () => ({
      methodResponses: [
        null,
        ['Email/get', { list: [
          null,
          { id: 42, bodyValues: { 'h-e1': { value: 'numeric id' } } },
          { id: 'e1', bodyValues: 'not a map' },
          { id: 'e2' },
          { id: 'e3', bodyValues: { 'h-e3': { value: '<p>Three</p>' } } },
        ] }, 'missingHtml'],
      ],
    }));
    const { emails } = await client.getThread('e1', false, true, true);
    assert.deepEqual(emails[0].bodyValues, { 't-e1': { value: '' } });
    assert.deepEqual(emails[1].bodyValues, { 't-e2': { value: '' } });
    assert.deepEqual(emails[2].bodyValues['h-e3'], { value: '<p>Three</p>' });
  });

  it('leaves the value missing when the extra result has no list', async () => {
    stubThread([emptyPlainAlt('e1')], async () => ({
      methodResponses: [['Email/get', { notFound: ['e1'] }, 'missingHtml']],
    }));
    const { emails } = await client.getThread('e1', false, true, true);
    assert.equal(emails[0].bodyValues['h-e1'], undefined);
  });

  it('reads the extra result by call id, so a response without it leaves the value missing', async () => {
    stubThread([emptyPlainAlt('e1')], async () => ({
      methodResponses: [
        ['Email/get', { list: [{ id: 'e1', bodyValues: { 'h-e1': { value: '<p>wrong batch</p>' } } }] }, 'emails'],
        ['Thread/get', { list: [] }, 'getThread'],
      ],
    }));
    const { emails } = await client.getThread('e1', false, true, true);
    assert.equal(emails[0].bodyValues['h-e1'], undefined);
  });

  it('leaves the value missing on an error entry or a failed request, without failing the read', async () => {
    stubThread([emptyPlainAlt('e1')], async () => ({
      methodResponses: [['error', { type: 'serverFail' }, 'missingHtml']],
    }));
    const first = await client.getThread('e1', false, true, true);
    assert.equal(first.emails[0].bodyValues['h-e1'], undefined);

    client = makeClient();
    stubThread([emptyPlainAlt('e1')], async () => { throw new Error('network down'); });
    const second = await client.getThread('e1', false, true, true);
    assert.equal(second.emails[0].bodyValues['h-e1'], undefined);
  });
});
