import { describe, it, beforeEach, mock } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { callArguments } from './testing/mock-calls.js';
import { EMAIL_PROPERTIES_COMPACT, EMAIL_PROPERTIES_VERBOSE, EMAIL_BODY_PROPERTIES } from './jmap-email-properties.js';
import { stubRequests } from './testing/jmap-client-request-helpers.js';
import { DEFAULT_MAILBOXES, makeClient } from './testing/jmap-client-mailbox-helpers.js';

// ---------- list method property checks ----------

describe('list method property checks', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  const standardQueryResponse = {
    methodResponses: [
      ['Email/query', { ids: ['e1'], total: 1 }, 'query'],
      ['Email/get', { list: [{ id: 'e1', subject: 'Test' }] }, 'emails'],
    ],
  };

  // getEmails/searchEmails fetch getMailboxes() separately, so stub it (mocked, not via
  // makeRequest) — makeRequest then only ever sees the Email/query batch as calls[0].
  function mockAndCall(method: string, callFn: () => Promise<any>) {
    mock.method(client, 'getMailboxes', async () => DEFAULT_MAILBOXES);
    const makeReq = stubRequests(client, async () => standardQueryResponse);
    return { makeReq, result: callFn() };
  }

  it('getEmails always requests compact properties (no bodies)', async () => {
    const { makeReq, result } = mockAndCall('getEmails', () => client.getEmails());
    await result;
    const emailGetArgs = callArguments(makeReq)[0].methodCalls[1][1];
    // textBody structure requested (bodyTextSize hint, #59); body content still not.
    assert.ok(emailGetArgs.properties.includes('textBody'), 'should request textBody structure');
    assert.ok(!emailGetArgs.properties.includes('bodyValues'), 'should NOT request bodyValues');
    assert.equal(emailGetArgs.fetchTextBodyValues, undefined);
  });

  it('searchEmails always requests compact properties (no bodies)', async () => {
    const { makeReq, result } = mockAndCall('searchEmails', () => client.searchEmails({ query: 'test' }));
    await result;
    const emailGetArgs = callArguments(makeReq)[0].methodCalls[1][1];
    assert.ok(!emailGetArgs.properties.includes('bodyValues'));
    assert.equal(emailGetArgs.fetchTextBodyValues, undefined);
  });

  it('searchEmails with structured filters still requests compact properties', async () => {
    const { makeReq, result } = mockAndCall('searchEmails', () => client.searchEmails({ query: 'test', from: 'a@b.example' }));
    await result;
    const emailGetArgs = callArguments(makeReq)[0].methodCalls[1][1];
    assert.ok(!emailGetArgs.properties.includes('bodyValues'));
    assert.equal(emailGetArgs.fetchTextBodyValues, undefined);
  });
});

// ---------- JMAP property consistency ----------

describe('JMAP property consistency', () => {
  // The property lists are readonly tuples of string literals, so a name a list does
  // NOT contain is not even an allowed argument to that list's own .includes(). The
  // assertions below are about absence and have to keep working — by failing — on the
  // day someone adds one of these names, so they read the list as plain strings.
  // Widening the list, rather than casting each argument, keeps the argument itself
  // checked as a string and leaves nothing to go stale silently.
  const compactProperties: readonly string[] = EMAIL_PROPERTIES_COMPACT;

  it('verbose properties are a superset of compact properties', () => {
    for (const prop of EMAIL_PROPERTIES_COMPACT) {
      assert.ok(
        EMAIL_PROPERTIES_VERBOSE.includes(prop),
        `verbose properties missing compact property: ${prop}`
      );
    }
  });

  it('verbose includes body-content properties that compact does not', () => {
    assert.ok(EMAIL_PROPERTIES_VERBOSE.includes('htmlBody'));
    assert.ok(EMAIL_PROPERTIES_VERBOSE.includes('bodyValues'));
    assert.ok(EMAIL_PROPERTIES_VERBOSE.includes('attachments'));
    // Body *content* stays verbose-only; compact must never fetch it.
    assert.ok(!compactProperties.includes('htmlBody'));
    assert.ok(!compactProperties.includes('bodyValues'));
    assert.ok(!compactProperties.includes('attachments'));
  });

  it('verbose fetches both draft provenance headers; compact fetches neither', () => {
    // Get-path reads must surface which message a forward names (forwardedMessageId)
    // and which stored copy send_draft will mark (sourceEmailId); list items show
    // forward-ness via isForwarded instead.
    assert.ok(EMAIL_PROPERTIES_VERBOSE.includes('header:X-Forwarded-Message-Id:asMessageIds'));
    assert.ok(EMAIL_PROPERTIES_VERBOSE.includes('header:X-Fastmail-MCP-Source-Id:asText'));
    assert.ok(!compactProperties.includes('header:X-Forwarded-Message-Id:asMessageIds'));
    assert.ok(!compactProperties.includes('header:X-Fastmail-MCP-Source-Id:asText'));
  });

  it('compact includes textBody structure (part sizes) for the bodyTextSize hint (#59)', () => {
    // textBody is a compact property: it fetches the part *structure* (partId/type/size),
    // not content, so the response stays "no bodies" while exposing the text part size.
    assert.ok(EMAIL_PROPERTIES_COMPACT.includes('textBody'));
    assert.ok(EMAIL_PROPERTIES_VERBOSE.includes('textBody'));
  });

  it('compact fetches sentAt, defined once across both lists (#84)', () => {
    assert.ok(EMAIL_PROPERTIES_COMPACT.includes('sentAt'));
    assert.equal(EMAIL_PROPERTIES_VERBOSE.filter((p) => p === 'sentAt').length, 1);
  });

  it('compact fetches List-Unsubscribe both raw and as URLs (#293)', () => {
    assert.ok(EMAIL_PROPERTIES_COMPACT.includes('header:List-Unsubscribe'));
    assert.ok(EMAIL_PROPERTIES_COMPACT.includes('header:List-Unsubscribe:asURLs'));
  });

  it('body properties include required fields', () => {
    assert.ok(EMAIL_BODY_PROPERTIES.includes('partId'));
    assert.ok(EMAIL_BODY_PROPERTIES.includes('blobId'));
    assert.ok(EMAIL_BODY_PROPERTIES.includes('type'));
    assert.ok(EMAIL_BODY_PROPERTIES.includes('size'));
    assert.ok(EMAIL_BODY_PROPERTIES.includes('name'));
  });
});
