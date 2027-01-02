import { describe, it, beforeEach, mock } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { InvalidInputError } from './coerce.js';
import { callArguments } from './testing/mock-calls.js';
import { ACCOUNT_ID, stubMakeRequest, stubRequests } from './testing/jmap-client-request-helpers.js';
import { DRAFTS_MAILBOX } from './testing/jmap-client-mailbox-helpers.js';
import { IDENTITY, makeClient } from './testing/jmap-client-draft-helpers.js';

// ---------- tests ----------

// Every throwing set-error site routes through throwSingleSetError, so the same JMAP
// reason means the same MCP error code wherever it surfaces. The behavioural cases below
// pin the draft-lifecycle create path; the source check pins the other two notCreated
// throws, which need a whole draft lifecycle to reach and would otherwise be guarded by
// nothing.
describe('draft-lifecycle set errors are classified, not just described', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  function stubCreateFailure(setError: { type: string; description?: string }) {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/set', { notCreated: { draft: setError } }, 'createDraft'],
      ],
    });
  }

  it('reports a rejected property on create as the caller\'s to fix', async () => {
    stubCreateFailure({ type: 'invalidProperties', description: 'to' });

    await assert.rejects(
      () => client.createDraft({ subject: 'Hello' }),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.equal(err.message, 'Failed to create draft: invalidProperties - to');
        return true;
      },
    );
  });

  it('keeps a create refused on quota a server-side failure', async () => {
    stubCreateFailure({ type: 'overQuota' });

    await assert.rejects(
      () => client.createDraft({ subject: 'Hello' }),
      (err: Error) => {
        assert.ok(!(err instanceof InvalidInputError));
        assert.equal(err.message, 'Failed to create draft: overQuota');
        return true;
      },
    );
  });

  it('builds no set-error message outside the classifier', async () => {
    const { readFileSync, readdirSync } = await import('fs');
    const modules = readdirSync(new URL('.', import.meta.url))
      .filter((file) => /^jmap-.*\.ts$/.test(file) && !file.endsWith('.test.ts'));
    assert.ok(modules.includes('jmap-set-errors.ts'), 'the scan does not reach the module that formats set errors');

    // describeSetError formats the reason; throwSingleSetError formats AND classifies it.
    // A throw that reaches for the formatter directly has skipped the classification, so
    // it always surfaces as InternalError regardless of what the server actually said.
    const unclassified = modules.flatMap((file) => readFileSync(new URL(`./${file}`, import.meta.url), 'utf-8')
      .split('\n')
      .map((line, i) => ({ line, lineNo: i + 1 }))
      .filter(({ line }) => /throw new Error\(.*describeSetError\(/.test(line))
      .map(({ line, lineNo }) => `${file}:${lineNo}: ${line.trim()}`));

    assert.deepEqual(
      unclassified,
      [],
      'these throws format a set error without classifying it; route them through throwSingleSetError',
    );
  });
});

describe('createDraft', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('returns email ID on success', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'email-42' } } }, 'createDraft'],
      ],
    });

    const id = await client.createDraft({ subject: 'Hello' });
    assert.equal(id, 'email-42');
  });

  it('sends correct JMAP request structure', async () => {
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'email-1' } } }, 'createDraft'],
      ],
    }));

    await client.createDraft({ subject: 'Test', textBody: 'body' });

    assert.equal(makeReq.mock.calls.length, 1);
    const request = callArguments(makeReq)[0];

    assert.deepEqual(request.using, [
      'urn:ietf:params:jmap:core',
      'urn:ietf:params:jmap:mail',
    ]);

    assert.equal(request.methodCalls[0][0], 'Email/set');

    assert.equal(request.methodCalls[0][1].accountId, ACCOUNT_ID);

    const emailObj = request.methodCalls[0][1].create.draft;
    assert.equal(emailObj.subject, 'Test');
    assert.deepEqual(emailObj.from, [{ name: 'Test User', email: 'me@example.com' }]);
    assert.deepEqual(emailObj.keywords, { $draft: true });
    assert.equal(emailObj.mailboxIds[DRAFTS_MAILBOX.id], true);
  });

  it('throws on JMAP method-level error', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['error', { type: 'unknownMethod', description: 'bad call' }, 'createDraft'],
      ],
    });

    await assert.rejects(
      () => client.createDraft({ subject: 'X' }),
      (err: Error) => {
        assert.match(err.message, /unknownMethod/);
        assert.match(err.message, /bad call/);
        return true;
      },
    );
  });

  it('throws with server-provided error details from notCreated', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        [
          'Email/set',
          {
            notCreated: {
              draft: { type: 'invalidProperties', description: 'subject too long' },
            },
          },
          'createDraft',
        ],
      ],
    });

    await assert.rejects(
      () => client.createDraft({ subject: 'X' }),
      (err: Error) => {
        assert.match(err.message, /invalidProperties/);
        assert.match(err.message, /subject too long/);
        // the rejected property came from this call, so the caller can fix it by
        // re-forming the request → InvalidInputError → InvalidParams
        assert.equal(err.name, 'InvalidInputError');
        return true;
      },
    );
  });

  it('throws when created.draft.id is missing', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/set', { created: { draft: {} } }, 'createDraft'],
      ],
    });

    await assert.rejects(
      () => client.createDraft({ subject: 'X' }),
      (err: Error) => {
        assert.match(err.message, /no email ID/);
        // operational post-condition (not caller-fixable) stays a plain Error → InternalError;
        // pins the #41 classification boundary against over-migration.
        assert.equal(err.name, 'Error');
        return true;
      },
    );
  });

  it('throws when no meaningful fields are provided', async () => {
    await assert.rejects(
      () => client.createDraft({}),
      (err: Error) => {
        assert.match(err.message, /at least one/i);
        return true;
      },
    );
  });

  it('uses custom from address when provided', async () => {
    const altIdentity = { id: 'id-2', name: 'Alias User', email: 'alias@example.com', mayDelete: true };
    mock.method(client, 'getIdentities', async () => [IDENTITY, altIdentity]);

    const makeReq = stubRequests(client, async () => ({
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'email-7' } } }, 'createDraft'],
      ],
    }));

    await client.createDraft({ subject: 'Hi', from: 'alias@example.com' });

    const emailObj = callArguments(makeReq)[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.from, [{ name: 'Alias User', email: 'alias@example.com' }]);
  });

  it('throws when from address is not a verified identity', async () => {
    await assert.rejects(
      () => client.createDraft({ subject: 'Hi', from: 'nobody@example.com' }),
      (err: Error) => {
        assert.match(err.message, /not verified/i);
        return true;
      },
    );
  });

  it('matches wildcard identity for from address', async () => {
    const wildcardIdentity = { id: 'id-wild', name: 'Wild User', email: '*@example.com', mayDelete: true };
    mock.method(client, 'getIdentities', async () => [wildcardIdentity]);

    const makeReq = stubRequests(client, async () => ({
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'email-wild' } } }, 'createDraft'],
      ],
    }));

    await client.createDraft({ subject: 'Hi', from: 'work@example.com' });

    const emailObj = callArguments(makeReq)[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.from, [{ name: 'Wild User', email: 'work@example.com' }]);
  });

  it('rejects bare @ address against wildcard identity', async () => {
    const wildcardIdentity = { id: 'id-wild', email: '*@example.com', mayDelete: true };
    mock.method(client, 'getIdentities', async () => [wildcardIdentity]);

    await assert.rejects(
      () => client.createDraft({ subject: 'Hi', from: '@example.com' }),
      (err: Error) => {
        assert.match(err.message, /not verified/i);
        return true;
      },
    );
  });

  it('rejects from address that does not match wildcard domain', async () => {
    const wildcardIdentity = { id: 'id-wild', email: '*@example.com', mayDelete: true };
    mock.method(client, 'getIdentities', async () => [wildcardIdentity]);

    await assert.rejects(
      () => client.createDraft({ subject: 'Hi', from: 'work@other.com' }),
      (err: Error) => {
        assert.match(err.message, /not verified/i);
        return true;
      },
    );
  });

  // The injected string ends in the wildcard domain, so a suffix match alone would accept it.
  it('rejects a composite from address against a wildcard identity', async () => {
    const wildcardIdentity = { id: 'id-wild', email: '*@example.com', mayDelete: true };
    mock.method(client, 'getIdentities', async () => [wildcardIdentity]);

    await assert.rejects(
      () => client.createDraft({ subject: 'Hi', from: 'attacker@evil.com,me@example.com' }),
      (err: Error) => {
        assert.match(err.message, /not verified/i);
        return true;
      },
    );
  });

  it('rejects a from address with CR/LF against a wildcard identity', async () => {
    const wildcardIdentity = { id: 'id-wild', email: '*@example.com', mayDelete: true };
    mock.method(client, 'getIdentities', async () => [wildcardIdentity]);

    await assert.rejects(
      () => client.createDraft({ subject: 'Hi', from: 'a@example.com\r\nBCC:x@example.com' }),
      (err: Error) => {
        assert.match(err.message, /not verified/i);
        return true;
      },
    );
  });

  it('saves into the provided mailbox, resolved against the mailbox list', async () => {
    mock.method(client, 'getMailboxes', async () => [
      DRAFTS_MAILBOX,
      { id: 'mb-custom', name: 'Project X', role: null },
    ]);

    const makeReq = stubRequests(client, async () => ({
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'email-9' } } }, 'createDraft'],
      ],
    }));

    await client.createDraft({ subject: 'Custom', mailbox: 'Project X' });

    const emailObj = callArguments(makeReq)[0].methodCalls[0][1].create.draft;
    assert.equal(emailObj.mailboxIds['mb-custom'], true);
  });

  it('throws InvalidInputError when the provided mailbox is unknown', async () => {
    mock.method(client, 'getMailboxes', async () => [DRAFTS_MAILBOX]);
    stubMakeRequest(client, {
      methodResponses: [['Email/set', { created: { draft: { id: 'x' } } }, 'createDraft']],
    });

    await assert.rejects(
      () => client.createDraft({ subject: 'Custom', mailbox: 'nope' }),
      (err: Error) => {
        assert.equal(err.name, 'InvalidInputError');
        assert.match(err.message, /not found/);
        return true;
      },
    );
  });

  // The default save target is resolved by EXACT role, the same question send_draft asks
  // before it will transmit. A substring name match would file the draft into a custom
  // folder and report success, and the send would then refuse it with no move that repairs
  // it — a create surface producing a record the send gate can never accept.
  it('refuses to default-save when no mailbox carries the drafts role, even beside a "Draft notes" folder', async () => {
    mock.method(client, 'getMailboxes', async () => [
      { id: 'mb-notes', name: 'Draft notes', role: null },
    ]);
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [['Email/set', { created: { draft: { id: 'x' } } }, 'createDraft']],
    }));

    await assert.rejects(() => client.createDraft({ subject: 'X' }), /drafts.*role/i);
    // Refused before the write: no draft is left behind in the wrong folder.
    assert.equal(makeReq.mock.calls.length, 0);
  });

  // Exact but case-INSENSITIVE, so a server spelling the role differently still resolves
  // by role rather than falling to a name match.
  it('resolves the drafts role whatever case the server spells it in', async () => {
    mock.method(client, 'getMailboxes', async () => [
      { id: 'mb-d', name: 'Entwürfe', role: 'Drafts' },
    ]);
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [['Email/set', { created: { draft: { id: 'x' } } }, 'createDraft']],
    }));

    await client.createDraft({ subject: 'X' });
    assert.equal(callArguments(makeReq)[0].methodCalls[0][1].create.draft.mailboxIds['mb-d'], true);
  });

  it('derives a text/plain fallback for an html-only draft', async () => {
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [
        ['Email/set', { created: { draft: { id: 'email-10' } } }, 'createDraft'],
      ],
    }));

    await client.createDraft({ subject: 'Rich', htmlBody: '<p>Hello</p>' });

    const emailObj = callArguments(makeReq)[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.htmlBody, [{ partId: 'html', type: 'text/html' }]);
    assert.deepEqual(emailObj.textBody, [{ partId: 'text', type: 'text/plain' }]);
    assert.equal(emailObj.bodyValues.html.value, '<p>Hello</p>');
    assert.match(emailObj.bodyValues.text.value, /Hello/);
  });
});
