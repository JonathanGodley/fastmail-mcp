import { describe, it, beforeEach, mock } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import type { JmapRequest } from './jmap-protocol.js';
import { composeDraftEmail } from './draft-email-handler.js';
import { InvalidInputError } from './coerce.js';
import { callArguments } from './testing/mock-calls.js';
import { stubMakeRequest, stubRequests } from './testing/jmap-client-request-helpers.js';
import { DRAFTS_MAILBOX, SENT_MAILBOX } from './testing/jmap-client-mailbox-helpers.js';
import { EXISTING_DRAFT, makeClient, SENDABLE_DRAFT } from './testing/jmap-client-draft-helpers.js';

// ---------- wildcard identity ----------

const WILDCARD_IDENTITY = { id: 'id-wild', name: 'Alex Example', email: '*@example.com', mayDelete: true };

// A wildcard identity's `email` is a pattern, not an address, so it must never become the
// value of a `from` header (#160). The refusal is on the WRITE: it fires only on the arm that
// would put the identity's own `email` into the message, and never on an arm that writes a
// concrete address.
describe('createDraft wildcard identity', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    mock.method(client, 'getIdentities', async () => [WILDCARD_IDENTITY]);
  });

  it('refuses to write the wildcard pattern when the caller passes no from (#160)', async () => {
    stubMakeRequest(client, {
      methodResponses: [['Email/set', { created: { draft: { id: 'email-wild' } } }, 'createDraft']],
    });

    await assert.rejects(
      () => client.createDraft({ subject: 'Hi' }),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /\*@example\.com/);
        assert.match(err.message, /from/);
        return true;
      },
    );
  });

  // The PASSED value, which the #160 guard above does not reach: it fires only when `from`
  // is omitted. A caller who passes the pattern itself gets past it, and then past the
  // identity match too — matchesIdentity opens with a plain equality test, so
  // `*@example.com` matches the `*@example.com` identity it came from and reads as verified.
  // Without this refusal the pattern lands in the stored draft's From header, with nothing
  // said until send_draft refuses it.
  for (const passed of ['*@example.com', 'Ops <*@example.com>']) {
    it(`refuses the wildcard pattern passed as from: ${passed}`, async () => {
      const makeReq = stubRequests(client, async () => ({
        methodResponses: [['Email/set', { created: { draft: { id: 'email-wild' } } }, 'createDraft']],
      }));

      await assert.rejects(
        () => client.createDraft({ subject: 'Hi', from: passed }),
        (err: Error) => {
          assert.ok(err instanceof InvalidInputError);
          assert.match(err.message, /\*@example\.com/);
          assert.match(err.message, /from/);
          // Says what is wrong AND what to do instead, and says it as its own sentence
          // rather than borrowing the omitted-from refusal, which tells the caller to pass
          // a from they have just passed.
          assert.match(err.message, /is a wildcard identity's pattern, not an address/);
          assert.match(err.message, /concrete address in that domain; the wildcard identity still verifies it/);
          // The ADDRESS half is quoted, never the display name: the name is not the half
          // that has to change, and quoting it back would blur which one does.
          assert.equal(err.message.includes('Ops'), false);
          return true;
        },
      );

      // Refused before the identity match, so nothing was requested at all.
      assert.equal(makeReq.mock.calls.length, 0);
    });
  }

  // The same refusal, reached the way the `draft_email` tool reaches it: through
  // composeDraftEmail, with a real client injected (#160, #161). Nothing in the compose
  // handler looks at this value — it hands `from` to createDraft raw, and the signing
  // identity it resolves separately is found by matchesIdentity's equality arm, so a
  // wildcard pattern matches the very identity it came from and the compose path sees a
  // perfectly ordinary sender. createDraft's guard is the only thing between the pattern and
  // the stored From header, so what this pins is that the refusal still reaches the CALLER
  // rather than being absorbed into one of the receipt's notes.
  for (const passed of ['*@example.com', 'Ops <*@example.com>']) {
    it(`surfaces the refusal through composeDraftEmail: ${passed}`, async () => {
      // Answers a read-back as well as the create, so that a compose which got past the
      // guard would RESOLVE rather than trip over an unstubbed method — the missing
      // rejection is then the only thing this test can fail on.
      const makeReq = stubRequests(client, async (request: JmapRequest) => (
        request.methodCalls[0][0] === 'Email/get'
          ? { methodResponses: [['Email/get', { list: [{ id: 'email-wild' }] }, 'getEmail']] }
          : { methodResponses: [['Email/set', { created: { draft: { id: 'email-wild' } } }, 'createDraft']] }
      ));

      await assert.rejects(
        () => composeDraftEmail(
          { mode: 'new', from: passed, subject: 'Hi', textBody: 'Body' },
          client,
          undefined,
          false,
        ),
        (err: Error) => {
          assert.ok(err instanceof InvalidInputError);
          assert.match(err.message, /is a wildcard identity's pattern, not an address/);
          return true;
        },
      );

      // Refused before the identity match, so nothing was requested at all.
      assert.equal(makeReq.mock.calls.length, 0);
    });
  }

  it('still composes on an explicit concrete from that matches the wildcard (#160)', async () => {
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [['Email/set', { created: { draft: { id: 'email-wild' } } }, 'createDraft']],
    }));

    await client.createDraft({ subject: 'Hi', from: 'work@example.com' });

    const emailObj = callArguments(makeReq)[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.from, [{ name: 'Alex Example', email: 'work@example.com' }]);
  });

  // The refusal is on the ADDRESS half and nothing else. A display name that happens to look
  // like a pattern is still just a display name — #161 never validates the name half, because
  // nothing on the platform reads it — so this composes, with the asterisks written through.
  it('accepts a pattern-shaped display NAME in front of a concrete address', async () => {
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [['Email/set', { created: { draft: { id: 'email-wild' } } }, 'createDraft']],
    }));

    await client.createDraft({ subject: 'Hi', from: '"*@example.com" <ops@example.com>' });

    const emailObj = callArguments(makeReq)[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.from, [{ name: '*@example.com', email: 'ops@example.com' }]);
  });

  // The named spelling of the same concrete address: the refusal above must be about the
  // ADDRESS half being a pattern, not about the angle-addr form (#161).
  it('still composes on a named concrete from under a wildcard identity', async () => {
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [['Email/set', { created: { draft: { id: 'email-wild' } } }, 'createDraft']],
    }));

    await client.createDraft({ subject: 'Hi', from: 'Ops <ops@example.com>' });

    const emailObj = callArguments(makeReq)[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.from, [{ name: 'Ops', email: 'ops@example.com' }]);
  });
});

describe('sendDraft wildcard identity', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    mock.method(client, 'getIdentities', async () => [WILDCARD_IDENTITY]);
    mock.method(client, 'getMailboxes', async () => [DRAFTS_MAILBOX, SENT_MAILBOX]);
  });

  // A draft whose STORED from is itself the pattern. `matchesIdentity` opens with a plain
  // equality test, so `*@example.com` matches the wildcard identity `*@example.com` and sails
  // through the "does not match any sending identity" refusal below — the pattern would reach
  // the wire. This is the heal path for a draft written before the write guards existed (#160).
  it('refuses to transmit a draft whose stored from is a wildcard pattern (#160)', async () => {
    const patternDraft = { ...SENDABLE_DRAFT, from: [{ email: '*@example.com' }] };
    const makeReq = stubRequests(client, async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [patternDraft] }, 'getEmail']] };
      }
      return { methodResponses: [['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitDraft']] };
    });

    await assert.rejects(
      () => client.sendDraft('draft-1'),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /\*@example\.com/);
        assert.match(err.message, /from/);
        return true;
      },
    );

    // Nothing was submitted: the only request made was the draft read.
    assert.equal(makeReq.mock.calls.length, 1);
    assert.equal(callArguments(makeReq)[0].methodCalls[0][0], 'Email/get');
  });

  // Also the #160 pin for this site: a concrete stored address still sends normally with a
  // wildcard identity present — the refusal is on the stored value, not on the identity.
  it('matches wildcard identity when draft has concrete from address', async () => {
    const wildcardDraft = { ...SENDABLE_DRAFT, from: [{ email: 'work@example.com' }] };
    const makeReq = stubRequests(client, async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [wildcardDraft] }, 'getEmail']] };
      }
      return { methodResponses: [['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitDraft']] };
    });

    const { submissionId } = await client.sendDraft('draft-1');
    assert.equal(submissionId, 'sub-1');

    const submitCall = callArguments(makeReq, 1)[0];
    assert.equal(submitCall.methodCalls[0][1].create.submission.identityId, WILDCARD_IDENTITY.id);
    assert.deepEqual(submitCall.methodCalls[0][1].create.submission.envelope.mailFrom, { email: 'work@example.com' });
  });
});

describe('updateDraft wildcard identity', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    mock.method(client, 'getIdentities', async () => [WILDCARD_IDENTITY]);
  });

  it('uses concrete from address when updating with wildcard identity', async () => {
    const existingWild = { ...EXISTING_DRAFT, from: [{ email: 'old@example.com' }] };
    const makeReq = stubRequests(client, async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [existingWild] }, 'getEmail']] };
      }
      return { methodResponses: [['Email/set', { created: { draft: { id: 'draft-2' } }, destroyed: ['draft-1'] }, 'updateDraft']] };
    });

    await client.updateDraft('draft-1', { from: 'new@example.com' });

    const emailObj = callArguments(makeReq, 1)[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.from, [{ name: 'Alex Example', email: 'new@example.com' }]);
  });

  it('preserves concrete from when updating without changing from', async () => {
    const existingWild = { ...EXISTING_DRAFT, from: [{ email: 'work@example.com' }] };
    const makeReq = stubRequests(client, async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [existingWild] }, 'getEmail']] };
      }
      return { methodResponses: [['Email/set', { created: { draft: { id: 'draft-2' } }, destroyed: ['draft-1'] }, 'updateDraft']] };
    });

    await client.updateDraft('draft-1', { subject: 'Changed subject only' });

    const emailObj = callArguments(makeReq, 1)[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.from, [{ name: 'Alex Example', email: 'work@example.com' }]);
  });

  // The passed value, as on createDraft: the arm below fires only when the edit passes no
  // `from`, so without this refusal a caller passing the pattern gets past it and past the
  // identity match, and the recreated draft stores the pattern in its From header.
  for (const passed of ['*@example.com', 'Ops <*@example.com>']) {
    it(`refuses the wildcard pattern passed as from on an edit: ${passed}`, async () => {
      const existingWild = { ...EXISTING_DRAFT, from: [{ email: 'work@example.com' }] };
      const makeReq = stubRequests(client, async (req: any) => {
        if (req.methodCalls[0][0] === 'Email/get') {
          return { methodResponses: [['Email/get', { list: [existingWild] }, 'getEmail']] };
        }
        return { methodResponses: [['Email/set', { created: { draft: { id: 'draft-2' } }, destroyed: ['draft-1'] }, 'updateDraft']] };
      });

      await assert.rejects(
        () => client.updateDraft('draft-1', { from: passed }),
        (err: Error) => {
          assert.ok(err instanceof InvalidInputError);
          assert.match(err.message, /\*@example\.com/);
          assert.match(err.message, /from/);
          // The same sentence createDraft raises, so the two read as one rule — and not the
          // omitted-from one, which would tell this caller to pass a from they just passed.
          assert.match(err.message, /is a wildcard identity's pattern, not an address/);
          assert.match(err.message, /concrete address in that domain; the wildcard identity still verifies it/);
          assert.equal(err.message.includes('Ops'), false);
          return true;
        },
      );

      // The draft was read, and nothing was written: no Email/set went out, so the stored
      // draft still carries the concrete address it had.
      const methods = makeReq.mock.calls.map((c: any) => c.arguments[0].methodCalls[0][0]);
      assert.deepEqual(methods, ['Email/get']);
    });
  }

  it('still accepts a named concrete from on an edit under a wildcard identity', async () => {
    const existingWild = { ...EXISTING_DRAFT, from: [{ email: 'old@example.com' }] };
    const makeReq = stubRequests(client, async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [existingWild] }, 'getEmail']] };
      }
      return { methodResponses: [['Email/set', { created: { draft: { id: 'draft-2' } }, destroyed: ['draft-1'] }, 'updateDraft']] };
    });

    await client.updateDraft('draft-1', { from: 'Ops <ops@example.com>' });

    const emailObj = callArguments(makeReq, 1)[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.from, [{ name: 'Ops', email: 'ops@example.com' }]);
  });

  // The one updateDraft arm that would write the identity's own email: no `from` in the
  // edit, and no `from` stored on the draft either (#160).
  it('refuses to write the wildcard pattern when neither the edit nor the draft carries a from (#160)', async () => {
    const fromlessDraft = { ...EXISTING_DRAFT, from: undefined };
    stubRequests(client, async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [fromlessDraft] }, 'getEmail']] };
      }
      return { methodResponses: [['Email/set', { created: { draft: { id: 'draft-2' } }, destroyed: ['draft-1'] }, 'updateDraft']] };
    });

    await assert.rejects(
      () => client.updateDraft('draft-1', { subject: 'Changed subject only' }),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /\*@example\.com/);
        assert.match(err.message, /from/);
        return true;
      },
    );
  });

  // The fix the refusal above names: an explicit concrete `from` supplies the address the
  // draft lacks, so the same edit goes through (#160).
  it('edits a from-less draft when the caller supplies a concrete from (#160)', async () => {
    const fromlessDraft = { ...EXISTING_DRAFT, from: undefined };
    const makeReq = stubRequests(client, async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [fromlessDraft] }, 'getEmail']] };
      }
      return { methodResponses: [['Email/set', { created: { draft: { id: 'draft-2' } }, destroyed: ['draft-1'] }, 'updateDraft']] };
    });

    await client.updateDraft('draft-1', { from: 'work@example.com' });

    const emailObj = callArguments(makeReq, 1)[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.from, [{ name: 'Alex Example', email: 'work@example.com' }]);
  });

  // The sharpest case the refusal must NOT touch: the stored address matches no verified
  // identity at all, so selectedIdentity has fallen back to the wildcard default — and the
  // address written is still the draft's own concrete one. Refusing here would make a draft
  // composed under a wildcard identity permanently uneditable (#160).
  it('edits a draft whose stored from matches no identity, with only a wildcard identity present (#160)', async () => {
    const foreignFrom = { ...EXISTING_DRAFT, from: [{ email: 'someone@other.test' }] };
    const makeReq = stubRequests(client, async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [foreignFrom] }, 'getEmail']] };
      }
      return { methodResponses: [['Email/set', { created: { draft: { id: 'draft-2' } }, destroyed: ['draft-1'] }, 'updateDraft']] };
    });

    await client.updateDraft('draft-1', { subject: 'Changed subject only' });

    const emailObj = callArguments(makeReq, 1)[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.from, [{ name: null, email: 'someone@other.test' }]);
  });

  // Both fixtures above are nameless drafts, so they pass under either name precedence and
  // don't pin #152 for the wildcard-identity path specifically. This one does.
  it('keeps the draft\'s own name over a wildcard identity on a metadata-only edit (#152)', async () => {
    const namedWild = { ...EXISTING_DRAFT, from: [{ name: 'Work Sender', email: 'work@example.com' }] };
    const makeReq = stubRequests(client, async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [namedWild] }, 'getEmail']] };
      }
      return { methodResponses: [['Email/set', { created: { draft: { id: 'draft-2' } }, destroyed: ['draft-1'] }, 'updateDraft']] };
    });

    await client.updateDraft('draft-1', { subject: 'Changed subject only' });

    const emailObj = callArguments(makeReq, 1)[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.from, [{ name: 'Work Sender', email: 'work@example.com' }]);
  });
});

describe('an exact-address identity beats a wildcard listed before it', () => {
  const EXACT = { id: 'id-ops', name: 'Ops Desk', email: 'ops@example.com', mayDelete: true };
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    mock.method(client, 'getIdentities', async () => [WILDCARD_IDENTITY, EXACT]);
    mock.method(client, 'getMailboxes', async () => [DRAFTS_MAILBOX, SENT_MAILBOX]);
  });

  it('createDraft refuses rather than writing a from with no address when no identity has one', async () => {
    mock.method(client, 'getIdentities', async () => [{ id: 'id-x', name: 'No Address', mayDelete: false }]);
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [['Email/set', { created: { draft: { id: 'email-x' } } }, 'createDraft']],
    }));
    await assert.rejects(() => client.createDraft({ subject: 'Hi' }), /No sending identities found/);
    assert.equal(makeReq.mock.calls.length, 0);
  });

  it('updateDraft refuses when no identity has an address, even for a draft that has a from', async () => {
    mock.method(client, 'getIdentities', async () => [{ id: 'id-x', name: 'No Address', mayDelete: false }]);
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [['Email/get', { list: [{ ...EXISTING_DRAFT, from: [{ email: 'ops@example.com' }] }] }, 'getEmail']],
    }));
    await assert.rejects(() => client.updateDraft('draft-1', { subject: 'Changed' }), /No sending identities found/);
    assert.equal(makeReq.mock.calls.length, 1);
  });

  it('createDraft writes the exact identity\'s name', async () => {
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [['Email/set', { created: { draft: { id: 'email-x' } } }, 'createDraft']],
    }));
    await client.createDraft({ subject: 'Hi', from: 'ops@example.com' });
    const emailObj = callArguments(makeReq)[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.from, [{ name: 'Ops Desk', email: 'ops@example.com' }]);
  });

  for (const updates of [{ subject: 'Changed' }, { from: 'ops@example.com' }]) {
    it(`updateDraft writes the exact identity's name: ${Object.keys(updates)[0]}`, async () => {
      const existing = { ...EXISTING_DRAFT, from: [{ email: 'ops@example.com' }] };
      const makeReq = stubRequests(client, async (req: any) => {
        if (req.methodCalls[0][0] === 'Email/get') {
          return { methodResponses: [['Email/get', { list: [existing] }, 'getEmail']] };
        }
        return { methodResponses: [['Email/set', { created: { draft: { id: 'draft-2' } }, destroyed: ['draft-1'] }, 'updateDraft']] };
      });
      await client.updateDraft('draft-1', updates);
      const emailObj = callArguments(makeReq, 1)[0].methodCalls[0][1].create.draft;
      assert.deepEqual(emailObj.from, [{ name: 'Ops Desk', email: 'ops@example.com' }]);
    });
  }

  it('sendDraft submits under the exact identity', async () => {
    const draft = { ...SENDABLE_DRAFT, from: [{ email: 'ops@example.com' }] };
    const makeReq = stubRequests(client, async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [draft] }, 'getEmail']] };
      }
      return { methodResponses: [['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitDraft']] };
    });
    await client.sendDraft('draft-1');
    const submitCall = callArguments(makeReq, 1)[0];
    assert.equal(submitCall.methodCalls[0][1].create.submission.identityId, EXACT.id);
  });
});
