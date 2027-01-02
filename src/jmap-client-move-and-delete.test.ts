import { describe, it, beforeEach } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { InvalidInputError } from './coerce.js';
import { callArguments } from './testing/mock-calls.js';
import { stubMakeRequest, stubRequests } from './testing/jmap-client-request-helpers.js';
import { DRAFTS_MAILBOX, INBOX_MAILBOX, makeClient, stubMailboxes } from './testing/jmap-client-mailbox-helpers.js';

// ---------- moveEmail ----------

describe('moveEmail', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    // moveEmail resolves the destination against getMailboxes(); stub it so 'mb-archive'
    // resolves and makeRequest only sees the Email/set.
    stubMailboxes(client);
  });

  it('sets mailboxIds whole-value in a single request, and writes no keywords', async () => {
    // The membership is REPLACED rather than read and patched id-by-id, which is what the
    // tool promises and what keeps a mailbox added between a read and a write from
    // surviving the move. And a move is a filing change only: writing a keyword here would
    // silently change a message's read or flagged state.
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [['Email/set', { updated: { 'e1': null } }, 'moveEmail']],
    }));

    await client.moveEmail('e1', 'mb-archive');

    assert.equal(makeReq.mock.callCount(), 1, 'no pre-read round trip');
    const methodCalls = callArguments(makeReq, 0)[0].methodCalls;
    assert.equal(methodCalls.length, 1);
    assert.equal(methodCalls[0][0], 'Email/set');
    const update = methodCalls[0][1].update.e1;
    assert.deepEqual(update, { mailboxIds: { 'mb-archive': true } });
    assert.deepEqual(Object.keys(update), ['mailboxIds']);
  });

  function stubMoveFailure(setError: { type: string; description?: string }) {
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/set', { notUpdated: { 'e1': setError } }, 'moveEmail'],
      ],
    });
  }

  it('throws InvalidInputError with the JMAP reason when the id is notFound (#22 + #41)', async () => {
    stubMoveFailure({ type: 'notFound' });

    await assert.rejects(
      () => client.moveEmail('e1', 'mb-archive'),
      (err: Error) => {
        // #22: the server's reason is surfaced (not a bare "Failed to move email.")
        assert.match(err.message, /Failed to move email: notFound/);
        // type-only SetError → no dangling " - " from describeSetError
        assert.doesNotMatch(err.message, / - /);
        // #41: notFound is a caller-fixable bad id → InvalidInputError → InvalidParams
        assert.equal(err.name, 'InvalidInputError');
        return true;
      },
    );
  });

  it('surfaces type AND description, and stays a plain Error for an operational failure (#22 + #41)', async () => {
    stubMoveFailure({ type: 'forbidden', description: 'mailbox is read-only' });

    await assert.rejects(
      () => client.moveEmail('e1', 'mb-archive'),
      (err: Error) => {
        assert.match(err.message, /Failed to move email: forbidden - mailbox is read-only/);
        // a server refusal is not caller-fixable by re-forming args → plain Error → InternalError
        assert.equal(err.name, 'Error');
        return true;
      },
    );
  });

  // Both halves of the JMAP set-error split are pinned by type. Asserting only the
  // caller-fixable half would let a later blanket widening — every type becoming
  // InvalidInputError — pass unnoticed, which would tell callers to re-form arguments
  // in the face of failures no argument can clear.
  const CALLER_FIXABLE_TYPES = [
    'notFound',
    'invalidProperties',
    'invalidArguments',
    'invalidPatch',
    'tooLarge',
    'singleton',
    'mailboxHasEmail',
    'mailboxHasChild',
  ];

  for (const type of CALLER_FIXABLE_TYPES) {
    it(`classes a ${type} set error as caller-fixable input`, async () => {
      stubMoveFailure({ type });

      await assert.rejects(
        () => client.moveEmail('e1', 'mb-archive'),
        (err: Error) => {
          assert.ok(err instanceof InvalidInputError, `${type} should map to InvalidParams`);
          // the message is the shared "Failed to <action>: <type>" format either way
          assert.equal(err.message, `Failed to move email: ${type}`);
          return true;
        },
      );
    });
  }

  const SERVER_SIDE_TYPES = [
    'forbidden',
    'overQuota',
    'rateLimit',
    'serverFail',
    'serverPartialFail',
    'stateMismatch',
    'accountReadOnly',
    'cannotCalculateChanges',
    'willDestroy',
    // A type this client has no judgement about falls to the same side: an unknown
    // failure is not evidence that the caller's input was wrong.
    'someFutureJmapError',
  ];

  for (const type of SERVER_SIDE_TYPES) {
    it(`keeps a ${type} set error a server-side failure`, async () => {
      stubMoveFailure({ type });

      await assert.rejects(
        () => client.moveEmail('e1', 'mb-archive'),
        (err: Error) => {
          assert.ok(!(err instanceof InvalidInputError), `${type} must not map to InvalidParams`);
          assert.equal(err.message, `Failed to move email: ${type}`);
          return true;
        },
      );
    });
  }
});

// ---------- deleteEmail ----------

describe('deleteEmail', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('deletes email by moving to trash', async () => {
    stubMailboxes(client);
    stubMakeRequest(client, {
      methodResponses: [
        ['Email/set', { updated: { 'e1': null } }, 'moveToTrash'],
      ],
    });

    await client.deleteEmail('e1');
  });

  it('throws when trash mailbox is not found', async () => {
    stubMailboxes(client, [INBOX_MAILBOX, DRAFTS_MAILBOX]);

    await assert.rejects(
      () => client.deleteEmail('e1'),
      (err: Error) => {
        assert.match(err.message, /Trash/);
        return true;
      },
    );
  });
});

// ---------- bulkMove resolution ----------

describe('bulkMove resolution', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    stubMailboxes(client);
  });

  it('resolves the destination by name and replaces membership whole-value', async () => {
    const makeReq = stubRequests(client, async () => (
      { methodResponses: [['Email/set', { updated: { e1: null } }, 'bulkMove']] }
    ));
    await client.bulkMove(['e1'], 'Archive');
    assert.equal(makeReq.mock.callCount(), 1, 'no pre-read round trip');
    const update = callArguments(makeReq, 0)[0].methodCalls[0][1].update;
    // Same shape as moveEmail: one whole-value mailboxIds per email, and no keyword.
    assert.deepEqual(update.e1, { mailboxIds: { 'mb-archive': true } });
  });

  it('throws InvalidInputError on an unknown destination', async () => {
    await assert.rejects(
      () => client.bulkMove(['e1'], 'nope'),
      (err: Error) => { assert.ok(err instanceof InvalidInputError); return true; },
    );
  });

  it('sends an update for an id named __proto__ instead of silently writing nothing', async () => {
    // The update map is keyed by caller-supplied ids, so it must not inherit from
    // Object.prototype: `updates['__proto__'] = patch` on a plain {} runs the prototype
    // SETTER, the entry never appears in the request, and the caller is told the move
    // succeeded for a message the server never saw. Pinned on a bulk writer as well as on
    // archive_email, because the null-prototype map is shared across all of them and
    // reverting one back to {} would otherwise leave the suite green.
    //
    // The stubbed response's `updated` is built via JSON.parse, not an object literal: the
    // object-literal form `{ '__proto__': null }` invokes the same special-cased
    // proto-setting behaviour as bare `{ __proto__: null }` (only the COMPUTED-key form,
    // `{ ['__proto__']: null }`, would create a real own key), so it never produces an own
    // `__proto__` key at all. A real server's JSON response does not go through
    // object-literal syntax, so JSON.parse is what it would actually send for this id.
    const makeReq = stubRequests(client, async () => (
      { methodResponses: [['Email/set', { updated: JSON.parse('{"__proto__":null}') }, 'bulkMove']] }
    ));
    await client.bulkMove(['__proto__'], 'Archive');
    const update = callArguments(makeReq, 0)[0].methodCalls[0][1].update;
    assert.ok(
      Object.prototype.hasOwnProperty.call(update, '__proto__'),
      'the id must be an OWN key of the update map, not swallowed by the prototype setter',
    );
    assert.deepEqual((update as any)['__proto__'], { mailboxIds: { 'mb-archive': true } });
  });
});
