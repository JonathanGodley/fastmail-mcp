import { describe, it, beforeEach, mock } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import type { JmapRequest } from './jmap-protocol.js';
import { InvalidInputError } from './coerce.js';
import { stubRequests } from './testing/jmap-client-request-helpers.js';
import { INBOX_MAILBOX, makeClient, stubMailboxes } from './testing/jmap-client-mailbox-helpers.js';
import {
  issuedEmailSet, LABEL_MAILBOXES, RECEIPTS_MAILBOX, setUpdateOf, stubRemoval,
} from './testing/jmap-client-label-helpers.js';

// ---------- removing the last label archives rather than destroys (#132) ----------
//
// A bare {"mailboxIds/<id>": null} that would empty a message does not fail safe: the
// server rejects it for a message that has never moved and ACCEPTS it, expunging the
// message, for one carrying a tombstone from an earlier move. The Fastmail client answers
// this by rehoming to Archive, and these pin that this server does the same.
describe('label removal never leaves a message filed nowhere (#132)', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    stubMailboxes(client, LABEL_MAILBOXES);
  });

  it('re-asserts the surviving mailboxes rather than emitting a bare null', async () => {
    const makeReq = stubRemoval(client, { e1: { 'mb-receipts': true, 'mb-archive': true } });
    await client.removeLabels('e1', ['Receipts']);
    const update = setUpdateOf(makeReq);
    assert.equal(update.e1['mailboxIds/mb-receipts'], null);
    // The re-assert is the safety property: without it the emptiness guard is the only
    // thing between this call and a destroyed message.
    assert.equal(update.e1['mailboxIds/mb-archive'], true);
  });

  it('adds Archive when the removal would take the last mailbox', async () => {
    const makeReq = stubRemoval(client, { e1: { 'mb-receipts': true } });
    await client.removeLabels('e1', ['Receipts']);
    const update = setUpdateOf(makeReq);
    assert.equal(update.e1['mailboxIds/mb-receipts'], null);
    assert.equal(update.e1['mailboxIds/mb-archive'], true);
  });

  it('does NOT add Archive when another mailbox survives', async () => {
    const makeReq = stubRemoval(client, { e1: { 'mb-receipts': true, 'mb-sent': true } });
    await client.removeLabels('e1', ['Receipts']);
    const update = setUpdateOf(makeReq);
    assert.equal(update.e1['mailboxIds/mb-archive'], undefined);
    assert.equal(update.e1['mailboxIds/mb-sent'], true);
  });

  it('never re-asserts a mailbox whose entry is false', async () => {
    // Reading the VALUE, not just the key, is what keeps the re-assert faithful: a false
    // entry written back as true would file the message somewhere it never was.
    const makeReq = stubRemoval(client, { e1: { 'mb-receipts': true, 'mb-sent': false } });
    await client.removeLabels('e1', ['Receipts']);
    const update = setUpdateOf(makeReq);
    assert.equal(update.e1['mailboxIds/mb-sent'], undefined);
    assert.equal(update.e1['mailboxIds/mb-archive'], true, 'mb-sent was not a real membership, so this empties');
  });

  it('rejects an emptying removal when the account has no archive-role mailbox', async () => {
    stubMailboxes(client, [INBOX_MAILBOX, RECEIPTS_MAILBOX]);
    const makeReq = stubRemoval(client, { e1: { 'mb-receipts': true } });
    await assert.rejects(
      () => client.removeLabels('e1', ['Receipts']),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /move_email/);
        return true;
      },
    );
    assert.equal(issuedEmailSet(makeReq), false);
  });

  it('serves a non-emptying removal even with no archive-role mailbox', async () => {
    // The guard is conditional for the same reason archive_email's is: an unconditional
    // check would reject calls this tool can serve perfectly.
    stubMailboxes(client, [INBOX_MAILBOX, RECEIPTS_MAILBOX]);
    const makeReq = stubRemoval(client, { e1: { 'mb-receipts': true, 'mb-inbox': true } });
    await client.removeLabels('e1', ['Receipts']);
    assert.equal(setUpdateOf(makeReq).e1['mailboxIds/mb-inbox'], true);
  });

  it('fails closed, writing nothing, when a message has no readable mailboxIds', async () => {
    const makeReq = stubRemoval(client, { e1: undefined });
    await assert.rejects(
      () => client.removeLabels('e1', ['Receipts']),
      (err: Error) => { assert.match(err.message, /nothing was changed/); return true; },
    );
    assert.equal(issuedEmailSet(makeReq), false);
  });

  it('fails closed on an array-shaped mailboxIds', async () => {
    // typeof [] === 'object', so this is the shape that slips past a bare object test and
    // would read as the INDICES under Object.keys.
    const makeReq = stubRemoval(client, { e1: ['mb-receipts'] });
    await assert.rejects(() => client.removeLabels('e1', ['Receipts']), /nothing was changed/);
    assert.equal(issuedEmailSet(makeReq), false);
  });

  it('fails closed when every mailboxIds entry is false', async () => {
    const makeReq = stubRemoval(client, { e1: { 'mb-receipts': false } });
    await assert.rejects(() => client.removeLabels('e1', ['Receipts']), /nothing was changed/);
    assert.equal(issuedEmailSet(makeReq), false);
  });

  it('still reports a notFound error for an id the server does not know', async () => {
    // The read already told us the id does not exist, so it is left out of the write
    // entirely rather than sent as a bare null against an unknown filing.
    const makeReq = stubRemoval(client, {});
    await assert.rejects(
      () => client.removeLabels('e1', ['Receipts']),
      (err: Error) => { assert.match(err.message, /remove labels from email: notFound/); return true; },
    );
    assert.equal(issuedEmailSet(makeReq), false);
  });

  it('does not report a failure for an id a non-compliant server listed in both maps', async () => {
    // A server that returns the same id in `list` AND `notFound` gave us a filing, so the id
    // was written. Synthesizing a notFound off list membership alone would report a write
    // that succeeded as one that never happened — the mirror of the class this code guards.
    const makeReq = stubRequests(client, async (request: JmapRequest) => {
      const [method, , callId] = request.methodCalls[0] as [string, any, string];
      if (method === 'Email/get') {
        return {
          methodResponses: [['Email/get', {
            list: [{ id: 'e1', mailboxIds: { 'mb-receipts': true, 'mb-sent': true } }],
            notFound: ['e1'],
          }, callId]],
        };
      }
      return { methodResponses: [['Email/set', { updated: { e1: null } }, callId]] };
    });
    await client.removeLabels('e1', ['Receipts']);
    assert.equal(setUpdateOf(makeReq).e1['mailboxIds/mb-receipts'], null);
  });

  it('reports notFound for the unknown id while serving the rest of the batch', async () => {
    const makeReq = stubRemoval(client, { e2: { 'mb-receipts': true, 'mb-sent': true } });
    await assert.rejects(
      () => client.bulkRemoveLabels(['e1', 'e2'], ['Receipts']),
      (err: Error) => { assert.match(err.message, /notFound/); return true; },
    );
    // e2 is a real message and is still written; only the unknown id is dropped.
    const update = setUpdateOf(makeReq);
    assert.deepEqual(Object.keys(update), ['e2']);
  });

  it('writes nothing for the whole batch when one message cannot be served', async () => {
    // The refusals are raised before the write, so a batch containing an unservable
    // message leaves every message in it untouched rather than half-applying.
    const makeReq = stubRemoval(client, {
      e1: { 'mb-receipts': true, 'mb-sent': true },  // ordinary, would be served
      e2: undefined,                                 // filing unreadable -> unservable
    });
    await assert.rejects(
      () => client.bulkRemoveLabels(['e1', 'e2'], ['Receipts']),
      (err: Error) => { assert.match(err.message, /nothing was changed/); return true; },
    );
    assert.equal(issuedEmailSet(makeReq), false);
  });

  it('writes nothing at all when the removal is a no-op for every message', async () => {
    // Removing a label the message does not carry changes nothing, so there is no patch
    // to send. Emitting one would be a bare null against a mailbox it was never in.
    const makeReq = stubRemoval(client, { e1: { 'mb-sent': true } });
    await client.removeLabels('e1', ['Receipts']);
    assert.equal(issuedEmailSet(makeReq), false);
  });

  it('bulkRemoveLabels decides the rescue per message, not per batch', async () => {
    const makeReq = stubRemoval(client, {
      e1: { 'mb-receipts': true },                      // emptied -> rescued
      e2: { 'mb-receipts': true, 'mb-sent': true },     // survives -> not rescued
    });
    await client.bulkRemoveLabels(['e1', 'e2'], ['Receipts']);
    const update = setUpdateOf(makeReq);
    assert.equal(update.e1['mailboxIds/mb-archive'], true);
    assert.equal(update.e2['mailboxIds/mb-archive'], undefined);
    assert.equal(update.e2['mailboxIds/mb-sent'], true);
    // Both still carry the removal itself.
    assert.equal(update.e1['mailboxIds/mb-receipts'], null);
    assert.equal(update.e2['mailboxIds/mb-receipts'], null);
  });

  it('reports a notFound for an email id of __proto__ instead of claiming success', async () => {
    // The synthesized set-error is ASSIGNED into the notUpdated map under a caller-supplied
    // id. On an ordinary {} that assignment runs the prototype setter for this id: no own key
    // appears, Object.keys stays empty, and a message the server said does not exist is
    // reported as successfully unlabelled. Underscores are in the JMAP id alphabet, so this
    // is a legal id rather than a contrived one.
    stubRemoval(client, {});
    await assert.rejects(
      () => client.removeLabels('__proto__', ['Receipts']),
      (err: Error) => { assert.match(err.message, /notFound/); return true; },
    );
  });

  it('carries a server set-error for an email id of __proto__ through to the caller', async () => {
    // The sibling path: the error comes from the server's own notUpdated rather than being
    // synthesized, and Object.assign onto the map must keep it an own key.
    // Computed keys, not `{ __proto__: … }`: the literal form sets the prototype instead of
    // creating an own property, so the fixture would be empty and the test would pass for
    // the wrong reason.
    stubRemoval(
      client,
      { ['__proto__']: { 'mb-receipts': true, 'mb-sent': true } },
      { notUpdated: { ['__proto__']: { type: 'forbidden' } } },
    );
    await assert.rejects(
      () => client.removeLabels('__proto__', ['Receipts']),
      (err: Error) => { assert.match(err.message, /forbidden/); return true; },
    );
  });

  it('fails closed for an id the server accounted for in neither list', async () => {
    // An id the server said NOTHING about is not an id the server said does not exist. Left
    // to fall through it becomes a reported success for a message whose filing is unknown —
    // and the filing being unknown is the one state a removal destroys a message from.
    const makeReq = stubRequests(client, async (request: JmapRequest) => {
      const [method, , callId] = request.methodCalls[0] as [string, any, string];
      if (method === 'Email/get') return { methodResponses: [['Email/get', { list: [], notFound: [] }, callId]] };
      return { methodResponses: [['Email/set', { updated: { e1: null } }, callId]] };
    });
    await assert.rejects(
      () => client.removeLabels('e1', ['Receipts']),
      (err: Error) => {
        assert.match(err.message, /did not report a readable current filing/);
        return true;
      },
    );
    assert.equal(issuedEmailSet(makeReq), false);
  });

  it('keeps the tell when the mailbox read returns a truthy non-array', async () => {
    // getMailboxes() returns `result.list || []` unchecked, so a non-array list is handed
    // straight back. Without the normalisation it dies in the resolver, OUTSIDE the guarded
    // block, and the failure loses the tell that says no write happened.
    mock.method(client, 'getMailboxes', async () => ({ nope: true }) as any);
    const makeReq = stubRemoval(client, { e1: { 'mb-receipts': true } });
    await assert.rejects(
      () => client.removeLabels('e1', ['Receipts']),
      (err: Error) => {
        assert.match(err.message, /Nothing was changed\.$/);
        return true;
      },
    );
    assert.equal(issuedEmailSet(makeReq), false);
  });

  it('fails closed with the tell when the filing read comes back malformed', async () => {
    // A non-array `list` must not degrade to empty, because that puts every id on the
    // "filing unknown" path, which is the one place a removal destroys a message.
    const makeReq = stubRequests(client, async (request: JmapRequest) => {
      const [method, , callId] = request.methodCalls[0] as [string, any, string];
      if (method === 'Email/get') return { methodResponses: [['Email/get', { list: null, notFound: [] }, callId]] };
      return { methodResponses: [['Email/set', {}, callId]] };
    });
    await assert.rejects(
      () => client.removeLabels('e1', ['Receipts']),
      (err: Error) => { assert.match(err.message, /malformed.*Nothing was changed\./s); return true; },
    );
    assert.equal(issuedEmailSet(makeReq), false);
  });

  it('appends the "Nothing was changed." tell when the read itself fails', async () => {
    const makeReq = stubRequests(client, async () => { throw new Error('JMAP request failed: Bad Gateway'); });
    await assert.rejects(
      () => client.removeLabels('e1', ['Receipts']),
      (err: Error) => {
        assert.match(err.message, /Bad Gateway Nothing was changed\.$/);
        return true;
      },
    );
    assert.equal(issuedEmailSet(makeReq), false);
  });

  it('keeps the error CLASS when the read fails with an input error', async () => {
    // The suffix must not flatten an InvalidInputError into a plain Error: the two map to
    // different JSON-RPC codes, which is how a caller knows whether to re-form or retry.
    mock.method(client, 'getMailboxes', async () => { throw new InvalidInputError('no such account.'); });
    stubRequests(client, async (request: JmapRequest) => {
      const [, , callId] = request.methodCalls[0] as [string, any, string];
      return { methodResponses: [['Email/get', { list: [], notFound: ['e1'] }, callId]] };
    });
    await assert.rejects(
      () => client.removeLabels('e1', ['Receipts']),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /Nothing was changed\.$/);
        return true;
      },
    );
  });

  it('blames the read, not the caller, when the mailbox list comes back unusable', async () => {
    // Left to the resolver this surfaces as "no mailbox named 'Receipts', valid mailboxes:
    // (none)" — an input error for what was a server-side read failure.
    stubMailboxes(client, []);
    const makeReq = stubRemoval(client, { e1: { 'mb-receipts': true } });
    await assert.rejects(
      () => client.removeLabels('e1', ['Receipts']),
      (err: Error) => {
        assert.match(err.message, /Could not read this account's mailboxes/);
        assert.doesNotMatch(err.message, /not found/);
        return true;
      },
    );
    assert.equal(issuedEmailSet(makeReq), false);
  });
});
