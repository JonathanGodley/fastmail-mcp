import { describe, it, beforeEach } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import type { JmapRequest } from './jmap-protocol.js';
import { stubRequests } from './testing/jmap-client-request-helpers.js';
import { makeClient, stubMailboxes } from './testing/jmap-client-mailbox-helpers.js';
import { LABEL_MAILBOXES, setUpdateOf, stubRemoval } from './testing/jmap-client-label-helpers.js';

describe('label removal never leaves a message filed nowhere (#132)', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    stubMailboxes(client, LABEL_MAILBOXES);
  });

  it('does not claim a rescue the server refused', async () => {
    // "filed in Archive" is a relocation claim. Reporting it for a message the Email/set
    // rejected would state as fact something that did not happen.
    stubRemoval(client, { e1: { 'mb-receipts': true } }, { notUpdated: { e1: { type: 'forbidden' } } });
    await assert.rejects(
      () => client.bulkRemoveLabels(['e1'], ['Receipts']),
      (err: Error) => {
        assert.match(err.message, /forbidden/);
        // The load-bearing half. Matching only /forbidden/ passes with the filter deleted,
        // and the error then reads "forbidden: e1 … 1 had no mailbox left and was filed in
        // Archive: e1" — a relocation claim about the one message that did not move.
        assert.doesNotMatch(err.message, /filed in Archive/);
        return true;
      },
    );
  });

  it('names the rescued messages on the error when part of the batch fails', async () => {
    // A stale id in a batch is the commonest failure there is. Without this, a message the
    // same call relocated to Archive is never mentioned to anyone.
    stubRemoval(
      client,
      { e1: { 'mb-receipts': true }, e2: { 'mb-receipts': true, 'mb-sent': true } },
      { notUpdated: { e2: { type: 'forbidden' } } },
    );
    await assert.rejects(
      () => client.bulkRemoveLabels(['e1', 'e2'], ['Receipts']),
      (err: Error) => {
        assert.match(err.message, /filed in Archive: e1/);
        // Nothing was skipped in this batch, so the note must not appear. An always-true
        // guard around it would print "0 of the messages named … were left untouched" here
        // — a false statement — with every other assertion in this test still passing.
        assert.doesNotMatch(err.message, /did not carry any of these labels/);
        return true;
      },
    );
  });

  it('says plainly that the rest of the batch was written when an unknown id fails', async () => {
    const makeReq = stubRemoval(client, { e1: { 'mb-receipts': true, 'mb-inbox': true } }, { updated: { e1: null } });
    await assert.rejects(
      () => client.bulkRemoveLabels(['e1', 'typo'], ['Receipts']),
      (err: Error) => {
        assert.match(err.message, /notFound: typo/);
        assert.match(err.message, /The 1 that succeeded were written: this is a partial write/);
        return true;
      },
    );
    const set = makeReq.mock.calls.map((c: any) => c.arguments[0].methodCalls[0]).find((m: any) => m[0] === 'Email/set');
    assert.deepEqual(Object.keys(set[1].update), ['e1']);
  });

  it('ends the failure list with a period before the trailing note (#120)', async () => {
    // Reuses the rescue-note fixture above: it already produces both a reason-grouped
    // failure list and a trailing note, which is exactly the boundary a run-on sentence
    // would appear at. Asserting the note is merely PRESENT proves nothing about the
    // period - this checks the punctuation between the two halves specifically.
    stubRemoval(
      client,
      { e1: { 'mb-receipts': true }, e2: { 'mb-receipts': true, 'mb-sent': true } },
      { notUpdated: { e2: { type: 'forbidden' } } },
    );
    await assert.rejects(
      () => client.bulkRemoveLabels(['e1', 'e2'], ['Receipts']),
      (err: Error) => {
        assert.match(err.message, /forbidden: e2\. Of the messages that did succeed/);
        return true;
      },
    );
  });

  it('treats an id the server acknowledged in neither map as a failure', async () => {
    // Reporting it as done — and worse, as rescued — would state an outcome nothing
    // confirmed. archiveEmails draws the same conclusion for the same case.
    stubRemoval(client, { e1: { 'mb-receipts': true } }, { updated: {}, notUpdated: {} });
    await assert.rejects(
      () => client.removeLabels('e1', ['Receipts']),
      (err: Error) => { assert.match(err.message, /outcomeUnknown/); return true; },
    );
  });

  it('counts distinct ids, not the raw input, in the bulk failure message', async () => {
    // What de-duplication actually buys. Asserting the update-map size instead proves
    // nothing: two writes to the same object key collapse whether or not ids are deduped.
    stubRemoval(
      client,
      { e1: { 'mb-receipts': true, 'mb-sent': true }, e2: { 'mb-receipts': true, 'mb-sent': true } },
      { notUpdated: { e2: { type: 'forbidden' } } },
    );
    await assert.rejects(
      () => client.bulkRemoveLabels(['e1', 'e1', 'e2'], ['Receipts']),
      (err: Error) => {
        assert.match(err.message, /1 of 2 emails/);
        return true;
      },
    );
  });

  it('discloses the duplicate collapse on the failure text too (#185)', async () => {
    // buildIdCollapseNote(emailIds) is pushed onto `notes` before this call's own
    // throwBulkSetError, alongside the rescue/unchanged notes above - a duplicated id must
    // be disclosed on the failure path exactly as it is on formatLabelRemoval's success
    // path, so the two never say something different about the same call.
    stubRemoval(
      client,
      { e1: { 'mb-receipts': true, 'mb-sent': true }, e2: { 'mb-receipts': true, 'mb-sent': true } },
      { notUpdated: { e2: { type: 'forbidden' } } },
    );
    await assert.rejects(
      () => client.bulkRemoveLabels(['e1', 'e1', 'e2'], ['Receipts']),
      (err: Error) => {
        assert.match(err.message, /duplicates collapsed them to 2 distinct emails; nothing was skipped\./);
        return true;
      },
    );
  });

  it('pins the optional-chained read of a malformed (null) Email/set result on the #185 line', async () => {
    // A non-compliant server can send `null` as Email/set's own result data -
    // getMethodResult hands it straight back, and this read goes through
    // `result?.updated`/`result?.notUpdated` rather than assuming `result` is always an
    // object. The read predates #185. This is a mutation kill on the line #185 rewrote, not
    // a pin of behaviour #185 introduced.
    stubRequests(client, async (request: JmapRequest) => {
      const [method, , callId] = request.methodCalls[0] as [string, any, string];
      if (method === 'Email/get') {
        return {
          methodResponses: [['Email/get', {
            list: [{ id: 'e1', mailboxIds: { 'mb-receipts': true, 'mb-sent': true } }],
            notFound: [],
          }, callId]],
        };
      }
      return { methodResponses: [['Email/set', null, callId]] };
    });
    await assert.rejects(
      () => client.bulkRemoveLabels(['e1'], ['Receipts']),
      (err: Error) => { assert.match(err.message, /outcomeUnknown: e1/); return true; },
    );
  });

  it('never counts a skipped no-op id among the successes (#120)', async () => {
    // e1 carries none of the named labels, so the write skips it entirely - it is never
    // submitted to Email/set. e2 is submitted and the server refuses it. e3 is submitted and
    // succeeds. The only real success is e3: counting the skipped e1 as a second success is
    // exactly the #120 defect (deriving the count as total - failCount, which reads "not
    // reported as failed" as "succeeded" even for an id the write never touched).
    stubRemoval(
      client,
      {
        e1: { 'mb-sent': true },
        e2: { 'mb-receipts': true, 'mb-sent': true },
        e3: { 'mb-receipts': true, 'mb-sent': true },
      },
      { notUpdated: { e2: { type: 'forbidden' } } },
    );
    await assert.rejects(
      () => client.bulkRemoveLabels(['e1', 'e2', 'e3'], ['Receipts']),
      (err: Error) => {
        assert.match(err.message, /Failed to remove labels from 1 of 2 emails \(1 succeeded\)/);
        assert.match(err.message, /1 of the messages named did not carry any of these labels and was left untouched\./);
        return true;
      },
    );
  });

  it('states both the rescue note and the skip note together when a batch has one of each', async () => {
    stubRemoval(
      client,
      {
        e1: { 'mb-sent': true },                     // no Receipts -> unchanged
        e2: { 'mb-receipts': true },                  // emptied by the removal -> rescued
        e3: { 'mb-receipts': true, 'mb-sent': true }, // submitted, server refuses
      },
      { notUpdated: { e3: { type: 'forbidden' } } },
    );
    await assert.rejects(
      () => client.bulkRemoveLabels(['e1', 'e2', 'e3'], ['Receipts']),
      (err: Error) => {
        assert.match(err.message, /filed in Archive: e2/);
        assert.match(err.message, /1 of the messages named did not carry any of these labels and was left untouched\./);
        return true;
      },
    );
  });

  it('uses the plural form of the skip note when more than one message is left untouched', async () => {
    stubRemoval(
      client,
      {
        e1: { 'mb-sent': true },  // unchanged
        e2: { 'mb-sent': true },  // unchanged
        e3: { 'mb-receipts': true, 'mb-sent': true },
      },
      { notUpdated: { e3: { type: 'forbidden' } } },
    );
    await assert.rejects(
      () => client.bulkRemoveLabels(['e1', 'e2', 'e3'], ['Receipts']),
      (err: Error) => {
        assert.match(err.message, /2 of the messages named did not carry any of these labels and were left untouched\./);
        return true;
      },
    );
  });

  it('reports how many messages did not carry any of the named labels', async () => {
    const result = await (async () => {
      stubRemoval(client, { e1: { 'mb-sent': true }, e2: { 'mb-receipts': true, 'mb-sent': true } });
      return client.bulkRemoveLabels(['e1', 'e2'], ['Receipts']);
    })();
    assert.equal(result.unchangedCount, 1);
  });

  it('reports which ids were rescued, so the side effect is not silent', async () => {
    stubRemoval(client, {
      e1: { 'mb-receipts': true },
      e2: { 'mb-receipts': true, 'mb-sent': true },
    });
    const result = await client.bulkRemoveLabels(['e1', 'e2'], ['Receipts']);
    assert.deepEqual(result.rescued, ['e1']);
  });

  it('reports no rescue when the removal left the message filed somewhere', async () => {
    stubRemoval(client, { e1: { 'mb-receipts': true, 'mb-sent': true } });
    const result = await client.removeLabels('e1', ['Receipts']);
    assert.deepEqual(result.rescued, []);
  });

  it('bulkRemoveLabels de-duplicates ids', async () => {
    const makeReq = stubRemoval(client, { e1: { 'mb-receipts': true, 'mb-sent': true } });
    await client.bulkRemoveLabels(['e1', 'e1'], ['Receipts']);
    assert.equal(Object.keys(setUpdateOf(makeReq)).length, 1);
  });
});
