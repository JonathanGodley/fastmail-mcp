import { describe, it, beforeEach } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { stubMakeRequest, stubRequests } from './testing/jmap-client-request-helpers.js';
import { makeClient, stubMailboxes } from './testing/jmap-client-mailbox-helpers.js';
import { LABEL_MAILBOXES } from './testing/jmap-client-label-helpers.js';

// ---------- bulk writers treat an unacknowledged id as a failure (#185) ----------
//
// Each of these five throws on a submitted id the server acknowledged in NEITHER `updated`
// nor `notUpdated`, as archiveEmails and applyLabelRemoval do (outcomeUnknown) — a write
// nothing confirmed must not read as a success just because the server never named the id
// as failed.
describe('bulk writers treat an unacknowledged id as a failure (#185)', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    stubMailboxes(client);
  });

  it('bulkMarkRead throws naming an id the server acknowledged in neither map', async () => {
    stubMakeRequest(client, {
      methodResponses: [['Email/set', { updated: { e1: null } }, 'bulkUpdate']],
    });
    await assert.rejects(
      () => client.bulkMarkRead(['e1', 'e2']),
      (err: Error) => {
        // Pins the id to the FAILURE side specifically, not merely present somewhere in the
        // message: the type it was synthesized under, on the failed-1-of-2 count clause, and
        // a plain Error (outcomeUnknown is deliberately not in CALLER_FIXABLE_SET_ERROR_TYPES,
        // so a batch that is ALL outcomeUnknown must still read as InternalError, not
        // InvalidParams).
        assert.equal(err.name, 'Error');
        assert.match(err.message, /Failed to mark as read 1 of 2 emails \(1 succeeded\)/);
        assert.match(err.message, /outcomeUnknown: e2/);
        return true;
      },
    );
  });

  it('bulkPinEmails throws naming an id the server acknowledged in neither map', async () => {
    stubMakeRequest(client, {
      methodResponses: [['Email/set', { updated: { e1: null } }, 'bulkFlag']],
    });
    await assert.rejects(
      () => client.bulkPinEmails(['e1', 'e2']),
      (err: Error) => { assert.match(err.message, /e2/); return true; },
    );
  });

  it('bulkMove throws naming an id the server acknowledged in neither map', async () => {
    stubMakeRequest(client, {
      methodResponses: [['Email/set', { updated: { e1: null } }, 'bulkMove']],
    });
    await assert.rejects(
      () => client.bulkMove(['e1', 'e2'], 'Archive'),
      (err: Error) => { assert.match(err.message, /e2/); return true; },
    );
  });

  it('bulkDelete throws naming an id the server acknowledged in neither map', async () => {
    stubMakeRequest(client, {
      methodResponses: [['Email/set', { updated: { e1: null } }, 'bulkDelete']],
    });
    await assert.rejects(
      () => client.bulkDelete(['e1', 'e2']),
      (err: Error) => { assert.match(err.message, /e2/); return true; },
    );
  });

  it('bulkAddLabels throws naming an id the server acknowledged in neither map', async () => {
    stubMakeRequest(client, {
      methodResponses: [['Email/set', { updated: { e1: null } }, 'bulkAddLabels']],
    });
    await assert.rejects(
      () => client.bulkAddLabels(['e1', 'e2'], ['inbox']),
      (err: Error) => { assert.match(err.message, /e2/); return true; },
    );
  });
});

// buildIdCollapseNote(emailIds) is threaded through as throwBulkSetError's trailingNote at
// all five uniform writers, so a genuine failure (not merely an unaccounted id) still
// carries the disclosure - the success and failure texts must never disagree about whether
// a call submitted a duplicated id.
describe('bulk writers disclose a duplicate-id collapse on the failure path too (#185)', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    stubMailboxes(client);
  });

  it('bulkMarkRead appends the collapse note to a genuine failure', async () => {
    stubMakeRequest(client, {
      methodResponses: [['Email/set', { notUpdated: { e1: { type: 'forbidden' } } }, 'bulkUpdate']],
    });
    await assert.rejects(
      () => client.bulkMarkRead(['e1', 'e1']),
      (err: Error) => {
        assert.match(err.message, /duplicates collapsed them to 1 distinct email; nothing was skipped\./);
        return true;
      },
    );
  });

  it('bulkAddLabels appends the collapse note to a genuine failure', async () => {
    stubMakeRequest(client, {
      methodResponses: [['Email/set', { notUpdated: { e1: { type: 'forbidden' } } }, 'bulkAddLabels']],
    });
    await assert.rejects(
      () => client.bulkAddLabels(['e1', 'e1'], ['inbox']),
      (err: Error) => {
        assert.match(err.message, /duplicates collapsed them to 1 distinct email; nothing was skipped\./);
        return true;
      },
    );
  });

  it('bulkPinEmails appends the collapse note to a genuine failure', async () => {
    stubMakeRequest(client, {
      methodResponses: [['Email/set', { notUpdated: { e1: { type: 'forbidden' } } }, 'bulkFlag']],
    });
    await assert.rejects(
      () => client.bulkPinEmails(['e1', 'e1']),
      (err: Error) => {
        assert.match(err.message, /duplicates collapsed them to 1 distinct email; nothing was skipped\./);
        return true;
      },
    );
  });

  it('bulkMove appends the collapse note to a genuine failure', async () => {
    stubMakeRequest(client, {
      methodResponses: [['Email/set', { notUpdated: { e1: { type: 'forbidden' } } }, 'bulkMove']],
    });
    await assert.rejects(
      () => client.bulkMove(['e1', 'e1'], 'archive'),
      (err: Error) => {
        assert.match(err.message, /duplicates collapsed them to 1 distinct email; nothing was skipped\./);
        return true;
      },
    );
  });

  it('bulkDelete appends the collapse note to a genuine failure', async () => {
    stubMakeRequest(client, {
      methodResponses: [['Email/set', { notUpdated: { e1: { type: 'forbidden' } } }, 'bulkDelete']],
    });
    await assert.rejects(
      () => client.bulkDelete(['e1', 'e1']),
      (err: Error) => {
        assert.match(err.message, /duplicates collapsed them to 1 distinct email; nothing was skipped\./);
        return true;
      },
    );
  });
});

// ---------- single-id writes: an id the server acknowledged in neither map ----------

describe('single-id Email/set writes with no reported outcome', () => {
  const cases: Array<[string, string, (c: JmapClient) => Promise<void>]> = [
    ['markEmailRead', 'mark email as read', (c) => c.markEmailRead('e1')],
    ['markEmailRead(false)', 'mark email as unread', (c) => c.markEmailRead('e1', false)],
    ['addKeywords', '', (c) => c.addKeywords('e1', ['$answered'])],
    ['pinEmail', 'pin email', (c) => c.pinEmail('e1')],
    ['pinEmail(false)', 'unpin email', (c) => c.pinEmail('e1', false)],
    ['deleteEmail', 'delete email', (c) => c.deleteEmail('e1')],
    ['moveEmail', '', (c) => c.moveEmail('e1', 'mb-archive')],
    ['addLabels', 'add labels to email', (c) => c.addLabels('e1', ['inbox'])],
  ];
  for (const [name, action, run] of cases) {
    it(`${name} refuses to report success when e1 is in neither updated nor notUpdated`, async () => {
      const client = makeClient();
      stubMailboxes(client, LABEL_MAILBOXES);
      stubRequests(client, async () => ({ methodResponses: [['Email/set', { updated: {} }, 'set']] }));
      await assert.rejects(
        () => run(client),
        (err: Error) => {
          assert.match(err.message, /: outcomeUnknown - the server neither confirmed nor refused the change$/);
          if (action) assert.ok(err.message.startsWith(`Failed to ${action}: `), err.message);
          assert.notEqual(err.name, 'InvalidInputError');
          return true;
        },
      );
    });
  }

  it('reads a set response the server left null as an unknown outcome, not a crash', async () => {
    const client = makeClient();
    stubRequests(client, async () => ({ methodResponses: [['Email/set', null, 'set']] }));
    await assert.rejects(() => client.markEmailRead('e1'), /outcomeUnknown/);
  });
});
