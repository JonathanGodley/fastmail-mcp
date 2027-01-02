import { describe, it, beforeEach } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { InvalidInputError } from './coerce.js';
import { callArguments } from './testing/mock-calls.js';
import { stubRequests } from './testing/jmap-client-request-helpers.js';
import {
  ARCHIVE_MAILBOX, DEFAULT_MAILBOXES, INBOX_MAILBOX, LOOPED_TREE, makeClient, stubMailboxes,
} from './testing/jmap-client-mailbox-helpers.js';
import { issuedEmailSet, LABEL_MAILBOXES, setUpdateOf, stubRemoval } from './testing/jmap-client-label-helpers.js';

// ---------- label tools resolve mailbox inputs by id/role/name (#50) ----------

describe('label mailboxId resolution (#50)', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    stubMailboxes(client, LABEL_MAILBOXES);
  });

  function stubSet(c: JmapClient, callId: string) {
    return stubRequests(c, async () =>
      ({ methodResponses: [['Email/set', { updated: { e1: null } }, callId]] }));
  }


  it('resolves a ROLE to its id and emits the mailboxIds/<id> patch', async () => {
    // `inbox` rather than `archive`: the label tools take labels, and the Inbox is the one
    // role mailbox that is one (#133), so it is the role form these tools can resolve.
    const makeReq = stubSet(client, 'addLabels');
    await client.addLabels('e1', ['inbox']); // role
    const update = callArguments(makeReq)[0].methodCalls[0][1].update;
    assert.equal(update.e1['mailboxIds/mb-inbox'], true);
  });

  it('resolves a NAME (name-only mailbox, no role) to its id', async () => {
    const makeReq = stubSet(client, 'addLabels');
    await client.addLabels('e1', ['Receipts']); // name, resolves via the name branch only
    const update = callArguments(makeReq)[0].methodCalls[0][1].update;
    assert.equal(update.e1['mailboxIds/mb-receipts'], true);
  });

  it('accepts a raw id (resolves to itself)', async () => {
    const makeReq = stubSet(client, 'addLabels');
    await client.addLabels('e1', ['mb-inbox']);
    const update = callArguments(makeReq)[0].methodCalls[0][1].update;
    assert.equal(update.e1['mailboxIds/mb-inbox'], true);
  });

  it('collapses a duplicate id + its own name into one patch key', async () => {
    const makeReq = stubSet(client, 'addLabels');
    // Receipts is name-only, so this exercises id + NAME collapse (not id + role): both
    // 'mb-receipts' and 'Receipts' resolve to the same id and dedupe to one patch key.
    await client.addLabels('e1', ['mb-receipts', 'Receipts']);
    const patch = callArguments(makeReq)[0].methodCalls[0][1].update.e1;
    const labelKeys = Object.keys(patch).filter(k => k.startsWith('mailboxIds/'));
    assert.deepEqual(labelKeys, ['mailboxIds/mb-receipts']);
  });

  it('names ALL unresolved values and applies nothing (all-or-nothing)', async () => {
    const makeReq = stubRequests(client, async () => { throw new Error('should not be called'); });
    await assert.rejects(
      () => client.addLabels('e1', ['nope', 'alsobad']),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /"nope"/);
        assert.match(err.message, /"alsobad"/);
        return true;
      },
    );
    assert.equal(makeReq.mock.calls.length, 0); // rejected before any Email/set
  });

  it('rejects the whole call when one value of a mix is unresolved', async () => {
    const makeReq = stubRequests(client, async () => { throw new Error('should not be called'); });
    await assert.rejects(
      () => client.addLabels('e1', ['archive', 'nope']),
      (err: Error) => { assert.ok(err instanceof InvalidInputError); return true; },
    );
    assert.equal(makeReq.mock.calls.length, 0);
  });

  it('rejects a SUBSTRING input (exact-only, no injection-steering)', async () => {
    await assert.rejects(
      () => client.addLabels('e1', ['Arch']), // substring of Archive
      (err: Error) => { assert.ok(err instanceof InvalidInputError); return true; },
    );
  });

  it('caps the reflected unresolved list with a "…and N more" tail', async () => {
    const many = Array.from({ length: 32 }, (_, i) => `bad${i}`);
    await assert.rejects(
      () => client.addLabels('e1', many),
      (err: Error) => { assert.match(err.message, /…and 2 more/); return true; },
    );
  });

  it('clamps an over-long unresolved value in the error message', async () => {
    const long = 'x'.repeat(200);
    await assert.rejects(
      () => client.addLabels('e1', [long]),
      (err: Error) => {
        assert.ok(!err.message.includes(long)); // full value not reflected wholesale
        assert.match(err.message, /xxx…/);       // clamped with an ellipsis
        return true;
      },
    );
  });

  it('removeLabels resolves a role and emits the null patch', async () => {
    // The message keeps Receipts, so this exercises resolution without the rescue.
    const makeReq = stubRemoval(client, { e1: { 'mb-inbox': true, 'mb-receipts': true } });
    await client.removeLabels('e1', ['inbox']);
    const update = setUpdateOf(makeReq);
    assert.equal(update.e1['mailboxIds/mb-inbox'], null);
  });

  it('bulkAddLabels resolves a name/role across the array', async () => {
    const makeReq = stubSet(client, 'bulkAddLabels');
    await client.bulkAddLabels(['e1'], ['Receipts', 'inbox']);
    const update = callArguments(makeReq)[0].methodCalls[0][1].update;
    assert.equal(update.e1['mailboxIds/mb-receipts'], true);
    assert.equal(update.e1['mailboxIds/mb-inbox'], true);
  });

  it('bulkAddLabels still rejects a genuinely-unresolvable value', async () => {
    await assert.rejects(
      () => client.bulkAddLabels(['e1'], ['nope']),
      (err: Error) => { assert.ok(err instanceof InvalidInputError); return true; },
    );
  });

  it('names the action as "add labels to" when a genuine server failure partially fails the batch', async () => {
    stubRequests(client, async () => ({
      methodResponses: [
        ['Email/set', { updated: { e1: null }, notUpdated: { e2: { type: 'notFound' } } }, 'bulkAddLabels'],
      ],
    }));
    await assert.rejects(
      () => client.bulkAddLabels(['e1', 'e2'], ['inbox']),
      (err: Error) => { assert.match(err.message, /Failed to add labels to/); return true; },
    );
  });
});

// ---------- a role mailbox is a folder, not a label (#133) ----------
//
// Measured from Fastmail's own two pickers: the Labels picker offers the Inbox and the
// account's user labels and NOTHING else, while Archive, Trash, Spam, Drafts, Sent, Snoozed
// and Scheduled appear only under "Move to". So the four label tools refuse a mailbox
// carrying any role but `inbox`, in both directions, before anything is written — and the
// Inbox itself is served in both, because removing the inbox label is what archiving is.
describe('label tools take labels, not folders (#133)', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    stubMailboxes(client, LABEL_MAILBOXES);
  });

  // A stub that fails the test if any request reaches it. The refusal has to land before the
  // Email/set, so on the add paths the only correct number of requests is zero.
  function stubNoWrite(c: JmapClient) {
    return stubRequests(c, async () => { throw new Error('no request may be issued'); });
  }

  function assertRefusal(err: Error): true {
    assert.ok(err instanceof InvalidInputError);
    assert.match(err.message, /is a folder in Fastmail's model, not a label/);
    assert.match(err.message, /move_email \(or bulk_move\)/);
    return true;
  }

  it('add_labels refuses a role mailbox', async () => {
    const makeReq = stubNoWrite(client);
    await assert.rejects(() => client.addLabels('e1', ['archive']), (err: Error) => {
      assertRefusal(err);
      assert.match(err.message, /"Archive" \(archive\)/); // names the offending mailbox
      return true;
    });
    assert.equal(makeReq.mock.calls.length, 0);
  });

  it('remove_labels refuses a role mailbox', async () => {
    const makeReq = stubRemoval(client, { e1: { 'mb-trash': true, 'mb-receipts': true } });
    await assert.rejects(() => client.removeLabels('e1', ['trash']), assertRefusal);
    assert.equal(issuedEmailSet(makeReq), false);
  });

  it('bulk_add_labels refuses a role mailbox', async () => {
    const makeReq = stubNoWrite(client);
    await assert.rejects(() => client.bulkAddLabels(['e1', 'e2'], ['sent']), assertRefusal);
    assert.equal(makeReq.mock.calls.length, 0);
  });

  it('bulk_remove_labels refuses a role mailbox', async () => {
    const makeReq = stubRemoval(client, {
      e1: { 'mb-drafts': true, 'mb-receipts': true },
      e2: { 'mb-receipts': true, 'mb-sent': true },
    });
    await assert.rejects(() => client.bulkRemoveLabels(['e1', 'e2'], ['drafts']), assertRefusal);
    assert.equal(issuedEmailSet(makeReq), false, 'no message in the batch may be written');
  });

  it('refuses a role mailbox named by NAME, not only by role', async () => {
    // The check runs AFTER resolution, which is the whole reason it can be trusted: a caller
    // naming the junk-role mailbox by its display name "Spam" is refused exactly as a caller
    // naming it by its role is. A check on the raw argument would see only the string "Spam".
    const makeReq = stubNoWrite(client);
    await assert.rejects(() => client.addLabels('e1', ['Spam']), (err: Error) => {
      assertRefusal(err);
      assert.match(err.message, /"Spam" \(junk\)/);
      return true;
    });
    assert.equal(makeReq.mock.calls.length, 0);
  });

  it('refuses a role mailbox named by its raw id', async () => {
    const makeReq = stubNoWrite(client);
    await assert.rejects(() => client.addLabels('e1', ['mb-archive']), assertRefusal);
    assert.equal(makeReq.mock.calls.length, 0);
  });

  it('names every offending mailbox in one error, and each one once', async () => {
    // Same single-retry property the resolver's aggregate error has. 'mb-archive' and
    // 'Archive' are one mailbox named twice, so they are one entry, not two.
    const makeReq = stubNoWrite(client);
    await assert.rejects(
      () => client.addLabels('e1', ['mb-archive', 'Archive', 'Spam']),
      (err: Error) => {
        assert.match(err.message, /are folders in Fastmail's model, not labels/);
        assert.equal(err.message.match(/"Archive" \(archive\)/g)?.length, 1);
        assert.match(err.message, /"Spam" \(junk\)/);
        return true;
      },
    );
    assert.equal(makeReq.mock.calls.length, 0);
  });

  it('refuses on the namespace regardless of what the message is filed under', async () => {
    // The refusal does not depend on the message's filing: a message filed in Archive AND a
    // user label is refused just the same, before its filing is consulted.
    const makeReq = stubRemoval(client, { e1: { 'mb-archive': true, 'mb-receipts': true } });
    await assert.rejects(() => client.removeLabels('e1', ['archive', 'Receipts']), assertRefusal);
    assert.equal(issuedEmailSet(makeReq), false);
  });

  it('accepts the Inbox on add_labels, which is how a message returns to the Inbox', async () => {
    const makeReq = stubRequests(client, async () =>
      ({ methodResponses: [['Email/set', { updated: { e1: null } }, 'addLabels']] }));
    await client.addLabels('e1', ['inbox']);
    assert.equal(callArguments(makeReq)[0].methodCalls[0][1].update.e1['mailboxIds/mb-inbox'], true);
  });

  it('accepts the Inbox on remove_labels, which is exactly what archiving is', async () => {
    const makeReq = stubRemoval(client, { e1: { 'mb-inbox': true, 'mb-receipts': true } });
    await client.removeLabels('e1', ['inbox']);
    const update = setUpdateOf(makeReq);
    assert.equal(update.e1['mailboxIds/mb-inbox'], null);
    assert.equal(update.e1['mailboxIds/mb-receipts'], true); // the rest of the filing survives
  });

  it('accepts the Inbox on both bulk tools', async () => {
    const addReq = stubRequests(client, async () =>
      ({ methodResponses: [['Email/set', { updated: { e1: null, e2: null } }, 'bulkAddLabels']] }));
    await client.bulkAddLabels(['e1', 'e2'], ['inbox']);
    assert.equal(callArguments(addReq)[0].methodCalls[0][1].update.e2['mailboxIds/mb-inbox'], true);

    client = makeClient();
    stubMailboxes(client, LABEL_MAILBOXES);
    const removeReq = stubRemoval(client, {
      e1: { 'mb-inbox': true, 'mb-receipts': true },
      e2: { 'mb-inbox': true, 'mb-sent': true },
    });
    await client.bulkRemoveLabels(['e1', 'e2'], ['inbox']);
    const update = setUpdateOf(removeReq);
    assert.equal(update.e1['mailboxIds/mb-inbox'], null);
    assert.equal(update.e2['mailboxIds/mb-inbox'], null);
  });

  it('serves a user label untouched, rescue included', async () => {
    // The role refusal must not reach a label: a role-less mailbox is a label, and removing
    // a message's last one still files it in Archive rather than destroying it.
    const makeReq = stubRemoval(client, { e1: { 'mb-receipts': true } });
    const result = await client.removeLabels('e1', ['Receipts']);
    const update = setUpdateOf(makeReq);
    assert.equal(update.e1['mailboxIds/mb-receipts'], null);
    assert.equal(update.e1['mailboxIds/mb-archive'], true);
    assert.deepEqual(result.rescued, ['e1']);
  });

  it('accepts a role-less mailbox that merely LOOKS like a folder', async () => {
    // The test is the role, never the name: a user label someone called "Archive" carries no
    // role, so it is a label and is served. A name list would refuse it.
    client = makeClient();
    stubMailboxes(client, [INBOX_MAILBOX, ARCHIVE_MAILBOX, { id: 'mb-my-archive', name: 'Archive', parentId: 'mb-inbox' }]);
    const makeReq = stubRequests(client, async () =>
      ({ methodResponses: [['Email/set', { updated: { e1: null } }, 'addLabels']] }));
    await client.addLabels('e1', ['Inbox/Archive']); // the path form reaches the user label
    assert.equal(callArguments(makeReq)[0].methodCalls[0][1].update.e1['mailboxIds/mb-my-archive'], true);
  });
});

// The label arrays call the matcher directly rather than going through resolveMailbox, so
// the path form has to be asserted here too: a form accepted on move_email but not in a
// mailboxIds entry would be exactly the split vocabulary this server resolves against one
// matcher to avoid.
describe('label mailboxId resolution accepts a path, and reports failures in separate buckets', () => {
  let client: JmapClient;

  // Two "Receipts" folders under different parents, plus one unambiguous nested folder.
  const NESTED_LABEL_MAILBOXES = [
    ...DEFAULT_MAILBOXES,
    { id: 'mb-personal', name: 'Personal' },
    { id: 'mb-work', name: 'Work' },
    { id: 'mb-personal-receipts', name: 'Receipts', parentId: 'mb-personal' },
    { id: 'mb-work-receipts', name: 'Receipts', parentId: 'mb-work' },
  ];

  beforeEach(() => {
    client = makeClient();
    stubMailboxes(client, NESTED_LABEL_MAILBOXES);
  });

  it('resolves a full path given as a mailboxIds entry', async () => {
    const makeReq = stubRequests(client, async () =>
      ({ methodResponses: [['Email/set', { updated: { e1: null } }, 'addLabels']] }));
    await client.addLabels('e1', ['Work/Receipts']);
    const update = callArguments(makeReq)[0].methodCalls[0][1].update;
    assert.equal(update.e1['mailboxIds/mb-work-receipts'], true);
  });

  it('reports an ambiguous entry as ambiguous, never as "not found"', async () => {
    await assert.rejects(
      () => client.addLabels('e1', ['Receipts']),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /Ambiguous mailbox name\(s\)/);
        assert.match(err.message, /Personal\/Receipts, Work\/Receipts/);
        assert.doesNotMatch(err.message, /not found/);
        return true;
      },
    );
  });

  it('folds an ambiguous entry and a typo into ONE error, each in its own bucket', async () => {
    const makeReq = stubRequests(client, async () => { throw new Error('should not be called'); });
    await assert.rejects(
      () => client.addLabels('e1', ['Receipts', 'nope']),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /Mailbox\(es\) not found: "nope"\./);
        assert.match(err.message, /Ambiguous mailbox name\(s\)[^.]*"Receipts" matches Personal\/Receipts, Work\/Receipts/);
        return true;
      },
    );
    assert.equal(makeReq.mock.calls.length, 0); // still all-or-nothing
  });

  it('says when a bucket list was truncated, so a capped list never reads as complete', async () => {
    // 31 mailboxes sharing one name: the candidate list is capped at 30 and has to say so.
    const many = Array.from({ length: 31 }, (_, i) => [
      { id: `mb-p${i}`, name: `P${i}` },
      { id: `mb-r${i}`, name: 'Receipts', parentId: `mb-p${i}` },
    ]).flat();
    client = makeClient();
    stubMailboxes(client, many);
    await assert.rejects(
      () => client.addLabels('e1', ['Receipts']),
      (err: Error) => {
        assert.match(err.message, /Ambiguous mailbox name\(s\)/);
        assert.match(err.message, /…and 1 more/);
        return true;
      },
    );
  });

  it('reports a name/path collision in its own bucket, never as "not found"', async () => {
    // The label arrays inherit the matcher, so the collision has to reach a caller here too —
    // and in a bucket of its own, because its correction (an id) differs from both a typo's
    // and a duplicated name's.
    client = makeClient();
    stubMailboxes(client, [
      ...DEFAULT_MAILBOXES,
      { id: 'mb-literal', name: 'A/B' },
      { id: 'mb-a', name: 'A' },
      { id: 'mb-b', name: 'B', parentId: 'mb-a' },
    ]);
    const makeReq = stubRequests(client, async () => { throw new Error('should not be called'); });
    await assert.rejects(
      () => client.addLabels('e1', ['A/B', 'nope']),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /Mailbox\(es\) not found: "nope"\./);
        assert.match(
          err.message,
          /name a folder and describe a path to a different mailbox[^.]*"A\/B" matches folder named "A\/B" \(id: mb-literal\), nested folder A > B \(id: mb-b\)/,
        );
        assert.match(err.message, /retry with an id/);
        return true;
      },
    );
    assert.equal(makeReq.mock.calls.length, 0); // still all-or-nothing
  });

  it('reports an unwalkable path entry in its own bucket', async () => {
    client = makeClient();
    stubMailboxes(client, [...DEFAULT_MAILBOXES, ...LOOPED_TREE]);
    await assert.rejects(
      () => client.addLabels('e1', ['A/B']),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /never reaches a top-level mailbox/);
        // The ENTRY, not just the surrounding prose: both halves of it, in the double quotes
        // the echo's neutralisation protects. Asserting the prose alone left the whole entry
        // free to render as nothing — the blocking id also appears in the "Valid:" hint, so
        // even naming it proved only that the hint had run.
        assert.match(err.message, /"A\/B" \(blocked by mailbox "mb-loop-a"\)/);
        return true;
      },
    );
  });
});
