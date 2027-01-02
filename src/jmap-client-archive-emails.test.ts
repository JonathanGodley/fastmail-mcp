import { describe, it, beforeEach } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { InvalidInputError } from './coerce.js';
import { callArguments } from './testing/mock-calls.js';
import { decideArchiveBranch } from './jmap-archive-rules.js';
import {
  ARCHIVE_MAILBOX, DRAFTS_MAILBOX, INBOX_MAILBOX, JUNK_MAILBOX, makeClient, SENT_MAILBOX, TRASH_MAILBOX,
} from './testing/jmap-client-mailbox-helpers.js';
import {
  ARCHIVE_MAILBOXES, email, LABEL_MAILBOX, SCHEDULED_MAILBOX, SNOOZED_MAILBOX, stubArchive, writtenUpdate,
} from './testing/jmap-client-archive-helpers.js';

// ---------- archiveEmails ----------

describe('archiveEmails', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('removes the Inbox and KEEPS other filing, without adding Archive', async () => {
    // Measured against the live Fastmail client: a message in Inbox + a label comes out
    // holding the label alone. A whole-value mailboxIds replace destroys the label.
    const makeReq = stubArchive(client, { emails: [email('e1', 'mb-inbox', 'mb-label')] });

    const result = await client.archiveEmails(['e1']);

    assert.deepEqual(result.results, [{ id: 'e1', action: 'removedFromInbox', mailboxes: ['Gmail'] }]);
    assert.deepEqual(writtenUpdate(makeReq).e1, {
      'mailboxIds/mb-inbox': null,
      'mailboxIds/mb-label': true,
    });
  });

  it('moves an Inbox-ONLY message to Archive', async () => {
    const makeReq = stubArchive(client, { emails: [email('e1', 'mb-inbox')] });

    const result = await client.archiveEmails(['e1']);

    assert.deepEqual(result.results, [
      { id: 'e1', action: 'movedToArchive', mailboxes: ['Archive'], roles: ['archive'] },
    ]);
    assert.deepEqual(writtenUpdate(makeReq).e1, {
      'mailboxIds/mb-inbox': null,
      'mailboxIds/mb-archive': true,
    });
  });

  it('reports a message already out of the Inbox as a no-op and writes NOTHING', async () => {
    const makeReq = stubArchive(client, { emails: [email('e1', 'mb-label')] });

    const result = await client.archiveEmails(['e1']);

    assert.deepEqual(result.results, [{ id: 'e1', action: 'notInInbox', mailboxes: ['Gmail'] }]);
    assert.equal(writtenUpdate(makeReq), undefined, 'a no-op must not issue an Email/set');
    assert.equal(makeReq.mock.callCount(), 1, 'and must not cost a second round trip');
  });

  it('keeps the Inbox test FIRST: an Inbox+Trash message is archived, keeping Trash and gaining nothing', async () => {
    // Measured: the client offers Archive on a message viewed from the Inbox even when it
    // also carries Trash. Nothing is added to rescue it — that would be a
    // destructive-destination guard this codebase deliberately does not have anywhere.
    // This is the case a later "surely we should not leave it only in Trash" tidy-up would
    // most plausibly break.
    const makeReq = stubArchive(client, { emails: [email('e1', 'mb-inbox', 'mb-trash')] });

    const result = await client.archiveEmails(['e1']);

    assert.deepEqual(result.results, [
      { id: 'e1', action: 'removedFromInbox', mailboxes: ['Trash'], roles: ['trash'] },
    ]);
    assert.deepEqual(writtenUpdate(makeReq).e1, {
      'mailboxIds/mb-inbox': null,
      'mailboxIds/mb-trash': true,
    });
  });

  for (const [role, mailbox] of [
    ['trash', TRASH_MAILBOX], ['junk', JUNK_MAILBOX], ['drafts', DRAFTS_MAILBOX],
    ['scheduled', SCHEDULED_MAILBOX], ['sent', SENT_MAILBOX], ['snoozed', SNOOZED_MAILBOX],
  ] as const) {
    it(`refuses a message in ${role}, which the Fastmail client offers no Archive action for`, async () => {
      const makeReq = stubArchive(client, { emails: [email('e1', mailbox.id)] });

      const result = await client.archiveEmails(['e1']);

      assert.deepEqual(result.results, [
        { id: 'e1', action: 'refused', mailboxes: [mailbox.name], roles: [role], reason: { role } },
      ]);
      assert.equal(writtenUpdate(makeReq), undefined, 'a refusal must not write');
    });
  }

  it('picks the refusal role deterministically when a message is in two of them', async () => {
    // Real on this account: messages filed in both Snoozed and Sent. The constant's fixed
    // order decides, so the reported role does not depend on mailboxIds key order.
    stubArchive(client, { emails: [email('e1', 'mb-snoozed', 'mb-sent')] });
    const first = await client.archiveEmails(['e1']);

    client = makeClient();
    stubArchive(client, { emails: [email('e2', 'mb-sent', 'mb-snoozed')] });
    const second = await client.archiveEmails(['e2']);

    assert.equal(first.results[0].reason?.role, 'sent');
    assert.equal(second.results[0].reason?.role, 'sent');
  });

  it('does NOT refuse a user folder merely NAMED "Trash" when it carries no role', async () => {
    // The resolve-by-role rule, from the refusal side: a folder anyone can create must not
    // acquire a system mailbox's behaviour by wearing its name.
    stubArchive(client, {
      mailboxes: [INBOX_MAILBOX, ARCHIVE_MAILBOX, { id: 'mb-fake-trash', name: 'Trash', role: null }],
      emails: [email('e1', 'mb-fake-trash')],
    });

    const result = await client.archiveEmails(['e1']);

    assert.equal(result.results[0].action, 'notInInbox');
  });

  it('treats a role outside the measured refusal set as an ordinary no-op', async () => {
    // memos is a real role on this account and was never measured, so it must fall through
    // rather than be guessed into the refusal set from its name.
    stubArchive(client, { emails: [email('e1', 'mb-memos')] });

    const result = await client.archiveEmails(['e1']);

    assert.deepEqual(result.results, [
      { id: 'e1', action: 'notInInbox', mailboxes: ['Notes'], roles: ['memos'] },
    ]);
  });

  it('reports an Inbox+Archive message as removedFromInbox but still IN Archive', async () => {
    // Why a caller must read roles rather than the branch name: this took the branch whose
    // name says Archive was not added, and it is in Archive.
    const result = await (() => {
      stubArchive(client, { emails: [email('e1', 'mb-inbox', 'mb-archive')] });
      return client.archiveEmails(['e1']);
    })();

    assert.equal(result.results[0].action, 'removedFromInbox');
    assert.ok(result.results[0].roles?.includes('archive'));
  });

  it('surfaces an unresolvable mailbox id rather than dropping the location silently', async () => {
    stubArchive(client, { emails: [email('e1', 'mb-inbox', 'mb-vanished')] });

    const result = await client.archiveEmails(['e1']);

    assert.deepEqual(result.results, [
      { id: 'e1', action: 'removedFromInbox', mailboxes: [], unresolvedMailboxIds: ['mb-vanished'] },
    ]);
  });

  it('returns results in the caller\'s order, whatever order the server answered in', async () => {
    // The type doc promises caller order with first occurrence winning, and a caller
    // zipping this against its own input array depends on it. Email/get is free to return
    // its list in any order (RFC 8621 puts no ordering on it), so this is not implied by
    // the request.
    stubArchive(client, {
      emails: [
        email('c', 'mb-label'),
        email('a', 'mb-inbox', 'mb-label'),
        email('b', 'mb-trash'),
      ],
    });

    const result = await client.archiveEmails(['a', 'b', 'c', 'a']);

    assert.deepEqual(result.results.map(r => r.id), ['a', 'b', 'c']);
  });

  // The destination is resolved by ROLE and never by name. This is the security property the
  // whole tool leans on — a caller, or text a model merely read, can create a mailbox NAMED
  // "archive", while a role is assigned by the server and cannot be minted that way — and it
  // is exactly what is lost if someone ever "simplifies" findByExactRole into a name lookup.
  it('files into the mailbox carrying the archive ROLE, not a folder merely NAMED "Archive"', async () => {
    const makeReq = stubArchive(client, {
      // The decoy is FIRST. Behind the real Archive it discriminates nothing: a name lookup
      // would find the role-carrying mailbox anyway and the assertion below would still pass,
      // so the test would go green against exactly the change it exists to catch.
      mailboxes: [{ id: 'mb-decoy', name: 'Archive', role: null }, ...ARCHIVE_MAILBOXES],
      emails: [email('e1', 'mb-inbox')],
    });

    const result = await client.archiveEmails(['e1']);

    assert.equal(result.results[0].action, 'movedToArchive');
    assert.deepEqual(writtenUpdate(makeReq).e1, {
      'mailboxIds/mb-inbox': null,
      'mailboxIds/mb-archive': true,
    });
  });

  it('refuses the batch rather than filing into a folder NAMED "Archive" when no mailbox carries the role', async () => {
    const makeReq = stubArchive(client, {
      mailboxes: [INBOX_MAILBOX, { id: 'mb-decoy', name: 'Archive', role: null }],
      emails: [email('e1', 'mb-inbox')],
    });

    await assert.rejects(client.archiveEmails(['e1']), /no mailbox with the archive role/);
    assert.equal(writtenUpdate(makeReq), undefined, 'the decoy folder must never be written to');
  });

  it('treats a role mailbox with no usable id as absent, rather than writing "mailboxIds/undefined"', async () => {
    // findByExactRole matches on role AND a usable id. Without the id half, this record
    // satisfies a bare truthiness test and the patch key becomes the literal string
    // "mailboxIds/undefined" — a silently corrupt write, which is far worse for the caller
    // than the rejection they get instead.
    const makeReq = stubArchive(client, {
      mailboxes: [INBOX_MAILBOX, { name: 'Archive', role: 'archive' }],
      emails: [email('e1', 'mb-inbox')],
    });

    await assert.rejects(client.archiveEmails(['e1']), /no mailbox with the archive role/);
    assert.equal(writtenUpdate(makeReq), undefined);
  });

  it('never re-asserts a mailbox whose membership value was false', async () => {
    // Every writing branch RE-ASSERTS the memberships it read, so reading keys wholesale
    // instead of truthy values would write `mailboxIds/mb-label: true` for an entry that says
    // the message is NOT in that mailbox — filing it somewhere it never was, which is the one
    // thing this tool promises never to do. Deleting the truthy filter leaves every other
    // assertion in this file green.
    const makeReq = stubArchive(client, {
      emails: [{ id: 'e1', mailboxIds: { 'mb-inbox': true, 'mb-label': false } }],
    });

    const result = await client.archiveEmails(['e1']);

    // Inbox was its only real membership, so it is an Inbox-only message: it moves to Archive.
    assert.equal(result.results[0].action, 'movedToArchive');
    assert.deepEqual(writtenUpdate(makeReq).e1, {
      'mailboxIds/mb-inbox': null,
      'mailboxIds/mb-archive': true,
    });
  });

  // ---- the two role guards ----

  it('throws a plain Error when the account has no inbox-role mailbox', async () => {
    // Not InvalidInputError: unlike a missing Archive there is no substitute call the
    // caller could make instead, so this is not caller-fixable.
    //
    // A folder NAMED "Inbox" is in the fixture and must not rescue it. The Inbox is resolved
    // by role for the same reason Archive is, and this hard error is the natural place for a
    // later "just fall back to the folder called Inbox" edit — which would hand a mailbox
    // anyone can create control over which messages this tool unfiles.
    stubArchive(client, {
      mailboxes: [ARCHIVE_MAILBOX, TRASH_MAILBOX, { id: 'mb-fake-inbox', name: 'Inbox', role: null }],
      emails: [email('e1', 'mb-archive')],
    });

    await assert.rejects(
      () => client.archiveEmails(['e1']),
      (err: Error) => {
        assert.ok(!(err instanceof InvalidInputError));
        assert.match(err.message, /inbox role/);
        return true;
      },
    );
  });

  it('rejects a missing archive role ONLY when a message actually needs Archive', async () => {
    const makeReq = stubArchive(client, {
      mailboxes: [INBOX_MAILBOX, LABEL_MAILBOX],
      emails: [email('e1', 'mb-inbox')],
    });

    await assert.rejects(
      () => client.archiveEmails(['e1']),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /archive role/);
        assert.match(err.message, /move_email/);
        // The guard rejects the WHOLE batch, so it has to say nothing was written — the three
        // sibling guards say the same, and a caller cannot otherwise tell a pre-write refusal
        // from one that stopped halfway.
        assert.match(err.message, /Nothing was archived\./);
        return true;
      },
    );
    assert.equal(writtenUpdate(makeReq), undefined, 'the guard must reject before any write');
  });

  it('serves a batch that never needs Archive even with no archive-role mailbox', async () => {
    // An unconditional guard would reject this outright, and the call is perfectly
    // serviceable: nothing here reaches the Inbox-only branch.
    const makeReq = stubArchive(client, {
      mailboxes: [INBOX_MAILBOX, LABEL_MAILBOX],
      emails: [email('e1', 'mb-inbox', 'mb-label'), email('e2', 'mb-label')],
    });

    const result = await client.archiveEmails(['e1', 'e2']);

    assert.deepEqual(result.counts.removedFromInbox, 1);
    assert.deepEqual(result.counts.notInInbox, 1);
    assert.deepEqual(writtenUpdate(makeReq).e1, {
      'mailboxIds/mb-inbox': null,
      'mailboxIds/mb-label': true,
    });
  });

  it('counts every action and sums them to the number of DISTINCT ids', async () => {
    const makeReq = stubArchive(client, {
      emails: [
        email('a', 'mb-inbox'), email('b', 'mb-inbox', 'mb-label'),
        email('c', 'mb-label'), email('d', 'mb-trash'),
        email('e', 'mb-inbox'),
      ],
      notFound: ['f'],
      set: { notUpdated: { e: { type: 'forbidden' } } },
    });

    const result = await client.archiveEmails(['a', 'b', 'c', 'd', 'e', 'f', 'a']);

    assert.deepEqual(result.counts, {
      movedToArchive: 1, removedFromInbox: 1, notInInbox: 1, refused: 1, notFound: 1, failed: 1,
    });
    const sum = Object.values(result.counts).reduce((t, n) => t + n, 0);
    assert.equal(sum, 6, 'six distinct ids from seven inputs');
    assert.equal(result.results.length, 6);

    // The non-writing branches must stay OUT of an Email/set that IS being issued. The
    // refusal tests only prove no write happens when nothing writes at all, so nothing else
    // pins the branch filter in a mixed batch — and breaking it would write silently.
    assert.deepEqual(
      Object.keys(writtenUpdate(makeReq)).sort(),
      ['a', 'b', 'e'],
      'only the two writing branches (plus the one that failed at the server) are sent',
    );
  });

  it('collapses duplicate ids before the read', async () => {
    const makeReq = stubArchive(client, { emails: [email('e1', 'mb-inbox')] });

    await client.archiveEmails(['e1', 'e1', 'e1']);

    assert.deepEqual(callArguments(makeReq, 0)[0].methodCalls[1][1].ids, ['e1']);
  });

  it('writes both patch shapes in ONE Email/set for a mixed batch', async () => {
    const makeReq = stubArchive(client, {
      emails: [email('a', 'mb-inbox'), email('b', 'mb-inbox', 'mb-label')],
    });

    await client.archiveEmails(['a', 'b']);

    const setCalls = [];
    for (let i = 0; i < makeReq.mock.callCount(); i++) {
      const call = callArguments(makeReq, i)[0];
      if (call.methodCalls[0][0] === 'Email/set') setCalls.push(call);
    }
    assert.equal(setCalls.length, 1, 'one write for the whole batch');
    // Spread before comparing: the update map is built with Object.create(null) so that an
    // id of "__proto__" becomes an ordinary key instead of invoking the prototype setter,
    // and deepEqual compares prototypes. The keys and values are what this pins.
    assert.deepEqual({ ...setCalls[0].methodCalls[0][1].update }, {
      a: { 'mailboxIds/mb-inbox': null, 'mailboxIds/mb-archive': true },
      b: { 'mailboxIds/mb-inbox': null, 'mailboxIds/mb-label': true },
    });
  });

  it('never mixes a bare mailboxIds with mailboxIds/ patch keys in one update', async () => {
    // Cyrus's patch-key loop lives inside the `mailboxids == NULL` branch
    // (imap/jmap_mail.c:11760-11773) and there is no prefix-collision check — RFC 8620
    // section 5.3 is an explicit TODO at jmap_util.c:136-139 — so an update carrying both
    // would silently apply only the whole-value half and still report success. This pins
    // OUR side of that.
    const makeReq = stubArchive(client, {
      emails: [email('a', 'mb-inbox'), email('b', 'mb-inbox', 'mb-label'), email('c', 'mb-label')],
    });

    await client.archiveEmails(['a', 'b', 'c']);

    for (const patch of Object.values(writtenUpdate(makeReq)) as Record<string, any>[]) {
      assert.ok(!('mailboxIds' in patch), 'no whole-value key');
      assert.ok(Object.keys(patch).every(k => k.startsWith('mailboxIds/')), 'patch keys only');
      assert.ok(!('keywords' in patch), 'no keyword is written');
    }
  });

  it('requests only the properties it reads, in one batch of two', async () => {
    const makeReq = stubArchive(client, { emails: [email('e1', 'mb-label')] });

    await client.archiveEmails(['e1']);

    const methodCalls = callArguments(makeReq, 0)[0].methodCalls;
    assert.equal(methodCalls.length, 2);
    assert.deepEqual(methodCalls[0][1].properties, ['id', 'name', 'role']);
    assert.deepEqual(methodCalls[1][1].properties, ['id', 'mailboxIds']);
  });
});

describe('decideArchiveBranch', () => {
  const roles = new Map<string, string | null>([
    ['mb-inbox', 'inbox'], ['mb-trash', 'trash'], ['mb-label', null], ['mb-sent', 'sent'],
  ]);

  it('tests Inbox membership before the refusal set', () => {
    assert.deepEqual(decideArchiveBranch(['mb-inbox', 'mb-trash'], 'mb-inbox', roles), {
      branch: 'removedFromInbox',
      keptIds: ['mb-trash'],
    });
  });

  it('reports movedToArchive with no kept ids when the Inbox is the only membership', () => {
    assert.deepEqual(decideArchiveBranch(['mb-inbox'], 'mb-inbox', roles), {
      branch: 'movedToArchive',
      keptIds: [],
    });
  });

  it('refuses on a refusing role once the message has left the Inbox', () => {
    assert.deepEqual(decideArchiveBranch(['mb-sent'], 'mb-inbox', roles), {
      branch: 'refused',
      keptIds: [],
      refusingRole: 'sent',
    });
  });

  it('treats a message with NO memberships at all as not-in-Inbox rather than refused', () => {
    assert.deepEqual(decideArchiveBranch([], 'mb-inbox', roles), { branch: 'notInInbox', keptIds: [] });
  });
});
