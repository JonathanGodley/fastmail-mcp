import { describe, it, beforeEach } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import type { JmapRequest } from './jmap-protocol.js';
import { InvalidInputError } from './coerce.js';
import { stubRequests } from './testing/jmap-client-request-helpers.js';
import { makeClient } from './testing/jmap-client-mailbox-helpers.js';
import { ARCHIVE_MAILBOXES, email, stubArchive, writtenUpdate } from './testing/jmap-client-archive-helpers.js';

describe('archiveEmails', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  // ---- failing closed on the reads ----

  it('fails closed when Mailbox/get errors', async () => {
    stubArchive(client, {
      readResponse: {
        methodResponses: [
          ['error', { type: 'serverFail' }, 'mailboxes'],
          ['Email/get', { list: [email('e1', 'mb-inbox')] }, 'emails'],
        ],
      },
    });

    // A predicate, not a bare rejects: without one this passes on ANY throw, including a
    // TypeError from a refactor that broke the call before it ever reached the guard.
    await assert.rejects(
      () => client.archiveEmails(['e1']),
      (err: Error) => {
        assert.match(err.message, /JMAP error: serverFail/);
        return true;
      },
    );
  });

  it('fails closed when Mailbox/get succeeds with an EMPTY list', async () => {
    // The shape getListResult cannot distinguish from a real answer. Left unchecked it
    // would produce the confidently wrong "this account has no inbox-role mailbox".
    stubArchive(client, { mailboxes: [], emails: [email('e1', 'mb-inbox')] });

    await assert.rejects(
      () => client.archiveEmails(['e1']),
      (err: Error) => {
        assert.ok(!(err instanceof InvalidInputError));
        assert.match(err.message, /mailboxes/);
        return true;
      },
    );
  });

  it('fails closed when Email/get errors', async () => {
    stubArchive(client, {
      readResponse: {
        methodResponses: [
          ['Mailbox/get', { list: ARCHIVE_MAILBOXES }, 'mailboxes'],
          ['error', { type: 'serverFail' }, 'emails'],
        ],
      },
    });

    await assert.rejects(
      () => client.archiveEmails(['e1']),
      (err: Error) => {
        assert.match(err.message, /JMAP error: serverFail/);
        return true;
      },
    );
  });

  it('fails closed on an id the server accounted for in NEITHER list nor notFound', async () => {
    stubArchive(client, { emails: [email('e1', 'mb-inbox')], notFound: [] });

    await assert.rejects(
      () => client.archiveEmails(['e1', 'ghost']),
      (err: Error) => {
        assert.match(err.message, /ghost/);
        assert.match(err.message, /Nothing was archived/);
        return true;
      },
    );
  });

  it('reports a message returned WITHOUT mailboxIds as failed, never as already archived', async () => {
    // mailboxIds is requested explicitly, so this is a non-compliant server. The danger is
    // that the obvious `Object.keys(email.mailboxIds || {})` default reads as an EMPTY
    // membership, which has no Inbox and no refusing role — so the message would take the
    // notInInbox branch and be reported as "already archived, nothing to do". That is a
    // confident success statement about filing this server never saw.
    const makeReq = stubArchive(client, {
      emails: [{ id: 'e1' }, email('e2', 'mb-inbox', 'mb-label')],
    });

    const result = await client.archiveEmails(['e1', 'e2']);

    const bad = result.results.find(r => r.id === 'e1')!;
    assert.equal(bad.action, 'failed');
    assert.match(bad.reason!.description!, /mailboxIds/);
    assert.equal(result.counts.notInInbox, 0);
    assert.equal(result.counts.failed, 1);
    // The unreadable id never reaches the write, and its sibling is still served.
    const update = writtenUpdate(makeReq);
    assert.deepEqual(Object.keys(update), ['e2']);
    assert.equal(result.results.find(r => r.id === 'e2')!.action, 'removedFromInbox');
  });

  // The other three shapes an unreadable filing arrives in. Each is a separate guard, and
  // each fails the same way if it is dropped: no Inbox and no refusing role means
  // decideArchiveBranch answers notInInbox, and the tool reports "already archived, nothing
  // to do" about filing it never learned.
  for (const [label, filing] of [
    ['an ARRAY (typeof [] is "object", so a plain typeof test passes it through)', ['mb-inbox', 'mb-label']],
    ['an EMPTY map (a message is always filed somewhere, so {} is a server fault)', {}],
    ['a map whose only entries are FALSE', { 'mb-inbox': false }],
  ] as [string, any][]) {
    it(`reports a message whose mailboxIds is ${label} as failed`, async () => {
      const makeReq = stubArchive(client, { emails: [{ id: 'e1', mailboxIds: filing }] });

      const result = await client.archiveEmails(['e1']);

      assert.equal(result.results[0].action, 'failed');
      assert.equal(result.counts.notInInbox, 0);
      assert.equal(writtenUpdate(makeReq), undefined, 'nothing may be written for it');
      // The reason has to be true of the shape that produced it. An array and a false-valued
      // map both HAVE the property, so the absent-property sentence would send a reader
      // looking for something that is there.
      assert.doesNotMatch(result.results[0].reason!.description!, /without a mailboxIds property/);
    });
  }

  it('carries the "Nothing was archived" tell when the read itself errors', async () => {
    // The tool description tells a caller to key off that phrase to decide whether to re-read
    // the messages. A method-level error entry is the commonest way the read fails, and it
    // throws from getMethodResult with no tell of its own — so a caller reading its absence
    // as "the write may have happened" would re-read for nothing, or worse, trust a stale
    // picture. The server's own diagnosis has to survive alongside it.
    stubArchive(client, {
      readResponse: {
        methodResponses: [
          ['error', { type: 'serverFail' }, 'mailboxes'],
          ['Email/get', { list: [], notFound: [] }, 'emails'],
        ],
      },
    });

    await assert.rejects(client.archiveEmails(['e1']), (err: Error) => {
      assert.match(err.message, /serverFail/);
      assert.match(err.message, /Nothing was archived\./);
      return true;
    });
  });

  it('aborts the whole batch when the Email/set itself fails, rather than bucketing the ids', async () => {
    // The fourth abort, and the only one that fires AFTER the write was dispatched — so it is
    // the one whose caller instruction differs ("re-read rather than assume nothing changed").
    // Degrading it into per-message buckets would state an outcome for ids whose outcome
    // nothing observed.
    stubRequests(client, async (request: JmapRequest) => {
      if (request.methodCalls[0][0] === 'Mailbox/get') {
        return {
          methodResponses: [
            ['Mailbox/get', { list: ARCHIVE_MAILBOXES }, 'mailboxes'],
            ['Email/get', { list: [email('e1', 'mb-inbox', 'mb-label')], notFound: [] }, 'emails'],
          ],
        };
      }
      return { methodResponses: [['error', { type: 'serverFail' }, 'archiveEmails']] };
    });

    await assert.rejects(client.archiveEmails(['e1']), /serverFail/);
  });

  it('does not read a set-error out of a non-object notUpdated', async () => {
    // typeof is not enough on its own: for a STRING, hasOwnProperty.call('oops', '0') is true,
    // so an id of "0" reads a character out of it as a set-error and a write the server
    // confirmed in `updated` comes back reported as failed.
    stubArchive(client, {
      emails: [email('0', 'mb-inbox', 'mb-label')],
      set: { updated: { '0': null }, notUpdated: 'oops' },
    });

    const result = await client.archiveEmails(['0']);

    assert.equal(result.results[0].action, 'removedFromInbox');
    assert.equal(result.counts.failed, 0);
  });

  it('reports an id the server listed in notUpdated with a null value as failed, not as unknown', async () => {
    // A null entry is still the server explicitly saying it did not update the record. Reading
    // the map by truthiness rather than by key presence drops it through to the
    // acknowledgement check, which then tells the caller nothing confirmed the outcome — about
    // an id whose outcome the server confirmed.
    stubArchive(client, {
      emails: [email('e1', 'mb-inbox', 'mb-label')],
      set: { updated: {}, notUpdated: { e1: null } },
    });

    const result = await client.archiveEmails(['e1']);

    assert.equal(result.results[0].action, 'failed');
    assert.ok(!result.results[0].reason?.outcomeUnknown, 'the outcome was reported, not withheld');
  });

  it('fails closed with the read-path message when notFound is not an array', async () => {
    // `notFound || []` lets a non-array through, and spreading it into a Set throws a bare
    // TypeError that surfaces as "object is not iterable" — the one read-path failure in this
    // method that would not tell the caller nothing was archived.
    stubArchive(client, {
      readResponse: {
        methodResponses: [
          ['Mailbox/get', { list: ARCHIVE_MAILBOXES }, 'mailboxes'],
          ['Email/get', { list: [], notFound: { e1: true } }, 'emails'],
        ],
      },
    });

    await assert.rejects(
      client.archiveEmails(['e1']),
      /neither a result nor a not-found entry.*Nothing was archived/s,
    );
  });

  it('does not read a set-error off Object.prototype for an id named after one', async () => {
    // Ids are caller-supplied strings. A bare `notUpdated[id]` lookup for an id of
    // "constructor" finds a function on the prototype chain and reports a set-error the
    // server never sent.
    stubArchive(client, {
      emails: [email('constructor', 'mb-inbox', 'mb-label')],
      set: { notUpdated: {} },
    });

    const result = await client.archiveEmails(['constructor']);

    assert.equal(result.results[0].action, 'removedFromInbox');
    assert.equal(result.counts.failed, 0);
  });

  it('writes an id of "__proto__" as an ordinary key instead of silently dropping it', async () => {
    // On a plain object, `update['__proto__'] = patch` invokes the prototype SETTER rather
    // than creating an own key. The entry vanishes from the write, no Email/set carries it,
    // and the id then gets reported as "acknowledged in neither map" — a statement about a
    // request the server was never sent.
    const makeReq = stubArchive(client, {
      emails: [email('__proto__', 'mb-inbox', 'mb-label')],
    });

    const result = await client.archiveEmails(['__proto__']);

    const update = writtenUpdate(makeReq);
    assert.deepEqual(Object.keys(update), ['__proto__']);
    assert.deepEqual(
      { ...update }['__proto__'],
      { 'mailboxIds/mb-inbox': null, 'mailboxIds/mb-label': true },
    );
    assert.equal(result.results[0].action, 'removedFromInbox');
    assert.equal(result.counts.failed, 0);
  });

  // ---- the never-throw report ----

  it('buckets an unknown id as notFound instead of throwing', async () => {
    const result = await (() => {
      stubArchive(client, { emails: [], notFound: ['bogus'] });
      return client.archiveEmails(['bogus']);
    })();

    assert.deepEqual(result.results, [{ id: 'bogus', action: 'notFound' }]);
    assert.equal(result.counts.notFound, 1);
  });

  it("routes Email/set's own notFound set-error to the notFound bucket, not failed", async () => {
    // Cyrus emits notFound for the empty-membership rejection too. One condition, one
    // answer — folding it into `failed` would give the same situation two names.
    stubArchive(client, {
      emails: [email('e1', 'mb-inbox')],
      set: { notUpdated: { e1: { type: 'notFound' } } },
    });

    const result = await client.archiveEmails(['e1']);

    assert.equal(result.results[0].action, 'notFound');
    assert.equal(result.counts.failed, 0);
  });

  it('buckets an operational set-error as failed, reporting the OBSERVED filing', async () => {
    stubArchive(client, {
      emails: [email('e1', 'mb-inbox', 'mb-label')],
      set: { notUpdated: { e1: { type: 'forbidden', description: 'mailbox is read-only' } } },
    });

    const result = await client.archiveEmails(['e1']);

    assert.deepEqual(result.results, [{
      id: 'e1',
      action: 'failed',
      mailboxes: ['Inbox', 'Gmail'],
      roles: ['inbox'],
      reason: { setErrorType: 'forbidden', description: 'mailbox is read-only' },
    }]);
  });

  it('reports a write the server acknowledged in neither map as failed, not as success', async () => {
    // RFC 8620 §5.3 requires every id in exactly one of updated/notUpdated, and Cyrus does
    // that, so this models a server that stopped honouring it. Reporting our own plan as the
    // outcome would state as fact something nothing confirmed.
    const makeReq = stubArchive(client, {
      emails: [email('e1', 'mb-inbox', 'mb-label')],
      set: { updated: {}, notUpdated: {} },
    });

    const result = await client.archiveEmails(['e1']);

    assert.ok(writtenUpdate(makeReq), 'the write was still issued');
    assert.equal(result.results[0].action, 'failed');
    assert.match(String(result.results[0].reason?.description), /neither/);
    // The filing reported is the pre-write observation, and the entry says so.
    assert.deepEqual(result.results[0].mailboxes, ['Inbox', 'Gmail']);
    assert.equal(result.counts.failed, 1);
    assert.equal(result.counts.removedFromInbox, 0);
  });
});
