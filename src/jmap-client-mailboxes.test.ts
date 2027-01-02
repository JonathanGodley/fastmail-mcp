import { describe, it, beforeEach, mock } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { InvalidInputError } from './coerce.js';
import { callArguments } from './testing/mock-calls.js';
import { filterMailboxesByParent, filterTopLevelMailboxes } from './jmap-mailboxes.js';
import { stubMakeRequest, stubRequests } from './testing/jmap-client-request-helpers.js';
import {
  ARCHIVE_MAILBOX, DEFAULT_MAILBOXES, DRAFTS_MAILBOX, INBOX_MAILBOX, makeClient, stubMailboxes,
} from './testing/jmap-client-mailbox-helpers.js';

// ---------- getMailboxes ----------

describe('getMailboxes', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('returns list of mailboxes on valid response', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Mailbox/get', { list: [INBOX_MAILBOX, DRAFTS_MAILBOX] }, 'mailboxes'],
      ],
    });

    const mailboxes = await client.getMailboxes();
    assert.equal(mailboxes.length, 2);
    assert.equal(mailboxes[0].role, 'inbox');
    assert.equal(mailboxes[1].id, 'mb-drafts');
  });

  it('returns empty array when response list is missing', async () => {
    stubMakeRequest(client, {
      methodResponses: [
        ['Mailbox/get', {}, 'mailboxes'],
      ],
    });

    const mailboxes = await client.getMailboxes();
    assert.deepEqual(mailboxes, []);
  });
});

// ---------- getMailboxStats resolution ----------

describe('getMailboxStats resolution', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('resolves a named mailbox and reads stats off the fetched list', async () => {
    mock.method(client, 'getMailboxes', async () => [
      { id: 'mb-inbox', name: 'Inbox', role: 'inbox', totalEmails: 42, unreadEmails: 5, totalThreads: 30, unreadThreads: 3 },
    ]);
    const stats = await client.getMailboxStats('Inbox');
    assert.equal(stats.id, 'mb-inbox');
    assert.equal(stats.totalEmails, 42);
    assert.equal(stats.unreadEmails, 5);
  });

  it('throws InvalidInputError on an unknown mailbox', async () => {
    mock.method(client, 'getMailboxes', async () => [{ id: 'mb-inbox', name: 'Inbox', role: 'inbox' }]);
    await assert.rejects(
      () => client.getMailboxStats('nope'),
      (err: Error) => { assert.ok(err instanceof InvalidInputError); return true; },
    );
  });

  it('refuses a blank mailbox rather than returning every mailbox', async () => {
    mock.method(client, 'getMailboxes', async () => DEFAULT_MAILBOXES);
    for (const blank of ['', '  ']) {
      await assert.rejects(
        () => client.getMailboxStats(blank),
        (err: Error) => {
          assert.ok(err instanceof InvalidInputError);
          assert.match(err.message, /^mailbox cannot be blank; omit it to get the stats of every mailbox\.$/);
          return true;
        },
      );
    }
  });

  it('returns all mailboxes when no argument is given', async () => {
    mock.method(client, 'getMailboxes', async () => DEFAULT_MAILBOXES);
    const stats = await client.getMailboxStats();
    assert.ok(Array.isArray(stats));
    assert.equal(stats.length, DEFAULT_MAILBOXES.length);
  });
});

// ---------- filterMailboxesByParent ----------

describe('filterMailboxesByParent', () => {
  const TREE = [
    { id: 'mb-archive', name: 'Archive', role: 'archive' },
    { id: 'mb-2026', name: '2026', parentId: 'mb-archive' },
    { id: 'mb-2025', name: '2025', parentId: 'mb-archive' },
    { id: 'mb-q1', name: 'Q1', parentId: 'mb-2026' },
  ];

  it('returns the whole list when no parent is given', () => {
    assert.equal(filterMailboxesByParent(TREE).length, 4);
    assert.equal(filterMailboxesByParent(TREE, null as any).length, 4);
  });

  it('refuses a blank parent rather than reading it as no filter', () => {
    for (const blank of ['', '   ']) {
      assert.throws(
        () => filterMailboxesByParent(TREE, blank),
        (err: Error) => {
          assert.ok(err instanceof InvalidInputError);
          assert.match(err.message, /^parent cannot be blank; omit it to list every mailbox\.$/);
          return true;
        },
      );
    }
  });

  it('narrows to DIRECT children only, by any accepted parent form', () => {
    for (const form of ['mb-archive', 'archive', 'Archive']) {
      assert.deepEqual(filterMailboxesByParent(TREE, form).map(mb => mb.id), ['mb-2026', 'mb-2025'], form);
    }
    assert.deepEqual(filterMailboxesByParent(TREE, 'Archive/2026').map(mb => mb.id), ['mb-q1']);
  });

  it('rejects an unknown parent rather than listing everything', () => {
    assert.throws(() => filterMailboxesByParent(TREE, 'nope'), InvalidInputError);
  });
});

// ---------- filterTopLevelMailboxes ----------

describe('filterTopLevelMailboxes', () => {
  const TREE = [
    { id: 'mb-projects', name: 'Projects', parentId: null },
    { id: 'mb-alpha', name: 'Alpha', parentId: 'mb-projects' },
    { id: 'mb-inbox', name: 'Inbox', role: 'inbox' },
    { id: 'mb-receipts', name: 'Receipts', parentId: 'mb-inbox' },
    { id: 'mb-orphan', name: 'Orphan', parentId: 'mb-gone' },
  ];
  const ids = () => filterTopLevelMailboxes(TREE).map(mb => mb.id);

  it('keeps every mailbox whose parentId is null or absent', () => {
    for (const id of ['mb-projects', 'mb-inbox']) assert.ok(ids().includes(id), id);
  });

  it('drops an orphan, whose parent the account did not return', () => {
    assert.ok(!ids().includes('mb-orphan'), ids().join(', '));
  });

  it('drops a child of the Inbox', () => {
    assert.ok(!ids().includes('mb-receipts'), ids().join(', '));
  });
});

// ---------- createMailbox ----------

describe('createMailbox', () => {
  let client: JmapClient;

  const TREE = [
    ARCHIVE_MAILBOX,
    { id: 'mb-2026', name: '2026', parentId: 'mb-archive' },
  ];

  beforeEach(() => {
    client = makeClient();
  });

  function stubCreate(setResult: any = { created: { newMailbox: { id: 'mb-new' } } }) {
    stubMailboxes(client, TREE);
    return stubRequests(client, async () =>
      ({ methodResponses: [['Mailbox/set', setResult, 'createMailbox']] }));
  }

  function createArgs(makeReq: ReturnType<typeof stubRequests>) {
    return callArguments(makeReq)[0].methodCalls[0][1].create.newMailbox;
  }

  it('creates at the top level when no parent is given, and returns the mailbox with its path', async () => {
    const makeReq = stubCreate();
    const result = await client.createMailbox({ name: 'Receipts' });
    assert.deepEqual(createArgs(makeReq), { name: 'Receipts', parentId: null });
    assert.equal(result.mailbox.id, 'mb-new');
    assert.equal(result.mailbox.name, 'Receipts');
    assert.equal(result.path, 'Receipts');
  });

  it('resolves the parent by id, role, name or path', async () => {
    for (const [form, expectedParent, expectedPath] of [
      ['mb-archive', 'mb-archive', 'Archive/Receipts'],
      ['archive', 'mb-archive', 'Archive/Receipts'],
      ['Archive', 'mb-archive', 'Archive/Receipts'],
      ['Archive/2026', 'mb-2026', 'Archive/2026/Receipts'],
    ] as const) {
      client = makeClient();
      const makeReq = stubCreate();
      const result = await client.createMailbox({ name: 'Receipts', parent: form });
      assert.equal(createArgs(makeReq).parentId, expectedParent, form);
      assert.equal(result.path, expectedPath, form);
    }
  });

  it('rejects a name containing the path separator and points at the parent parameter', async () => {
    stubCreate();
    await assert.rejects(
      () => client.createMailbox({ name: 'Archive/Receipts' }),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /must not contain "\/"/);
        assert.match(err.message, /parent parameter/);
        return true;
      },
    );
  });

  it('rejects an empty name', async () => {
    stubCreate();
    await assert.rejects(() => client.createMailbox({ name: '   ' }), InvalidInputError);
  });

  it('rejects an unknown parent', async () => {
    stubCreate();
    await assert.rejects(() => client.createMailbox({ name: 'Receipts', parent: 'nope' }), InvalidInputError);
  });

  it('routes a caller-fixable set error to InvalidInputError, carrying the server reason', async () => {
    stubCreate({ notCreated: { newMailbox: { type: 'invalidProperties', description: 'name already in use' } } });
    await assert.rejects(
      () => client.createMailbox({ name: 'Receipts' }),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /Failed to create mailbox: invalidProperties/);
        assert.match(err.message, /name already in use/);
        return true;
      },
    );
  });

  it('routes an operational set error to a plain Error', async () => {
    stubCreate({ notCreated: { newMailbox: { type: 'forbidden' } } });
    await assert.rejects(
      () => client.createMailbox({ name: 'Receipts' }),
      (err: Error) => {
        assert.ok(!(err instanceof InvalidInputError));
        assert.match(err.message, /Failed to create mailbox: forbidden/);
        return true;
      },
    );
  });

  it('fails loudly when the server reports success but returns no id', async () => {
    stubCreate({ created: { newMailbox: {} } });
    await assert.rejects(() => client.createMailbox({ name: 'Receipts' }), /returned no mailbox id/);
  });

  it('returns the server created object untouched, alongside the merged mailbox', async () => {
    // `created` is what the raw path emits, so it must stay exactly what Mailbox/set sent
    // back (RFC 8620 §5.3: only the properties the server set) with nothing merged in.
    stubCreate({ created: { newMailbox: { id: 'mb-new', sortOrder: 7 } } });
    const result = await client.createMailbox({ name: 'Receipts' });
    assert.deepEqual(result.created, { id: 'mb-new', sortOrder: 7 });
    assert.equal(result.mailbox.name, 'Receipts');
    assert.equal(result.mailbox.parentId, null);
  });

  it('omits path rather than fabricating one when the parent has no computable path', async () => {
    // The parent sits in a loop, so no root-anchored path exists for it. Concatenating the
    // leaf onto its bare name would produce a plausible string that does not resolve.
    client = makeClient();
    stubMailboxes(client, [
      { id: 'mb-loop-a', name: 'Loop', parentId: 'mb-loop-b' },
      { id: 'mb-loop-b', name: 'Other', parentId: 'mb-loop-a' },
    ]);
    stubRequests(client, async () =>
      ({ methodResponses: [['Mailbox/set', { created: { newMailbox: { id: 'mb-new' } } }, 'createMailbox']] }));
    const result = await client.createMailbox({ name: 'Receipts', parent: 'mb-loop-a' });
    assert.equal(result.path, undefined);
    assert.equal(result.mailbox.parentId, 'mb-loop-a');
  });
});
