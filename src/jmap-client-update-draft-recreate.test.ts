import { describe, it, beforeEach, mock } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { InvalidInputError } from './coerce.js';
import { callArguments } from './testing/mock-calls.js';
import { stubRequests } from './testing/jmap-client-request-helpers.js';
import { DRAFTS_MAILBOX } from './testing/jmap-client-mailbox-helpers.js';
import {
  draftFromCall, EXISTING_DRAFT, hashOf, MAILBOXES_WITH_TRASH, makeClient, mockUpdate, RICH_DRAFT,
} from './testing/jmap-client-draft-helpers.js';

// ---------- updateDraft ----------

describe('updateDraft', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  it('returns new email ID on success (create first, then dispose of the old draft)', async () => {
    const makeReq = mockUpdate(client, EXISTING_DRAFT);

    const result = await client.updateDraft('draft-1', { subject: 'New Subject' });
    assert.equal(result.id, 'draft-2');
    assert.equal(result.destroyedOldDraftId, 'draft-1');
    assert.equal(result.orphanedOldDraftId, undefined);

    // Three calls: Email/get, a create-ONLY Email/set, then the destroy.
    assert.equal(makeReq.mock.calls.length, 3);
    const createCall = callArguments(makeReq, 1)[0].methodCalls[0];
    assert.equal(createCall[0], 'Email/set');
    assert.equal(createCall[1].destroy, undefined); // create call must NOT also destroy
    assert.equal(createCall[1].update, undefined);  // nor touch the old draft
    assert.equal(createCall[1].create.draft.subject, 'New Subject');
    const disposeCall = callArguments(makeReq, 2)[0].methodCalls[0];
    assert.equal(disposeCall[0], 'Email/set');
    assert.equal(disposeCall[1].create, undefined); // dispose call must NOT also create
  });

  // ---- disposal of the replaced draft: destroyed, as Fastmail's own client does (#229) ----

  it('destroys the replaced draft, and only that draft, without moving it first', async () => {
    const makeReq = mockUpdate(client, EXISTING_DRAFT);

    const result = await client.updateDraft('draft-1', { subject: 'New Subject' });
    assert.equal(result.destroyedOldDraftId, 'draft-1');

    const disposeParams = callArguments(makeReq, 2)[0].methodCalls[0][1];
    assert.deepEqual(disposeParams.destroy, ['draft-1']);
    // No call anywhere in the exchange moves the replaced draft: nothing is left in Trash.
    for (const call of makeReq.mock.calls) {
      assert.equal(call.arguments[0].methodCalls[0][1].update, undefined);
    }
  });

  it('destroys the replaced draft on an account with no Trash mailbox', async () => {
    mockUpdate(client, EXISTING_DRAFT, [DRAFTS_MAILBOX]);

    const result = await client.updateDraft('draft-1', { subject: 'X' });
    assert.equal(result.id, 'draft-2');
    assert.equal(result.destroyedOldDraftId, 'draft-1');
    assert.equal(result.orphanedOldDraftId, undefined);
  });

  it('when the old draft is already gone (notFound): reports it vanished, not orphaned or destroyed', async () => {
    mock.method(client, 'getMailboxes', async () => MAILBOXES_WITH_TRASH);
    stubRequests(client, async (req: any) => {
      const [method, params] = req.methodCalls[0];
      if (method === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [EXISTING_DRAFT] }, 'getEmail']] };
      }
      if (params.create) {
        return { methodResponses: [['Email/set', { created: { draft: { id: 'draft-2' } } }, 'createDraft']] };
      }
      return { methodResponses: [['Email/set', { notDestroyed: { 'draft-1': { type: 'notFound' } } }, 'destroyOldDraft']] };
    });

    const result = await client.updateDraft('draft-1', { subject: 'X' });
    assert.equal(result.id, 'draft-2');
    assert.equal(result.vanishedOldDraftId, 'draft-1');
    assert.equal(result.destroyedOldDraftId, undefined);
    assert.equal(result.orphanedOldDraftId, undefined);
  });

  it('on a failed destroy (notDestroyed): surfaces the orphan + reason, does NOT throw', async () => {
    mock.method(client, 'getMailboxes', async () => MAILBOXES_WITH_TRASH);
    stubRequests(client, async (req: any) => {
      const [method, params] = req.methodCalls[0];
      if (method === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [EXISTING_DRAFT] }, 'getEmail']] };
      }
      if (params.create) {
        return { methodResponses: [['Email/set', { created: { draft: { id: 'draft-2' } } }, 'createDraft']] };
      }
      return { methodResponses: [['Email/set', { notDestroyed: { 'draft-1': { type: 'serverFail', description: 'busy' } } }, 'destroyOldDraft']] };
    });

    const result = await client.updateDraft('draft-1', { subject: 'X' });
    assert.equal(result.id, 'draft-2');
    assert.equal(result.destroyedOldDraftId, undefined);
    assert.equal(result.vanishedOldDraftId, undefined);
    assert.equal(result.orphanedOldDraftId, 'draft-1');
    assert.match(result.orphanedOldDraftReason!, /serverFail|busy/);
  });

  it('when the server reports the destroy in neither destroyed nor notDestroyed: orphaned, not assumed gone', async () => {
    mock.method(client, 'getMailboxes', async () => MAILBOXES_WITH_TRASH);
    stubRequests(client, async (req: any) => {
      const [method, params] = req.methodCalls[0];
      if (method === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [EXISTING_DRAFT] }, 'getEmail']] };
      }
      if (params.create) {
        return { methodResponses: [['Email/set', { created: { draft: { id: 'draft-2' } } }, 'createDraft']] };
      }
      // Neither list mentions draft-1: claiming it was deleted here would be a guess about
      // a draft that may still be sitting in Drafts.
      return { methodResponses: [['Email/set', { destroyed: [], notDestroyed: {} }, 'destroyOldDraft']] };
    });

    const result = await client.updateDraft('draft-1', { subject: 'X' });
    assert.equal(result.id, 'draft-2');
    assert.equal(result.destroyedOldDraftId, undefined);
    assert.equal(result.orphanedOldDraftId, 'draft-1');
    assert.match(result.orphanedOldDraftReason!, /did not report the delete/i);
  });

  it('when the destroy request throws: surfaces the orphan + reason, does NOT throw', async () => {
    mock.method(client, 'getMailboxes', async () => MAILBOXES_WITH_TRASH);
    stubRequests(client, async (req: any) => {
      const [method, params] = req.methodCalls[0];
      if (method === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [EXISTING_DRAFT] }, 'getEmail']] };
      }
      if (params.create) {
        return { methodResponses: [['Email/set', { created: { draft: { id: 'draft-2' } } }, 'createDraft']] };
      }
      throw new Error('network down');
    });

    const result = await client.updateDraft('draft-1', { subject: 'X' });
    assert.equal(result.id, 'draft-2');
    assert.equal(result.orphanedOldDraftId, 'draft-1');
    assert.match(result.orphanedOldDraftReason!, /network down/);
  });

  // ---- the saved draft's body sizes ----

  it('reports no body sizes on a metadata-only edit', async () => {
    mockUpdate(client, RICH_DRAFT);

    const result = await client.updateDraft('draft-1', { subject: 'New Subject' });
    assert.equal(result.savedBodies, undefined);
  });

  it('reports the saved sizes of an html-alone edit, marking the text part as derived', async () => {
    const makeReq = mockUpdate(client, RICH_DRAFT);

    const html = '<p>A new and rather longer html body</p>';
    const result = await client.updateDraft('draft-1', { htmlBody: html, bodyHash: hashOf(RICH_DRAFT) });
    // The size reported is the size of the text part actually sent, not of the old one.
    const sentText = draftFromCall(makeReq).bodyValues.text.value;
    assert.notEqual(sentText.length, 'The text'.length);
    assert.deepEqual(result.savedBodies, {
      htmlBodySize: html.length,
      textBodySize: sentText.length,
      textDerived: true,
    });
  });

  it('reports a text-only edit as text alone, not derived', async () => {
    mockUpdate(client, EXISTING_DRAFT);

    const result = await client.updateDraft('draft-1', { textBody: 'A new body', bodyHash: hashOf(EXISTING_DRAFT) });
    assert.deepEqual(result.savedBodies, { textBodySize: 'A new body'.length });
  });

  it('merges fields — preserves existing values for unspecified fields', async () => {
    const makeReq = stubRequests(client, async (req) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [EXISTING_DRAFT] }, 'getEmail']] };
      }
      return { methodResponses: [['Email/set', { created: { draft: { id: 'draft-2' } }, destroyed: ['draft-1'] }, 'updateDraft']] };
    });

    await client.updateDraft('draft-1', { subject: 'Updated' });

    const emailObj = callArguments(makeReq, 1)[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.to, [{ email: 'bob@example.com' }]);
    assert.equal(emailObj.subject, 'Updated');
  });

  it('refuses to edit a draft that is in Trash, naming where it is', async () => {
    mock.method(client, 'getMailboxes', async () => [
      DRAFTS_MAILBOX,
      { id: 'mb-trash', name: 'Trash "old"\nX', role: 'trash' },
    ]);
    const trashed = { ...EXISTING_DRAFT, mailboxIds: { 'mb-trash': true } };
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [['Email/get', { list: [trashed] }, 'getEmail']],
    }));

    await assert.rejects(
      () => client.updateDraft('draft-1', { subject: 'X' }),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /is in Trash, so it will not be edited/);
        // Through describeUntrusted: the name's own quote cannot close the quoted span.
        assert.match(err.message, /\(it is in: "Trash 'old'X"\)/);
        assert.equal(err.message.includes('\n'), false, err.message);
        assert.match(err.message, /Move it back to Drafts with move_email/);
        return true;
      },
    );
    // Nothing was written: the only request was the draft read.
    assert.equal(makeReq.mock.calls.length, 1);
  });

  it('lists every mailbox a trashed draft is filed in, naming the unnamed and the unknown by id', async () => {
    mock.method(client, 'getMailboxes', async () => [
      null,
      DRAFTS_MAILBOX,
      { id: 'mb-trash', name: 'Trash', role: 'trash' },
      { id: 'mb-blank', name: '' },
      { id: 'mb-space', name: '  ' },
    ]);
    const trashed = {
      ...EXISTING_DRAFT,
      mailboxIds: { 'mb-trash': true, 'mb-blank': true, 'mb-space': true, 'mb-gone': true, 'mb-drafts': false },
    };
    stubRequests(client, async () => ({ methodResponses: [['Email/get', { list: [trashed] }, 'getEmail']] }));
    await assert.rejects(
      () => client.updateDraft('draft-1', { subject: 'X' }),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError, err.message);
        assert.ok(err.message.includes(
          '(it is in: "Trash", unnamed mailbox (id: "mb-blank"), unnamed mailbox (id: "mb-space"), ' +
          'unknown mailbox (id: "mb-gone")).',
        ), err.message);
        return true;
      },
    );
  });

  it('edits a draft whose mailboxIds carry the Trash id with a value other than true', async () => {
    mockUpdate(client, { ...EXISTING_DRAFT, mailboxIds: { 'mb-drafts': true, 'mb-trash': false } });
    assert.equal((await client.updateDraft('draft-1', { subject: 'X' })).id, 'draft-2');
  });

  it('edits a draft filed in a mailbox that is neither Drafts nor Trash', async () => {
    const parked = { ...EXISTING_DRAFT, mailboxIds: { 'mb-parked': true } };
    const makeReq = mockUpdate(client, parked);
    assert.equal((await client.updateDraft('draft-1', { subject: 'X' })).id, 'draft-2');
    assert.deepEqual(callArguments(makeReq, 1)[0].methodCalls[0][1].create.draft.mailboxIds, { 'mb-parked': true });
  });

  it('edits a draft that is in Drafts alongside another mailbox', async () => {
    const alsoLabelled = { ...EXISTING_DRAFT, mailboxIds: { 'mb-drafts': true, 'mb-archive': true } };
    mockUpdate(client, alsoLabelled);
    assert.equal((await client.updateDraft('draft-1', { subject: 'X' })).id, 'draft-2');
  });

  it('rejects non-draft email', async () => {
    const nonDraft = { ...EXISTING_DRAFT, keywords: { $seen: true } };
    stubRequests(client, async () => ({
      methodResponses: [['Email/get', { list: [nonDraft] }, 'getEmail']],
    }));

    await assert.rejects(
      () => client.updateDraft('email-1', { subject: 'X' }),
      (err: Error) => {
        assert.match(err.message, /non-draft/i);
        return true;
      },
    );
  });

  it('throws when email not found', async () => {
    stubRequests(client, async () => ({
      methodResponses: [['Email/get', { list: [] }, 'getEmail']],
    }));

    await assert.rejects(
      () => client.updateDraft('missing-id', { subject: 'X' }),
      (err: Error) => {
        assert.match(err.message, /not found/i);
        return true;
      },
    );
  });

  it('throws on JMAP error during the create call', async () => {
    stubRequests(client, async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [EXISTING_DRAFT] }, 'getEmail']] };
      }
      return { methodResponses: [['error', { type: 'serverFail', description: 'oops' }, 'updateDraft']] };
    });

    await assert.rejects(
      () => client.updateDraft('draft-1', { subject: 'X' }),
      (err: Error) => {
        assert.match(err.message, /serverFail/);
        return true;
      },
    );
  });

  // Body extraction. Fixtures mirror real Fastmail
  // shapes captured live: a single-format draft aliases its one part into BOTH the
  // textBody and htmlBody lists; a dual-format draft has two distinct typed parts.
  // Assertions are on the recreate OUTPUT, whose bodyValues are re-keyed to 'text'/'html'.

  it('preserves a single text-only body without synthesising a phantom html part', async () => {
    const aliasedDraft = {
      ...EXISTING_DRAFT,
      textBody: [{ partId: '1', type: 'text/plain' }],
      htmlBody: [{ partId: '1', type: 'text/plain' }], // server aliases the one part into both lists
      bodyValues: { '1': { value: 'Plain only' } },
    };
    const makeReq = stubRequests(client, async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [aliasedDraft] }, 'getEmail']] };
      }
      return { methodResponses: [['Email/set', { created: { draft: { id: 'draft-2' } }, destroyed: ['draft-1'] }, 'updateDraft']] };
    });

    await client.updateDraft('draft-1', { subject: 'New subject' });

    const emailObj = callArguments(makeReq, 1)[0].methodCalls[0][1].create.draft;
    assert.equal(emailObj.htmlBody, undefined);
    assert.deepEqual(emailObj.bodyValues, { text: { value: 'Plain only' } });
  });

  // ---- faithful recreate: carry threading / attachments / keywords ----

  const DRAFT_WITH_EXTRAS = {
    ...EXISTING_DRAFT,
    keywords: { $draft: true, $flagged: true, 'custom-label': true },
    inReplyTo: ['<orig@example.com>'],
    references: ['<root@example.com>', '<orig@example.com>'],
    attachments: [
      { blobId: 'blob-att', type: 'application/pdf', name: 'doc.pdf', disposition: 'attachment', cid: null, partId: '3', size: 1234 },
    ],
  };

  it('carries inReplyTo/references/keywords/attachments through the recreate', async () => {
    const makeReq = mockUpdate(client, DRAFT_WITH_EXTRAS);
    await client.updateDraft('draft-1', { subject: 'New subject' });
    const draft = draftFromCall(makeReq);
    assert.deepEqual(draft.inReplyTo, ['<orig@example.com>']);
    assert.deepEqual(draft.references, ['<root@example.com>', '<orig@example.com>']);
    assert.equal(draft.keywords.$draft, true);
    assert.equal(draft.keywords.$flagged, true);
    assert.equal(draft.keywords['custom-label'], true);
    // attachments carried by blobId, whitelisted fields only (NO partId/size)
    assert.deepEqual(draft.attachments, [
      { blobId: 'blob-att', type: 'application/pdf', name: 'doc.pdf', disposition: 'attachment' },
    ]);
  });

  it('carries an embedded (cid:) image through a metadata edit unchanged', async () => {
    const inlineDraft = {
      ...EXISTING_DRAFT,
      attachments: [{ blobId: 'blob-img', type: 'image/png', disposition: 'inline', cid: 'img@x', name: null, partId: '2', size: 70 }],
    };
    const makeReq = mockUpdate(client, inlineDraft);
    await client.updateDraft('draft-1', { subject: 'X' });
    assert.deepEqual(draftFromCall(makeReq).attachments, [
      { blobId: 'blob-img', type: 'image/png', disposition: 'inline', cid: 'img@x' },
    ]);
  });

  it('carries a regular attachment that merely has a cid (disposition not inline)', async () => {
    const cidAttachDraft = {
      ...EXISTING_DRAFT,
      attachments: [{ blobId: 'blob-logo', type: 'image/png', disposition: 'attachment', cid: 'logo@x', name: 'logo.png', partId: '2', size: 99 }],
    };
    const makeReq = mockUpdate(client, cidAttachDraft);
    await client.updateDraft('draft-1', { subject: 'X' }); // not rejected
    assert.deepEqual(draftFromCall(makeReq).attachments, [
      { blobId: 'blob-logo', type: 'image/png', name: 'logo.png', disposition: 'attachment', cid: 'logo@x' },
    ]);
  });

  it('rejects editing a draft whose body carries a part the recreate cannot reproduce', async () => {
    const weirdDraft = {
      ...EXISTING_DRAFT,
      textBody: [{ partId: '1', type: 'text/calendar' }],
      htmlBody: null,
      bodyValues: { '1': { value: 'BEGIN:VCALENDAR' } },
    };
    mockUpdate(client, weirdDraft);
    await assert.rejects(
      () => client.updateDraft('draft-1', { subject: 'X' }),
      /body contains a part this server cannot carry.*text\/calendar.*Recreate it/s,
    );
  });

  it('does NOT reject a text-only draft aliased into both body lists (alias-aware)', async () => {
    const aliasedDraft = {
      ...EXISTING_DRAFT,
      textBody: [{ partId: '1', type: 'text/plain' }],
      htmlBody: [{ partId: '1', type: 'text/plain' }], // single part aliased into both lists
      bodyValues: { '1': { value: 'Plain only' } },
    };
    const makeReq = mockUpdate(client, aliasedDraft);
    await client.updateDraft('draft-1', { subject: 'New' }); // must not throw
    assert.equal(draftFromCall(makeReq).subject, 'New');
  });

  // ---- create-before-dispose ordering (data-loss prevention) ----

  it('on create failure: throws, disposes of nothing, leaves the old draft untouched', async () => {
    mock.method(client, 'getMailboxes', async () => MAILBOXES_WITH_TRASH);
    const makeReq = stubRequests(client, async (req: any) => {
      const [method, params] = req.methodCalls[0];
      if (method === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [EXISTING_DRAFT] }, 'getEmail']] };
      }
      if (params.create) {
        return { methodResponses: [['Email/set', { notCreated: { draft: { type: 'invalidProperties', description: 'bad blob' } } }, 'createDraft']] };
      }
      return { methodResponses: [['Email/set', { destroyed: ['draft-1'] }, 'destroyOldDraft']] };
    });
    await assert.rejects(
      () => client.updateDraft('draft-1', { subject: 'X' }),
      /Failed to create updated draft.*invalidProperties/s,
    );
    // Exactly 2 calls: Email/get + the failed create. The old draft must NEVER be moved.
    assert.equal(makeReq.mock.calls.length, 2);
    assert.ok(callArguments(makeReq, 1)[0].methodCalls[0][1].create);
  });

  it('on a transport error while disposing (after a good create): returns orphan warning, does NOT throw', async () => {
    mock.method(client, 'getMailboxes', async () => MAILBOXES_WITH_TRASH);
    stubRequests(client, async (req: any) => {
      const [method, params] = req.methodCalls[0];
      if (method === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [EXISTING_DRAFT] }, 'getEmail']] };
      }
      if (params.create) {
        return { methodResponses: [['Email/set', { created: { draft: { id: 'draft-2' } } }, 'createDraft']] };
      }
      throw new Error('network down');
    });
    const result = await client.updateDraft('draft-1', { subject: 'X' });
    assert.equal(result.id, 'draft-2');
    assert.equal(result.orphanedOldDraftId, 'draft-1');
    assert.match(result.orphanedOldDraftReason!, /network down/);
  });
});
