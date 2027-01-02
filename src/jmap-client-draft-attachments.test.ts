import { describe, it, beforeEach } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { callArguments } from './testing/mock-calls.js';
import { stubRequests } from './testing/jmap-client-request-helpers.js';
import { draftFromCall, EXISTING_DRAFT, hashOf, makeClient, mockUpdate } from './testing/jmap-client-draft-helpers.js';

// ---------- outgoing attachments wired into createDraft ----------

describe('attachments on create', () => {
  it('createDraft places attachment parts in the email object (reply draft branch)', async () => {
    const client = makeClient();
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [['Email/set', { created: { draft: { id: 'email-42' } } }, 'createDraft']],
    }));
    const part = { blobId: 'b2', type: 'image/png', name: 'p.png', disposition: 'attachment' };
    await client.createDraft({ subject: 'Hello', attachments: [part] });
    const emailObj = callArguments(makeReq)[0].methodCalls[0][1].create.draft;
    assert.deepEqual(emailObj.attachments, [part]);
  });

  it('createDraft accepts an attachment-only draft (no to/subject/body) — attachments count as content', async () => {
    const client = makeClient();
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [['Email/set', { created: { draft: { id: 'email-43' } } }, 'createDraft']],
    }));
    const part = { blobId: 'b3', type: 'application/pdf', name: 'only.pdf', disposition: 'attachment' };
    const id = await client.createDraft({ attachments: [part] }); // must NOT throw the contentless guard
    assert.equal(id, 'email-43');
    assert.deepEqual(callArguments(makeReq)[0].methodCalls[0][1].create.draft.attachments, [part]);
  });

  it('createDraft still rejects a truly empty draft (no fields, no attachments)', async () => {
    const client = makeClient();
    await assert.rejects(
      () => client.createDraft({}),
      (err: Error) => {
        assert.match(err.message, /At least one of to, subject, textBody, htmlBody, or attachments/);
        // compose-path input reject → InvalidInputError → InvalidParams (#41)
        assert.equal(err.name, 'InvalidInputError');
        return true;
      },
    );
  });
});

// ---------- outgoing attachments: updateDraft append / remove / clear-all ----------

describe('updateDraft attachments', () => {
  let client: JmapClient;
  beforeEach(() => { client = makeClient(); });

  const NEW_PART = { blobId: 'new-blob', type: 'application/pdf', name: 'new.pdf', disposition: 'attachment' };

  const DRAFT_ONE_ATT = {
    ...EXISTING_DRAFT,
    attachments: [{ blobId: 'blob-att', type: 'application/pdf', name: 'doc.pdf', disposition: 'attachment', cid: null, partId: '3', size: 1234 }],
  };

  // Every other carry test stubs the Email/get RESPONSE, so all of them stay green if
  // someone drops a name from the REQUEST's properties list — the recreate would then
  // silently rebuild the draft without whatever was dropped. This pins the request side.
  it('asks the server for every property the faithful recreate carries', async () => {
    const makeReq = mockUpdate(client, DRAFT_ONE_ATT);
    await client.updateDraft('draft-1', { subject: 'New' });
    const [method, params] = callArguments(makeReq)[0].methodCalls[0];
    assert.equal(method, 'Email/get');
    for (const prop of [
      'attachments', 'inReplyTo', 'references', 'keywords', 'mailboxIds',
      'header:X-Forwarded-Message-Id:asMessageIds',
    ]) {
      assert.ok(params.properties.includes(prop), `Email/get must request '${prop}'`);
    }
    // Attachment metadata rides on bodyProperties, not properties — a carried part needs
    // its name/disposition, and the inline-image reject needs cid.
    for (const prop of ['blobId', 'type', 'name', 'disposition', 'cid']) {
      assert.ok(params.bodyProperties.includes(prop), `Email/get must request bodyProperty '${prop}'`);
    }
  });

  it('appends new parts, keeping carried attachments', async () => {
    const makeReq = mockUpdate(client, DRAFT_ONE_ATT);
    await client.updateDraft('draft-1', { attachments: [NEW_PART] });
    assert.deepEqual(draftFromCall(makeReq).attachments, [
      { blobId: 'blob-att', type: 'application/pdf', name: 'doc.pdf', disposition: 'attachment' },
      NEW_PART,
    ]);
  });

  it('removes a carried attachment by blobId', async () => {
    const makeReq = mockUpdate(client, DRAFT_ONE_ATT);
    await client.updateDraft('draft-1', { removeAttachments: ['blob-att'] });
    assert.equal(draftFromCall(makeReq).attachments, undefined);
  });

  it('removes a carried attachment by a unique name', async () => {
    const makeReq = mockUpdate(client, DRAFT_ONE_ATT);
    await client.updateDraft('draft-1', { removeAttachments: ['doc.pdf'] });
    assert.equal(draftFromCall(makeReq).attachments, undefined);
  });

  it('matches a stored name that carries surrounding whitespace', async () => {
    // BOTH sides of the comparison are trimmed, and the pair is what makes it safe. The
    // coercer trims the caller's ref so the three ways of writing a list agree, which on its
    // own would make ' doc.pdf ' unreachable — a caller could name it exactly and still be
    // told it matched nothing, with no spelling that works. Trimming the stored side too
    // restores it. Delete either half and this test fails.
    const paddedDraft = {
      ...EXISTING_DRAFT,
      attachments: [
        { blobId: 'b-pad', type: 'application/pdf', name: ' doc.pdf ', disposition: 'attachment', cid: null, partId: '3', size: 1 },
      ],
    };
    const makeReq = mockUpdate(client, paddedDraft);
    await client.updateDraft('draft-1', { removeAttachments: ['doc.pdf'] });
    assert.equal(draftFromCall(makeReq).attachments, undefined);
  });

  it('rejects a remove ref that matches nothing', async () => {
    mockUpdate(client, DRAFT_ONE_ATT);
    await assert.rejects(
      () => client.updateDraft('draft-1', { removeAttachments: ['nonexistent'] }),
      /matched no attachment/,
    );
  });

  it('rejects an ambiguous remove-by-name (more than one match)', async () => {
    const dupDraft = {
      ...EXISTING_DRAFT,
      attachments: [
        { blobId: 'b1', type: 'application/pdf', name: 'dup.pdf', disposition: 'attachment', cid: null, partId: '3', size: 1 },
        { blobId: 'b2', type: 'application/pdf', name: 'dup.pdf', disposition: 'attachment', cid: null, partId: '4', size: 2 },
      ],
    };
    mockUpdate(client, dupDraft);
    await assert.rejects(
      () => client.updateDraft('draft-1', { removeAttachments: ['dup.pdf'] }),
      /matches 2 attachments by name/,
    );
  });

  it('never matches a null-named attachment by name (and removes the named one only)', async () => {
    const mixedDraft = {
      ...EXISTING_DRAFT,
      attachments: [
        { blobId: 'b-null', type: 'application/octet-stream', name: null, disposition: 'attachment', cid: null, partId: '3', size: 1 },
        { blobId: 'b-real', type: 'application/pdf', name: 'real.pdf', disposition: 'attachment', cid: null, partId: '4', size: 2 },
      ],
    };
    const makeReq = mockUpdate(client, mixedDraft);
    await client.updateDraft('draft-1', { removeAttachments: ['real.pdf'] });
    assert.deepEqual(draftFromCall(makeReq).attachments, [
      { blobId: 'b-null', type: 'application/octet-stream', disposition: 'attachment' },
    ]);
  });

  it('clears all attachments on clearFields:["attachments"]', async () => {
    const makeReq = mockUpdate(client, DRAFT_ONE_ATT);
    await client.updateDraft('draft-1', { clearFields: ['attachments'] });
    assert.equal(draftFromCall(makeReq).attachments, undefined);
  });

  it('rejects attachments + clearFields:["attachments"] together (conflict)', async () => {
    mockUpdate(client, DRAFT_ONE_ATT);
    await assert.rejects(
      () => client.updateDraft('draft-1', { attachments: [NEW_PART], clearFields: ['attachments'] }),
      /cannot both set and clear attachments/,
    );
  });

  it('leaves a body-less draft body-invariant on an attachment-only edit (no no-body throw)', async () => {
    const bodyless = { ...EXISTING_DRAFT, textBody: null, htmlBody: null, bodyValues: {} };
    const makeReq = mockUpdate(client, bodyless);
    const result = await client.updateDraft('draft-1', { attachments: [NEW_PART] });
    assert.equal(result.id, 'draft-2');
    const draft = draftFromCall(makeReq);
    assert.deepEqual(draft.attachments, [NEW_PART]);
    assert.equal(draft.textBody, undefined);
    assert.equal(draft.htmlBody, undefined);
  });

  it('still throws the no-body error when the last body is cleared alongside an attachments change', async () => {
    mockUpdate(client, DRAFT_ONE_ATT); // text-only draft with one attachment
    await assert.rejects(
      () => client.updateDraft('draft-1', { attachments: [NEW_PART], clearFields: ['textBody'], bodyHash: hashOf(DRAFT_ONE_ATT) }),
      /a draft needs a body/,
    );
  });
});
