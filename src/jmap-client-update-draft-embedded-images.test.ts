import { describe, it, beforeEach, mock } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { findCallArguments } from './testing/mock-calls.js';
import { type RequestMock } from './testing/jmap-client-request-helpers.js';
import { EXISTING_DRAFT, hashOf, MAILBOXES_WITH_TRASH, makeClient } from './testing/jmap-client-draft-helpers.js';

describe('updateDraft embedded images (#13)', () => {
  let client: JmapClient;
  beforeEach(() => { client = makeClient(); });

  // The shape of an identifier this server mints for a quoted image. Tests can't inject the
  // generator through updateDraft, so a fresh mint is recognized by shape.
  const MINT_SHAPE = /^ii-[0-9a-f]{32}@inline\.invalid$/;
  // A stored one, standing in for a mint an earlier call made.
  const STORED_MINT = 'ii-0123456789abcdef0123456789abcdef@inline.invalid';
  const SECOND_MINT = 'ii-fedcba9876543210fedcba9876543210@inline.invalid';

  function imagePart(over: any = {}) {
    return {
      partId: 'p9', blobId: 'blob-img', type: 'image/png', name: 'pic.png',
      cid: 'pic@x', disposition: 'inline', size: 2048, ...over,
    };
  }

  // An html-only draft: `parts` populates the JMAP attachments array, `bodyParts` the html
  // body list (which is where a server routes an embedded image on some MIME shapes).
  function htmlDraft(html: string, parts: any[] = [], bodyParts: any[] = []) {
    return {
      ...EXISTING_DRAFT,
      textBody: null,
      htmlBody: [{ partId: 'h', type: 'text/html' }, ...bodyParts],
      bodyValues: { h: { value: html } },
      attachments: parts,
    };
  }

  // Dispatches Email/get by id so the post-edit re-read can return a DIFFERENT draft from the
  // one the edit started with — the whole point of that read is to report on the saved state.
  let servedDraft: any;
  function mockEdit(c: JmapClient, before: any, saved?: any, opts: { readBackFails?: boolean } = {}) {
    servedDraft = before;
    mock.method(c, 'getMailboxes', async () => MAILBOXES_WITH_TRASH);
    return mock.method(c, 'makeRequest', async (req: any) => {
      const [method, params] = req.methodCalls[0];
      if (method === 'Email/get') {
        if (params.ids?.[0] === 'draft-2') {
          if (opts.readBackFails) throw new Error('read-back unavailable');
          return { methodResponses: [['Email/get', { list: saved ? [saved] : [] }, 'getEmail']] };
        }
        return { methodResponses: [['Email/get', { list: [before] }, 'getEmail']] };
      }
      if (params.create) return { methodResponses: [['Email/set', { created: { draft: { id: 'draft-2' } } }, 'createDraft']] };
      return { methodResponses: [['Email/set', { destroyed: ['draft-1'] }, 'destroyOldDraft']] };
    });
  }

  function createdDraft(makeReq: RequestMock) {
    const [request] = findCallArguments(
      makeReq,
      ([req]) => req.methodCalls[0][1].create,
      'creating the replacement draft',
    );
    return request.methodCalls[0][1].create.draft;
  }

  /**
   * An edit of the draft the harness is currently serving, carrying that draft's `bodyHash`.
   *
   * The hash is a lost-update guard and is not what these tests are about, so it is supplied
   * from the fixture rather than written out at every call site — and it is supplied on
   * metadata-only edits too, where updateDraft ignores it, so no call site has to know which
   * kind it is. Passing an explicit `bodyHash` in `updates` overrides it, which is how the
   * few tests that DO care about the guard say so.
   */
  function edit(updates: any) {
    return client.updateDraft('draft-1', { bodyHash: hashOf(servedDraft), ...updates });
  }

  // ---- what the draft carries survives an edit that isn't about it ----

  it('carries a body-list-routed image the JMAP attachments array never listed', async () => {
    const draft = htmlDraft('<p>see <img src="cid:pic@x"></p>', [], [imagePart()]);
    const makeReq = mockEdit(client, draft);
    await edit({ subject: 'New' });
    assert.deepEqual(createdDraft(makeReq).attachments, [
      { blobId: 'blob-img', type: 'image/png', name: 'pic.png', disposition: 'inline', cid: 'pic@x' },
    ]);
  });

  it('says nothing about images on an edit that cannot have changed what the body displays', async () => {
    const draft = htmlDraft('<p><img src="cid:pic@x"></p>', [imagePart()]);
    const makeReq = mockEdit(client, draft);
    const result = await edit({ subject: 'New' });
    assert.equal(result.notes, undefined);
    assert.equal(result.inlineImages, undefined);
    assert.equal(makeReq.mock.calls.length, 3); // no re-read: nothing was attached
  });

  it('resolves a percent-encoded reference to the part that supplies it', async () => {
    const draft = htmlDraft('<p>x</p>', [imagePart()]);
    const makeReq = mockEdit(client, draft, htmlDraft('<p>y</p>', [imagePart()]));
    await edit({ htmlBody: '<p>y <img src="cid:pic%40x"></p>' });
    assert.match(createdDraft(makeReq).bodyValues.html.value, /cid:pic%40x/);
  });

  // ---- a draft whose stored body already references an image it doesn't carry ----

  const BROKEN = htmlDraft('<p>hi</p><img src="cid:gone@x">');

  it('refuses a body edit while the stored body references an image nothing supplies', async () => {
    mockEdit(client, BROKEN);
    await assert.rejects(
      () => edit({ htmlBody: '<p>new</p><img src="cid:gone@x">' }),
      /stored body references image identifier\(s\) with no matching attachment.*gone@x/s,
    );
  });

  it('still runs a metadata edit on such a draft, carrying the broken body verbatim', async () => {
    const makeReq = mockEdit(client, BROKEN);
    await edit({ subject: 'Renamed' });
    const draft = createdDraft(makeReq);
    assert.equal(draft.bodyValues.html.value, '<p>hi</p><img src="cid:gone@x">');
    assert.equal(draft.textBody, undefined); // body-invariant: no text part invented
  });

  it('still appends an unrelated attachment to such a draft', async () => {
    const makeReq = mockEdit(client, BROKEN);
    await edit({
      attachments: [{ blobId: 'b-doc', type: 'application/pdf', name: 'doc.pdf', disposition: 'attachment' }],
    });
    assert.equal(createdDraft(makeReq).attachments.length, 1);
  });

  it('accepts an attachment that supplies the missing image', async () => {
    const supplied = imagePart({ cid: 'gone@x', blobId: 'b-gone' });
    const makeReq = mockEdit(client, BROKEN, htmlDraft('<p>hi</p><img src="cid:gone@x">', [supplied]));
    const result = await edit({
      attachments: [{ blobId: 'b-gone', type: 'image/png', name: 'pic.png', cid: 'gone@x', disposition: 'inline' }],
    });
    assert.equal(createdDraft(makeReq).attachments.length, 1);
    assert.deepEqual(result.notes, ['This draft embeds 1 image(s) (2 KB).']);
  });

  it('accepts a body edit that replaces the broken body outright', async () => {
    const makeReq = mockEdit(client, BROKEN);
    await edit({ htmlBody: '<p>all new</p>' });
    assert.equal(createdDraft(makeReq).bodyValues.html.value, '<p>all new</p>');
  });

  // ---- identifiers the recreate cannot reproduce ----

  const EXOTIC_CID = htmlDraft('<p>hi</p>', [imagePart({ cid: 'has space@x' })]);

  it('refuses a body edit when a stored identifier cannot be re-created faithfully', async () => {
    mockEdit(client, EXOTIC_CID);
    await assert.rejects(
      () => edit({ htmlBody: '<p>new</p>' }),
      /cannot safely re-create.*Recreate it with draft_email/s,
    );
  });

  it('leaves metadata edits of such a draft alone (the carry reproduces the value verbatim)', async () => {
    const makeReq = mockEdit(client, EXOTIC_CID);
    await edit({ subject: 'Renamed' });
    assert.equal(createdDraft(makeReq).attachments[0].cid, 'has space@x');
  });

  // ---- body shapes the recreate cannot express ----

  it('refuses a body that interleaves two parts of the same text type', async () => {
    const interleaved = {
      ...EXISTING_DRAFT,
      textBody: null,
      htmlBody: [{ partId: 'h1', type: 'text/html' }, imagePart(), { partId: 'h2', type: 'text/html' }],
      bodyValues: { h1: { value: '<p>above</p>' }, h2: { value: '<p>below</p>' } },
      attachments: [],
    };
    mockEdit(client, interleaved);
    await assert.rejects(
      () => edit({ subject: 'X' }),
      /interleaves multiple text parts of the same type.*see issue #85/s,
    );
  });

  it('raises a body-shape refusal before an attachment one', async () => {
    const weird = {
      ...EXISTING_DRAFT,
      textBody: [{ partId: '1', type: 'text/calendar' }],
      htmlBody: null,
      bodyValues: { '1': { value: 'BEGIN:VCALENDAR' } },
      attachments: [],
    };
    mockEdit(client, weird);
    await assert.rejects(
      () => edit({ removeAttachments: ['no-such-blob'] }),
      /cannot carry/,
    );
  });

  // ---- removals ----

  it('refuses a removal that would leave the surviving body pointing at nothing', async () => {
    mockEdit(client, htmlDraft('<p><img src="cid:pic@x"></p>', [imagePart()]));
    await assert.rejects(
      () => edit({ removeAttachments: ['blob-img'] }),
      /removeAttachments would remove an image the draft's body still references/,
    );
  });

  it('refuses an attachment wipe that would leave the surviving body pointing at nothing', async () => {
    mockEdit(client, htmlDraft('<p><img src="cid:pic@x"></p>', [imagePart()]));
    await assert.rejects(
      () => edit({ clearFields: ['attachments'] }),
      /would strip image\(s\) the surviving body still references/,
    );
  });

  it('wipes the attachments when the surviving body references none of them', async () => {
    const makeReq = mockEdit(client, htmlDraft('<p>no images here</p>', [imagePart()]));
    await edit({ clearFields: ['attachments'] });
    assert.equal(createdDraft(makeReq).attachments, undefined);
  });

  it('takes a server-managed image off the draft when the rewritten body stops displaying it', async () => {
    const draft = htmlDraft(`<p><img src="cid:${STORED_MINT}"></p>`, [imagePart({ cid: STORED_MINT })]);
    const makeReq = mockEdit(client, draft);
    const result = await edit({ htmlBody: '<p>text only now</p>' });
    assert.equal(createdDraft(makeReq).attachments, undefined);
    assert.deepEqual(result.inlineImages, { embedded: 0, degraded: 0, removed: 1 });
    assert.deepEqual(result.notes, ['Removed 1 image(s) that were embedded in the quote.']);
  });

  it("keeps someone else's image as a regular attachment when the body stops displaying it", async () => {
    const draft = htmlDraft('<p><img src="cid:pic@x"></p>', [imagePart()]);
    const makeReq = mockEdit(client, draft);
    const result = await edit({ htmlBody: '<p>text only now</p>' });
    assert.deepEqual(createdDraft(makeReq).attachments, [
      { blobId: 'blob-img', type: 'image/png', name: 'pic.png', disposition: 'attachment', cid: 'pic@x' },
    ]);
    assert.deepEqual(result.notes, ['1 of your image(s) became regular attachments (nothing in the body displays them).']);
  });

  it('counts both parts when two embedded images share one blob', async () => {
    // The same bytes displayed twice under different Content-IDs are two parts, and both
    // leave the draft. Counting by blob would report one and quietly lose the other.
    const shared = [
      imagePart({ partId: 'a', cid: STORED_MINT }),
      imagePart({ partId: 'b', cid: SECOND_MINT }),
    ];
    const draft = htmlDraft(`<p><img src="cid:${STORED_MINT}"><img src="cid:${SECOND_MINT}"></p>`, shared);
    const makeReq = mockEdit(client, draft);
    const result = await edit({ htmlBody: '<p>text only now</p>' });
    assert.equal(createdDraft(makeReq).attachments, undefined);
    assert.deepEqual(result.inlineImages, { embedded: 0, degraded: 0, removed: 2 });
    assert.deepEqual(result.notes, ['Removed 2 image(s) that were embedded in the quote.']);
  });

  it('counts both parts when two blob-sharing images degrade to attachments', async () => {
    const shared = [
      imagePart({ partId: 'a', cid: 'first@x' }),
      imagePart({ partId: 'b', cid: 'second@x' }),
    ];
    const draft = htmlDraft('<p><img src="cid:first@x"><img src="cid:second@x"></p>', shared);
    const makeReq = mockEdit(client, draft);
    const result = await edit({ htmlBody: '<p>text only now</p>' });
    assert.equal(createdDraft(makeReq).attachments.length, 2);
    assert.deepEqual(result.inlineImages, { embedded: 0, degraded: 2, removed: 0 });
    assert.deepEqual(result.notes, ['2 of your image(s) became regular attachments (nothing in the body displays them).']);
  });

  // A metadata-only edit writes no body and is not asked for a hash — but taking a part out
  // of a body list changes the SET the hash is taken over, so a hash the caller was holding
  // stops matching after an edit that wrote nothing. Nothing is lost: the next body edit is
  // refused and the caller re-reads, which is the guard working.
  it('stales a held hash when removeAttachments takes an image out of a body list', async () => {
    const before = htmlDraft('<p>no image displayed here</p>', [], [imagePart()]);
    const heldHash = hashOf(before);
    const after = htmlDraft('<p>no image displayed here</p>');

    mockEdit(client, before, after);
    const removal = await client.updateDraft('draft-1', { removeAttachments: ['blob-img'] });
    // Metadata-only: no body written, so no hash is issued for the next edit either.
    assert.equal(removal.bodyHash, undefined);

    mockEdit(client, after, after);
    await assert.rejects(
      () => client.updateDraft('draft-2', { htmlBody: '<p>next</p>', bodyHash: heldHash }),
      /not this draft's current one/,
    );
  });

  // The other half of the same claim, and the reason both descriptions say "a part the
  // server routed into a body list" rather than "an attachment". collectDraftBodyParts walks
  // textBody and htmlBody and nothing else, so a part that only ever sat in the attachments
  // array is not in the hash and taking it off cannot stale one.
  it('leaves a held hash valid when removeAttachments takes off a part no body list carries', async () => {
    const attached = {
      partId: 'p1', blobId: 'blob-att', type: 'application/pdf',
      name: 'doc.pdf', disposition: 'attachment', size: 10,
    };
    const before = htmlDraft('<p>unchanged body</p>', [attached]);
    const heldHash = hashOf(before);
    const after = htmlDraft('<p>unchanged body</p>');

    mockEdit(client, before, after);
    await client.updateDraft('draft-1', { removeAttachments: ['blob-att'] });

    mockEdit(client, after, after);
    const next = await client.updateDraft('draft-2', { htmlBody: '<p>next</p>', bodyHash: heldHash });
    assert.ok(next.id, 'the held hash was rejected after a removal the hash does not cover');
  });

  it('reports a part the caller removed once, as a removal it asked for', async () => {
    // The explicit removal is the caller's own action and needs no sentence; what must not
    // happen is the same part ALSO being counted as one the edit took off the body.
    const draft = htmlDraft(`<p><img src="cid:${STORED_MINT}"></p>`, [imagePart({ cid: STORED_MINT })]);
    mockEdit(client, draft);
    const result = await edit({ htmlBody: '<p>gone</p>', removeAttachments: ['blob-img'] });
    assert.equal(result.notes, undefined);
    assert.equal(result.inlineImages, undefined);
  });

  // ---- collisions ----

  it('refuses two attachments in one call sharing an identifier', async () => {
    mockEdit(client, htmlDraft('<p>x</p>', []));
    await assert.rejects(
      () => edit({
        htmlBody: '<p>y <img src="cid:dup@me"></p>',
        attachments: [
          { blobId: 'b1', type: 'image/png', cid: 'dup@me', disposition: 'inline' },
          { blobId: 'b2', type: 'image/png', cid: 'dup@me', disposition: 'inline' },
        ],
      }),
      /2 attachments items share cid "dup@me"/,
    );
  });

  it('refuses an attachment whose identifier is already used on the draft', async () => {
    mockEdit(client, htmlDraft('<p><img src="cid:pic@x"></p>', [imagePart()]));
    await assert.rejects(
      () => edit({
        attachments: [{ blobId: 'b-other', type: 'image/png', cid: 'pic@x', disposition: 'inline' }],
      }),
      /already used by another attachment on this draft/,
    );
  });

  // A minted identifier survives an edit for as long as the body keeps referencing it, so
  // the two halves are a matched pair and the pair is what pins the rule: naming a part the
  // draft does not carry is refused, naming one it does is the ordinary read-edit-write
  // shape. Refusing both would refuse the first edit of every image-bearing draft this
  // server made.
  it('refuses a caller reference AUTHORING a server-managed identifier the draft has no part for', async () => {
    mockEdit(client, htmlDraft('<p>x</p>', []));
    await assert.rejects(
      () => edit({ htmlBody: `<p><img src="cid:${STORED_MINT}"></p>` }),
      /a server-managed identifier for quoted images, and this draft carries no part under it/,
    );
  });

  it('accepts the same reference handed back on a draft that carries the part', async () => {
    const draft = htmlDraft(`<p>x <img src="cid:${STORED_MINT}"></p>`, [imagePart({ cid: STORED_MINT })]);
    const makeReq = mockEdit(client, draft);
    await edit({ htmlBody: `<p>my edited prose <img src="cid:${STORED_MINT}"></p>` });
    const saved = createdDraft(makeReq);
    assert.match(saved.bodyValues.html.value, new RegExp(`cid:${STORED_MINT}`));
    assert.equal(saved.attachments.some((a: any) => a.cid === STORED_MINT), true);
  });

  it('takes the part off when the caller drops that reference, rather than refusing', async () => {
    const draft = htmlDraft(`<p>x <img src="cid:${STORED_MINT}"></p>`, [imagePart({ cid: STORED_MINT })]);
    const makeReq = mockEdit(client, draft);
    const result = await edit({ htmlBody: '<p>my edited prose</p>' });
    assert.equal(createdDraft(makeReq).attachments, undefined); // an empty list is omitted, not written
    assert.equal(result.inlineImages?.removed, 1);
  });

  it('refuses a caller reference nothing supplies', async () => {
    mockEdit(client, htmlDraft('<p>x</p>', []));
    await assert.rejects(
      () => edit({ htmlBody: '<p><img src="cid:mine-logo"></p>' }),
      /references cid "mine-logo" but no attachment supplies it.*add an attachments item with cid: "mine-logo"/s,
    );
  });

  it('offers no attachments repair when this server cannot attach files at all', async () => {
    mockEdit(client, htmlDraft('<p>x</p>', []));
    await assert.rejects(
      () => client.updateDraft(
        'draft-1',
        { htmlBody: '<p><img src="cid:mine-logo"></p>', bodyHash: hashOf(servedDraft) },
        { attachmentsEnabled: false },
      ),
      /sending attachments is disabled on this server/,
    );
  });

  // ---- an added file the edited body displays ----

  // The upload cannot know what body the edit ends up with, so a freshly uploaded part
  // arrives dispositioned as an ordinary attachment. A Content-ID never makes a part inline
  // on its own, so the marking has to happen here, against the body this call assembled.
  it('marks an added file inline when the edited body references its cid', async () => {
    const makeReq = mockEdit(client, htmlDraft('<p>x</p>', []));
    await edit({
      htmlBody: '<p><img src="cid:mine-logo"></p>',
      attachments: [{ blobId: 'b-logo', type: 'image/png', name: 'logo.png', cid: 'mine-logo', disposition: 'attachment' }],
    });
    assert.deepEqual(createdDraft(makeReq).attachments, [
      { blobId: 'b-logo', type: 'image/png', name: 'logo.png', cid: 'mine-logo', disposition: 'inline' },
    ]);
  });

  it('leaves an added file with an unreferenced cid as an ordinary attachment, and says so', async () => {
    const makeReq = mockEdit(client, htmlDraft('<p>x</p>', []));
    const result = await edit({
      htmlBody: '<p>no image here</p>',
      attachments: [{ blobId: 'b-logo', type: 'image/png', name: 'logo.png', cid: 'mine-logo', disposition: 'attachment' }],
    });
    assert.equal(createdDraft(makeReq).attachments[0].disposition, 'attachment');
    assert.equal(createdDraft(makeReq).attachments[0].cid, 'mine-logo');
    assert.deepEqual(result.notes, ['1 of your image(s) became regular attachments (nothing in the body displays them).']);
  });

  // The other way to end up with a file nothing displays: the reference was written, but
  // the same edit left the draft with no html body to display it from.
  it('says an added file was attached when the edit clears the html body', async () => {
    mockEdit(client, htmlDraft('<p>x</p>', []));
    const result = await edit({
      textBody: 'plain text only now',
      clearFields: ['htmlBody'],
      attachments: [{ blobId: 'b-logo', type: 'image/png', name: 'logo.png', cid: 'mine-logo', disposition: 'attachment' }],
    });
    assert.deepEqual(result.notes, ['1 of your image(s) became regular attachments (nothing in the body displays them).']);
  });

  it('says nothing about an ordinary added file that asked to embed nothing', async () => {
    mockEdit(client, htmlDraft('<p>x</p>', []));
    const result = await edit({
      subject: 'New subject',
      attachments: [{ blobId: 'b-doc', type: 'application/pdf', name: 'doc.pdf', disposition: 'attachment' }],
    });
    assert.equal(result.notes, undefined);
  });

  // ---- confirming what the saved draft carries ----

  const NEW_INLINE = { blobId: 'b-logo', type: 'image/png', name: 'logo.png', cid: 'logo@me', disposition: 'inline' };
  const WITH_LOGO = htmlDraft('<p><img src="cid:logo@me"></p>', [imagePart({ blobId: 'b-logo', cid: 'logo@me', name: 'logo.png' })]);

  it('re-reads the saved draft when it attached an embedded image, and reports its size', async () => {
    const makeReq = mockEdit(client, htmlDraft('<p>x</p>', []), WITH_LOGO);
    const result = await edit({
      htmlBody: '<p><img src="cid:logo@me"></p>',
      attachments: [NEW_INLINE],
    });
    // get, create, trash, then TWO reads of the saved draft: the inline-image confirm and
    // the read the returned bodyHash is taken from. They are separate on purpose — the hash
    // must come from the stored parts, not from the bytes this call sent.
    assert.equal(makeReq.mock.calls.length, 5);
    assert.deepEqual(result.notes, ['This draft embeds 1 image(s) (2 KB).']);
  });

  it('says so when the saved draft comes back without the image it attached', async () => {
    mockEdit(client, htmlDraft('<p>x</p>', []), htmlDraft('<p>x</p>', []));
    const result = await edit({ htmlBody: '<p><img src="cid:logo@me"></p>', attachments: [NEW_INLINE] });
    assert.ok(result.notes?.some((n) => /were not found on the saved draft/.test(n)));
  });

  it('never fails the edit when the confirming read does', async () => {
    mockEdit(client, htmlDraft('<p>x</p>', []), undefined, { readBackFails: true });
    const result = await edit({
      htmlBody: '<p><img src="cid:logo@me"></p>',
      attachments: [NEW_INLINE],
    });
    assert.equal(result.id, 'draft-2');
    assert.ok(result.notes?.some((n) => /could not re-read it to confirm/.test(n)));
  });
});
