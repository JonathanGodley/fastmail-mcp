import { describe, it, beforeEach, mock } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { resolveDraftBodyHash } from './body-hash.js';
import { findCallArguments } from './testing/mock-calls.js';
import { type RequestMock } from './testing/jmap-client-request-helpers.js';
import { hashOf, MAILBOXES_WITH_TRASH, makeClient } from './testing/jmap-client-draft-helpers.js';

describe('updateDraft', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  // ---- body edits: stored as written, proved by a hash (#37/#42's guard replaced) ----
  //
  // There is deliberately no quote-preservation guard. This tool stores the body it is
  // handed byte for byte — a quote survives an edit because the caller handed it back, and
  // vanishes because the caller did not, with no challenge either way.
  //
  // A body edit must instead carry the `bodyHash` of the read or write its copy came from.
  // That proves the copy is current; it never proves the caller kept any of it. So these fixtures keep the raw Fastmail reply
  // shapes, because "a body with a quote in it is stored with the quote in it, unchanged" is
  // exactly the property to pin. Captured from a live store/fetch round-trip (2026-06-28)
  // and trimmed; the quoted lines carry synthetic content, because nothing reads them.
  const RAW_HTML_QUOTE = '<p>my reply</p><div><br></div><div>On Sun, Jun 28, 2026, at 12:46 AM, Example Alerts wrote:</div><blockquote type="cite" style="margin:0 0 0 .8ex;border-left:1px solid #ccc;padding-left:1ex">\n  1 new planning application near 1 Example Street\n</blockquote>';
  const RAW_TEXT_QUOTE = 'my reply\n\nOn Sun, Jun 28, 2026, at 12:46 AM, Example Alerts wrote:\n> 2/2 Example St Sampleton NSW 2000: Change of Use and Fitout of a Studio\n> \n> Contact us if you have questions.';

  const REPLY_BASE = {
    id: 'draft-1', subject: 'Re: Hello',
    from: [{ email: 'me@example.com' }], to: [{ email: 'bob@example.com' }],
    cc: [], bcc: [],
    mailboxIds: { 'mb-drafts': true }, keywords: { $draft: true },
    inReplyTo: ['orig-msg@example.com'], references: ['orig-msg@example.com'],
  };
  // dual: text/plain + text/html, both quoted (the common shape this server creates).
  const DUAL_REPLY = { ...REPLY_BASE,
    textBody: [{ partId: 't', type: 'text/plain' }], htmlBody: [{ partId: 'h', type: 'text/html' }],
    bodyValues: { t: { value: RAW_TEXT_QUOTE }, h: { value: RAW_HTML_QUOTE } } };
  // text-only: the ONE text/plain part aliases into BOTH lists (RFC 8621 §4.1.4), which is
  // why the hash dedupes by part identity rather than counting list entries.
  const TEXT_ONLY_REPLY = { ...REPLY_BASE,
    textBody: [{ partId: 't', type: 'text/plain' }], htmlBody: [{ partId: 't', type: 'text/plain' }],
    bodyValues: { t: { value: RAW_TEXT_QUOTE } } };
  // html-only: the ONE text/html part aliases into both lists (a foreign-client shape).
  const HTML_ONLY_REPLY = { ...REPLY_BASE,
    textBody: [{ partId: 'h', type: 'text/html' }], htmlBody: [{ partId: 'h', type: 'text/html' }],
    bodyValues: { h: { value: RAW_HTML_QUOTE } } };

  /**
   * Serve `fixture` as the draft, and serve the draft the create call ACTUALLY WROTE back as
   * the re-read of the new id.
   *
   * The re-read is what makes the returned hash a statement about stored bytes. A harness
   * that echoed the caller's arguments instead would let an implementation hashing the sent
   * bytes pass every test here, so the saved email is reconstructed from the create call and
   * from nothing else. `savedOverride` replaces it, which is how the provenance test below
   * makes the two differ on purpose.
   */
  function mockBodyEdit(c: JmapClient, fixture: any, savedOverride?: any) {
    mock.method(c, 'getMailboxes', async () => MAILBOXES_WITH_TRASH);
    let created: any;
    return mock.method(c, 'makeRequest', async (req: any) => {
      const [method, params] = req.methodCalls[0];
      if (method === 'Email/get') {
        if (params.ids?.[0] === 'draft-2') {
          return { methodResponses: [['Email/get', { list: [savedOverride ?? created] }, 'getEmail']] };
        }
        return { methodResponses: [['Email/get', { list: [fixture] }, 'getEmail']] };
      }
      if (params.create) {
        created = params.create.draft;
        return { methodResponses: [['Email/set', { created: { draft: { id: 'draft-2' } } }, 'createDraft']] };
      }
      return { methodResponses: [['Email/set', { destroyed: ['draft-1'] }, 'destroyOldDraft']] };
    });
  }

  /** The replacement draft the create call wrote, found by predicate (indices vary). */
  function createdDraft(makeReq: RequestMock) {
    const [request] = findCallArguments(
      makeReq,
      ([req]) => req.methodCalls[0][1].create,
      'creating the replacement draft',
    );
    return request.methodCalls[0][1].create.draft;
  }

  // -- the hash: provenance --

  // THE test for the returned hash, and the only one that can tell the two implementations
  // apart. The saved draft is served back with DIFFERENT bytes from the ones the call sent;
  // a hash computed over the sent bytes would match hashOf(sent) and pass every other
  // assertion in this file. The result must carry the re-read's hash.
  it('returns the hash of the RE-READ, never of the bytes the call sent', async () => {
    const sentHtml = '<p>what the caller wrote</p>';
    const saved = { ...REPLY_BASE, id: 'draft-2',
      textBody: [{ partId: 'text', type: 'text/plain' }],
      htmlBody: [{ partId: 'html', type: 'text/html' }],
      bodyValues: { text: { value: 'what the SERVER stored' }, html: { value: '<p>what the SERVER stored</p>' } } };
    mockBodyEdit(client, HTML_ONLY_REPLY, saved);

    const result = await client.updateDraft('draft-1', { htmlBody: sentHtml, bodyHash: hashOf(HTML_ONLY_REPLY) });
    assert.equal(result.bodyHash, hashOf(saved));
    assert.notEqual(result.bodyHash, hashOf({
      textBody: [{ partId: 'html', type: 'text/html' }],
      htmlBody: [{ partId: 'html', type: 'text/html' }],
      bodyValues: { html: { value: sentHtml } },
    }));
  });

  it('the hash it returns is the one the caller\'s next body edit is accepted with', async () => {
    const makeReq = mockBodyEdit(client, HTML_ONLY_REPLY);
    const first = await client.updateDraft('draft-1', { htmlBody: '<p>one</p>', bodyHash: hashOf(HTML_ONLY_REPLY) });
    assert.ok(first.bodyHash);
    // Re-point the harness at the draft the first edit saved, then edit again with the hash
    // it handed back — the run-of-edits case the return exists for.
    const savedFirst = createdDraft(makeReq);
    mockBodyEdit(client, { ...savedFirst, id: 'draft-1', keywords: { $draft: true }, mailboxIds: { 'mb-drafts': true } });
    const second = await client.updateDraft('draft-1', { htmlBody: '<p>two</p>', bodyHash: first.bodyHash });
    assert.ok(second.bodyHash);
  });

  it('withholds the hash with a reason when the re-read fails, never falling back to the sent bytes', async () => {
    mock.method(client, 'getMailboxes', async () => MAILBOXES_WITH_TRASH);
    mock.method(client, 'makeRequest', async (req: any) => {
      const [method, params] = req.methodCalls[0];
      if (method === 'Email/get') {
        if (params.ids?.[0] === 'draft-2') return { methodResponses: [['Email/get', { list: [] }, 'getEmail']] };
        return { methodResponses: [['Email/get', { list: [HTML_ONLY_REPLY] }, 'getEmail']] };
      }
      if (params.create) return { methodResponses: [['Email/set', { created: { draft: { id: 'draft-2' } } }, 'createDraft']] };
      return { methodResponses: [['Email/set', { destroyed: ['draft-1'] }, 'destroyOldDraft']] };
    });
    const result = await client.updateDraft('draft-1', { htmlBody: '<p>x</p>', bodyHash: hashOf(HTML_ONLY_REPLY) });
    assert.equal(result.bodyHash, undefined);
    assert.match(result.bodyHashWithheld!, /re-reading the saved draft.*failed/s);
    // The edit itself still landed: a hash that cannot be issued is a degrade, not a failure.
    assert.equal(result.id, 'draft-2');
  });

  it('withholds the hash when the re-read comes back truncated', async () => {
    const truncated = { ...REPLY_BASE, id: 'draft-2',
      textBody: [{ partId: 'text', type: 'text/plain' }],
      bodyValues: { text: { value: 'partial', isTruncated: true } } };
    mockBodyEdit(client, TEXT_ONLY_REPLY, truncated);
    const result = await client.updateDraft('draft-1', { textBody: 'x', bodyHash: hashOf(TEXT_ONLY_REPLY) });
    assert.equal(result.bodyHash, undefined);
    assert.match(result.bodyHashWithheld!, /truncated or as having encoding problems/);
    assert.match(result.bodyHashWithheld!, /the saved draft was re-read/);
  });

  // The saved body is judged by the READ side's rule, so a shape get_email refuses to hash
  // is one edit_draft refuses to hash too.
  it('withholds the hash when the saved draft carries a body part no read returns', async () => {
    const mismatched = { ...REPLY_BASE, id: 'draft-2',
      textBody: [{ partId: 'text', type: 'text/plain' }, { partId: 'stray', type: 'text/html' }],
      bodyValues: { text: { value: 'x' }, stray: { value: '<p>hidden</p>' } } };
    mockBodyEdit(client, TEXT_ONLY_REPLY, mismatched);
    const result = await client.updateDraft('draft-1', { textBody: 'x', bodyHash: hashOf(TEXT_ONLY_REPLY) });
    assert.equal(result.bodyHash, undefined);
    assert.match(result.bodyHashWithheld!, /a body part no read returns/);
    assert.match(result.bodyHashWithheld!, /Recreate the draft/);
    // The same reason the read side gives for the same saved object, said on this surface.
    const readSide = resolveDraftBodyHash(mismatched, { bodyText: true, bodyHtml: true, stripQuoted: false })!;
    assert.ok('bodyHashWithheld' in readSide);
    assert.ok(result.bodyHashWithheld!.endsWith((readSide as { bodyHashWithheld: string }).bodyHashWithheld));
  });

  // The other half of the same routing: an empty saved part set is a body, not a degraded
  // read. get_email hashes it, so this does too.
  it('issues the hash when the saved draft comes back with no body parts at all', async () => {
    const empty = { ...REPLY_BASE, id: 'draft-2', textBody: [], htmlBody: [], bodyValues: {} };
    mockBodyEdit(client, TEXT_ONLY_REPLY, empty);
    const result = await client.updateDraft('draft-1', { textBody: 'x', bodyHash: hashOf(TEXT_ONLY_REPLY) });
    assert.equal(result.bodyHashWithheld, undefined);
    assert.equal(result.bodyHash, hashOf(empty));
  });

  // THE pin on the routing, and it is not implied by the shapes above. resolveDraftBodyHash
  // takes a descriptor of what a read SHOWED, and two of its branches exist only because a
  // read can be field-scoped or quote-stripped. This path controls its own re-read and so
  // claims a whole one; passing anything less would make an edit that has no `fields` at all
  // withhold with a reason about the caller's `fields` selection. This stays meaningful as
  // the read side grows branches, which is exactly when it would otherwise break in silence.
  it('never withholds with a reason about the read\'s scope, whatever the saved draft looks like', async () => {
    const shapes: Record<string, any> = {
      truncated: { textBody: [{ partId: 't', type: 'text/plain' }],
        bodyValues: { t: { value: 'partial', isTruncated: true } } },
      encodingProblem: { textBody: [{ partId: 't', type: 'text/plain' }],
        bodyValues: { t: { value: 'partial', isEncodingProblem: true } } },
      unreturnablePart: { textBody: [{ partId: 't', type: 'text/plain' }, { partId: 's', type: 'text/html' }],
        bodyValues: { t: { value: 'x' }, s: { value: '<p>hidden</p>' } } },
      emptyPartSet: { textBody: [], htmlBody: [], bodyValues: {} },
      htmlOnly: { htmlBody: [{ partId: 'h', type: 'text/html' }], bodyValues: { h: { value: '<p>x</p>' } } },
    };
    for (const [name, shape] of Object.entries(shapes)) {
      mockBodyEdit(client, TEXT_ONLY_REPLY, { ...REPLY_BASE, id: 'draft-2', ...shape });
      const result = await client.updateDraft('draft-1', { textBody: 'x', bodyHash: hashOf(TEXT_ONLY_REPLY) });
      const withheld = result.bodyHashWithheld ?? '';
      assert.equal(/fields:/.test(withheld), false, name);
      assert.equal(/stripQuoted/.test(withheld), false, name);
      assert.equal(/verbose/.test(withheld), false, name);
      assert.equal(/did not return the draft's stored body whole/.test(withheld), false, name);
    }
  });

  // resolveDraftBodyHash answers for drafts and returns nothing for anything else, so a
  // re-read that does not come back as one would drop the promised field with no trace.
  it('withholds with a reason when the saved message does not read back as a draft', async () => {
    const notADraft = { ...REPLY_BASE, id: 'draft-2', keywords: {},
      textBody: [{ partId: 't', type: 'text/plain' }], bodyValues: { t: { value: 'x' } } };
    mockBodyEdit(client, TEXT_ONLY_REPLY, notADraft);
    const result = await client.updateDraft('draft-1', { textBody: 'x', bodyHash: hashOf(TEXT_ONLY_REPLY) });
    assert.equal(result.bodyHash, undefined);
    assert.match(result.bodyHashWithheld!, /did not read back as a draft/);
  });

  it('asks the server for the keywords that decide it, so the re-read can be judged at all', async () => {
    const makeReq = mockBodyEdit(client, TEXT_ONLY_REPLY);
    await client.updateDraft('draft-1', { textBody: 'x', bodyHash: hashOf(TEXT_ONLY_REPLY) });
    const [reRead] = findCallArguments(
      makeReq,
      ([req]) => req.methodCalls[0][0] === 'Email/get' && req.methodCalls[0][1].ids?.[0] === 'draft-2',
      're-reading the saved draft',
    );
    assert.ok(reRead.methodCalls[0][1].properties.includes('keywords'));
  });

  it('withholds the hash when the governing part is one this server derived', async () => {
    // clearFields:['htmlBody'] with no body supplied leaves the draft's own stored text
    // standing. The caller did not write those bytes, so it has not read what now governs.
    mockBodyEdit(client, DUAL_REPLY);
    const result = await client.updateDraft('draft-1', {
      clearFields: ['htmlBody'], bodyHash: hashOf(DUAL_REPLY),
    });
    assert.equal(result.bodyHash, undefined);
    assert.match(result.bodyHashWithheld!, /derived from html rather than written by you/);
  });

  it('issues the hash on the same clear when the caller supplies the surviving text', async () => {
    mockBodyEdit(client, DUAL_REPLY);
    const result = await client.updateDraft('draft-1', {
      clearFields: ['htmlBody'], textBody: 'my plain-text reply', bodyHash: hashOf(DUAL_REPLY),
    });
    assert.ok(result.bodyHash);
    assert.equal(result.bodyHashWithheld, undefined);
  });

  // A body part carrying no stored VALUE is not a degraded read. It is an embedded image the
  // server routed into a body list, which the hash covers with a sentinel of its own — and
  // the read side treats it exactly that way, so counting it as degradation here would make
  // get_email and edit_draft give different answers about the identical saved draft, under a
  // note claiming the server flagged truncation when it flagged nothing.
  it('issues the hash when the saved draft carries a body part with no stored value', async () => {
    const savedWithImagePart = { ...REPLY_BASE, id: 'draft-2',
      textBody: [{ partId: 'text', type: 'text/plain' }],
      htmlBody: [
        { partId: 'html', type: 'text/html' },
        { blobId: 'blob-img', type: 'image/png', cid: 'img@example.com', disposition: 'inline' },
      ],
      bodyValues: { text: { value: '[image]' }, html: { value: '<p>x</p><img src="cid:img@example.com">' } } };
    mockBodyEdit(client, HTML_ONLY_REPLY, savedWithImagePart);

    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>x</p>', bodyHash: hashOf(HTML_ONLY_REPLY),
    });
    assert.equal(result.bodyHashWithheld, undefined);
    assert.equal(result.bodyHash, hashOf(savedWithImagePart));
    // The two sides agree on that draft, which is the property the predicate exists to keep.
    assert.deepEqual(
      resolveDraftBodyHash(savedWithImagePart, { bodyText: true, bodyHtml: true, stripQuoted: false }),
      { bodyHash: result.bodyHash },
    );
  });

  // Clearing htmlBody on a draft that never HAD html leaves the caller's own stored text
  // standing — not a part derived from html — and this call proved it read those bytes.
  it('issues the hash when an html clear leaves the caller\'s own text on a text-only draft', async () => {
    mockBodyEdit(client, TEXT_ONLY_REPLY);
    const result = await client.updateDraft('draft-1', {
      clearFields: ['htmlBody'], bodyHash: hashOf(TEXT_ONLY_REPLY),
    });
    assert.equal(result.bodyHashWithheld, undefined);
    assert.ok(result.bodyHash);
  });

  it('issues the hash on an html-alone edit, whose derived text part is not the governing one', async () => {
    // The governing part is the html when the message ships one. An html-alone edit derives
    // a fresh text fallback, but that part is not what a later edit has to hand back.
    mockBodyEdit(client, DUAL_REPLY);
    const result = await client.updateDraft('draft-1', { htmlBody: '<p>x</p>', bodyHash: hashOf(DUAL_REPLY) });
    assert.ok(result.bodyHash);
    assert.equal(result.bodyHashWithheld, undefined);
  });
});
