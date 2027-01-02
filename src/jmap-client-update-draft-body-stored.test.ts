import { describe, it, beforeEach, mock } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { InvalidInputError } from './coerce.js';
import { findCallArguments } from './testing/mock-calls.js';
import { type RequestMock, stubMakeRequest } from './testing/jmap-client-request-helpers.js';
import { EXISTING_DRAFT, hashOf, MAILBOXES_WITH_TRASH, makeClient } from './testing/jmap-client-draft-helpers.js';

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

  const SIGNING_IDENTITY = {
    id: 'id-1', name: 'Test User', email: 'me@example.com', mayDelete: false,
    textSignature: '-- \nTest User', htmlSignature: '<div>Test User</div>',
  };

  /**
   * Serve `fixture` as the draft, and serve the draft the create call ACTUALLY WROTE back as
   * the re-read of the new id.
   *
   * The re-read is what makes the returned hash a statement about stored bytes. A harness
   * that echoed the caller's arguments instead would let an implementation hashing the sent
   * bytes pass every test here, so the saved email is reconstructed from the create call and
   * from nothing else. `savedOverride` replaces it, which is how the provenance test in
   * jmap-client-update-draft-body-hash.test.ts makes the two differ on purpose.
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

  // -- the body is stored exactly as written --

  it('stores a quote-bearing body back byte for byte, adding and removing nothing', async () => {
    const makeReq = mockBodyEdit(client, DUAL_REPLY);
    const html = RAW_HTML_QUOTE.replace('<p>my reply</p>', '<p>my EDITED reply</p>');
    const result = await client.updateDraft('draft-1', {
      htmlBody: html, textBody: RAW_TEXT_QUOTE, bodyHash: hashOf(DUAL_REPLY),
    });
    const draft = createdDraft(makeReq);
    assert.equal(draft.bodyValues.html.value, html);
    assert.equal(draft.bodyValues.text.value, RAW_TEXT_QUOTE);
    assert.deepEqual(result.notes, undefined);
  });

  // Allowed on purpose: the caller is handed the body, so dropping the quote is the
  // caller's edit, not a loss to challenge.
  it('drops a quote the caller did not hand back, with no challenge and no note', async () => {
    const makeReq = mockBodyEdit(client, DUAL_REPLY);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>just my new reply</p>', textBody: 'just my new reply', bodyHash: hashOf(DUAL_REPLY),
    });
    const draft = createdDraft(makeReq);
    assert.equal(draft.bodyValues.html.value, '<p>just my new reply</p>');
    assert.equal(/blockquote/.test(draft.bodyValues.html.value), false);
    assert.equal(/wrote:/.test(draft.bodyValues.text.value), false);
    assert.deepEqual(result.notes, undefined);
  });

  // The one thing a quote-dropping edit IS told, and it is about the plain-text part rather
  // than the quote: html alone discards the stored text part, because that part is a derived
  // fallback and is re-derived from the new html. Nothing here challenges the drop.
  it('says the stored plain-text part was discarded when html is written alone', async () => {
    const makeReq = mockBodyEdit(client, DUAL_REPLY);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>just my new reply</p>', bodyHash: hashOf(DUAL_REPLY),
    });
    assert.deepEqual(result.notes, [
      'This edit wrote htmlBody alone, so the draft\'s stored plain-text part was discarded and a fresh fallback derived from your html. If that part was hand-written, supply it as textBody alongside htmlBody.',
    ]);
    assert.equal(createdDraft(makeReq).bodyValues.text.value, 'just my new reply');
  });

  it('stores a text-only draft\'s body as written and stays text-only', async () => {
    const makeReq = mockBodyEdit(client, TEXT_ONLY_REPLY);
    await client.updateDraft('draft-1', { textBody: 'bare reply', bodyHash: hashOf(TEXT_ONLY_REPLY) });
    const draft = createdDraft(makeReq);
    assert.equal(draft.bodyValues.text.value, 'bare reply');
    assert.equal(draft.htmlBody, undefined);
  });

  it('never fetches the message a reply draft answers', async () => {
    // A tool that stores what it is handed has no reason to read the original, so no
    // Email/get in the whole exchange may name anything but the draft and its replacement.
    const makeReq = mockBodyEdit(client, DUAL_REPLY);
    await client.updateDraft('draft-1', { htmlBody: '<p>x</p>', bodyHash: hashOf(DUAL_REPLY) });
    for (const call of makeReq.mock.calls) {
      const [method, params] = call.arguments[0].methodCalls[0];
      if (method !== 'Email/get') continue;
      assert.ok(['draft-1', 'draft-2'].includes(params.ids?.[0]), params.ids?.[0]);
    }
  });

  // -- the hash: what it refuses --

  it('refuses a body write with no bodyHash, naming the read that issues one', async () => {
    const makeReq = mockBodyEdit(client, DUAL_REPLY);
    await assert.rejects(
      () => client.updateDraft('draft-1', { htmlBody: '<p>x</p>' }),
      (e: unknown) => e instanceof InvalidInputError && /needs bodyHash.*get_email/s.test((e as Error).message),
    );
    // Nothing was written: the refusal is not a partial edit.
    assert.equal(makeReq.mock.calls.some((c) => c.arguments[0].methodCalls[0][1].create), false);
  });

  it('refuses a body CLEAR with no bodyHash — a clear replaces the body too', async () => {
    mockBodyEdit(client, DUAL_REPLY);
    await assert.rejects(
      () => client.updateDraft('draft-1', { clearFields: ['htmlBody'] }),
      /needs bodyHash/,
    );
  });

  it('refuses a hash that is not this draft\'s current one, and writes nothing', async () => {
    const makeReq = mockBodyEdit(client, DUAL_REPLY);
    await assert.rejects(
      () => client.updateDraft('draft-1', { htmlBody: '<p>x</p>', bodyHash: hashOf(TEXT_ONLY_REPLY) }),
      /not this draft's current one.*Nothing was written/s,
    );
    assert.equal(makeReq.mock.calls.some((c) => c.arguments[0].methodCalls[0][1].create), false);
  });

  it('refuses a blank hash the same way as an absent one', async () => {
    mockBodyEdit(client, DUAL_REPLY);
    await assert.rejects(
      () => client.updateDraft('draft-1', { htmlBody: '<p>x</p>', bodyHash: '   ' }),
      /needs bodyHash/,
    );
  });

  it('accepts a hash with surrounding whitespace (a value copied out of a response)', async () => {
    const makeReq = mockBodyEdit(client, DUAL_REPLY);
    await client.updateDraft('draft-1', { htmlBody: '<p>x</p>', bodyHash: `  ${hashOf(DUAL_REPLY)}  ` });
    assert.equal(createdDraft(makeReq).bodyValues.html.value, '<p>x</p>');
  });

  it('needs no hash for a metadata-only edit, which is body-invariant', async () => {
    const makeReq = mockBodyEdit(client, DUAL_REPLY);
    const result = await client.updateDraft('draft-1', { subject: 'Re: Hello (edited)' });
    const draft = createdDraft(makeReq);
    assert.equal(draft.bodyValues.text.value, RAW_TEXT_QUOTE);
    assert.equal(draft.bodyValues.html.value, RAW_HTML_QUOTE);
    // Neither half of the pair: nothing was promised, so there is nothing to withhold.
    assert.equal(result.bodyHash, undefined);
    assert.equal(result.bodyHashWithheld, undefined);
  });

  it('needs no hash for an attachment-only edit either', async () => {
    mockBodyEdit(client, DUAL_REPLY);
    const result = await client.updateDraft('draft-1', { removeAttachments: [] });
    assert.equal(result.bodyHash, undefined);
    assert.equal(result.bodyHashWithheld, undefined);
  });

  // createDraft returns the new id alone: a hash over the bytes it sent would prove nothing
  // about what the server stored, so draft_email takes its hash from a re-read instead
  // (`hashSavedDraft`).
  it('createDraft hands back an id and nothing else', async () => {
    stubMakeRequest(client, {
      methodResponses: [['Email/set', { created: { draft: { id: 'email-42' } } }, 'createDraft']],
    });
    const result = await client.createDraft({ subject: 'Hello', textBody: 'body' });
    assert.equal(result, 'email-42');
    assert.equal(typeof result, 'string');
  });

  // -- the refusal order, over inputs that trip more than one guard --

  it('coupling guard beats a stale hash: the caller is told the SHAPE to fix', async () => {
    mockBodyEdit(client, DUAL_REPLY);
    await assert.rejects(
      () => client.updateDraft('draft-1', { textBody: 'new text', bodyHash: 'bh1-not-this-draft' }),
      /editing textBody alone won't change what most recipients see/,
    );
  });

  it('coupling guard beats a stale hash on a clear, too', async () => {
    mockBodyEdit(client, DUAL_REPLY);
    await assert.rejects(
      () => client.updateDraft('draft-1', { clearFields: ['textBody'], bodyHash: 'bh1-not-this-draft' }),
      /textBody can't be cleared on its own while htmlBody is present/,
    );
  });

  it('a stale hash beats the flagged count refusal: re-read first, then worry about tokens', async () => {
    mock.method(client, 'getIdentities', async () => [SIGNING_IDENTITY]);
    mockBodyEdit(client, HTML_ONLY_REPLY);
    await assert.rejects(
      () => client.updateDraft('draft-1', {
        htmlBody: '<p>{{signature}}</p><p>{{signature}}</p>',
        expandSignature: true, bodyHash: 'bh1-not-this-draft',
      }),
      /not this draft's current one/,
    );
  });

  it('assertBodyInputs beats the coupling guard: a malformed body is the first thing to fix', async () => {
    mockBodyEdit(client, DUAL_REPLY);
    await assert.rejects(
      () => client.updateDraft('draft-1', { htmlBody: '<![CDATA[<p>Hi</p>]]>', clearFields: ['textBody'] }),
      (e: unknown) => {
        const m = (e as Error).message;
        assert.match(m, /htmlBody contains a CDATA section/);
        assert.doesNotMatch(m, /can't be cleared on its own/);
        return true;
      },
    );
  });

  it('assertBodyInputs beats the hash check as well', async () => {
    mockBodyEdit(client, DUAL_REPLY);
    await assert.rejects(
      () => client.updateDraft('draft-1', { htmlBody: '<![CDATA[<p>Hi</p>]]>', bodyHash: 'bh1-not-this-draft' }),
      (e: unknown) => {
        const m = (e as Error).message;
        assert.match(m, /htmlBody contains a CDATA section/);
        assert.doesNotMatch(m, /bodyHash/);
        return true;
      },
    );
  });

  it('coupling guard beats the flagged count refusal', async () => {
    mock.method(client, 'getIdentities', async () => [SIGNING_IDENTITY]);
    mockBodyEdit(client, DUAL_REPLY);
    await assert.rejects(
      () => client.updateDraft('draft-1', {
        textBody: '{{signature}} and {{signature}}',
        expandSignature: true, bodyHash: hashOf(DUAL_REPLY),
      }),
      /editing textBody alone won't change what most recipients see/,
    );
  });

  // -- clearFields:['forwardedMessageId'] --

  const FORWARD_DRAFT = { ...REPLY_BASE,
    inReplyTo: null, references: null,
    'header:X-Forwarded-Message-Id:asMessageIds': ['orig-msg@example.com'],
    textBody: [{ partId: 't', type: 'text/plain' }],
    bodyValues: { t: { value: 'FYI\n\n----- Original message -----\nFrom: someone' } } };

  it('de-forwards a draft, dropping the recorded X-Forwarded-Message-Id', async () => {
    const makeReq = mockBodyEdit(client, FORWARD_DRAFT);
    await client.updateDraft('draft-1', { clearFields: ['forwardedMessageId'] });
    const draft = createdDraft(makeReq);
    assert.equal(draft['header:X-Forwarded-Message-Id:asMessageIds'], undefined);
  });

  it('carries the header forward when the clear is not asked for', async () => {
    const makeReq = mockBodyEdit(client, FORWARD_DRAFT);
    await client.updateDraft('draft-1', { subject: 'Fwd: Hello (edited)' });
    const draft = createdDraft(makeReq);
    assert.deepEqual(draft['header:X-Forwarded-Message-Id:asMessageIds'], ['orig-msg@example.com']);
  });

  it('de-forwarding is metadata: it needs no bodyHash and leaves the body alone', async () => {
    const makeReq = mockBodyEdit(client, FORWARD_DRAFT);
    const result = await client.updateDraft('draft-1', { clearFields: ['forwardedMessageId'] });
    assert.equal(createdDraft(makeReq).bodyValues.text.value, FORWARD_DRAFT.bodyValues.t.value);
    assert.equal(result.bodyHash, undefined);
    assert.equal(result.bodyHashWithheld, undefined);
  });

  it('de-forwards alongside a body edit, which still needs its hash', async () => {
    const makeReq = mockBodyEdit(client, FORWARD_DRAFT);
    await client.updateDraft('draft-1', {
      clearFields: ['forwardedMessageId'], textBody: 'just my note', bodyHash: hashOf(FORWARD_DRAFT),
    });
    const draft = createdDraft(makeReq);
    assert.equal(draft['header:X-Forwarded-Message-Id:asMessageIds'], undefined);
    assert.equal(draft.bodyValues.text.value, 'just my note');
  });

  // -- non-reply draft --

  it('treats a plain (non-reply) draft exactly the same — the hash is not about replies', async () => {
    const makeReq = mockBodyEdit(client, EXISTING_DRAFT);
    await client.updateDraft('draft-1', { htmlBody: '<p>NEW</p>', bodyHash: hashOf(EXISTING_DRAFT) });
    assert.equal(createdDraft(makeReq).bodyValues.html.value, '<p>NEW</p>');
  });
});
