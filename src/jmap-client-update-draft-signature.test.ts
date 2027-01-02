import { describe, it, beforeEach, mock } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { InvalidInputError } from './coerce.js';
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
  // A draft whose stored html carries a literal `{{signature}}` inside the quoted original —
  // text somebody else wrote, handed back on every edit. The security case for the flag.
  const PLANTED_TOKEN_REPLY = { ...REPLY_BASE,
    textBody: [{ partId: 't', type: 'text/plain' }], htmlBody: [{ partId: 'h', type: 'text/html' }],
    bodyValues: {
      t: { value: 'my reply\n\nOn Sun, Jun 28, 2026, at 12:46 AM, Example Alerts wrote:\n> {{signature}}' },
      h: { value: '<p>my reply</p><blockquote type="cite"><p>{{signature}}</p></blockquote>' },
    } };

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

  // -- expandSignature --

  it('expands a {{signature}} the caller wrote when the flag is passed', async () => {
    mock.method(client, 'getIdentities', async () => [SIGNING_IDENTITY]);
    const makeReq = mockBodyEdit(client, HTML_ONLY_REPLY);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>Thanks.</p>{{signature}}', expandSignature: true, bodyHash: hashOf(HTML_ONLY_REPLY),
    });
    const html = createdDraft(makeReq).bodyValues.html.value;
    assert.match(html, /Test User/);
    assert.equal(/\{\{signature\}\}/.test(html), false);
    // The join lines show where the block landed, so an expansion withholds nothing: the hash
    // is the re-read's, as on any other body edit.
    assert.equal(result.bodyHashWithheld, undefined);
    assert.equal(result.bodyHash, hashOf(createdDraft(makeReq)));
  });

  it('issues the hash after a bodyEdits expansion too', async () => {
    mock.method(client, 'getIdentities', async () => [SIGNING_IDENTITY]);
    const makeReq = mockBodyEdit(client, HTML_ONLY_REPLY);
    const result = await client.updateDraft('draft-1', {
      bodyEdits: [{ find: '<p>my reply</p>', replace: '<p>my reply</p>{{signature}}' }],
      expandSignature: true, bodyHash: hashOf(HTML_ONLY_REPLY),
    });
    assert.match(createdDraft(makeReq).bodyValues.html.value, /Test User/);
    assert.equal(result.bodyHashWithheld, undefined);
    assert.equal(result.bodyHash, hashOf(createdDraft(makeReq)));
  });

  it('shows the join at the site that expanded, though the same sign-off text is already in the body', async () => {
    mock.method(client, 'getIdentities', async () => [SIGNING_IDENTITY]);
    mockBodyEdit(client, HTML_ONLY_REPLY);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<div><div>Test User</div></div><p>Thanks.</p>{{signature}}<p>After</p>',
      expandSignature: true, bodyHash: hashOf(HTML_ONLY_REPLY),
    });
    assert.deepEqual(result.joins, [{
      token: 'signature', part: 'htmlBody',
      above: ['Test User', 'Thanks.'], markupAbove: '</p>',
      block: ['Test User'],
      markupBelow: '<p>', below: ['After'],
    }]);
  });

  it('echoes a handed-back line beside the join neutralised and bounded', async () => {
    mock.method(client, 'getIdentities', async () => [SIGNING_IDENTITY]);
    mockBodyEdit(client, TEXT_ONLY_REPLY);
    const hostile = '> A' + String.fromCharCode(0x2028) + 'B' + String.fromCharCode(0x0085) + 'C\rD'
      + String.fromCharCode(0x202e) + 'E"F' + 'x'.repeat(200);
    const result = await client.updateDraft('draft-1', {
      textBody: `Thanks.\n{{signature}}\n${hostile}`,
      expandSignature: true, bodyHash: hashOf(TEXT_ONLY_REPLY),
    });
    const [join] = result.joins!;
    assert.deepEqual(join.block, ['--', 'Test User']);
    const below = join.below as string[];
    assert.equal(below[0], '> ABC');
    assert.ok(below[1].startsWith("DE'Fxxx") && below[1].endsWith('…') && [...below[1]].length === 121, below[1]);
  });

  it('reports no join on an unflagged edit, which inserts nothing', async () => {
    mockBodyEdit(client, HTML_ONLY_REPLY);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>Thanks.</p>{{signature}}', bodyHash: hashOf(HTML_ONLY_REPLY),
    });
    assert.equal(result.joins, undefined);
  });

  // A flagged call whose identity has no sign-off REMOVES the token and says why. It is not
  // a refusal: the flag was honoured, there was simply nothing to put there, and leaving the
  // braces in a body the caller declared its own would ship them to the recipient.
  it('removes the token and names the cause when the identity has no signature', async () => {
    mock.method(client, 'getIdentities', async () => [{ ...SIGNING_IDENTITY, textSignature: '', htmlSignature: '' }]);
    const makeReq = mockBodyEdit(client, HTML_ONLY_REPLY);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>Thanks.</p>{{signature}}', expandSignature: true, bodyHash: hashOf(HTML_ONLY_REPLY),
    });
    assert.equal(createdDraft(makeReq).bodyValues.html.value, '<p>Thanks.</p>');
    assert.ok(result.notes?.some((n) => /the sending identity has no signature configured/.test(n)));
  });

  it('keeps the backslash of an escaped {{quote}} or {{forward}} under the flag', async () => {
    mock.method(client, 'getIdentities', async () => [SIGNING_IDENTITY]);
    const makeReq = mockBodyEdit(client, HTML_ONLY_REPLY);
    await client.updateDraft('draft-1', {
      htmlBody: '<p>Thanks.</p>{{signature}}<blockquote>type \\{{quote}} or \\{{ forward }}</blockquote>',
      expandSignature: true, bodyHash: hashOf(HTML_ONLY_REPLY),
    });
    const html = createdDraft(makeReq).bodyValues.html.value;
    assert.match(html, /Test User/);
    assert.ok(
      html.endsWith('<blockquote>type \\{{quote}} or \\{{ forward }}</blockquote>'),
      `expected both escapes kept as written, got ${html}`,
    );
  });

  it('names an unverified stored From, not a missing signature, when the token is removed', async () => {
    mock.method(client, 'getIdentities', async () => [
      { ...SIGNING_IDENTITY, email: 'other@example.com', mayDelete: false },
    ]);
    const makeReq = mockBodyEdit(client, HTML_ONLY_REPLY);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>Thanks.</p>{{signature}}', expandSignature: true, bodyHash: hashOf(HTML_ONLY_REPLY),
    });
    assert.equal(createdDraft(makeReq).bodyValues.html.value, '<p>Thanks.</p>');
    assert.ok(
      result.notes?.some((n) => /is not one of your verified identities/.test(n)),
      `got ${JSON.stringify(result.notes)}`,
    );
    assert.equal(result.notes?.some((n) => /has no signature configured/.test(n)), false);
  });

  it('keeps the dangling-reference refusal for a cid the caller wrote under the flag', async () => {
    mock.method(client, 'getIdentities', async () => [SIGNING_IDENTITY]);
    mockBodyEdit(client, HTML_ONLY_REPLY);
    await assert.rejects(
      client.updateDraft('draft-1', {
        htmlBody: '<p>Thanks.</p><img src="cid:nope">{{signature}}',
        expandSignature: true, bodyHash: hashOf(HTML_ONLY_REPLY),
      }),
      (e: any) => e instanceof InvalidInputError && /^htmlBody references cid "nope"/.test(e.message),
    );
  });

  it('refuses, naming the signature, when the html sign-off displays an embedded image', async () => {
    mock.method(client, 'getIdentities', async () => [
      { ...SIGNING_IDENTITY, htmlSignature: '<div>Regards</div><img src="cid:logo">' },
    ]);
    mockBodyEdit(client, HTML_ONLY_REPLY);
    await assert.rejects(
      client.updateDraft('draft-1', {
        htmlBody: '<p>Thanks.</p>{{signature}}', expandSignature: true, bodyHash: hashOf(HTML_ONLY_REPLY),
      }),
      (e: any) => e instanceof InvalidInputError
        && /signature displays an embedded image "logo"/.test(e.message),
    );
  });

  // Both parts supplied, the token in only one: the other ships unsigned, and a recipient
  // reading that alternative sees no sign-off. Said out loud, because the body that ships is
  // the caller's and nothing here will add the missing one.
  it('says so when one supplied part took the sign-off and the other carried no token', async () => {
    mock.method(client, 'getIdentities', async () => [SIGNING_IDENTITY]);
    mockBodyEdit(client, DUAL_REPLY);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>Thanks.</p>{{signature}}', textBody: 'Thanks.',
      expandSignature: true, bodyHash: hashOf(DUAL_REPLY),
    });
    assert.ok(result.notes?.some((n) => /textBody carries none/.test(n)));
  });

  // The same shape with NOTHING to expand. The other part carried the token, but the identity
  // has no sign-off, so the token was removed and no sign-off landed anywhere — saying it
  // "expanded in htmlBody" beside the note saying it could not would be a receipt for an
  // event that did not happen, and the two notes would contradict each other.
  it('does not claim the other part expanded when nothing expanded there', async () => {
    mock.method(client, 'getIdentities', async () => [{ ...SIGNING_IDENTITY, textSignature: '', htmlSignature: '' }]);
    mockBodyEdit(client, DUAL_REPLY);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>Thanks.</p>{{signature}}', textBody: 'Thanks.',
      expandSignature: true, bodyHash: hashOf(DUAL_REPLY),
    });
    assert.ok(result.notes?.some((n) => /has no signature configured/.test(n)));
    assert.equal(result.notes?.some((n) => /expanded in htmlBody/.test(n)), false);
  });

  it('refuses the flag when the body carries no {{signature}} to expand', async () => {
    mock.method(client, 'getIdentities', async () => [SIGNING_IDENTITY]);
    const makeReq = mockBodyEdit(client, HTML_ONLY_REPLY);
    await assert.rejects(
      () => client.updateDraft('draft-1', {
        htmlBody: '<p>Thanks.</p>', expandSignature: true, bodyHash: hashOf(HTML_ONLY_REPLY),
      }),
      /carries no \{\{signature\}\}/,
    );
    // Refused before anything is written, the same as its sibling below: the caller's body
    // was otherwise perfectly storable, so an implementation that stored it and complained
    // afterwards would leave a draft rewritten by a call that reported failure.
    assert.equal(makeReq.mock.calls.some((c) => c.arguments[0].methodCalls[0][1].create), false);
  });

  // THE PAIR. Same body, same draft, the flag the only difference. A table built only from
  // flagged inputs would read green on an implementation that refused both.
  it('UNFLAGGED: two bare {{signature}} the stored body did not have are stored, with a note naming the flag', async () => {
    const makeReq = mockBodyEdit(client, HTML_ONLY_REPLY);
    const body = '<p>{{signature}}</p><p>and again {{signature}}</p>';
    const result = await client.updateDraft('draft-1', { htmlBody: body, bodyHash: hashOf(HTML_ONLY_REPLY) });
    assert.equal(createdDraft(makeReq).bodyValues.html.value, body);
    assert.deepEqual(result.notes, [
      'htmlBody carries 2 {{signature}} tokens the stored body did not, and this edit stored ' +
      'the body as written. Pass expandSignature: true to expand it.',
    ]);
  });

  it('FLAGGED: the identical body is refused, naming the count and the escape', async () => {
    mock.method(client, 'getIdentities', async () => [SIGNING_IDENTITY]);
    const makeReq = mockBodyEdit(client, HTML_ONLY_REPLY);
    const body = '<p>{{signature}}</p><p>and again {{signature}}</p>';
    await assert.rejects(
      () => client.updateDraft('draft-1', { htmlBody: body, expandSignature: true, bodyHash: hashOf(HTML_ONLY_REPLY) }),
      (e: unknown) => {
        const m = (e as Error).message;
        assert.match(m, /htmlBody carries 2 \{\{signature\}\} tokens/);
        assert.match(m, /\\\{\{signature\}\}/);
        return true;
      },
    );
    // Refused BEFORE anything expands: no create call, so nothing was written and no block
    // was built. An oracle that only asked "was it refused" would miss this.
    assert.equal(makeReq.mock.calls.some((c) => c.arguments[0].methodCalls[0][1].create), false);
  });

  // The escape, under the flag: the backslash is consumed and the bare braces are stored.
  // NO note is emitted for it, and that is what this pins. The escape notes exist to tell an
  // UNFLAGGED caller that its backslash shipped as literal text, which is not what happened
  // here — under the flag the escape did exactly what it is for.
  it('consumes the escape under the flag and stores the bare token, silently', async () => {
    mock.method(client, 'getIdentities', async () => [SIGNING_IDENTITY]);
    const makeReq = mockBodyEdit(client, HTML_ONLY_REPLY);
    const result = await client.updateDraft('draft-1', {
      htmlBody: String.raw`<p>write \{{signature}} to mean the token</p>{{signature}}`,
      expandSignature: true, bodyHash: hashOf(HTML_ONLY_REPLY),
    });
    const html = createdDraft(makeReq).bodyValues.html.value;
    assert.match(html, /write \{\{signature\}\} to mean the token/);
    assert.match(html, /Test User/); // the unescaped one still expanded
    assert.equal(result.notes, undefined); // the escape note is for UNFLAGGED edits
  });

  // Unflagged, the backslash is not consumed — the body is stored byte for byte, backslash
  // included — so the caller is told, because it almost certainly meant the braces alone.
  it('reports an escape the caller added on an UNFLAGGED edit, where the backslash ships', async () => {
    const makeReq = mockBodyEdit(client, HTML_ONLY_REPLY);
    const body = String.raw`<p>write \{{signature}} to mean the token</p>`;
    const result = await client.updateDraft('draft-1', { htmlBody: body, bodyHash: hashOf(HTML_ONLY_REPLY) });
    assert.equal(createdDraft(makeReq).bodyValues.html.value, body);
    assert.ok(result.notes?.some((n) => /an escaped token spelling the stored body did not/.test(n)));
  });

  // The converse. The escape
  // notes are keyed on a COUNT RISE against the stored bytes, exactly as the {{signature}}
  // note is, so an escape the body handed back already carried ships in silence — otherwise
  // the original author's text would be reported back on every edit of that draft forever.
  it('says nothing about an escape the body handed back already carried', async () => {
    const stored = String.raw`<p>they wrote \{{signature}} in the original</p>`;
    const carriesEscape = { ...REPLY_BASE,
      textBody: [{ partId: 'h', type: 'text/html' }], htmlBody: [{ partId: 'h', type: 'text/html' }],
      bodyValues: { h: { value: stored } } };
    const makeReq = mockBodyEdit(client, carriesEscape);
    const result = await client.updateDraft('draft-1', { htmlBody: stored, bodyHash: hashOf(carriesEscape) });
    assert.equal(createdDraft(makeReq).bodyValues.html.value, stored);
    assert.equal((result.notes ?? []).some((n) => /an escaped token spelling/.test(n)), false);
  });

  // The security case for the flag rather than the token: the second token here is one the
  // ORIGINAL's author wrote, sitting inside the quoted history the caller hands back.
  it('stores a planted {{signature}} unchanged and in silence on an unflagged edit', async () => {
    const makeReq = mockBodyEdit(client, PLANTED_TOKEN_REPLY);
    const stored = PLANTED_TOKEN_REPLY.bodyValues.h.value;
    const result = await client.updateDraft('draft-1', {
      htmlBody: stored, textBody: PLANTED_TOKEN_REPLY.bodyValues.t.value,
      bodyHash: hashOf(PLANTED_TOKEN_REPLY),
    });
    assert.equal(createdDraft(makeReq).bodyValues.html.value, stored);
    // No note: the count did not rise, so nothing the caller did is being reported back.
    assert.deepEqual(result.notes, undefined);
  });
});
