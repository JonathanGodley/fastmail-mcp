import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { composeDraftEmail, isSettableMessageId, sanitizeEmlFilename } from './draft-email-handler.js';
import type { DraftEmailClient } from './draft-email-handler.js';
import { InvalidInputError, registerSecret } from './coerce.js';
import {
  CAUSE_SENTENCE, noteAttachmentsExcluded, noteDroppedQuoteImages, noteTokenEmpty,
} from './inline-notes.js';
import { EMAIL_BODY_PROPERTIES } from './jmap-email-properties.js';
import { buildBodyParts, normalizeBodies } from './body-format.js';
import { noteComposeSubjectPrefix } from './subject-prefix.js';
import { formatDraftEmailResult } from './response-formatters.js';
import { bodyHash, collectDraftBodyParts, resolveDraftBodyHash } from './body-hash.js';
import { JOIN_LINE_ECHO_LIMIT } from './body-joins.js';

// ---------------------------------------------------------------------------
// Fixtures
// ---------------------------------------------------------------------------

// A raw-JMAP-shaped original, as getEmailById returns it.
function makeOriginal(over: any = {}) {
  return {
    id: 'o1',
    blobId: 'blob-orig',
    messageId: ['orig-msg@example.com'],
    references: ['root@example.com'],
    subject: 'Project update',
    from: [{ name: 'Alex Example', email: 'jon@example.com' }],
    to: [{ email: 'me@example.com' }],
    sentAt: '2026-06-15T03:29:02Z',
    textBody: [{ partId: 't', type: 'text/plain' }],
    htmlBody: [{ partId: 'h', type: 'text/html' }],
    bodyValues: { t: { value: 'original text' }, h: { value: '<p>original html</p>' } },
    ...over,
  };
}

const SIGNED_IDENTITY = {
  id: 'id-1',
  name: 'Test User',
  email: 'me@example.com',
  mayDelete: false,
  textSignature: 'Kind regards,\nTest User',
  htmlSignature: '<div>Kind regards,</div><div>Test User</div>',
};

const UNSIGNED_IDENTITY = { id: 'id-1', name: 'Test User', email: 'me@example.com' };

// An original whose html displays an embedded image the message really carries.
const inlinePng = {
  partId: '4', blobId: 'blob-png', type: 'image/png', size: 70, name: 'pic.png',
  disposition: 'inline', cid: 'img-1',
};
function withInlineImage(over: any = {}) {
  return makeOriginal({
    bodyValues: { t: { value: 'original text' }, h: { value: '<p>hi <img src="cid:img-1"></p>' } },
    attachments: [inlinePng],
    ...over,
  });
}

/** A spy client: records what each method was called with, serves one canned original. */
function spyClient(original: any = makeOriginal(), over: Partial<DraftEmailClient> = {}) {
  const calls: any = { gets: [] as string[] };
  const client: DraftEmailClient = {
    getEmailById: async (id) => {
      calls.gets.push(id);
      // Serves two jobs: fetching the original, and the post-save read-back. The saved id
      // is what tells them apart, and the read-back must echo what this call attached or
      // every image-bearing draft grows a spurious "not found on the saved draft" note.
      if (id === 'draft-9') {
        return { id, attachments: (calls.draft?.attachments ?? []).map((p: any) => ({ ...p, size: 70 })) };
      }
      return original;
    },
    getIdentities: async () => [SIGNED_IDENTITY],
    uploadAttachments: async (specs, dir, allowBlob, options) => {
      calls.upload = { specs, dir, allowBlob, options };
      return [];
    },
    createDraft: async (p) => { calls.draft = p; return 'draft-9'; },
    readDraftBody: async (id) => savedDraft(id, calls.draft),
    ...over,
  };
  return { client, calls };
}

/**
 * The saved draft as the hash re-read returns it: what `createDraft` would store for these
 * params, through the same `normalizeBodies` and `buildBodyParts` it uses.
 */
function savedDraft(id: string, params: any) {
  return {
    id,
    keywords: { $draft: true },
    ...buildBodyParts(normalizeBodies({ textBody: params?.textBody, htmlBody: params?.htmlBody })),
  };
}

const compose = (args: any, client: DraftEmailClient, dir?: string, allowBlob = false) =>
  composeDraftEmail(args, client, dir, allowBlob);

/**
 * The shape of an identifier this server mints for an image it carries out of a fetched
 * message. Production mints from the CSPRNG, so the value cannot be pinned — but the shape
 * can, and every assertion that follows a minted part through to the stored body reads the
 * value back off `createDraft` rather than predicting it.
 */
const MINTED_CID = /^ii-[0-9a-f]{32}@inline\.invalid$/;

/** The note a reply gets when it placed no {{quote}}. */
const NOTE_REPLY_UNQUOTED =
  'This reply was stored without the original: place {{quote}} in the body to include it.';

function count(haystack: string, needle: string): number {
  return haystack.split(needle).length - 1;
}

/**
 * The refusal message a call produced, for assertions about what a message must NOT contain.
 * A `assert.rejects` regex can only pin what is present; an absent spelling needs the string.
 * Fails the test if the call resolved rather than refusing.
 */
async function messageFrom(run: () => Promise<unknown>): Promise<string> {
  try {
    await run();
  } catch (err) {
    return (err as Error).message;
  }
  assert.fail('expected the call to be refused, but it resolved');
}

// ---------------------------------------------------------------------------
// Mode, and the parameters that belong to one mode
// ---------------------------------------------------------------------------

describe('draft_email — mode', () => {
  it('refuses a missing mode, naming all three and saying it is not defaulted', async () => {
    const { client, calls } = spyClient();
    await assert.rejects(
      () => compose({ textBody: 'hi' }, client),
      /mode is required and must be exactly one of "new", "reply" or "forward".*not defaulted/s,
    );
    assert.equal(calls.draft, undefined);
  });

  it('refuses a mode that is not one of the three, rather than guessing', async () => {
    const { client } = spyClient();
    await assert.rejects(() => compose({ mode: 'Reply', textBody: 'hi' }, client), /must be exactly one of/);
    await assert.rejects(() => compose({ mode: 'replyall', textBody: 'hi' }, client), /must be exactly one of/);
  });

  it('requires originalEmailId on reply and forward, and refuses it on new', async () => {
    const { client } = spyClient();
    await assert.rejects(() => compose({ mode: 'reply', textBody: 'hi' }, client), /originalEmailId is required for mode:'reply'/);
    await assert.rejects(() => compose({ mode: 'forward', textBody: 'hi' }, client), /originalEmailId is required for mode:'forward'/);
    await assert.rejects(
      () => compose({ mode: 'new', textBody: 'hi', originalEmailId: 'o1' }, client),
      /originalEmailId applies to mode:'reply' and mode:'forward' only/,
    );
  });

  it('refuses each mode-only parameter in one message shape, so the rule is learnt once', async () => {
    const { client } = spyClient();
    const cases: [string, any][] = [
      ['mailbox', { mode: 'reply', originalEmailId: 'o1', textBody: 'hi', mailbox: 'Drafts' }],
      ['inReplyTo', { mode: 'reply', originalEmailId: 'o1', textBody: 'hi', inReplyTo: ['thread@example.com'] }],
      ['references', { mode: 'reply', originalEmailId: 'o1', textBody: 'hi', references: ['thread@example.com'] }],
      ['asAttachment', { mode: 'new', textBody: 'hi', asAttachment: true }],
      ['includeOriginalAttachments', { mode: 'new', textBody: 'hi', includeOriginalAttachments: false }],
    ];
    for (const [param, args] of cases) {
      await assert.rejects(
        () => compose(args, client),
        new RegExp(`^McpError: MCP error -32602: ${param} applies to mode:'(new|forward)' only \\(this call is mode:'(new|reply)'\\)\\.$`),
        param,
      );
    }
  });

  it('reads an explicit null on a mode-only parameter as absent, as a lenient client sends it', async () => {
    const nulls = {
      asAttachment: null, includeOriginalAttachments: null, mailbox: null,
      inReplyTo: null, references: null,
    };
    const { client, calls } = spyClient();
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'hi', ...nulls }, client);
    assert.equal(calls.draft.inReplyTo?.[0], 'orig-msg@example.com');
    await compose({ mode: 'new', textBody: 'hi', originalEmailId: null, ...nulls }, client);
    assert.equal(calls.draft.textBody, 'hi');
    assert.equal('mailbox' in calls.draft, false);
    await assert.rejects(
      () => compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'hi', asAttachment: false }, client),
      /asAttachment applies to mode:'forward' only/,
    );
  });

  it('requires `to` on a forward — there is no default recipient', async () => {
    const { client } = spyClient();
    await assert.rejects(
      () => compose({ mode: 'forward', originalEmailId: 'o1', htmlBody: '{{forward}}' }, client),
      /to is required for a forward/,
    );
  });

  it('takes the recipient fields and the threading headers as an array OR a bare string', async () => {
    // Both declarations are `['array','string']`, so a client that sends one address or one
    // Message-ID as a scalar is not rejected.
    const { client, calls } = spyClient();
    await compose(
      {
        mode: 'new', to: 'sam@example.com', cc: 'cara@example.com',
        inReplyTo: 'thread@example.com', references: 'root@example.com,thread@example.com',
        textBody: 'hi',
      },
      client,
    );
    assert.deepEqual(calls.draft.to, ['sam@example.com']);
    assert.deepEqual(calls.draft.cc, ['cara@example.com']);
    assert.deepEqual(calls.draft.inReplyTo, ['thread@example.com']);
    assert.deepEqual(calls.draft.references, ['root@example.com', 'thread@example.com']);
  });

  for (const param of ['inReplyTo', 'references']) {
    for (const [value, message] of [
      [42, `${param} must be an array of strings`],
      [{ id: 'x' }, `${param} must be an array of strings`],
      [[null], `${param}[0] must be a string; received null.`],
      [[''], `${param}[0] must be a non-empty string.`],
    ] as Array<[unknown, string]>) {
      it(`refuses a ${param} of ${JSON.stringify(value)} rather than writing an unthreaded or wrong header`, async () => {
        const { client, calls } = spyClient();
        await assert.rejects(
          compose({ mode: 'new', to: 'sam@example.com', textBody: 'hi', [param]: value }, client),
          (e: any) => e instanceof InvalidInputError && e.message.startsWith(message),
        );
        assert.equal(calls.draft, undefined);
      });
    }
  }

  it("keeps the contentless-draft guard on mode:'new', testing bodies with isBlank", async () => {
    const { client } = spyClient();
    await assert.rejects(() => compose({ mode: 'new' }, client), /At least one of to, subject, textBody, htmlBody, or attachments/);
    // A whitespace-only body is contentless too.
    await assert.rejects(() => compose({ mode: 'new', textBody: '   ' }, client), /At least one of to, subject/);
  });
});

// ---------------------------------------------------------------------------
// Token acceptance — every refusal from the scan alone
// ---------------------------------------------------------------------------

describe('draft_email — token refusals, decided before anything is built', () => {
  it('refuses a near-miss spelling rather than guessing what was meant', async () => {
    const { client, calls } = spyClient();
    for (const miss of ['{{Quote}}', '{{{quote}}}', '{quote}}']) {
      await assert.rejects(
        () => compose({ mode: 'reply', originalEmailId: 'o1', htmlBody: `<p>hi</p>${miss}` }, client),
        /which is not a token.*on mode:'reply' the exact spellings are \{\{signature\}\} and \{\{quote\}\}/s,
        miss,
      );
    }
    assert.equal(calls.draft, undefined);
  });

  it('names only the spellings the mode accepts, so the refusal offers nothing it would reject', async () => {
    // The mode gate refuses the other mode's history token in every spelling, so listing it
    // here would hand the caller a spelling this same call is about to reject.
    const { client } = spyClient();

    const replyMessage = await messageFrom(
      () => compose({ mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>hi</p>{{Signature}}' }, client),
    );
    assert.match(replyMessage, /which is not a token/);
    assert.ok(replyMessage.includes('{{quote}}'), replyMessage);
    assert.ok(!replyMessage.includes('{{forward}}'), replyMessage);

    const forwardMessage = await messageFrom(
      () => compose(
        { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], htmlBody: '<p>hi</p>{{Signature}}' },
        client,
      ),
    );
    assert.ok(forwardMessage.includes('{{forward}}'), forwardMessage);
    assert.ok(!forwardMessage.includes('{{quote}}'), forwardMessage);

    // A new message has no history token at all, so it is offered neither — and the sentence
    // goes singular rather than leaving "the exact spellings are {{signature}}".
    const newMessage = await messageFrom(
      () => compose({ mode: 'new', htmlBody: '<p>hi</p>{{Signature}}' }, client),
    );
    assert.match(newMessage, /on mode:'new' the exact spelling is \{\{signature\}\}, lower case/);
    assert.ok(!newMessage.includes('{{quote}}'), newMessage);
    assert.ok(!newMessage.includes('{{forward}}'), newMessage);

    // Every mode names the caller's own spelling back and offers the escape.
    for (const message of [replyMessage, forwardMessage, newMessage]) {
      assert.ok(message.includes('"{{Signature}}"'), message);
      assert.match(message, /escape them: \\\{\{signature\}\} ships the literal token/);
      assert.match(message, /consumed only before a token name/);
    }
  });

  it('treats internal whitespace as part of the token, not as a near-miss', async () => {
    // `\s` inside the braces is trimmed by the one alternation, so `{{ quote }}` IS the
    // token. Pinned here because it is the spelling a caller is likeliest to write, and
    // refusing it would read as a near-miss bug rather than as a rule.
    const { client, calls } = spyClient();
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'hi\n{{ quote }}' }, client);
    assert.match(calls.draft.textBody, /wrote:\n> original text/);
  });

  it('offers each mode exactly its own history token', async () => {
    const { client } = spyClient();
    await assert.rejects(
      () => compose({ mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>hi</p>{{forward}}' }, client),
      /\{\{forward\}\} does not apply to mode:'reply'; use \{\{quote\}\} instead\./,
    );
    await assert.rejects(
      () => compose({ mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], htmlBody: '<p>hi</p>{{quote}}' }, client),
      /\{\{quote\}\} does not apply to mode:'forward'; use \{\{forward\}\} instead\./,
    );
    await assert.rejects(
      () => compose({ mode: 'new', htmlBody: '<p>hi</p>{{quote}}' }, client),
      /\{\{quote\}\} does not apply to mode:'new' \(a new message has no history to place\)\./,
    );
  });

  it('says how to write the braces as text when refusing a wrong-mode token', async () => {
    const { client } = spyClient();
    const message = await messageFrom(() => compose(
      { mode: 'new', to: ['sam@example.com'], textBody: 'type {{quote}} to quote' }, client,
    ));
    assert.match(message, /does not apply to mode:'new'/);
    assert.match(message, /To write braces as text, escape them/);
  });

  it('says how to write the braces as text when refusing {{forward}} with asAttachment', async () => {
    const { client } = spyClient();
    const message = await messageFrom(() => compose(
      {
        mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], asAttachment: true,
        textBody: 'type {{forward}} to forward',
      },
      client,
    ));
    assert.match(message, /does not apply to an asAttachment forward/);
    assert.match(message, /drop asAttachment to forward inline\. To write braces as text, escape them/);
  });

  it('refuses {{forward}} alongside asAttachment: the original already rides whole', async () => {
    const { client } = spyClient();
    await assert.rejects(
      () => compose(
        { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], asAttachment: true, htmlBody: '<p>n</p>{{forward}}' },
        client,
      ),
      /\{\{forward\}\} does not apply to an asAttachment forward/,
    );
  });

  it('refuses a forward that places neither {{forward}} nor asAttachment', async () => {
    const { client, calls } = spyClient();
    await assert.rejects(
      () => compose({ mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], htmlBody: '<p>FYI</p>' }, client),
      /A forward must place \{\{forward\}\} in a body part, or pass asAttachment:true/,
    );
    assert.equal(calls.draft, undefined);
  });

  it('refuses a token placed in one supplied part but not the other', async () => {
    const { client } = spyClient();
    await assert.rejects(
      () => compose(
        { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>hi</p><div>{{signature}}</div>', textBody: 'hi' },
        client,
      ),
      /\{\{signature\}\} is in htmlBody but not in textBody\./,
    );
    await assert.rejects(
      () => compose(
        { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>hi</p>', textBody: 'hi\n{{quote}}' },
        client,
      ),
      /\{\{quote\}\} is in textBody but not in htmlBody\./,
    );
    assert.equal(
      await messageFrom(() => compose(
        { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>hi</p>', textBody: 'hi\n{{quote}}' },
        client,
      )),
      'MCP error -32602: {{quote}} is in textBody but not in htmlBody. When you supply both ' +
      'parts, place each token in both, or supply only one part.',
    );
  });

  it('refuses the same token twice in one part', async () => {
    const { client, calls } = spyClient();
    await assert.rejects(
      () => compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'a {{quote}} b {{quote}} c' }, client),
      /\{\{quote\}\} appears 2 times in textBody; a token may be placed once per part.*escape it \(\\\{\{quote\}\}\)/s,
    );
    await assert.rejects(
      () => compose({ mode: 'new', htmlBody: '<div>{{signature}}</div><div>{{signature}}</div>' }, client),
      /\{\{signature\}\} appears 2 times in htmlBody/,
    );
    assert.equal(calls.draft, undefined);
  });

  it('counts unescaped EXACT tokens only, so an escaped twin is not a repeat', async () => {
    const { client, calls } = spyClient();
    await compose({ mode: 'new', textBody: 'a {{signature}} b \\{{signature}} c' }, client);
    assert.equal(calls.draft.textBody, 'a Kind regards,\nTest User b {{signature}} c');
  });

  it("refuses a wrong-mode token in ANY spelling, for the mode rather than the spelling", async () => {
    // The near-miss message lists this mode's own spellings, so on a reply it would answer
    // {{{forward}}} with {{signature}} and {{quote}} and never say the true thing — that a
    // reply has no forwarded block at all. The mode gate has to run first to say it.
    const { client } = spyClient();
    for (const spelling of ['{{forward}}', '{{Forward}}', '{{{forward}}}']) {
      await assert.rejects(
        () => compose({ mode: 'reply', originalEmailId: 'o1', htmlBody: `<p>hi</p>${spelling}` }, client),
        /\{\{forward\}\} does not apply to mode:'reply'; use \{\{quote\}\} instead\./,
        spelling,
      );
    }
    // A single brace each side is ordinary prose and reaches no gate at all.
    const { client: c2, calls } = spyClient();
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'see {forward} below\n{{quote}}' }, c2);
    assert.match(calls.draft.textBody, /see \{forward\} below/);
  });

  it('runs each gate across the WHOLE call, so no part can jump the order', async () => {
    // textBody is scanned first, so a per-part loop would report its near-miss and never
    // reach htmlBody's wrong-mode token.
    const { client } = spyClient();
    await assert.rejects(
      () => compose(
        { mode: 'reply', originalEmailId: 'o1', textBody: 'hi {{Quote}}', htmlBody: '<p>hi</p>{{forward}}' },
        client,
      ),
      /\{\{forward\}\} does not apply to mode:'reply'/,
    );
    // And the one-part refusal comes before both forward gates.
    await assert.rejects(
      () => compose(
        { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], asAttachment: true, htmlBody: '<p>n</p>{{forward}}', textBody: 'n' },
        client,
      ),
      /\{\{forward\}\} is in htmlBody but not in textBody\./,
    );
    await assert.rejects(
      () => compose(
        { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], htmlBody: '<p>n</p>{{signature}}', textBody: 'n' },
        client,
      ),
      /\{\{signature\}\} is in htmlBody but not in textBody\./,
    );
  });

  it('accepts a token in the only supplied part, and derives the other from it', async () => {
    const { client, calls } = spyClient();
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>hi</p><div>{{signature}}</div>' }, client,
    );
    assert.equal(r.emailId, 'draft-9');
    assert.match(calls.draft.htmlBody, /Kind regards/);
    assert.equal(calls.draft.textBody, undefined);
  });
});

// ---------------------------------------------------------------------------
// THE SECURITY PIN
// ---------------------------------------------------------------------------
//
// Expansion is a SINGLE PASS over the caller's OWN authored body, run before any fetched
// content is joined in. The quote and forwarded blocks are built from an attacker-authored
// original: a token spelling inside a stranger's email lands on the REPLACEMENT side of the
// substitution, where String.prototype.replace never rescans it, and must ship as inert text.
//
// Six pairs — each of the two history blocks against each of the three spellings — asserted
// in BOTH parts. The sharp assertion is the COUNT: the spelling appears exactly once in the
// stored body (the copy carried out of the original) and never twice, never zero times, and
// the signature block's own text never appears at all, because the caller placed no
// {{signature}} anywhere in these calls.

describe('draft_email — a token inside a fetched block stays inert (single-pass expansion)', () => {
  const SPELLINGS = ['{{signature}}', '{{quote}}', '{{forward}}'] as const;

  function poisoned(spelling: string) {
    return makeOriginal({
      bodyValues: {
        t: { value: `before ${spelling} after` },
        h: { value: `<p>before ${spelling} after</p>` },
      },
    });
  }

  for (const spelling of SPELLINGS) {
    it(`carries ${spelling} out of a QUOTED original as literal text, in both parts`, async () => {
      const { client, calls } = spyClient(poisoned(spelling));
      await compose(
        {
          mode: 'reply', originalEmailId: 'o1',
          htmlBody: '<p>my reply</p>{{quote}}',
          textBody: 'my reply\n{{quote}}',
        },
        client,
      );
      for (const part of ['htmlBody', 'textBody'] as const) {
        const body: string = calls.draft[part];
        assert.equal(count(body, spelling), 1, `${part} should carry exactly one inert ${spelling}`);
        assert.doesNotMatch(body, /Kind regards/, `${part} must not have grown a signature`);
      }
      // A re-run would have expanded the carried {{quote}} into a second attribution line.
      assert.equal(count(calls.draft.textBody, 'wrote:'), 1);
    });

    it(`carries ${spelling} out of a FORWARDED original as literal text, in both parts`, async () => {
      const { client, calls } = spyClient(poisoned(spelling));
      await compose(
        {
          mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'],
          htmlBody: '<p>FYI</p>{{forward}}',
          textBody: 'FYI\n{{forward}}',
        },
        client,
      );
      for (const part of ['htmlBody', 'textBody'] as const) {
        const body: string = calls.draft[part];
        assert.equal(count(body, spelling), 1, `${part} should carry exactly one inert ${spelling}`);
        assert.doesNotMatch(body, /Kind regards/, `${part} must not have grown a signature`);
      }
      // A re-run would have expanded the carried {{forward}} into a second header block.
      assert.equal(count(calls.draft.textBody, '----- Original message -----'), 1);
    });
  }
});

// ---------------------------------------------------------------------------
// The image-ordering pin
// ---------------------------------------------------------------------------

describe('draft_email — the authored-image plan reads PRE-expansion, the closure check POST', () => {
  it('embeds a quoted image with no attachment source enabled, and points the body at it', async () => {
    // This one call pins BOTH ends of the order. planAuthoredInlineImages runs on the
    // caller's own html, which carries no cid: reference at all — run after expansion it
    // would see the block's minted identifier as an authored reference with no attachment
    // source enabled and refuse. checkInlineClosure runs on what actually ships — run
    // before expansion it would find the minted cid referenced nowhere and throw.
    const { client, calls } = spyClient(withInlineImage());
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>hi</p>{{quote}}' }, client,
    );
    assert.equal(r.emailId, 'draft-9');
    const minted = calls.draft.attachments.filter((p: any) => p.blobId === 'blob-png');
    assert.equal(minted.length, 1);
    assert.match(minted[0].cid, /^ii-[0-9a-f]{32}@inline\.invalid$/);
    assert.equal(minted[0].disposition, 'inline');
    // The stored quote points at the MINTED identifier, not the original's own cid:img-1.
    assert.ok(calls.draft.htmlBody.includes(`src="cid:${minted[0].cid}"`), calls.draft.htmlBody);
    assert.doesNotMatch(calls.draft.htmlBody, /cid:img-1/);
    assert.deepEqual(r.notes, [
      'This draft embeds 1 image(s) from the quoted message (1 KB).',
      'Identity me@example.com has a signature; this body has no {{signature}}, so it was ' +
      'stored as written. To add one on edit_draft, place the token and pass expandSignature: true.',
    ]);
  });

  it('drops a minted image the expanded body does not really reference, and says so', async () => {
    // A token expanded inside an html comment leaves the block's markup in the body with its
    // <img> outside the document. checkInlineClosure throwing is the wrong answer for
    // something a caller can cause, so the part is dropped before assembly and named on the
    // result instead.
    const { client, calls } = spyClient(withInlineImage());
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>hi</p><!-- {{quote}} -->' }, client,
    );
    assert.equal(r.emailId, 'draft-9');
    assert.equal((calls.draft.attachments ?? []).length, 0);
    assert.ok(
      r.notes!.some((n) => /were dropped: after expansion no body written by this call references them/.test(n)),
      JSON.stringify(r.notes),
    );
    assert.ok(r.notes!.every((n) => !/embeds/.test(n)), JSON.stringify(r.notes));
  });

  it('carries a forwarded image the expanded body does not reference as an attachment, and says so once', async () => {
    const { client, calls } = spyClient(withInlineImage());
    const r = await compose(
      {
        mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'],
        htmlBody: '<p>hi</p><!-- {{forward}} -->',
      },
      client,
    );
    const carried = (calls.draft.attachments ?? []).filter((p: any) => p.blobId === 'blob-png');
    assert.equal(carried.length, 1, JSON.stringify(calls.draft.attachments));
    assert.equal(carried[0].disposition, 'attachment');
    assert.equal(carried[0].cid, undefined);
    assert.ok(r.notes!.every((n) => !/embeds/.test(n) && !/were dropped/.test(n)), JSON.stringify(r.notes));
    assert.equal(r.notes!.filter((n) => /pic\.png/.test(n)).length, 1, JSON.stringify(r.notes));
    assert.ok(
      r.notes!.some((n) => /ride as regular attachments.*inside a comment or an attribute/s.test(n)),
      JSON.stringify(r.notes),
    );
  });

  it('names the placement cause when includeOriginalAttachments:false leaves an undisplayed image behind', async () => {
    const { client, calls } = spyClient(withInlineImage());
    const r = await compose(
      {
        mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'],
        htmlBody: '<p>hi</p><!-- {{forward}} -->', includeOriginalAttachments: false,
      },
      client,
    );
    assert.equal((calls.draft.attachments ?? []).length, 0);
    const about = r.notes!.filter((n) => /pic\.png|image/.test(n));
    assert.equal(about.length, 1, JSON.stringify(r.notes));
    assert.match(about[0], /inside a comment or an attribute/);
    assert.match(about[0], /includeOriginalAttachments is false/);
    assert.equal(
      about[0],
      '1 image(s) the forwarded original displayed ("pic.png") were left out: after expansion ' +
      'no body written by this call references them, and includeOriginalAttachments is false. ' +
      'A token placed inside a comment or an attribute is the usual cause.',
    );
  });

  it('names no part when the undisplayed forwarded image has no filename', async () => {
    const { name: _unnamed, ...nameless } = inlinePng;
    const { client } = plainClient(withInlineImage({ attachments: [nameless] }));
    const r = await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], htmlBody: '<p>hi</p><!-- {{forward}} -->' },
      client,
    );
    assert.deepEqual(r.notes, [
      '1 image(s) the forwarded original displayed ride as regular attachments: after expansion ' +
      'no body written by this call references them. A token placed inside a comment or an ' +
      'attribute is the usual cause.',
    ]);
  });

  // An apostrophe in the original closes a single-quoted attribute part-way through the block,
  // so the images before it are inside the attribute and the ones after it are live: a PARTIAL
  // drop. More are dropped than kept, and a Content-ID shared by two parts sits among the live
  // ones, so the counts each filter feeds cannot coincide by accident.
  const splitByApostrophe = () => makeOriginal({
    bodyValues: {
      t: { value: 'original text' },
      h: {
        value: '<p><img src="cid:img-1"><img src="cid:img-2"></p><p>it\'s</p>' +
          '<p><img src="cid:img-3"><img src="cid:twin"></p>',
      },
    },
    attachments: [
      { ...inlinePng, partId: '4', blobId: 'blob-1', name: 'one.png', cid: 'img-1' },
      { ...inlinePng, partId: '5', blobId: 'blob-2', name: 'two.png', cid: 'img-2' },
      { ...inlinePng, partId: '6', blobId: 'blob-3', name: 'three.png', cid: 'img-3' },
      { ...inlinePng, partId: '7', blobId: 'blob-t1', name: 't1.png', cid: 'twin' },
      { ...inlinePng, partId: '8', blobId: 'blob-t2', name: 't2.png', cid: 'twin' },
    ],
  });

  it('on a reply, embeds the image still displayed and drops only the one that is not', async () => {
    const { client, calls } = plainClient(splitByApostrophe());
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: "<p title='{{quote}}'>x</p>" }, client,
    );
    const attached = calls.draft.attachments.map((p: any) => p.blobId);
    assert.deepEqual(attached, ['blob-3']);
    assert.match(calls.draft.attachments[0].cid, MINTED_CID);
    assert.deepEqual(r.notes, [
      'Embedded 1 of 3 image part(s) referenced by the quote (1 KB embedded); 2 could not be ' +
      'embedded and are not part of this draft.',
      '2 image(s) the quoted original displayed ("one.png", "two.png") were dropped: after ' +
      'expansion no body written by this call references them. A token placed inside a comment ' +
      'or an attribute is the usual cause.',
    ]);
  });

  it('on a forward, embeds the image still displayed and carries only the one that is not', async () => {
    const { client, calls } = plainClient(splitByApostrophe());
    const r = await compose(
      {
        mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'],
        htmlBody: "<p title='{{forward}}'>x</p>",
      },
      client,
    );
    const shape = calls.draft.attachments.map((p: any) => [p.blobId, MINTED_CID.test(p.cid ?? '') ? 'minted' : p.disposition]);
    assert.deepEqual(shape, [
      ['blob-1', 'attachment'], ['blob-2', 'attachment'], ['blob-t1', 'attachment'],
      ['blob-t2', 'attachment'], ['blob-3', 'minted'],
    ]);
    assert.deepEqual(r.notes, [
      'This draft embeds 1 image(s) from the original (1 KB).',
      '2 media part(s) could not be embedded and were attached as regular attachments: ' +
      '"t1.png", "t2.png" — drop {{forward}} and pass asAttachment: true to forward the ' +
      'original whole, then delete this draft.',
      '2 image(s) the forwarded original displayed ("one.png", "two.png") ride as regular ' +
      'attachments: after expansion no body written by this call references them. A token ' +
      'placed inside a comment or an attribute is the usual cause.',
    ]);
  });
});

// ---------------------------------------------------------------------------
// Placement: nothing is added that the caller did not place
// ---------------------------------------------------------------------------

describe('draft_email — nothing is added that the caller did not place', () => {
  it('stores a reply with no {{signature}} unsigned, and warns that the identity has one', async () => {
    const { client, calls } = spyClient();
    const r = await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'hi\n{{quote}}' }, client);
    assert.doesNotMatch(calls.draft.textBody, /Kind regards/);
    assert.ok(r.notes!.some((n) => /has a signature; this body has no \{\{signature\}\}/.test(n)));
  });

  it('warns about the signature when any supplied part has content, text read as text', async () => {
    // A literal "<br>" in a text part is two visible characters, not an html line break.
    for (const bodies of [{ textBody: '<br>' }, { textBody: 'hi', htmlBody: '' }]) {
      const { client } = spyClient();
      const r = await compose({ mode: 'reply', originalEmailId: 'o1', ...bodies }, client);
      assert.ok(
        (r.notes ?? []).some((n) => /has a signature/.test(n)),
        `${JSON.stringify(bodies)}: ${JSON.stringify(r.notes)}`,
      );
    }
  });

  it('says nothing about the signature on a reply whose only supplied body is blank', async () => {
    for (const blank of [
      { htmlBody: '' }, { textBody: '   ' }, { textBody: '', htmlBody: ' ' },
      { htmlBody: '<div><br></div>' }, { htmlBody: '<p>&nbsp;</p>' },
    ]) {
      const { client } = spyClient();
      const r = await compose({ mode: 'reply', originalEmailId: 'o1', ...blank }, client);
      assert.ok(
        (r.notes ?? []).every((n) => !/has a signature/.test(n)),
        `${JSON.stringify(blank)}: ${JSON.stringify(r.notes)}`,
      );
    }
  });

  it('says nothing about the signature when the identity has none', async () => {
    const { client } = spyClient(makeOriginal(), { getIdentities: async () => [UNSIGNED_IDENTITY] });
    const r = await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'hi\n{{quote}}' }, client);
    assert.equal(r.notes, undefined);
  });

  it('stores a reply with no {{quote}} without the conversation, and says so', async () => {
    const { client, calls } = spyClient();
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', textBody: 'hi\n{{signature}}' }, client,
    );
    assert.equal(calls.draft.textBody, 'hi\nKind regards,\nTest User');
    assert.doesNotMatch(calls.draft.textBody, /wrote:/);
    assert.ok(r.notes!.includes(
      'This reply was stored without the original: place {{quote}} in the body to include it.',
    ));
  });

  it('substitutes the block at the token position with nothing added around it', async () => {
    // The spacing at the join is the caller's. A sign-off placed BELOW the history is stored
    // below it, unjudged, and shows up in the receipt's position order.
    const { client, calls } = spyClient();
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', textBody: '{{quote}}\n---\n{{signature}}' }, client,
    );
    assert.ok(calls.draft.textBody.endsWith('\n---\nKind regards,\nTest User'), calls.draft.textBody);
    assert.deepEqual(r.tokens!.parts[0].order, ['quote', 'signature']);
  });

  it('threads a reply and defaults the recipient to the original sender', async () => {
    const { client, calls } = spyClient();
    const r = await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'hi\n{{quote}}' }, client);
    assert.equal(r.subject, 'Re: Project update');
    assert.deepEqual(calls.draft.to, ['Alex Example <jon@example.com>']);
    assert.deepEqual(calls.draft.inReplyTo, ['orig-msg@example.com']);
    assert.deepEqual(calls.draft.references, ['root@example.com', 'orig-msg@example.com']);
    assert.equal(calls.draft.sourceEmailId, 'o1');
  });

  it('records the forwarded source and starts a new conversation', async () => {
    const { client, calls } = spyClient();
    const r = await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], htmlBody: '<p>FYI</p>{{forward}}' },
      client,
    );
    assert.equal(r.subject, 'Fwd: Project update');
    assert.deepEqual(calls.draft.forwardedMessageId, ['orig-msg@example.com']);
    assert.equal(calls.draft.inReplyTo, undefined);
    assert.equal(calls.draft.sourceEmailId, 'o1');
  });
});

// ---------------------------------------------------------------------------
// A token with nothing behind it
// ---------------------------------------------------------------------------

describe('draft_email — a token with nothing to expand to', () => {
  const NOTHING_QUOTABLE = () => makeOriginal({
    textBody: undefined, htmlBody: undefined, bodyValues: {},
  });

  it('removes it, stores the rest as written, and names the cause per part', async () => {
    const { client, calls } = spyClient(NOTHING_QUOTABLE());
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', textBody: 'hi\n{{quote}}' }, client,
    );
    assert.equal(calls.draft.textBody, 'hi\n');
    assert.ok(r.notes!.includes(
      '{{quote}} in textBody was removed: the original has nothing quotable in any format. ' +
      'The rest of that part was stored as written.',
    ));
    assert.deepEqual(r.tokens!.parts[0].removed, [
      { token: 'quote', count: 1, cause: 'nothing-quotable' },
    ]);
    assert.deepEqual(r.tokens!.parts[0].expanded, []);
  });

  it('removes {{signature}} when the identity has none, naming that cause instead', async () => {
    const { client } = spyClient(makeOriginal(), { getIdentities: async () => [UNSIGNED_IDENTITY] });
    const r = await compose({ mode: 'new', textBody: 'hi\n{{signature}}' }, client);
    assert.deepEqual(r.tokens!.parts[0].removed, [
      { token: 'signature', count: 1, cause: 'no-signature' },
    ]);
    assert.ok(r.notes!.some((n) => /the sending identity has no signature configured/.test(n)));
  });

  it('refuses a part that was content before expansion and is empty after it', async () => {
    const { client, calls } = spyClient(NOTHING_QUOTABLE());
    await assert.rejects(
      () => compose({ mode: 'reply', originalEmailId: 'o1', htmlBody: '{{quote}}' }, client),
      /htmlBody is empty after expansion: it was nothing but tokens, and the original has nothing quotable in any format\..*Write prose beside the token/s,
    );
    assert.equal(calls.draft, undefined);
  });
});

// ---------------------------------------------------------------------------
// asAttachment
// ---------------------------------------------------------------------------

describe("draft_email — mode:'forward' with asAttachment", () => {
  it('attaches the original whole and writes the filler note when there is no body', async () => {
    const { client, calls } = spyClient();
    const r = await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], asAttachment: true }, client,
    );
    assert.equal(calls.draft.textBody, 'Forwarded message attached.');
    assert.equal(calls.draft.htmlBody, undefined);
    assert.deepEqual(calls.draft.attachments, [
      { blobId: 'blob-orig', type: 'message/rfc822', name: 'Project update.eml', disposition: 'attachment' },
    ]);
    assert.equal(r.tokens!.fillerBody, true);
  });

  it('leaves a caller-supplied note alone and reports no filler', async () => {
    const { client, calls } = spyClient();
    const r = await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], asAttachment: true, textBody: 'see attached' },
      client,
    );
    assert.equal(calls.draft.textBody, 'see attached');
    assert.equal(r.tokens, undefined); // no token written at all, so no receipt
  });

  it('attaches only the .eml whatever includeOriginalAttachments says', async () => {
    const pdf = { partId: '5', blobId: 'blob-pdf', type: 'application/pdf', name: 'r.pdf', disposition: 'attachment' };
    for (const includeOriginalAttachments of [true, false]) {
      const { client, calls } = spyClient(makeOriginal({ attachments: [pdf] }));
      await compose(
        {
          mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], asAttachment: true,
          includeOriginalAttachments,
        },
        client,
      );
      assert.deepEqual(calls.draft.attachments.map((p: any) => p.blobId), ['blob-orig']);
    }
  });
});

// ---------------------------------------------------------------------------
// A forwarded block that ships only in its text form
// ---------------------------------------------------------------------------

describe('draft_email — {{forward}} shipping in the text form over an html original', () => {
  const TEXT_FORM_NOTE =
    '{{forward}} ships in the text form only and the original ships HTML, so this forward ' +
    'loses its formatting and its inline images ride as attachments; put {{forward}} in ' +
    'htmlBody to keep both.';

  it('says the formatting is lost and names the remedy that fixes it', async () => {
    const { client, calls } = spyClient(withInlineImage());
    const r = await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], textBody: 'FYI\n{{forward}}' },
      client,
    );
    assert.equal(calls.draft.htmlBody, undefined);
    assert.ok(r.notes!.includes(TEXT_FORM_NOTE), JSON.stringify(r.notes));
    // The image sentence's remedy is corrected to match: the shared default sends the caller
    // to `asAttachment: true`, which this tool refuses while {{forward}} is in the body.
    assert.ok(r.notes!.some((n) => n.startsWith('1 media part(s) could not be embedded')
      && n.endsWith('put {{forward}} in htmlBody to embed them, or drop the token and pass '
        + 'asAttachment: true to forward the original whole, then delete this draft.')), JSON.stringify(r.notes));
    assert.ok(r.notes!.every((n) => !/re-run with asAttachment: true for full fidelity/.test(n)));
  });

  it('says only the formatting is lost when no inline image rode as an attachment', async () => {
    const FORMAT_ONLY =
      '{{forward}} ships in the text form only and the original ships HTML, so this forward ' +
      'loses its formatting; put {{forward}} in htmlBody to keep it.';
    const cases: [string, any, any][] = [
      ['an original with no images', makeOriginal(), {}],
      ['images left behind by includeOriginalAttachments:false', withInlineImage(), { includeOriginalAttachments: false }],
    ];
    for (const [label, original, extra] of cases) {
      const { client, calls } = spyClient(original);
      const r = await compose(
        { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], textBody: 'FYI\n{{forward}}', ...extra },
        client,
      );
      assert.equal((calls.draft.attachments ?? []).length, 0, label);
      assert.ok(r.notes!.includes(FORMAT_ONLY), `${label}: ${JSON.stringify(r.notes)}`);
      assert.ok(r.notes!.every((n) => n !== TEXT_FORM_NOTE), label);
    }
  });

  it('does not say images rode when the only pooled body part is not an image', async () => {
    const inlinePdf = {
      partId: '5', blobId: 'blob-pdf', type: 'application/pdf', size: 70, name: 'doc.pdf',
      disposition: 'inline', cid: 'doc-1',
    };
    const { client, calls } = spyClient(makeOriginal({ attachments: [inlinePdf] }));
    const r = await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], textBody: 'FYI\n{{forward}}' },
      client,
    );
    assert.equal(calls.draft.attachments.filter((p: any) => p.blobId === 'blob-pdf').length, 1);
    assert.ok(r.notes!.every((n) => n !== TEXT_FORM_NOTE), JSON.stringify(r.notes));
    assert.ok(r.notes!.some((n) => n.endsWith('loses its formatting; put {{forward}} in htmlBody to keep it.')),
      JSON.stringify(r.notes));
  });

  it('names a remedy the tool accepts when an html forward pools an image it cannot embed', async () => {
    // An inline image the html never references is body media the block cannot display.
    const unreferenced = makeOriginal({ attachments: [inlinePng] });
    const { client, calls } = spyClient(unreferenced);
    const r = await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], htmlBody: '<p>FYI</p>{{forward}}' },
      client,
    );
    assert.equal(calls.draft.attachments.filter((p: any) => p.blobId === 'blob-png').length, 1);
    const pooled = r.notes!.filter((n) => n.startsWith('1 media part(s) could not be embedded'));
    assert.equal(pooled.length, 1, JSON.stringify(r.notes));
    assert.ok(
      pooled[0].endsWith('drop {{forward}} and pass asAttachment: true to forward the original whole, then delete this draft.'),
      pooled[0],
    );
    assert.doesNotMatch(pooled[0], /re-run with asAttachment: true/);
  });

  it('says nothing when the block ships as html', async () => {
    const { client } = spyClient(withInlineImage());
    const r = await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], htmlBody: '<p>FYI</p>{{forward}}' },
      client,
    );
    assert.ok(r.notes!.every((n) => n !== TEXT_FORM_NOTE), JSON.stringify(r.notes));
  });

  it('says nothing when the original has no html to lose', async () => {
    const textOnly = makeOriginal({ htmlBody: undefined, bodyValues: { t: { value: 'plain original' } } });
    const { client } = spyClient(textOnly);
    const r = await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], textBody: 'FYI\n{{forward}}' },
      client,
    );
    assert.ok((r.notes ?? []).every((n) => n !== TEXT_FORM_NOTE), JSON.stringify(r.notes));
  });
});

// ---------------------------------------------------------------------------
// The identity whose signature expands
// ---------------------------------------------------------------------------

describe('draft_email — {{signature}} expands the FROM identity, not the first or the default', () => {
  // Three identities, deliberately arranged so "first", "default" and "the From one" are all
  // different rows: nothing here can pass by picking a fixed index.
  const IDENTITIES = [
    { id: 'a', email: 'first@example.com', textSignature: 'FIRST SIGN-OFF' },
    { id: 'b', email: 'me@example.com', mayDelete: false, textSignature: 'DEFAULT SIGN-OFF' },
    { id: 'c', email: 'alias@example.com', textSignature: 'ALIAS SIGN-OFF' },
  ];

  it('expands the identity named by `from`', async () => {
    const { client, calls } = spyClient(makeOriginal(), { getIdentities: async () => IDENTITIES });
    await compose(
      { mode: 'new', from: 'alias@example.com', to: ['sam@example.com'], textBody: 'hi\n{{signature}}' },
      client,
    );
    assert.equal(calls.draft.textBody, 'hi\nALIAS SIGN-OFF');
    assert.equal(calls.draft.from, 'alias@example.com');
  });

  it('expands the account default when `from` is omitted, not the first row', async () => {
    const { client, calls } = spyClient(makeOriginal(), { getIdentities: async () => IDENTITIES });
    await compose({ mode: 'new', to: ['sam@example.com'], textBody: 'hi\n{{signature}}' }, client);
    assert.equal(calls.draft.textBody, 'hi\nDEFAULT SIGN-OFF');
  });

  it('names the From identity in the not-placed warning too', async () => {
    const { client } = spyClient(makeOriginal(), { getIdentities: async () => IDENTITIES });
    const r = await compose(
      { mode: 'new', from: 'alias@example.com', to: ['sam@example.com'], textBody: 'hi' }, client,
    );
    assert.ok(r.notes!.some((n) => n.startsWith('Identity alias@example.com has a signature')));
  });

  it('resolves the identity from the ADDRESS half of a named `from`', async () => {
    // A `from` may carry a display name (#161). The address is what selects the identity, so
    // a named `from` keeps its sign-off; passing the whole string to matchesIdentity would
    // find nothing and store the draft unsigned with only a note to show for it.
    const { client, calls } = spyClient(makeOriginal(), { getIdentities: async () => IDENTITIES });
    await compose(
      {
        mode: 'new', from: 'Alias User <alias@example.com>', to: ['sam@example.com'],
        textBody: 'hi\n{{signature}}',
      },
      client,
    );
    assert.equal(calls.draft.textBody, 'hi\nALIAS SIGN-OFF');
    // The RAW value goes on to createDraft, which is what puts the name in the From header.
    assert.equal(calls.draft.from, 'Alias User <alias@example.com>');
  });

  it('names the ADDRESS, never the display name, in the not-placed warning', async () => {
    const { client } = spyClient(makeOriginal(), { getIdentities: async () => IDENTITIES });
    const r = await compose(
      {
        mode: 'new', from: 'Alias User <alias@example.com>', to: ['sam@example.com'],
        textBody: 'hi',
      },
      client,
    );
    assert.ok(r.notes!.some((n) => n.startsWith('Identity alias@example.com has a signature')));
    assert.equal(r.notes!.some((n) => n.includes('Alias User')), false);
  });

  it('refuses a `from` that matches no identity as unverified, before anything is built', async () => {
    const { client, calls } = spyClient(makeOriginal(), {
      getIdentities: async () => [{ id: 'a', email: 'first@example.com', textSignature: 'S' }],
    });
    const message = await messageFrom(() => compose(
      {
        mode: 'new', from: 'Nobody <nobody@example.com>', to: ['sam@example.com'],
        textBody: '{{signature}}', attachments: [{ path: 'a.pdf' }],
      },
      client,
      '/tmp/attach',
    ));
    assert.equal(
      message,
      'From address is not verified for sending. Choose one of your verified identities.',
    );
    assert.equal(calls.upload, undefined);
    assert.equal(calls.draft, undefined);
  });

  it('refuses the wildcard pattern as `from` before uploading, even with that identity present', async () => {
    // The pattern equals the wildcard identity's own email, so an identity lookup finds it.
    for (const from of ['*@example.com', 'Me <*@example.com>']) {
      const { client, calls } = spyClient(makeOriginal(), {
        getIdentities: async () => [{ id: 'w', email: '*@example.com', textSignature: 'S' }],
      });
      const message = await messageFrom(() => compose(
        { mode: 'new', from, to: ['sam@example.com'], textBody: 'hi', attachments: [{ path: 'a.pdf' }] },
        client,
        '/tmp/attach',
      ));
      assert.match(message, /is a wildcard identity's pattern, not an address/);
      assert.equal(calls.upload, undefined);
      assert.equal(calls.draft, undefined);
    }
  });

  it('skips identity entries with no email when checking a `from`', async () => {
    const { client, calls } = spyClient(makeOriginal(), {
      getIdentities: async () => [null, { id: 'x' }, SIGNED_IDENTITY] as any,
    });
    await compose({ mode: 'new', from: 'me@example.com', to: ['sam@example.com'], textBody: 'hi' }, client);
    assert.equal(calls.draft.from, 'me@example.com');
  });

  it('keeps the wildcard-pattern refusal for a `from` that IS the pattern', async () => {
    const { client } = spyClient(makeOriginal(), {
      getIdentities: async () => [{ id: 'a', email: 'first@example.com' }],
    });
    const message = await messageFrom(() => compose(
      { mode: 'new', from: '*@example.com', to: ['sam@example.com'], textBody: 'hi' }, client,
    ));
    assert.match(message, /is a wildcard identity's pattern, not an address/);
  });
});

// ---------------------------------------------------------------------------
// The receipt
// ---------------------------------------------------------------------------

describe('draft_email — the receipt', () => {
  it('is absent when the call wrote no token at all', async () => {
    const { client } = spyClient(makeOriginal(), { getIdentities: async () => [UNSIGNED_IDENTITY] });
    const r = await compose({ mode: 'new', textBody: 'plain note' }, client);
    assert.equal(r.tokens, undefined);
  });

  it('reports per part: position order, what expanded and how many times', async () => {
    // Position order, not an inferred one: the sign-off is placed BELOW the history here, and
    // the receipt says so without judging it. A token may appear only once per part, so the
    // counts are pinned across a part that carries two DIFFERENT tokens.
    const { client } = spyClient();
    const r = await compose(
      {
        mode: 'reply', originalEmailId: 'o1',
        htmlBody: '<p>hi</p><div>{{quote}}</div><div>{{signature}}</div>',
        textBody: 'hi\n{{quote}}\n{{signature}}',
      },
      client,
    );
    const html = r.tokens!.parts.find((p) => p.part === 'htmlBody')!;
    assert.deepEqual(html.order, ['quote', 'signature']);
    assert.deepEqual(html.expanded, [{ token: 'quote', count: 1 }, { token: 'signature', count: 1 }]);
    assert.deepEqual(html.removed, []);
    assert.deepEqual(r.tokens!.parts.map((p) => p.part), ['htmlBody', 'textBody']);
  });

  it("names a {{…}} spelling it left as written, so a typo does not ship braces silently", async () => {
    const { client, calls } = spyClient();
    const r = await compose({ mode: 'new', textBody: 'hi {{sig}}' }, client);
    assert.equal(calls.draft.textBody, 'hi {{sig}}');
    assert.match(r.tokens!.unexpanded!, /\{\{sig\}\}/);
  });

  // The receipt lists spellings and counts them in the same sentence, so both have to count
  // DISTINCT ones.
  it('counts one spelling written into both bodies once', async () => {
    const { client } = spyClient();
    const r = await compose(
      { mode: 'new', textBody: 'hi {{sig}}', htmlBody: '<p>hi {{sig}}</p>' },
      client,
    );
    assert.match(r.tokens!.unexpanded!, /^"\{\{sig\}\}"$/);
  });

  // With the display cap at three, four occurrences of two spellings must not quote one of
  // them twice and then promise a further spelling that was never in the body.
  it('does not spend the display cap on a repeat, nor promise a spelling that is not there', async () => {
    const { client } = spyClient();
    const r = await compose(
      { mode: 'new', textBody: 'hi {{sig}} {{fwd}}', htmlBody: '<p>hi {{sig}} {{fwd}}</p>' },
      client,
    );
    const listed = r.tokens!.unexpanded!;
    assert.match(listed, /\{\{sig\}\}/);
    assert.match(listed, /\{\{fwd\}\}/);
    assert.equal(/and \d+ more/.test(listed), false, `promised absent spellings: ${listed}`);
    assert.equal(listed.match(/\{\{sig\}\}/g)!.length, 1, `quoted one spelling twice: ${listed}`);
  });

  it('reports the escape as consumed, with the braces shipped as text', async () => {
    const { client, calls } = spyClient();
    const r = await compose({ mode: 'new', textBody: 'write \\{{signature}} to sign' }, client);
    assert.equal(calls.draft.textBody, 'write {{signature}} to sign');
    // An escape is not an expansion and must not be reported as one.
    assert.equal(r.tokens, undefined);
  });
});

// ---------------------------------------------------------------------------
// The handoff to createDraft: what a caller supplies, and what reaches the server
// ---------------------------------------------------------------------------

const UPLOADED: any[] = [
  { blobId: 'up-1', type: 'application/pdf', name: 'a.pdf', disposition: 'attachment' },
];

/**
 * The spy above, with two differences that matter to a whole-`notes` assertion.
 *
 * The identity has NO configured sign-off, because a signed identity with no
 * `{{signature}}` in the body adds a warning of its own — correct, and noise in every
 * assertion that is about something else. And `uploadAttachments` returns a caller-supplied
 * result, so an uploaded part can be followed all the way to `createDraft`.
 */
function plainClient(
  original: any = makeOriginal(),
  over: Partial<DraftEmailClient> = {},
  uploadResult: any[] = [],
) {
  const calls: any = { gets: [] as string[] };
  const client: DraftEmailClient = {
    getEmailById: async (id) => {
      calls.gets.push(id);
      if (id !== 'draft-9') return original;
      return {
        id,
        attachments: (calls.draft?.attachments ?? []).map(
          (p: any) => ({ ...p, size: p.size ?? 70 }),
        ),
      };
    },
    getIdentities: async () => [UNSIGNED_IDENTITY],
    uploadAttachments: async (specs, dir, allowBlob, options) => {
      calls.upload = { specs, dir, allowBlob, options };
      return uploadResult;
    },
    createDraft: async (p) => { calls.draft = p; return 'draft-9'; },
    readDraftBody: async (id) => savedDraft(id, calls.draft),
    ...over,
  };
  return { client, calls };
}

/** An uploaded part as it comes back when the message really does display it. */
function inlinePart(cid: string, name = 'logo.png') {
  return { blobId: 'blob-' + cid, type: 'image/png', name, disposition: 'inline', cid };
}

describe("draft_email — mode:'new' reaches createDraft with every field it was given", () => {
  it('returns the saved id, the mode, the subject and the recipients', async () => {
    const { client, calls } = plainClient();
    const r = await compose(
      { mode: 'new', to: ['a@b.example'], cc: ['c@d.example'], subject: 'Hi', textBody: 'hello' },
      client,
    );
    assert.deepEqual(r, {
      emailId: 'draft-9', mode: 'new', subject: 'Hi', to: ['a@b.example'], cc: ['c@d.example'],
      bodyHash: bodyHash(collectDraftBodyParts(savedDraft('draft-9', calls.draft))),
    });
    assert.equal(calls.draft.subject, 'Hi');
  });

  it('coerces a lone recipient string to an array (lenient-client input)', async () => {
    const { client, calls } = plainClient();
    await compose({ mode: 'new', to: 'a@b.example', subject: 'Hi', textBody: 'hello' }, client);
    assert.deepEqual(calls.draft.to, ['a@b.example']);
  });

  // Pin the WHOLE outgoing object, so a field dropped from the handoff fails the suite
  // rather than silently never reaching the server.
  it('passes every supported field through, and nothing beyond them', async () => {
    const { client, calls } = plainClient(makeOriginal(), {}, UPLOADED);
    await compose({
      mode: 'new',
      to: ['a@b.example'],
      cc: ['c@d.example'],
      bcc: ['e@f.example'],
      from: 'me@example.com',
      mailbox: 'Drafts',
      subject: 'Hi',
      textBody: 'hello',
      htmlBody: '<p>hello</p>',
      inReplyTo: ['prev@example.com'],
      references: ['root@example.com', 'prev@example.com'],
      replyTo: ['reply@example.com'],
      attachments: [{ path: 'a.pdf' }],
    }, client, '/attach/root');
    assert.deepEqual(calls.draft, {
      to: ['a@b.example'],
      cc: ['c@d.example'],
      bcc: ['e@f.example'],
      from: 'me@example.com',
      mailbox: 'Drafts',
      subject: 'Hi',
      textBody: 'hello',
      htmlBody: '<p>hello</p>',
      inReplyTo: ['prev@example.com'],
      references: ['root@example.com', 'prev@example.com'],
      replyTo: ['reply@example.com'],
      attachments: UPLOADED,
    });
  });

  it('allows an attachment-only draft: attachments count as content', async () => {
    const { client, calls } = plainClient(makeOriginal(), {}, UPLOADED);
    const r = await compose({ mode: 'new', attachments: [{ path: 'a.pdf' }] }, client, '/attach/root');
    assert.equal(r.emailId, 'draft-9');
    assert.deepEqual(calls.draft.attachments, UPLOADED);
  });
});

describe('draft_email — uploading the attachments the caller named', () => {
  it('uploads with the given attachDir and threads the parts into the draft', async () => {
    const { client, calls } = plainClient(makeOriginal(), {}, UPLOADED);
    await compose(
      { mode: 'new', to: ['a@b.example'], subject: 'Hi', textBody: 'hello', attachments: [{ path: 'a.pdf' }] },
      client, '/attach/root',
    );
    // The upload is told which Content-IDs the message displays; an ordinary attachment
    // displays none, so the set is empty and the part is dispositioned as a file.
    assert.deepEqual(calls.upload, {
      specs: [{ path: 'a.pdf' }], dir: '/attach/root', allowBlob: false, options: { inlineCids: new Set() },
    });
    assert.deepEqual(calls.draft.attachments, UPLOADED);
  });

  // The other half of the flag. Every other case passes false, so a handler that dropped the
  // argument and hardcoded "off" would still satisfy them — and the only symptom would be an
  // in-account source refused on a server configured to allow it. Pinned in all three modes,
  // because one shared orchestration is exactly the shape in which a mode could lose it.
  it('passes the blob opt-in through when it is on, in every mode', async () => {
    const spec = { blobId: 'G1', name: 'a.pdf' };
    const forNew = plainClient();
    await compose({ mode: 'new', to: ['a@b.example'], subject: 'Hi', textBody: 'hello', attachments: [spec] }, forNew.client, undefined, true);
    assert.deepEqual(forNew.calls.upload, { specs: [spec], dir: undefined, allowBlob: true, options: { inlineCids: new Set() } });

    const forReply = plainClient();
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'hi', attachments: [{ emailId: 'M1', attachmentId: 'p2' }] }, forReply.client, undefined, true);
    assert.deepEqual(forReply.calls.upload, {
      specs: [{ emailId: 'M1', attachmentId: 'p2' }], dir: undefined, allowBlob: true, options: { inlineCids: new Set() },
    });

    const forForward = plainClient();
    await compose({ mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], textBody: 'FYI\n{{forward}}', attachments: [spec] }, forForward.client, undefined, true);
    assert.deepEqual(forForward.calls.upload, { specs: [spec], dir: undefined, allowBlob: true, options: { inlineCids: new Set() } });
  });

  it('does not call uploadAttachments at all when no attachments are given, in every mode', async () => {
    const forNew = plainClient();
    await compose({ mode: 'new', to: ['a@b.example'], subject: 'Hi', textBody: 'hello' }, forNew.client, '/attach/root');
    assert.equal(forNew.calls.upload, undefined);

    const forReply = plainClient();
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'hi' }, forReply.client, '/attach/root');
    assert.equal(forReply.calls.upload, undefined);

    const forForward = plainClient();
    await compose({ mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], textBody: 'FYI\n{{forward}}' }, forForward.client, '/attach/root');
    assert.equal(forForward.calls.upload, undefined);
  });
});

// ---------------------------------------------------------------------------
// Malformed caller bodies, refused before anything is fetched, built or stored
// ---------------------------------------------------------------------------

describe('draft_email — a malformed body is refused before the draft is created', () => {
  it('refuses a non-string body, naming the type it got, and creates nothing', async () => {
    const { client, calls } = plainClient();
    await assert.rejects(
      () => compose({ mode: 'new', subject: 'Hi', textBody: ['a', 'b'] }, client),
      (e: any) => e instanceof InvalidInputError && /textBody must be a string; received array/.test(e.message),
    );
    assert.equal(calls.draft, undefined);
  });

  it('refuses an entirely HTML-escaped htmlBody', async () => {
    const { client, calls } = plainClient();
    await assert.rejects(
      () => compose({ mode: 'new', subject: 'Hi', htmlBody: '&lt;p&gt;Hi&lt;/p&gt;' }, client),
      /htmlBody appears to be HTML-escaped/,
    );
    assert.equal(calls.draft, undefined);
  });

  it('refuses a CDATA-wrapped body in either part', async () => {
    const { client, calls } = plainClient();
    await assert.rejects(
      () => compose({ mode: 'new', subject: 'Hi', htmlBody: '<![CDATA[<p>Hi</p>]]>' }, client),
      /htmlBody contains a CDATA section/,
    );
    await assert.rejects(
      () => compose({ mode: 'new', subject: 'Hi', textBody: '<![CDATA[Hi]]>' }, client),
      /textBody is wrapped in a CDATA section/,
    );
    assert.equal(calls.draft, undefined);
  });

  // The history block is what makes this class of malformed body dangerous on a reply or a
  // forward: it supplies the real tags an escaped-markup body lacks and the visible content
  // an empty one lacks, so every downstream check passes and the message ships with the
  // caller's own words missing from the plain-text alternative. The guard therefore runs on
  // the caller's authored body, before any block is built or expanded into it.
  it('refuses a CDATA body on a reply, even though the quote would supply visible content', async () => {
    const { client, calls } = plainClient();
    await assert.rejects(
      () => compose({ mode: 'reply', originalEmailId: 'o1', htmlBody: '<![CDATA[<p>Just checking in</p>]]>{{quote}}' }, client),
      /htmlBody contains a CDATA section/,
    );
    await assert.rejects(
      () => compose({ mode: 'reply', originalEmailId: 'o1', textBody: '<![CDATA[Just checking in]]>{{quote}}' }, client),
      /textBody is wrapped in a CDATA section/,
    );
    assert.equal(calls.draft, undefined);
    // Refused from the arguments alone: the original is never even fetched.
    assert.deepEqual(calls.gets, []);
  });

  it('refuses a CDATA note on a forward, even though the forwarded block would supply content', async () => {
    const { client, calls } = plainClient();
    await assert.rejects(
      () => compose({ mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], htmlBody: '<![CDATA[<p>FYI</p>]]>{{forward}}' }, client),
      /htmlBody contains a CDATA section/,
    );
    await assert.rejects(
      () => compose({ mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], textBody: '<![CDATA[FYI]]>{{forward}}' }, client),
      /textBody is wrapped in a CDATA section/,
    );
    assert.equal(calls.draft, undefined);
  });

  it('refuses it on the asAttachment path too, where the note is the whole body', async () => {
    const { client, calls } = plainClient();
    await assert.rejects(
      () => compose(
        { mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], asAttachment: true, htmlBody: '<![CDATA[<p>FYI</p>]]>' },
        client,
      ),
      /CDATA/,
    );
    assert.equal(calls.draft, undefined);
  });

  it('refuses before uploading, so nothing reaches the blob store, in every mode', async () => {
    const forNew = plainClient();
    await assert.rejects(
      () => compose({ mode: 'new', subject: 'Hi', htmlBody: '<![CDATA[<p>Hi</p>]]>', attachments: [{ path: 'a.pdf' }] }, forNew.client, '/attach/root'),
      /CDATA/,
    );
    assert.equal(forNew.calls.upload, undefined);

    const forReply = plainClient();
    await assert.rejects(
      () => compose({ mode: 'reply', originalEmailId: 'o1', htmlBody: '<![CDATA[<p>hi</p>]]>', attachments: [{ path: 'a.pdf' }] }, forReply.client, '/attach/root'),
      /CDATA/,
    );
    assert.equal(forReply.calls.upload, undefined);
    assert.equal(forReply.calls.draft, undefined);

    const forForward = plainClient();
    await assert.rejects(
      () => compose({ mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], htmlBody: '<![CDATA[<p>FYI</p>]]>', attachments: [{ path: 'a.pdf' }] }, forForward.client, '/attach/root'),
      /CDATA/,
    );
    assert.equal(forForward.calls.upload, undefined);
    assert.equal(forForward.calls.draft, undefined);
  });

  it('still accepts bodies that only look malformed: escaped markup in real tags, a bare ]]>', async () => {
    const { client, calls } = plainClient();
    await compose(
      {
        mode: 'new',
        subject: 'Hi',
        htmlBody: '<pre>&lt;p&gt;paragraph&lt;/p&gt;</pre>',
        textBody: 'Close it with ]]> here',
      },
      client,
    );
    assert.equal(calls.draft.htmlBody, '<pre>&lt;p&gt;paragraph&lt;/p&gt;</pre>');
    assert.equal(calls.draft.textBody, 'Close it with ]]> here');
  });

  it('leaves a legitimate reply body alone: escaped markup inside real tags', async () => {
    const { client, calls } = plainClient();
    await compose(
      {
        mode: 'reply',
        originalEmailId: 'o1',
        htmlBody: '<p>Write it as <code>&lt;p&gt;</code>, and end with ]]&gt;</p>{{quote}}',
      },
      client,
    );
    assert.match(calls.draft.htmlBody, /&lt;p&gt;/);
  });
});

// ---------------------------------------------------------------------------
// Threading headers on mode:'new' — coerced, then routed
// ---------------------------------------------------------------------------

// These pin that the orchestration routes each header through the coercer: an uncoerced
// string would reach JMAP as a per-character header list instead of one Message-ID.
describe("draft_email — threading headers on mode:'new'", () => {
  async function draftWith(args: object): Promise<any> {
    const { client, calls } = plainClient();
    await compose({ mode: 'new', subject: 'threading probe', ...args }, client);
    return calls.draft;
  }

  it('leaves a real array untouched', async () => {
    const params = await draftWith({ inReplyTo: ['<a@example.com>'], references: ['<a@example.com>'] });
    assert.deepEqual(params.inReplyTo, ['<a@example.com>']);
    assert.deepEqual(params.references, ['<a@example.com>']);
  });

  it('wraps a bare single Message-ID string in an array', async () => {
    const params = await draftWith({ inReplyTo: '<a@example.com>' });
    assert.deepEqual(params.inReplyTo, ['<a@example.com>']);
  });

  it('parses a JSON-stringified array', async () => {
    const params = await draftWith({ references: '["<a@example.com>", "<b@example.com>"]' });
    assert.deepEqual(params.references, ['<a@example.com>', '<b@example.com>']);
  });

  it('splits a comma-separated string', async () => {
    const params = await draftWith({ references: '<a@example.com>, <b@example.com>' });
    assert.deepEqual(params.references, ['<a@example.com>', '<b@example.com>']);
  });

  it('leaves both headers undefined when neither is supplied', async () => {
    const params = await draftWith({});
    assert.equal(params.inReplyTo, undefined);
    assert.equal(params.references, undefined);
  });
});

// ---------------------------------------------------------------------------
// The caller's OWN embedded images (cid: references they authored)
// ---------------------------------------------------------------------------

describe("draft_email — embedding the caller's own images", () => {
  const EMBED_ARGS = {
    mode: 'new',
    to: ['a@b.example'],
    subject: 'Logo',
    htmlBody: '<p>See:</p><img src="cid:logo">',
    attachments: [{ path: 'logo.png', cid: 'logo' }],
  };

  it('tells the upload which Content-ID the body displays', async () => {
    const { client, calls } = plainClient(makeOriginal(), {}, [inlinePart('logo')]);
    await compose(EMBED_ARGS, client, '/attach/root');
    assert.deepEqual(calls.upload.options, { inlineCids: new Set(['logo']) });
  });

  it('normalises the supplied spelling before matching it to the reference', async () => {
    const { client, calls } = plainClient(makeOriginal(), {}, [inlinePart('logo')]);
    await compose(
      { ...EMBED_ARGS, attachments: [{ path: 'logo.png', cid: '<cid:logo>' }] }, client, '/attach/root',
    );
    assert.deepEqual(calls.upload.options, { inlineCids: new Set(['logo']) });
  });

  it('reports what the saved draft embeds, with the size the server confirmed', async () => {
    let readBacks = 0;
    const { client } = plainClient(makeOriginal(), {
      getEmailById: async (id) => {
        readBacks += 1;
        return { id, attachments: [{ blobId: 'blob-logo', cid: 'logo', size: 214000, disposition: 'inline' }] };
      },
    }, [inlinePart('logo')]);
    const r = await compose(EMBED_ARGS, client, '/attach/root');
    assert.deepEqual(r.notes, ['This draft embeds 1 image(s) (209 KB).']);
    assert.equal(readBacks, 1);
  });

  it('does not read the draft back when nothing was embedded', async () => {
    const { client, calls } = plainClient(makeOriginal(), {}, UPLOADED);
    const r = await compose(
      { mode: 'new', to: ['a@b.example'], subject: 'Hi', textBody: 'hello', attachments: [{ path: 'a.pdf' }] },
      client, '/attach/root',
    );
    assert.deepEqual(calls.gets, []);
    assert.equal(r.notes, undefined);
  });

  it('says so when the saved draft could not be re-read', async () => {
    const { client } = plainClient(makeOriginal(), {
      getEmailById: async () => { throw new Error('network'); },
    }, [inlinePart('logo')]);
    const r = await compose(EMBED_ARGS, client, '/attach/root');
    assert.equal(r.emailId, 'draft-9');
    assert.ok(r.notes!.some((n) => /could not re-read it to confirm/.test(n)), JSON.stringify(r.notes));
  });

  it('says so when the saved draft is short of an image this call attached', async () => {
    const { client } = plainClient(makeOriginal(), {
      getEmailById: async (id) => ({ id, attachments: [] }),
    }, [inlinePart('logo')]);
    const r = await compose(EMBED_ARGS, client, '/attach/root');
    assert.ok(
      r.notes!.some((n) => /1 embedded image\(s\) this call attached were not found/.test(n)),
      JSON.stringify(r.notes),
    );
  });

  it('refuses a reference no attachment supplies, before anything is uploaded', async () => {
    const { client, calls } = plainClient();
    await assert.rejects(
      () => compose(
        { mode: 'new', to: ['a@b.example'], subject: 'Hi', htmlBody: '<img src="cid:missing">', attachments: [{ path: 'a.pdf' }] },
        client, '/attach/root',
      ),
      (e: any) => e instanceof InvalidInputError
        && /references cid "missing" but no attachment supplies it/.test(e.message)
        && /add an attachments item with cid: "missing"/.test(e.message),
    );
    assert.equal(calls.upload, undefined);
    assert.equal(calls.draft, undefined);
  });

  it('drops the add-an-attachment repair when no attachment source is configured', async () => {
    const { client } = plainClient();
    await assert.rejects(
      () => compose({ mode: 'new', to: ['a@b.example'], subject: 'Hi', htmlBody: '<img src="cid:missing">' }, client),
      (e: any) => e instanceof InvalidInputError
        && /neither FASTMAIL_ATTACH_DIR nor FASTMAIL_ALLOW_BLOB_ATTACH is set/.test(e.message)
        && !/add an attachments item with cid/.test(e.message),
    );
  });

  it('refuses a reference to a server-managed identifier, without diagnosing a draft', async () => {
    const { client } = plainClient();
    await assert.rejects(
      () => compose(
        { mode: 'new', to: ['a@b.example'], subject: 'Hi', htmlBody: '<img src="cid:ii-' + 'a'.repeat(32) + '@inline.invalid">' },
        client, '/attach/root',
      ),
      // A compose has no draft, so the refusal must not diagnose one: it says the identifier
      // is the server's to assign, and leaves the remedy (attach your own cid) unchanged.
      (e: any) => e instanceof InvalidInputError
        && /server-managed identifier/.test(e.message)
        && !/this draft/.test(e.message)
        && /add an attachments item with a cid of your choosing/.test(e.message),
    );
  });

  it('refuses two attachments sharing one Content-ID, interpolating the real count', async () => {
    const { client, calls } = plainClient();
    await assert.rejects(
      () => compose({
        mode: 'new',
        to: ['a@b.example'],
        subject: 'Hi',
        htmlBody: '<img src="cid:logo">',
        // Two spellings of ONE identifier: the collision is judged on the canonical value.
        attachments: [{ path: 'a.png', cid: 'logo' }, { path: 'b.png', cid: '<logo>' }],
      }, client, '/attach/root'),
      (e: any) => e instanceof InvalidInputError && /2 attachments/.test(e.message) && /"logo"/.test(e.message),
    );
    assert.equal(calls.upload, undefined);
  });

  // The file is the caller's; a message that cannot display it still carries it.
  it('attaches a cid-bearing file to a text-only draft and says it was not embedded', async () => {
    const degraded = [{ blobId: 'blob-logo', type: 'image/png', name: 'logo.png', disposition: 'attachment', cid: 'logo' }];
    const { client, calls } = plainClient(makeOriginal(), {}, degraded);
    const r = await compose(
      { mode: 'new', to: ['a@b.example'], subject: 'Hi', textBody: 'no html here', attachments: [{ path: 'logo.png', cid: 'logo' }] },
      client, '/attach/root',
    );
    assert.deepEqual(calls.upload.options, { inlineCids: new Set() });
    assert.deepEqual(calls.draft.attachments, degraded);
    assert.deepEqual(r.notes, ['1 of your image(s) became regular attachments (nothing in the body displays them).']);
    assert.deepEqual(calls.gets, []);
  });

  // The second route to the same outcome: an html body DOES ship, it just displays
  // something else. The note must not claim there was no html body.
  it('says an unreferenced image was attached even when an html body ships', async () => {
    const degraded = [{ blobId: 'blob-spare', type: 'image/png', name: 'spare.png', disposition: 'attachment', cid: 'spare' }];
    const { client, calls } = plainClient(makeOriginal(), {}, degraded);
    const r = await compose({
      mode: 'new',
      to: ['a@b.example'],
      subject: 'Hi',
      htmlBody: '<p>text, and no image reference at all</p>',
      attachments: [{ path: 'spare.png', cid: 'spare' }],
    }, client, '/attach/root');
    assert.deepEqual(calls.upload.options, { inlineCids: new Set() });
    assert.deepEqual(r.notes, ['1 of your image(s) became regular attachments (nothing in the body displays them).']);
  });

  it('notes reference-shaped prose it could not act on, without refusing the message', async () => {
    const { client } = plainClient(makeOriginal(), {}, [inlinePart('logo')]);
    const r = await compose({
      ...EMBED_ARGS,
      htmlBody: '<p>Reference it as cid:whatever in the css</p><img src="cid:logo">',
    }, client, '/attach/root');
    assert.ok(
      r.notes!.some((n) => /looks like an embedded-image \(cid:\) reference/.test(n)),
      JSON.stringify(r.notes),
    );
  });

  // A lenient client may send the whole array as a JSON string; the checks must see the
  // items, not an opaque string that would make every reference look unsupplied.
  it('sees attachments supplied as a JSON string, in every mode', async () => {
    const asString = '[{"path":"chart.png","cid":"chart"}]';
    const chart = [inlinePart('chart', 'chart.png')];

    const forNew = plainClient(makeOriginal(), {}, chart);
    await compose(
      { mode: 'new', to: ['a@b.example'], subject: 'Hi', htmlBody: '<p>See:</p><img src="cid:chart">', attachments: asString },
      forNew.client, '/attach/root',
    );
    assert.deepEqual(forNew.calls.upload.options, { inlineCids: new Set(['chart']) });

    const forReply = plainClient(makeOriginal(), {}, chart);
    await compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>See:</p><img src="cid:chart">{{quote}}', attachments: asString },
      forReply.client, '/attach/root',
    );
    assert.deepEqual(forReply.calls.upload.options, { inlineCids: new Set(['chart']) });

    const forForward = plainClient(makeOriginal(), {}, chart);
    await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], htmlBody: '<p>See:</p><img src="cid:chart">{{forward}}', attachments: asString },
      forForward.client, '/attach/root',
    );
    assert.deepEqual(forForward.calls.upload.options, { inlineCids: new Set(['chart']) });
  });

  it('reports a malformed body before an attachment problem, in every mode', async () => {
    const forNew = plainClient();
    await assert.rejects(
      () => compose(
        { mode: 'new', to: ['a@b.example'], subject: 'Hi', htmlBody: '<p>ok</p><img src="cid:missing"><![CDATA[x]]>' },
        forNew.client, '/attach/root',
      ),
      /htmlBody contains a CDATA section/,
    );

    const forReply = plainClient();
    await assert.rejects(
      () => compose(
        { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>hi</p><img src="cid:missing"><![CDATA[x]]>' },
        forReply.client, '/attach/root',
      ),
      /htmlBody contains a CDATA section/,
    );

    const forForward = plainClient();
    await assert.rejects(
      () => compose(
        { mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], htmlBody: '<p>FYI</p><img src="cid:missing"><![CDATA[x]]>' },
        forForward.client, '/attach/root',
      ),
      /htmlBody contains a CDATA section/,
    );
  });

  // The wording differs from a fresh compose on purpose: a reply or forward already carries
  // history below the note, and its images arrive on their own rather than being authored.
  it("refuses a note reference nothing supplies in the note wording, on a reply and a forward", async () => {
    const forReply = plainClient();
    const replyMessage = await messageFrom(() => compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: '<img src="cid:chart">{{quote}}' }, forReply.client, '/attach/root',
    ));
    assert.match(replyMessage, /your note/);
    assert.match(replyMessage, /Quoted images appear inside the quote automatically/);
    assert.equal(forReply.calls.upload, undefined);
    assert.equal(forReply.calls.draft, undefined);

    const forForward = plainClient();
    const forwardMessage = await messageFrom(() => compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], htmlBody: '<img src="cid:chart">{{forward}}' },
      forForward.client, '/attach/root',
    ));
    assert.match(forwardMessage, /your note/);
    assert.match(forwardMessage, /Quoted images appear inside the quote automatically/);
    assert.equal(forForward.calls.draft, undefined);
  });

  it("reports the saved draft's authored embeds on a reply and a forward too", async () => {
    const chart = [inlinePart('chart', 'chart.png')];
    const readBack = async (id: string) => (
      id === 'o1'
        ? makeOriginal()
        : { id, attachments: [{ blobId: 'blob-chart', cid: 'chart', size: 2048, disposition: 'inline' }] }
    );

    const forReply = plainClient(makeOriginal(), { getEmailById: readBack }, chart);
    const replyResult = await compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>Compare with:</p><img src="cid:chart">{{quote}}', attachments: [{ path: 'chart.png', cid: 'chart' }] },
      forReply.client, '/attach/root',
    );
    assert.deepEqual(replyResult.notes, ['This draft embeds 1 image(s) (2 KB).']);

    const forForward = plainClient(makeOriginal(), { getEmailById: readBack }, chart);
    const forwardResult = await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], htmlBody: '<p>Context:</p><img src="cid:chart">{{forward}}', attachments: [{ path: 'chart.png', cid: 'chart' }] },
      forForward.client, '/attach/root',
    );
    assert.deepEqual(forwardResult.notes, ['This draft embeds 1 image(s) (2 KB).']);
  });

  it('does not re-read the saved draft for an ordinary reply or forward', async () => {
    const forReply = plainClient();
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'hi\n{{quote}}' }, forReply.client);
    assert.deepEqual(forReply.calls.gets, ['o1']);

    const forForward = plainClient();
    await compose({ mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], textBody: 'FYI\n{{forward}}' }, forForward.client);
    assert.deepEqual(forForward.calls.gets, ['o1']);
  });
});

// ---------------------------------------------------------------------------
// mode:'reply' — subject, recipients, threading and the recorded source
// ---------------------------------------------------------------------------

describe("draft_email — mode:'reply' subject, recipients and threading", () => {
  it('prefixes the subject with Re: and does not double-prefix one that has it', async () => {
    const plain = plainClient(makeOriginal({ subject: 'Hello' }));
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, plain.client);
    assert.equal(plain.calls.draft.subject, 'Re: Hello');

    const already = plainClient(makeOriginal({ subject: 'Re: Hello' }));
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, already.client);
    assert.equal(already.calls.draft.subject, 'Re: Hello');
  });

  // The same prefix set the mode:'new' note reads (subject-prefix.ts): a counter or loose
  // whitespace is still a reply prefix. A forward prefix is not, so it gains one.
  it('does not double-prefix a counted or spaced reply prefix', async () => {
    for (const [orig, want] of [
      ['Re[2]: Hello', 'Re[2]: Hello'], ['RE : Hello', 'RE : Hello'], [' re: Hello', ' re: Hello'],
      ['Fwd: Hello', 'Re: Fwd: Hello'],
    ]) {
      const { client, calls } = plainClient(makeOriginal({ subject: orig }));
      await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, client);
      assert.equal(calls.draft.subject, want, orig);
    }
  });

  it('uses a caller subject verbatim, prefixes nothing, and threads the same way', async () => {
    const { client, calls } = plainClient(makeOriginal({ subject: 'Re: Project update' }));
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', textBody: 'x', subject: 'New topic' }, client,
    );
    assert.equal(calls.draft.subject, 'New topic');
    assert.equal(r.subject, 'New topic');
    assert.deepEqual(calls.draft.inReplyTo, ['orig-msg@example.com']);
    assert.deepEqual(calls.draft.references, ['root@example.com', 'orig-msg@example.com']);
  });

  it('treats a supplied-but-blank or null subject as omitted, on a reply and a forward', async () => {
    // '\u200B' is a zero-width space: visually empty, so it reads as blank like the rest.
    // Written as the escape because a raw one is invisible, and a normalisation pass could
    // eat it with nothing to see.
    for (const blank of ['', '   ', '\u200B', null]) {
      const reply = plainClient();
      await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x', subject: blank }, reply.client);
      assert.equal(reply.calls.draft.subject, 'Re: Project update', `reply, subject ${JSON.stringify(blank)}`);

      const forward = plainClient();
      await compose({ mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], textBody: 'x\n{{forward}}', subject: blank }, forward.client);
      assert.equal(forward.calls.draft.subject, 'Fwd: Project update', `forward, subject ${JSON.stringify(blank)}`);
    }
  });

  it('refuses a non-string subject rather than silently inheriting the default', async () => {
    for (const value of [42, ['a'], { s: 1 }, true]) {
      const reply = plainClient();
      await assert.rejects(
        () => compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x', subject: value }, reply.client),
        /subject must be a string/,
      );
      const forward = plainClient();
      await assert.rejects(
        () => compose({ mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], textBody: 'x\n{{forward}}', subject: value }, forward.client),
        /subject must be a string/,
      );
    }
  });

  it("defaults the recipient to the original sender, keeping the display name", async () => {
    const named = plainClient();
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, named.client);
    assert.deepEqual(named.calls.draft.to, ['Alex Example <jon@example.com>']);

    const bare = plainClient(makeOriginal({ from: [{ email: 'noname@example.com' }] }));
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, bare.client);
    assert.deepEqual(bare.calls.draft.to, ['noname@example.com']);

    const explicit = plainClient();
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x', to: ['alice@x.example'] }, explicit.client);
    assert.deepEqual(explicit.calls.draft.to, ['alice@x.example']);
  });

  it("carries the original's other To and CC recipients into cc, minus the account's own address", async () => {
    const { client, calls } = plainClient(makeOriginal({
      to: [{ email: 'me@example.com' }, { name: 'Dana Fox', email: 'dana@example.com' }],
      cc: [{ email: 'raj@example.com' }, { name: 'Sue Ng', email: 'sue@example.com' }],
    }));
    const r = await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, client);
    assert.deepEqual(calls.draft.to, ['Alex Example <jon@example.com>']);
    assert.deepEqual(calls.draft.cc, [
      'Dana Fox <dana@example.com>', 'raj@example.com', 'Sue Ng <sue@example.com>',
    ]);
    // The result reports the carry, so a caller can see who the reply went out to.
    assert.deepEqual(r.cc, calls.draft.cc);
  });

  it("prefers the original's Reply-To over its From when defaulting the recipient", async () => {
    const { client, calls } = plainClient(makeOriginal({
      replyTo: [{ name: 'List, Announce', email: 'list@example.com' }],
      to: [{ email: 'dana@example.com' }],
    }));
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, client);
    // The comma inside the display name must not split into a second recipient (#31).
    assert.deepEqual(calls.draft.to, ['List, Announce <list@example.com>']);
    assert.deepEqual(calls.draft.cc, ['dana@example.com']);

    // A Reply-To naming no address is no Reply-To: From still decides.
    const empty = plainClient(makeOriginal({ replyTo: [{ name: 'Nobody' }] }));
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, empty.client);
    assert.deepEqual(empty.calls.draft.to, ['Alex Example <jon@example.com>']);
  });

  it('excludes every address a wildcard identity covers from the carried cc', async () => {
    const { client, calls } = plainClient(
      makeOriginal({
        to: [{ email: 'me@example.com' }, { email: 'alias@example.com' }],
        cc: [{ email: 'outsider@other.example' }],
      }),
      { getIdentities: async () => [{ id: 'id-w', email: '*@example.com' }] },
    );
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, client);
    assert.deepEqual(calls.draft.cc, ['outsider@other.example']);
  });

  it('dedupes the carried cc by address, case-insensitively, keeping the first spelling', async () => {
    const { client, calls } = plainClient(makeOriginal({
      from: [{ name: 'Alex Example', email: 'JON@example.com' }],
      to: [{ name: 'Dana Fox', email: 'dana@example.com' }, { email: 'jon@EXAMPLE.com' }],
      cc: [{ name: 'D. Fox', email: 'DANA@Example.com' }],
    }));
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, client);
    // The recipient of the reply is not also cc'd, whatever case the original spelled it in;
    // and one participant listed twice is carried once, under the spelling met first.
    assert.deepEqual(calls.draft.cc, ['Dana Fox <dana@example.com>']);
  });

  it('omits cc entirely when the carry is empty after the exclusions', async () => {
    const { client, calls } = plainClient(makeOriginal({
      to: [{ email: 'me@example.com' }], cc: [{ email: 'jon@example.com' }],
    }));
    const r = await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, client);
    assert.equal('cc' in calls.draft, false);
    assert.equal('cc' in r, false);
  });

  it('carries no cc once the caller has named a recipient of their own', async () => {
    const original = makeOriginal({
      to: [{ email: 'dana@example.com' }], cc: [{ email: 'raj@example.com' }],
    });

    // An explicit `to` is a deliberately narrowed reply: nobody else is added.
    const narrowed = plainClient(original);
    await compose(
      { mode: 'reply', originalEmailId: 'o1', textBody: 'x', to: ['alice@x.example'] },
      narrowed.client,
    );
    assert.deepEqual(narrowed.calls.draft.to, ['alice@x.example']);
    assert.equal('cc' in narrowed.calls.draft, false);

    // An explicit `cc` suppresses the carry too, but the `to` fallback still runs.
    const ccOnly = plainClient(original);
    await compose(
      { mode: 'reply', originalEmailId: 'o1', textBody: 'x', cc: ['bob@x.example'] },
      ccOnly.client,
    );
    assert.deepEqual(ccOnly.calls.draft.to, ['Alex Example <jon@example.com>']);
    assert.deepEqual(ccOnly.calls.draft.cc, ['bob@x.example']);
  });

  it("carries the other participants when replying to the account's own message", async () => {
    // No special case for a self-sent original: `to` defaults to the account's own address
    // (that is what the original's From says) and the rest of the thread is carried into cc.
    // A caller who means to reply to one person passes `to` explicitly — the drafting
    // workflow does — and that suppresses the carry by the rule above.
    //
    // This fixture carries no Bcc header, so the Bcc carry (#189) has nothing to do here;
    // the sibling below is the same message WITH one.
    const { client, calls } = plainClient(makeOriginal({
      from: [{ name: 'Test User', email: 'me@example.com' }],
      to: [{ email: 'dana@example.com' }],
      cc: [{ email: 'raj@example.com' }],
    }));
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, client);
    assert.deepEqual(calls.draft.to, ['Test User <me@example.com>']);
    assert.deepEqual(calls.draft.cc, ['dana@example.com', 'raj@example.com']);
    assert.equal('bcc' in calls.draft, false);
  });

  it("carries the Bcc too when the account's own message had one", async () => {
    // The same message with a Bcc header: both carries run off the one call, and neither
    // takes anything from the other. A Bcc header is how the account's own copy is told
    // from a received one — a received message never carries one.
    const { client, calls } = plainClient(makeOriginal({
      from: [{ name: 'Test User', email: 'me@example.com' }],
      to: [{ email: 'dana@example.com' }],
      cc: [{ email: 'raj@example.com' }],
      bcc: [{ name: 'Ada Byron', email: 'ada@example.com' }, { email: 'bo@example.com' }],
    }));
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, client);
    assert.deepEqual(calls.draft.to, ['Test User <me@example.com>']);
    assert.deepEqual(calls.draft.cc, ['dana@example.com', 'raj@example.com']);
    assert.deepEqual(calls.draft.bcc, ['Ada Byron <ada@example.com>', 'bo@example.com']);
  });

  it('skips an original address entry that names no address at all', async () => {
    // A header entry can carry a display name and no address (a group syntax, or a client
    // that wrote one), and a malformed message can carry a hole in the list. Neither is a
    // recipient, and neither may throw.
    const { client, calls } = plainClient(makeOriginal({
      to: [null, { name: 'Undisclosed recipients' }, { email: '' }, { email: 'dana@example.com' }],
      cc: undefined,
    }));
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, client);
    assert.deepEqual(calls.draft.cc, ['dana@example.com']);
  });

  it('tests the carried cc against EVERY identity, and survives a malformed identity list', async () => {
    const { client, calls } = plainClient(
      makeOriginal({
        to: [{ email: 'me@example.com' }, { email: 'alias@example.com' }],
        cc: [{ email: 'outsider@other.example' }],
      }),
      // Two verified identities, so an exclusion that asked whether ALL of them matched
      // (rather than any) would carry both of the account's own addresses into the cc. The
      // null and the identity with no address must be stepped over, not thrown on.
      {
        getIdentities: async () => [
          null, { id: 'no-address' },
          { id: 'id-1', email: 'me@example.com' }, { id: 'id-2', email: 'alias@example.com' },
        ] as any,
      },
    );
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, client);
    assert.deepEqual(calls.draft.cc, ['outsider@other.example']);
  });

  it('carries the whole list when the account reports no identities at all', async () => {
    const { client, calls } = plainClient(
      makeOriginal({ to: [{ email: 'me@example.com' }], cc: [{ email: 'raj@example.com' }] }),
      { getIdentities: async () => undefined as any },
    );
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, client);
    // Nothing to exclude, so nothing is excluded — including the address that would have
    // been the account's own. An absent identity list must not throw the compose away.
    assert.deepEqual(calls.draft.cc, ['me@example.com', 'raj@example.com']);
  });

  it('does not carry a cc on a forward — reply-all is a reply rule', async () => {
    const { client, calls } = plainClient(makeOriginal({
      to: [{ email: 'dana@example.com' }], cc: [{ email: 'raj@example.com' }],
    }));
    await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], textBody: 'x\n{{forward}}' },
      client,
    );
    assert.equal('cc' in calls.draft, false);
  });

  it('allows a body-less reply draft — fill it in with edit_draft before sending', async () => {
    const { client, calls } = plainClient();
    const r = await compose({ mode: 'reply', originalEmailId: 'o1' }, client);
    assert.equal(r.emailId, 'draft-9');
    assert.equal(calls.draft.textBody, undefined);
    assert.equal(calls.draft.htmlBody, undefined);
  });

  it('refuses an original with no Message-ID, and one with no determinable recipient', async () => {
    const noId = plainClient(makeOriginal({ messageId: undefined }));
    await assert.rejects(
      () => compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, noId.client),
      /does not have a Message-ID/,
    );
    const noRecipient = plainClient(makeOriginal({ from: [] }));
    await assert.rejects(
      () => compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, noRecipient.client),
      /Could not determine reply recipient/,
    );
  });

  it("records the original's JMAP id as sourceEmailId, and omits it when there is none", async () => {
    const withId = plainClient();
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, withId.client);
    assert.equal(withId.calls.draft.sourceEmailId, 'o1');

    for (const id of [undefined, '']) {
      const withoutId = plainClient(makeOriginal({ id }));
      await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, withoutId.client);
      assert.equal('sourceEmailId' in withoutId.calls.draft, false, `id ${JSON.stringify(id)}`);
    }
  });
});

// ---------------------------------------------------------------------------
// The Bcc a reply carries
// ---------------------------------------------------------------------------

/** The note a reply gets when it carried the original's Bcc list. */
const NOTE_BCC_CARRIED =
  "The original's Bcc list was carried into this reply — pass bcc to replace it, or to or " +
  'cc to reply to fewer people and turn the carry off.';

/**
 * The measured shape, with the addresses replaced by example.com ones: the account's own
 * Sent copy of a message it sent to itself, carrying a six-entry Bcc list that includes the
 * account's own address. Pressing Reply (or Reply All) on this in Fastmail produced To = the
 * account's own address, no Cc, and the whole six-entry Bcc in the original's order.
 */
const BCC_SIX = [
  { email: 'me@example.com' },
  { name: 'Ada Byron', email: 'ada@example.com' },
  { email: 'bo@example.com' },
  { email: 'cleo@example.com' },
  { name: 'Dev Rao', email: 'dev@example.com' },
  { email: 'eve@example.com' },
];
const BCC_SIX_FORMATTED = [
  'me@example.com',
  'Ada Byron <ada@example.com>',
  'bo@example.com',
  'cleo@example.com',
  'Dev Rao <dev@example.com>',
  'eve@example.com',
];

/** The measured original: From self, To self, Bcc the six. */
function selfBccOriginal(over: any = {}) {
  return makeOriginal({
    from: [{ name: 'Test User', email: 'me@example.com' }],
    to: [{ email: 'me@example.com' }],
    bcc: BCC_SIX,
    ...over,
  });
}

describe("draft_email — mode:'reply' carries the original's Bcc", () => {
  it('reproduces the measured shape: to self, no cc, the whole Bcc list in order', async () => {
    const { client, calls } = plainClient(selfBccOriginal());
    const r = await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, client);
    assert.deepEqual(calls.draft.to, ['Test User <me@example.com>']);
    assert.equal('cc' in calls.draft, false);
    assert.deepEqual(calls.draft.bcc, BCC_SIX_FORMATTED);
    // The account's own address is in `to` AND in `bcc`, because that is what the client
    // stores: nothing is removed for being self, nor for already being addressed.
    assert.deepEqual(r.bcc, BCC_SIX_FORMATTED);
    assert.equal('cc' in r, false);
    assert.ok(r.notes?.includes(NOTE_BCC_CARRIED), `notes were ${JSON.stringify(r.notes)}`);
  });

  it('keeps display names and never re-splits a name carrying a comma', async () => {
    // The carry is built with formatAddress and never through coerceStringArray, for the
    // same reason the `to` default and the cc carry are (#31).
    const { client, calls } = plainClient(selfBccOriginal({
      bcc: [{ name: 'Fox, Dana', email: 'dana@example.com' }],
    }));
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, client);
    assert.deepEqual(calls.draft.bcc, ['Fox, Dana <dana@example.com>']);
  });

  it('deduplicates by address case-insensitively, keeping the first spelling', async () => {
    const { client, calls } = plainClient(selfBccOriginal({
      bcc: [
        { name: 'Dana Fox', email: 'dana@example.com' },
        { name: 'D. Fox', email: 'DANA@Example.com' },
        { email: 'raj@example.com' },
      ],
    }));
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, client);
    assert.deepEqual(calls.draft.bcc, ['Dana Fox <dana@example.com>', 'raj@example.com']);
  });

  it('leaves an address in both the cc and the bcc when the original had it in both', async () => {
    const { client, calls } = plainClient(makeOriginal({
      from: [{ email: 'jon@example.com' }],
      to: [{ email: 'me@example.com' }],
      cc: [{ email: 'raj@example.com' }],
      bcc: [{ email: 'raj@example.com' }, { email: 'ada@example.com' }],
    }));
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, client);
    assert.deepEqual(calls.draft.cc, ['raj@example.com']);
    assert.deepEqual(calls.draft.bcc, ['raj@example.com', 'ada@example.com']);
  });

  it('skips a Bcc entry that names no address at all', async () => {
    const { client, calls } = plainClient(selfBccOriginal({
      bcc: [null, { name: 'Undisclosed recipients' }, { email: '' }, { email: 'ada@example.com' }],
    }));
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, client);
    assert.deepEqual(calls.draft.bcc, ['ada@example.com']);
  });

  it('carries nothing, and says nothing, when the original has no Bcc', async () => {
    const { client, calls } = plainClient(makeOriginal());
    const r = await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, client);
    assert.equal('bcc' in calls.draft, false);
    assert.equal('bcc' in r, false);
    assert.equal(r.notes?.includes(NOTE_BCC_CARRIED) ?? false, false);
  });

  it("a caller's to turns the Bcc carry off along with the cc carry", async () => {
    const { client, calls } = plainClient(selfBccOriginal());
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', textBody: 'x', to: ['alice@x.example'] },
      client,
    );
    assert.deepEqual(calls.draft.to, ['alice@x.example']);
    assert.equal('cc' in calls.draft, false);
    assert.equal('bcc' in calls.draft, false);
    assert.equal('bcc' in r, false);
    assert.equal(r.notes?.includes(NOTE_BCC_CARRIED) ?? false, false);
  });

  it("a caller's cc turns the Bcc carry off, and the to default still runs", async () => {
    const { client, calls } = plainClient(selfBccOriginal());
    await compose(
      { mode: 'reply', originalEmailId: 'o1', textBody: 'x', cc: ['bob@x.example'] },
      client,
    );
    assert.deepEqual(calls.draft.to, ['Test User <me@example.com>']);
    assert.deepEqual(calls.draft.cc, ['bob@x.example']);
    assert.equal('bcc' in calls.draft, false);
  });

  it("a caller's bcc replaces the carry and leaves the cc carry running", async () => {
    const { client, calls } = plainClient(makeOriginal({
      from: [{ email: 'jon@example.com' }],
      to: [{ email: 'me@example.com' }, { email: 'dana@example.com' }],
      bcc: BCC_SIX,
    }));
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', textBody: 'x', bcc: ['bob@x.example'] },
      client,
    );
    assert.deepEqual(calls.draft.to, ['jon@example.com']);
    assert.deepEqual(calls.draft.cc, ['dana@example.com']);
    assert.deepEqual(calls.draft.bcc, ['bob@x.example']);
    assert.deepEqual(r.bcc, ['bob@x.example']);
    assert.equal(r.notes?.includes(NOTE_BCC_CARRIED) ?? false, false);
  });

  it('an empty caller bcc is no bcc at all: the carry still runs', async () => {
    for (const empty of [[], '']) {
      const { client, calls } = plainClient(selfBccOriginal());
      const r = await compose(
        { mode: 'reply', originalEmailId: 'o1', textBody: 'x', bcc: empty },
        client,
      );
      assert.deepEqual(calls.draft.bcc, BCC_SIX_FORMATTED, `for bcc: ${JSON.stringify(empty)}`);
      assert.deepEqual(r.bcc, BCC_SIX_FORMATTED);
    }
  });

  it('reports replyTo only when reading it split or collapsed what the caller wrote', async () => {
    for (const [replyTo, stored, reported] of [
      ['b@example.com; Ann <c@example.com>', ['b@example.com', 'Ann <c@example.com>'], true],
      ['b@example.com, Ann <c@example.com>', ['b@example.com', 'Ann <c@example.com>'], false],
    ] as [string, string[], boolean][]) {
      const { client, calls } = plainClient();
      const r = await compose({ mode: 'new', to: ['a@example.com'], subject: 'Hi', textBody: 'x', replyTo }, client);
      assert.deepEqual(calls.draft.replyTo, stored);
      assert.deepEqual(r.replyTo, reported ? stored : undefined, replyTo);
    }
  });

  it('never hands createDraft an empty cc array, and never reports one', async () => {
    for (const empty of [[], '']) {
      const { client, calls } = plainClient();
      const r = await compose(
        { mode: 'new', to: ['a@b.example'], subject: 'Hi', textBody: 'x', cc: empty },
        client,
      );
      assert.equal('cc' in calls.draft, false, `for cc: ${JSON.stringify(empty)}`);
      assert.equal('cc' in r, false);
    }
  });

  it('never hands createDraft an empty bcc array, and never reports one', async () => {
    // coerceRecipients returns [] for '' and for [], and [] is truthy — so a truthiness test
    // would put `bcc: []` into these params and into the result. createDraft drops an empty
    // list on .length, so no message is at stake; these pin the two surfaces this handler
    // owns, in every mode.
    for (const empty of [[], '']) {
      const newDraft = plainClient();
      const rNew = await compose(
        { mode: 'new', to: ['a@b.example'], subject: 'Hi', textBody: 'x', bcc: empty },
        newDraft.client,
      );
      assert.equal('bcc' in newDraft.calls.draft, false, `for bcc: ${JSON.stringify(empty)}`);
      assert.equal('bcc' in rNew, false);

      const fwd = plainClient();
      const rFwd = await compose(
        {
          mode: 'forward', originalEmailId: 'o1', to: ['a@b.example'],
          textBody: 'x\n{{forward}}', bcc: empty,
        },
        fwd.client,
      );
      assert.equal('bcc' in fwd.calls.draft, false);
      assert.equal('bcc' in rFwd, false);
    }
  });

  it("a bcc of [''] is refused, not shipped as one blank recipient", async () => {
    // Let through, [''] would read as a real caller bcc, suppress the carry, and ship a
    // blank entry. The recipient fields fail closed per element, so the caller is told which
    // entry is unusable instead.
    const { client, calls } = plainClient(selfBccOriginal());
    await assert.rejects(
      compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x', bcc: [''] }, client),
      (e: any) => e instanceof InvalidInputError && e.message === 'bcc[0] must be a non-empty string.',
    );
    assert.equal(calls.draft, undefined);
  });

  it('refuses an uncoercible to on a reply rather than falling back to reply-all', async () => {
    // Coerced to undefined, `to: 123` would read as "no to was passed", and the reply-all
    // default would fill to/cc from the original AND carry its Bcc list — a caller narrowing
    // a reply to one person would silently send it to everyone the original touched.
    const { client, calls } = plainClient(selfBccOriginal());
    await assert.rejects(
      compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x', to: 123 }, client),
      (e: any) => e instanceof InvalidInputError && /^to must be an array of strings/.test(e.message),
    );
    assert.equal(calls.draft, undefined);
  });

  it('refuses an uncoercible cc ELEMENT on a reply, naming its index', async () => {
    const { client, calls } = plainClient(selfBccOriginal());
    await assert.rejects(
      compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x', cc: [{}] }, client),
      (e: any) => e instanceof InvalidInputError && e.message === 'cc[0] must be a string; received object.',
    );
    assert.equal(calls.draft, undefined);
  });

  it('does not carry a Bcc on a forward — the carry is a reply rule', async () => {
    const { client, calls } = plainClient(selfBccOriginal());
    await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], textBody: 'x\n{{forward}}' },
      client,
    );
    assert.equal('bcc' in calls.draft, false);
  });
});

// ---------------------------------------------------------------------------
// The images a reply quote carries
// ---------------------------------------------------------------------------

describe('draft_email — the images a {{quote}} carries', () => {
  it('reproduces the original html inside a cite blockquote', async () => {
    const { client, calls } = plainClient();
    await compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>my reply</p>{{quote}}' }, client,
    );
    assert.match(calls.draft.htmlBody, /<blockquote type="cite"[^>]*>.*original html/s);
    assert.match(calls.draft.htmlBody, /my reply/);
  });

  it('carries nothing and reports nothing when no {{quote}} is placed at all', async () => {
    const { client, calls } = plainClient(withInlineImage());
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>my reply</p>' }, client,
    );
    assert.equal('attachments' in calls.draft, false);
    // Block construction runs the collect pass, so an unquoted reply must not gain
    // dropped-image notes by doing work nobody asked for. The unquoted-reply note is the
    // only thing this call has to say.
    assert.deepEqual(r.notes, [NOTE_REPLY_UNQUOTED]);
  });

  it('mints nothing for a text-only reply, and says the quote dropped the images', async () => {
    const { client, calls } = plainClient(withInlineImage());
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', textBody: 'my reply\n{{quote}}' }, client,
    );
    assert.equal('attachments' in calls.draft, false);
    assert.match(calls.draft.textBody, /On .*wrote:\n> original text/);
    assert.deepEqual(r.notes, [
      '1 image(s) from the quoted message were dropped and are not part of this draft.',
    ]);
  });

  it('quotes an image-only original, which has no text of its own to quote', async () => {
    const original = withInlineImage({
      textBody: [],
      bodyValues: { h: { value: '<div><img src="cid:img-1"></div>' } },
    });
    const { client, calls } = plainClient(original);
    await compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>my reply</p>{{quote}}' }, client,
    );
    const minted = calls.draft.attachments.filter((p: any) => p.blobId === 'blob-png');
    assert.equal(minted.length, 1);
    assert.ok(calls.draft.htmlBody.includes(`src="cid:${minted[0].cid}"`), calls.draft.htmlBody);
    assert.match(calls.draft.htmlBody, /wrote:/);
  });

  // An image-only original whose sole reference resolves to nothing has no content to quote
  // at all, so the reply must not open an attribution over an empty blockquote. The token is
  // removed and the result says why.
  it('ships no quote at all when an image-only original references a part it does not carry', async () => {
    const original = withInlineImage({
      textBody: [],
      bodyValues: { h: { value: '<div><img src="cid:gone"></div>' } },
      attachments: [],
    });
    const { client, calls } = plainClient(original);
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>my reply</p>{{quote}}' }, client,
    );
    assert.equal(calls.draft.htmlBody, '<p>my reply</p>');
    assert.doesNotMatch(calls.draft.htmlBody, /wrote:/);
    assert.ok(
      r.notes!.some((n) => /1 reference\(s\) matched no part and were skipped\./.test(n)),
      JSON.stringify(r.notes),
    );
    assert.deepEqual(
      r.tokens!.parts[0].removed, [{ token: 'quote', count: 1, cause: 'nothing-quotable' }],
    );
  });

  // The same original, but with an image it CAN carry and a reply that ships no html. The
  // quote has nothing to put in the plain-text alternative, so an attribution there would
  // describe a quote that is not present.
  it('gives a text-only reply to an image-only original no attribution in its text part', async () => {
    const original = withInlineImage({
      textBody: [],
      bodyValues: { h: { value: '<div><img src="cid:img-1"></div>' } },
    });
    const { client, calls } = plainClient(original);
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', textBody: 'my reply\n{{quote}}' }, client,
    );
    assert.doesNotMatch(calls.draft.textBody, /wrote:/);
    assert.equal('attachments' in calls.draft, false);
    assert.deepEqual(
      r.tokens!.parts[0].removed,
      [{ token: 'quote', count: 1, cause: 'nothing-quotable-in-this-form' }],
    );
  });

  it('carries an SVG the original displayed, like any other embedded image', async () => {
    const svg = { partId: '4', blobId: 'blob-svg', type: 'image/svg+xml', size: 70, name: 'logo.svg', disposition: 'inline', cid: 'img-1' };
    const { client, calls } = plainClient(withInlineImage({ attachments: [svg] }));
    await compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>my reply</p>{{quote}}' }, client,
    );
    assert.equal(calls.draft.attachments.length, 1);
    assert.equal(calls.draft.attachments[0].blobId, 'blob-svg');
    assert.equal(calls.draft.attachments[0].type, 'image/svg+xml');
    assert.match(calls.draft.attachments[0].cid, MINTED_CID);
  });

  // Two parts under one Content-ID name nothing unambiguously, so neither can be embedded —
  // and neither is a reference that matched nothing either, so the shortfall sentence is the
  // whole of what this call has to say.
  it('carries neither of two parts sharing one Content-ID, and counts both as a shortfall', async () => {
    const twin = { ...inlinePng, partId: '5', blobId: 'blob-png-2', name: 'pic2.png' };
    const { client, calls } = plainClient(withInlineImage({ attachments: [inlinePng, twin] }));
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>my reply</p>{{quote}}' }, client,
    );
    assert.equal('attachments' in calls.draft, false);
    assert.doesNotMatch(calls.draft.htmlBody, /<img/);
    assert.deepEqual(r.notes, [
      'Embedded 0 of 2 image part(s) referenced by the quote (0 KB embedded); ' +
      '2 could not be embedded and are not part of this draft.',
    ]);
  });

  it('counts a data:-URI image in the quoted body without carrying it', async () => {
    const original = withInlineImage({
      bodyValues: { t: { value: 'original text' }, h: { value: '<p>hi <img src="data:image/png;base64,AAA="></p>' } },
      attachments: [],
    });
    const { client, calls } = plainClient(original);
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>my reply</p>{{quote}}' }, client,
    );
    assert.equal('attachments' in calls.draft, false);
    assert.ok(
      r.notes!.some((n) => /data:/.test(n) || /dropped/.test(n)),
      JSON.stringify(r.notes),
    );
  });

  it("appends the quote's images BEHIND the caller's own files rather than replacing them", async () => {
    const { client, calls } = plainClient(withInlineImage(), {}, UPLOADED);
    await compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>hi</p>{{quote}}', attachments: [{ path: 'a.pdf' }] },
      client, '/attach/root',
    );
    assert.deepEqual(calls.draft.attachments.map((a: any) => a.blobId), ['up-1', 'blob-png']);
    assert.equal(calls.draft.attachments[1].disposition, 'inline');
  });

  it('re-reads the saved draft when the only images come from the quote', async () => {
    const { client, calls } = plainClient(withInlineImage());
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>hi</p>{{quote}}' }, client,
    );
    assert.deepEqual(calls.gets, ['o1', 'draft-9']);
    assert.deepEqual(r.notes, ['This draft embeds 1 image(s) from the quoted message (1 KB).']);
  });

  it('says so when an image the quote carries is not on the saved draft', async () => {
    const { client } = plainClient(withInlineImage(), {
      getEmailById: async (id) => (id === 'draft-9' ? { id, attachments: [] } : withInlineImage()),
    });
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>hi</p>{{quote}}' }, client,
    );
    assert.deepEqual(r.notes, [
      'This draft embeds 1 image(s) from the quoted message (1 KB).',
      '1 embedded image(s) this call attached were not found on the saved draft.' +
      ' Open the draft to check how it renders.',
    ]);
  });

  // A quote is re-sent from a different message, so an image referenced by a path relative to
  // the original's own origin cannot come with it. The quote still ships; the loss is said.
  it('says how many images the quote dropped for a reference form it cannot carry', async () => {
    const original = withInlineImage({
      bodyValues: {
        t: { value: 'original text' },
        h: { value: '<p><img src="cid:img-1"><img src="/logo.png"><img src="//cdn.example.com/a.png"></p>' },
      },
    });
    const { client } = plainClient(original);
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>hi</p>{{quote}}' }, client,
    );
    assert.deepEqual(r.notes, [
      'This draft embeds 1 image(s) from the quoted message (1 KB).',
      '2 image(s) in the quoted message used a reference form this server cannot carry into' +
      ' a quote and were dropped; the rest of the quote was kept.',
    ]);
  });
});

// ---------------------------------------------------------------------------
// mode:'forward' — subject, recipients and the recorded source
// ---------------------------------------------------------------------------

// The drop predicate in this file needs disposition+cid on every fetched part — pin the
// property list so a later "cleanup" of EMAIL_BODY_PROPERTIES cannot silently disarm it.
describe('EMAIL_BODY_PROPERTIES — what a forward needs fetched', () => {
  it('fetches disposition and cid, the inline-drop predicate inputs', () => {
    assert.ok((EMAIL_BODY_PROPERTIES as readonly string[]).includes('disposition'));
    assert.ok((EMAIL_BODY_PROPERTIES as readonly string[]).includes('cid'));
  });
});

describe("draft_email — mode:'forward' subject, recipients and the recorded source", () => {
  it('does not double-prefix a subject that already says it is a forward', async () => {
    for (const s of ['Fwd: Hello', 'fw: Hello', 'FWD: Hello', 'FW: Hello', 'Fwd[2]: Hello', 'FWD : Hello']) {
      const { client, calls } = plainClient(makeOriginal({ subject: s }));
      await compose({ mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], textBody: 'FYI\n{{forward}}' }, client);
      assert.equal(calls.draft.subject, s);
    }
  });

  it('uses a caller subject verbatim on a forward', async () => {
    const { client, calls } = plainClient();
    const r = await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], textBody: 'FYI\n{{forward}}', subject: 'Custom line' }, client,
    );
    assert.equal(calls.draft.subject, 'Custom line');
    assert.equal(r.subject, 'Custom line');
  });

  it('handles an original with no subject', async () => {
    const { client, calls } = plainClient(makeOriginal({ subject: undefined }));
    await compose({ mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], textBody: 'FYI\n{{forward}}' }, client);
    assert.equal(calls.draft.subject, 'Fwd: ');
  });

  it('requires a recipient — a forward has no default one, unlike a reply', async () => {
    const missing = plainClient();
    await assert.rejects(
      () => compose({ mode: 'forward', originalEmailId: 'o1', textBody: 'FYI\n{{forward}}' }, missing.client),
      /to is required for a forward; there is no default recipient/,
    );
    const empty = plainClient();
    await assert.rejects(
      () => compose({ mode: 'forward', originalEmailId: 'o1', to: [], textBody: 'FYI\n{{forward}}' }, empty.client),
      /to is required for a forward/,
    );
  });

  it('splits a comma-separated to string (lenient coercion)', async () => {
    const { client, calls } = plainClient();
    await compose(
      { mode: 'forward', originalEmailId: 'o1', to: 'a@x.example, b@y.example', textBody: 'FYI\n{{forward}}' }, client,
    );
    assert.deepEqual(calls.draft.to, ['a@x.example', 'b@y.example']);
  });

  it("records the original's Message-ID, and omits a malformed one rather than failing the create", async () => {
    const good = plainClient();
    await compose({ mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], textBody: 'FYI\n{{forward}}' }, good.client);
    assert.deepEqual(good.calls.draft.forwardedMessageId, ['orig-msg@example.com']);

    const absent = plainClient(makeOriginal({ messageId: undefined }));
    await compose({ mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], textBody: 'FYI\n{{forward}}' }, absent.client);
    assert.equal(absent.calls.draft.forwardedMessageId, undefined);
    // The id still names WHICH stored copy was forwarded; only the header marking is lost.
    assert.equal(absent.calls.draft.sourceEmailId, 'o1');

    // Fastmail rejects or mangles each of these on Email/set, so they are treated as absent.
    // The BEL is written as `\x07` because a raw one is invisible and could be eaten unseen,
    // leaving the case asserting nothing; the non-ASCII entry is visible, valid UTF-8, so it
    // stays literal.
    for (const value of [
      'has space@example.com',
      'angle<bracket@example.com',
      'angle>bracket@example.com',
      'non-ascii-käse@example.com',
      'ctrl\x07bell@example.com',
      'x'.repeat(999) + '@example.com',
      '',
    ]) {
      const { client, calls } = plainClient(makeOriginal({ messageId: [value] }));
      await compose({ mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], textBody: 'FYI\n{{forward}}' }, client);
      assert.equal(
        calls.draft.forwardedMessageId, undefined, `should omit: ${JSON.stringify(value.slice(0, 40))}`,
      );
    }
  });

  // send_draft finds the original to mark through the recorded Message-ID; with none recorded
  // the forward still sends, but the original is never marked, and the caller is told now.
  it('says the original will not be marked forwarded when it has no usable Message-ID', async () => {
    const NOTE = /^The original has no usable Message-ID, so send_draft will not mark it forwarded when this draft is sent; the forward itself is unaffected\.$/;
    for (const messageId of [undefined, ['has space@example.com']]) {
      for (const asAttachment of [false, true]) {
        const { client } = plainClient(makeOriginal({ messageId }));
        const r = await compose(
          asAttachment
            ? { mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], asAttachment: true }
            : { mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], textBody: 'FYI\n{{forward}}' },
          client,
        );
        assert.ok((r.notes ?? []).some((n) => NOTE.test(n)), JSON.stringify({ messageId, asAttachment, notes: r.notes }));
      }
    }
    const { client } = plainClient();
    const r = await compose({ mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], textBody: 'FYI\n{{forward}}' }, client);
    assert.equal((r.notes ?? []).some((n) => /no usable Message-ID/.test(n)), false);
  });

  it('records both the Message-ID and the source id on an asAttachment forward too', async () => {
    const { client, calls } = plainClient();
    await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], asAttachment: true }, client,
    );
    assert.deepEqual(calls.draft.forwardedMessageId, ['orig-msg@example.com']);
    assert.equal(calls.draft.sourceEmailId, 'o1');
  });

  it('leaves both caller bodies alone on asAttachment, with no forwarded block added', async () => {
    const { client, calls } = plainClient();
    await compose({
      mode: 'forward',
      originalEmailId: 'o1',
      to: ['x@y.example'],
      asAttachment: true,
      textBody: 'see attached',
      htmlBody: '<p>see attached</p>',
    }, client);
    assert.equal(calls.draft.textBody, 'see attached');
    assert.equal(calls.draft.htmlBody, '<p>see attached</p>');
    assert.doesNotMatch(calls.draft.htmlBody, /----- Original message -----/);
  });

  it('refuses an asAttachment forward of an original with no blobId', async () => {
    const { client, calls } = plainClient(makeOriginal({ blobId: undefined }));
    await assert.rejects(
      () => compose({ mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], asAttachment: true }, client),
      /no blobId/,
    );
    assert.equal(calls.draft, undefined);
  });

  it('appends caller uploads behind the .eml on an asAttachment forward', async () => {
    const { client, calls } = plainClient(makeOriginal(), {}, UPLOADED);
    await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], asAttachment: true, attachments: [{ path: 'a.pdf' }] },
      client, '/attach/root',
    );
    assert.deepEqual(calls.draft.attachments.map((a: any) => a.blobId), ['blob-orig', 'up-1']);
    assert.equal(calls.draft.attachments[0].type, 'message/rfc822');
  });
});

// ---------------------------------------------------------------------------
// What a {{forward}} carries out of the original
// ---------------------------------------------------------------------------

describe('draft_email — what a {{forward}} carries out of the original', () => {
  const FWD_DOC = {
    partId: '3', blobId: 'blob-doc', type: 'application/pdf', size: 1234, name: 'doc.pdf',
    disposition: 'attachment', cid: null,
  };
  const FWD_PNG = {
    partId: '4', blobId: 'blob-png', type: 'image/png', size: 70, name: 'p.png',
    disposition: 'inline', cid: 'img-1',
  };
  /** An original whose html displays the embedded image, so the block can carry it. */
  const referencing = (over: any = {}) => makeOriginal({
    bodyValues: { t: { value: 'original text' }, h: { value: '<p>hi <img src="cid:img-1"></p>' } },
    attachments: [FWD_PNG],
    ...over,
  });
  const HTML_FORWARD = { mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], htmlBody: '<p>FYI</p>{{forward}}' };

  it('carries a non-inline original through the whitelist, never its server-set partId/size', async () => {
    const { client, calls } = plainClient(makeOriginal({ attachments: [FWD_DOC] }));
    await compose(HTML_FORWARD, client);
    assert.deepEqual(calls.draft.attachments, [
      { blobId: 'blob-doc', type: 'application/pdf', name: 'doc.pdf', disposition: 'attachment' },
    ]);
  });

  it('says nothing at all about an ordinary file riding along with the forward', async () => {
    const { client } = plainClient(makeOriginal({ attachments: [FWD_DOC] }));
    const r = await compose(HTML_FORWARD, client);
    assert.equal(r.notes, undefined);
  });

  it('omits attachments entirely when the original carries none', async () => {
    const { client, calls } = plainClient(makeOriginal({ attachments: [] }));
    await compose(HTML_FORWARD, client);
    assert.equal('attachments' in calls.draft, false);
  });

  it('carries a body-referenced image under a minted identifier and points the block at it', async () => {
    const { client, calls } = plainClient(referencing());
    const r = await compose(HTML_FORWARD, client);
    assert.equal(calls.draft.attachments.length, 1);
    const carriedPart = calls.draft.attachments[0];
    assert.equal(carriedPart.blobId, 'blob-png');
    assert.equal(carriedPart.disposition, 'inline');
    assert.match(carriedPart.cid, MINTED_CID);
    assert.ok(calls.draft.htmlBody.includes(`src="cid:${carriedPart.cid}"`), calls.draft.htmlBody);
    assert.doesNotMatch(calls.draft.htmlBody, /cid:img-1/);
    assert.deepEqual(r.notes, ['This draft embeds 1 image(s) from the original (1 KB).']);
  });

  it('re-reads the saved draft when the only images come from the original', async () => {
    const { client, calls } = plainClient(referencing());
    await compose(HTML_FORWARD, client);
    assert.deepEqual(calls.gets, ['o1', 'draft-9']);
  });

  it('says so when a carried image is not on the saved draft', async () => {
    const { client } = plainClient(referencing(), {
      getEmailById: async (id) => (id === 'draft-9' ? { id, attachments: [] } : referencing()),
    });
    const r = await compose(HTML_FORWARD, client);
    assert.deepEqual(r.notes, [
      'This draft embeds 1 image(s) from the original (1 KB).',
      '1 embedded image(s) this call attached were not found on the saved draft.' +
      ' Open the draft to check how it renders.',
    ]);
  });

  it("pools an inline image the original's body never references, with its Content-ID stripped", async () => {
    const { client, calls } = plainClient(makeOriginal({ attachments: [FWD_DOC, FWD_PNG] }));
    const r = await compose(HTML_FORWARD, client);
    assert.deepEqual(calls.draft.attachments, [
      { blobId: 'blob-doc', type: 'application/pdf', name: 'doc.pdf', disposition: 'attachment' },
      { blobId: 'blob-png', type: 'image/png', name: 'p.png', disposition: 'attachment' },
    ]);
    assert.deepEqual(r.notes, [
      '1 media part(s) could not be embedded and were attached as regular attachments: "p.png"' +
      ' — drop {{forward}} and pass asAttachment: true to forward the original whole, then delete this draft.',
    ]);
  });

  // A part carrying NO disposition, listed only under attachments, is the ordinary shape a
  // body-embedded image arrives in — so what makes it body content is the body referencing
  // it, not its metadata.
  it('pools a referenced image the block could not display, even with no disposition on it', async () => {
    const twins = [
      { partId: '7', blobId: 'blob-a', type: 'image/png', size: 20, name: 'a.png', cid: 'a@x' },
      { partId: '8', blobId: 'blob-b', type: 'image/png', size: 30, name: 'b.png', cid: 'a@x' },
    ];
    const original = makeOriginal({
      bodyValues: { t: { value: 'original text' }, h: { value: '<p>hi <img src="cid:a@x"></p>' } },
      attachments: twins,
    });
    const { client } = plainClient(original);
    const r = await compose(HTML_FORWARD, client);
    assert.deepEqual(r.notes, [
      '2 media part(s) could not be embedded and were attached as regular attachments:' +
      ' "a.png", "b.png" — drop {{forward}} and pass asAttachment: true to forward the original whole, then delete this draft.',
    ]);
  });

  it('never carries a foreign Content-ID of the shape this server mints', async () => {
    const forged = {
      partId: '9', blobId: 'blob-forged', type: 'image/png', name: 'f.png', disposition: 'inline',
      cid: 'ii-0123456789abcdef0123456789abcdef@inline.invalid',
    };
    const { client, calls } = plainClient(makeOriginal({ attachments: [forged] }));
    await compose(HTML_FORWARD, client);
    assert.deepEqual(calls.draft.attachments, [
      { blobId: 'blob-forged', type: 'image/png', name: 'f.png', disposition: 'attachment' },
    ]);
  });

  it("normalises inline-WITHOUT-cid to disposition 'attachment' and counts it as a file", async () => {
    const inlineNoCid = {
      partId: '5', blobId: 'blob-odd', type: 'application/zip', size: 10, name: 'odd.zip',
      disposition: 'inline', cid: null,
    };
    const { client, calls } = plainClient(makeOriginal({ attachments: [inlineNoCid] }));
    const r = await compose(HTML_FORWARD, client);
    assert.deepEqual(calls.draft.attachments, [
      { blobId: 'blob-odd', type: 'application/zip', name: 'odd.zip', disposition: 'attachment' },
    ]);
    // Marked inline but with no Content-ID, so nothing could have displayed it: an ordinary
    // file riding along, not a media part the block failed to show.
    assert.equal(r.notes, undefined);
  });

  it('carries the body-referenced image past includeOriginalAttachments:false, and leaves the files', async () => {
    const { client, calls } = plainClient(referencing({ attachments: [FWD_PNG, FWD_DOC] }));
    const r = await compose({ ...HTML_FORWARD, includeOriginalAttachments: false }, client);
    assert.deepEqual(calls.draft.attachments.map((a: any) => a.blobId), ['blob-png']);
    assert.match(calls.draft.attachments[0].cid, MINTED_CID);
    assert.deepEqual(r.notes, [
      'This draft embeds 1 image(s) from the original (1 KB).',
      '1 attachment(s), including 0 image(s), were not included because includeOriginalAttachments is false.' +
      ' Body-embedded images were still carried — they are part of the message body.',
    ]);
  });

  it('omits the carried-anyway sentence when the forward embedded nothing', async () => {
    const { client } = plainClient(makeOriginal({ attachments: [FWD_DOC] }));
    const r = await compose({ ...HTML_FORWARD, includeOriginalAttachments: false }, client);
    assert.deepEqual(r.notes, [
      '1 attachment(s), including 0 image(s), were not included because includeOriginalAttachments is false.',
    ]);
  });

  // The force-carry is bounded to parts the sender declared an image. A body can point an
  // <img> at anything; the bound is what stops a reference dragging an arbitrary file past
  // includeOriginalAttachments:false.
  it('does not force-carry a referenced part the sender did not declare an image', async () => {
    const doc = {
      partId: '7', blobId: 'blob-doc2', type: 'application/pdf', name: 'sneaky.pdf',
      disposition: 'inline', cid: 'img-1',
    };
    const { client, calls } = plainClient(referencing({ attachments: [doc] }));
    await compose({ ...HTML_FORWARD, includeOriginalAttachments: false }, client);
    assert.equal('attachments' in calls.draft, false);
  });

  it('unions in an embedded image the server routed into a body list rather than attachments', async () => {
    const original = referencing({
      attachments: [],
      htmlBody: [{ partId: 'h', type: 'text/html' }, FWD_PNG],
    });
    const { client, calls } = plainClient(original);
    await compose(HTML_FORWARD, client);
    assert.deepEqual(calls.draft.attachments.map((a: any) => a.blobId), ['blob-png']);
  });

  it('reports a reference in the original that matched no part', async () => {
    const { client } = plainClient(referencing({ attachments: [] }));
    const r = await compose(HTML_FORWARD, client);
    assert.deepEqual(r.notes, [
      "1 image reference(s) in the original's body had no matching part; nothing was carried for them.",
    ]);
  });

  it('carries an SVG the original displayed, like any other embedded image', async () => {
    const svg = {
      partId: '6', blobId: 'blob-svg', type: 'image/svg+xml', size: 70, name: 'logo.svg',
      disposition: 'inline', cid: 'img-1',
    };
    const { client, calls } = plainClient(referencing({ attachments: [svg] }));
    await compose(HTML_FORWARD, client);
    assert.equal(calls.draft.attachments.length, 1);
    assert.equal(calls.draft.attachments[0].blobId, 'blob-svg');
    assert.equal(calls.draft.attachments[0].type, 'image/svg+xml');
    assert.match(calls.draft.attachments[0].cid, MINTED_CID);
  });

  it('appends caller uploads BEHIND the originals the forward carried', async () => {
    const { client, calls } = plainClient(makeOriginal({ attachments: [FWD_DOC] }), {}, UPLOADED);
    await compose(
      { ...HTML_FORWARD, attachments: [{ path: 'a.pdf' }] }, client, '/attach/root',
    );
    assert.deepEqual(calls.draft.attachments.map((a: any) => a.blobId), ['blob-doc', 'up-1']);
  });

  it('mints nothing for a {{forward}} that ships in the text form, and pools the image', async () => {
    const { client, calls } = plainClient(referencing());
    const r = await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], textBody: 'see below\n{{forward}}' },
      client,
    );
    assert.equal(calls.draft.htmlBody, undefined);
    assert.deepEqual(calls.draft.attachments, [
      { blobId: 'blob-png', type: 'image/png', name: 'p.png', disposition: 'attachment' },
    ]);
    assert.ok(
      r.notes!.some((n) => n.startsWith('1 media part(s) could not be embedded')),
      JSON.stringify(r.notes),
    );
  });

  it('embeds the image of an original whose only content IS an embedded image', async () => {
    const original = makeOriginal({
      textBody: [],
      htmlBody: [{ partId: 'h', type: 'text/html' }],
      bodyValues: { h: { value: '<div><img src="cid:img-1"></div>' } },
      attachments: [FWD_PNG],
    });
    const { client, calls } = plainClient(original);
    await compose(HTML_FORWARD, client);
    const carriedPart = calls.draft.attachments[0];
    assert.match(carriedPart.cid, MINTED_CID);
    assert.ok(calls.draft.htmlBody.includes(`src="cid:${carriedPart.cid}"`), calls.draft.htmlBody);
  });
});

// ---------------------------------------------------------------------------
// The .eml filename a forward derives from the original's subject
// ---------------------------------------------------------------------------

// The value is consumed as a SAVE NAME by receiving clients, and it comes verbatim from an
// attacker-controlled subject line.
describe('sanitizeEmlFilename', () => {
  it('keeps an ordinary subject', () => {
    assert.equal(sanitizeEmlFilename('Quarterly report'), 'Quarterly report.eml');
  });
  it('falls back on a blank/absent subject', () => {
    assert.equal(sanitizeEmlFilename(''), 'forwarded-message.eml');
    assert.equal(sanitizeEmlFilename('   '), 'forwarded-message.eml');
    assert.equal(sanitizeEmlFilename(undefined), 'forwarded-message.eml');
  });
  it('neutralizes traversal-shaped subjects (path separators, leading dots, colon)', () => {
    assert.equal(sanitizeEmlFilename('..\\..\\Startup\\x'), '_.._Startup_x.eml');
    assert.equal(sanitizeEmlFilename('../x'), '_x.eml');
    assert.equal(sanitizeEmlFilename('C:autorun'), 'C_autorun.eml');
  });
  it('strips control and format/bidi characters', () => {
    // U+202E (RLO) and U+0085 (NEL) are built from char codes so no raw invisible
    // character lives in this source file.
    const rlo = String.fromCharCode(0x202e);
    const nel = String.fromCharCode(0x85);
    assert.equal(sanitizeEmlFilename(`abc${rlo}lme.gpj`), 'abclme.gpj.eml');
    assert.equal(sanitizeEmlFilename(`ab${nel}cd`), 'abcd.eml');
  });
  it('caps the length before appending .eml', () => {
    const name = sanitizeEmlFilename('x'.repeat(500));
    assert.ok(name.length <= 84);
    assert.ok(name.endsWith('.eml'));
  });
  it('caps by code points — never splits a surrogate pair at the boundary', () => {
    // 79 ASCII chars then an astral char: a UTF-16-unit slice(0,80) would cut the
    // pair in half and leave a lone surrogate (invalid on the wire).
    const name = sanitizeEmlFilename('x'.repeat(79) + '\u{1F600}' + 'tail');
    assert.equal(name, 'x'.repeat(79) + '\u{1F600}.eml');
    assert.ok([...name].every((c) => !(c.length === 1 && c.charCodeAt(0) >= 0xd800 && c.charCodeAt(0) <= 0xdfff)));
  });
});

// ---------------------------------------------------------------------------
// What a quoted or forwarded block may carry INTO THE STORED MESSAGE
// ---------------------------------------------------------------------------
//
// These nine ask one question: can a construct out of a fetched message reach the recipient?
// That question is about the message this call STORES, so every assertion below reads
// `calls.draft` — the body handed to createDraft, after the block was built, after the single
// expansion pass joined it into the caller's own body.
//
// They are deliberately not written against buildQuoteBlocks / buildForwardBlocks, where the
// sanitising happens and the same assertion text would compile and pass: a block-level pin
// answers the strictly narrower "is the construct absent from the block", and says nothing
// about what the join produces.

describe('draft_email — the quote sanitiser, over the stored body', () => {
  // A reply whose html part carries the token, so the html quote is the one that ships.
  const storedHtmlQuoting = async (originalHtml: string) => {
    const original = makeOriginal({ bodyValues: { t: { value: 'x' }, h: { value: originalHtml } } });
    const { client, calls } = plainClient(original);
    await compose({ mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>r</p>{{quote}}' }, client);
    return calls.draft.htmlBody as string;
  };

  it('stores a full document as its body content only', async () => {
    const out = await storedHtmlQuoting(
      '<!DOCTYPE html><html><head><style>p{color:red}</style></head><body><p>kept</p></body></html>',
    );
    assert.match(out, /<p>kept<\/p>/);
    assert.doesNotMatch(out, /<style>|<head>|DOCTYPE|color:red/i);
  });

  it('stores no script and no event handler, and keeps the formatting', async () => {
    const out = await storedHtmlQuoting(
      '<p onclick="evil()">hi <b>bold</b> <a href="http://x.com">link</a></p><script>steal()</script>',
    );
    assert.doesNotMatch(out, /onclick|script|steal/i);
    assert.match(out, /<b>bold<\/b>/);
    assert.match(out, /<a href="http:\/\/x\.com">link<\/a>/);
  });

  it('stores no style attribute on a kept tag (no global "*" allowance)', async () => {
    const out = await storedHtmlQuoting('<p style="background:url(evil)">x</p>');
    assert.doesNotMatch(out, /style="background/);
    assert.match(out, /<p>x<\/p>/);
  });

  it('stores a real http(s) image but no cid:/data: image (no broken placeholder)', async () => {
    const out = await storedHtmlQuoting(
      '<p><img src="https://cdn/x.png" alt="real"> <img src="cid:logo@x"> <img src="data:image/png;base64,AAAA"></p>',
    );
    assert.match(out, /<img src="https:\/\/cdn\/x\.png" alt="real"/);
    assert.doesNotMatch(out, /cid:/);
    assert.doesNotMatch(out, /data:image/);
  });

  it('stores a no-<body> fragment intact (no regex extraction)', async () => {
    assert.match(await storedHtmlQuoting('<p>hi</p>'), /<p>hi<\/p>/);
  });
});

// A construct that swallows the REST OF THE DOCUMENT is a different question from the ones
// above, and none of them can ask it: every case up there puts `{{quote}}` last, and a
// construct that eats everything after itself eats nothing when there is nothing after it.
// Here the token sits ABOVE the caller's prose, so a swallower surviving the sanitiser has
// the caller's own words in its mouth — the message would ship with the prose invisible in
// a recipient's client, and nothing in the stored body would look wrong.
//
// This is the property the quote design rests on: the sanitiser's ALLOWLIST, not a
// blocklist. None of these six tags is in QUOTE_ALLOWED_TAGS (src/inline-images.ts), and
// these cases exist so that stays true — a future widening that admits one of them turns
// red here rather than in someone's inbox.
//
// The construct comes out of the FETCHED ORIGINAL, never the caller's body. The caller's
// text is checked by assertBodyInputs, which rejects several of these outright; the fetched
// original is deliberately not put through that gate, so the sanitiser is the only thing
// standing between it and the recipient.

describe('draft_email — a swallowing construct out of a fetched original cannot eat the caller\'s prose', () => {
  // Both parts are supplied, and the token leads each of them, so the stored draft carries a
  // text part to assert on as well as an html one. `compose` refuses a token placed in one
  // supplied part and not the other, and it derives no text part when only html is given.
  const storedWithQuoteAbovePros = async (originalHtml: string) => {
    const original = makeOriginal({
      bodyValues: { t: { value: 'original text' }, h: { value: originalHtml } },
    });
    const { client, calls } = plainClient(original);
    await compose(
      {
        mode: 'reply',
        originalEmailId: 'o1',
        htmlBody: '{{quote}}<p>PROSE-KEPT</p>',
        textBody: '{{quote}}\nPROSE-KEPT',
      },
      client,
    );
    return { html: calls.draft.htmlBody as string, text: calls.draft.textBody as string };
  };

  // Each is left UNCLOSED where the construct has a closing form, because that is the shape
  // that swallows: a well-formed pair only eats its own contents.
  const SWALLOWERS: [name: string, originalHtml: string, absent: RegExp][] = [
    ['a CDATA section', '<p>quoted</p><![CDATA[', /CDATA/i],
    ['an unclosed <style>', '<p>quoted</p><style>body{}', /<\/?style/i],
    ['an unclosed comment', '<p>quoted</p><!-- still going', /<!--/],
    ['a <script>', '<p>quoted</p><script>steal()', /<\/?script|steal/i],
    ['a <textarea>', '<p>quoted</p><textarea>', /<\/?textarea/i],
    ['an <xmp>', '<p>quoted</p><xmp>', /<\/?xmp/i],
  ];

  for (const [name, originalHtml, absent] of SWALLOWERS) {
    it(`drops ${name} and keeps the prose below the quote`, async () => {
      const { html, text } = await storedWithQuoteAbovePros(originalHtml);
      // The original's body really did reach the stored draft. Without this the case passes
      // when the quote never lands at all — the construct is absent and the prose is intact
      // because nothing was quoted, which is the vacuous version of this test.
      assert.match(html, /quoted/, `the quote block never reached the stored body: ${html}`);
      // Both halves, because either alone passes for the wrong reason: a construct that
      // vanishes while taking the prose with it satisfies the first, and prose that survives
      // beside a surviving swallower satisfies the second.
      assert.doesNotMatch(html, absent, `swallowing construct survived: ${html}`);
      assert.match(html, /PROSE-KEPT/, `the caller's prose was lost: ${html}`);
      assert.match(text, /PROSE-KEPT/, `the caller's prose was lost from the text part: ${text}`);

      // THE DERIVED TEXT PART, which is where a surviving swallower would do its damage: the
      // html→text conversion is the step that would read one and eat everything after it.
      // The supplied part above cannot answer this — it never passes through the converter.
      //
      // Through `normalizeBodies`, the seam createDraft uses (via shapeBodies in
      // jmap-draft-parts.ts), so the conversion mode is production's: `htmlToText` takes a mode
      // argument, and calling it directly would let the test pick behaviour the shipping path
      // does not use. Html alone, because given both parts normalizeBodies converts nothing.
      const derived = normalizeBodies({ htmlBody: html });
      assert.match(
        derived.textBody ?? '',
        /PROSE-KEPT/,
        `the derived text part lost the caller's prose: ${JSON.stringify(derived)}`,
      );
    });
  }
});

describe('draft_email — hostile fields out of a forwarded message, over the stored body', () => {
  it('stores every header field escaped in the html block (subject + display names)', async () => {
    const original = makeOriginal({
      subject: '<img src=x onerror=alert(1)>',
      from: [{ name: '"><script>alert(2)</script>', email: 'evil@example.com' }],
    });
    const { client, calls } = plainClient(original);
    await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], htmlBody: '<p>n</p>{{forward}}' },
      client,
    );
    assert.doesNotMatch(calls.draft.htmlBody, /<img src=x onerror/);
    assert.doesNotMatch(calls.draft.htmlBody, /<script>/);
    assert.match(calls.draft.htmlBody, /&lt;img src=x onerror=alert\(1\)&gt;/);
  });

  it('stores text header fields with line-splitting whitespace collapsed — incl. U+2028/U+2029/U+0085', async () => {
    // Invisible characters are built from char codes so no raw control char lives in this
    // source file. NEL is NOT in ECMAScript's \s, so the assertion checks ACTUAL collapse.
    const nel = String.fromCharCode(0x85);
    const ls = String.fromCharCode(0x2028);
    const ps = String.fromCharCode(0x2029);
    const original = makeOriginal({
      from: [{ name: 'Fake' + nel + 'To: victim@example.com' + ls + 'X:' + ps + 'Y', email: 'evil@example.com' }],
      subject: 'line1\r\nline2',
    });
    const { client, calls } = plainClient(original);
    await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], textBody: 'n\n{{forward}}' },
      client,
    );
    const lines = (calls.draft.textBody as string).split('\n');
    const fromLine = lines.find((l) => l.startsWith('From: '))!;
    assert.equal(fromLine.includes(nel), false);
    assert.equal(fromLine.includes(ls), false);
    assert.equal(fromLine.includes(ps), false);
    assert.match(fromLine, /^From: Fake To: victim@example\.com X: Y <evil@example\.com>$/);
    assert.equal(lines.find((l) => l.startsWith('Subject: ')), 'Subject: line1 line2');
  });

  it('stores the reproduced original html sanitised (script stripped, http img kept, cid img dropped)', async () => {
    const original = makeOriginal({
      bodyValues: {
        t: { value: 'x' },
        h: { value: '<p onclick="x()">hi</p><script>evil()</script><img src="https://x.com/a.png"><img src="cid:img1">' },
      },
    });
    const { client, calls } = plainClient(original);
    await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], htmlBody: '<p>note</p>{{forward}}' },
      client,
    );
    assert.doesNotMatch(calls.draft.htmlBody, /<script|onclick/);
    assert.match(calls.draft.htmlBody, /<img src="https:\/\/x\.com\/a\.png" \/>/);
    assert.doesNotMatch(calls.draft.htmlBody, /cid:img1/);
  });

  it('stores a forwarded REPLY with the nested cite attribute stripped and its content kept', async () => {
    // The forwarded original is itself a reply, so its html carries a quote blockquote of its
    // own. The sanitiser drops the attribute that marks it as quoted history while keeping
    // what it said — the forwarded block this call writes is the only cited region.
    const original = makeOriginal({
      bodyValues: { t: { value: 'x' }, h: { value: '<p>top</p><blockquote type="cite">quoted</blockquote>' } },
    });
    const { client, calls } = plainClient(original);
    await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], htmlBody: '<p>n</p>{{forward}}' },
      client,
    );
    assert.match(calls.draft.htmlBody, /<blockquote>quoted<\/blockquote>/);
    assert.doesNotMatch(calls.draft.htmlBody, /<blockquote type="cite"/);
  });
});

// ---------------------------------------------------------------------------
// "Does this message ship html" is NON-BLANK, not merely supplied
// ---------------------------------------------------------------------------
//
// One test decides whether the quoted images are MINTED (`historyHtmlShips`, which the block
// builders take as `htmlShips`) and one decides whether the part carrying them SHIPS
// (`messageShipsHtml`, and buildBodyParts downstream). Both are `!isBlank`. These pins hold
// them together: a regression that moves one and not the other stores a quote whose images
// have gone, with nothing in the output saying so.

/** A part did not ship when it is absent or blank — buildBodyParts drops both. */
const isBlankBody = (v: unknown) => v === undefined || (typeof v === 'string' && v.trim() === '');

describe('draft_email — a blank html part ships no html, and mints nothing for one', () => {
  it('treats a blank html part beside a token-bearing text part as absent, in either spelling', async () => {
    for (const htmlBody of ['', '   ']) {
      const { client, calls } = plainClient(withInlineImage());
      const r = await compose(
        { mode: 'reply', originalEmailId: 'o1', htmlBody, textBody: 'r\n{{quote}}' }, client,
      );
      assert.ok(isBlankBody(calls.draft.htmlBody), JSON.stringify(htmlBody));
      assert.match(calls.draft.textBody, /^r\n/);
      assert.equal('attachments' in calls.draft, false);
      assert.deepEqual(r.notes, [
        '1 image(s) from the quoted message were dropped and are not part of this draft.',
      ]);
    }
  });

  it('treats a blank html part as absent on a forward too', async () => {
    const { client, calls } = plainClient(withInlineImage());
    await compose(
      {
        mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'],
        htmlBody: '   ', textBody: 'note\n{{forward}}',
      },
      client,
    );
    assert.ok(isBlankBody(calls.draft.htmlBody), String(calls.draft.htmlBody));
    assert.match(calls.draft.textBody, /^note\n/);
  });

  it('treats a blank text part beside a token-bearing html part as absent', async () => {
    const { client, calls } = plainClient(withInlineImage());
    await compose(
      { mode: 'reply', originalEmailId: 'o1', textBody: '  ', htmlBody: '<p>r</p>{{quote}}' }, client,
    );
    assert.ok((calls.draft.htmlBody as string).startsWith('<p>r</p>'), calls.draft.htmlBody);
  });

  it('ships no html part, and no minted image, for a reply that supplies only a text part', async () => {
    // The reachable spelling of "this message ships no html": the part is absent, not blank.
    const { client, calls } = plainClient(withInlineImage());
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', textBody: 'r\n{{quote}}' }, client,
    );
    assert.ok(isBlankBody(calls.draft.htmlBody), String(calls.draft.htmlBody));
    assert.equal('attachments' in calls.draft, false);
    // And the images went with it — reported, not silently absent.
    assert.deepEqual(r.notes, [
      '1 image(s) from the quoted message were dropped and are not part of this draft.',
    ]);
  });

  it('ships html — and mints — for a body that is blank-looking MARKUP but not blank text', async () => {
    // The test is `isBlank` (what buildBodyParts drops), not "has visible content". A
    // `<div> </div>` renders as nothing but is a real html part, so it ships, and the quote
    // it carries is the html one.
    const { client, calls } = plainClient(withInlineImage());
    await compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: '<div> </div>{{quote}}' }, client,
    );
    assert.ok((calls.draft.htmlBody as string).startsWith('<div> </div>'), calls.draft.htmlBody);
    const minted = calls.draft.attachments.filter((p: any) => MINTED_CID.test(p.cid));
    assert.equal(minted.length, 1);
    assert.ok((calls.draft.htmlBody as string).includes(`src="cid:${minted[0].cid}"`), calls.draft.htmlBody);
  });

  it('mints nothing for a forward whose note is text only', async () => {
    const { client, calls } = plainClient(withInlineImage());
    await compose(
      {
        mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'],
        textBody: 'note\n{{forward}}',
      },
      client,
    );
    assert.ok(isBlankBody(calls.draft.htmlBody), String(calls.draft.htmlBody));
    // The forward still carries the original's image as an ordinary attachment — it is a file
    // the caller is forwarding — but nothing was minted for a block that ships no html.
    assert.deepEqual(
      (calls.draft.attachments ?? []).filter((p: any) => MINTED_CID.test(p.cid ?? '')),
      [],
    );
  });
});

// ---------------------------------------------------------------------------
// {{signature}} on the branches that carry no history
// ---------------------------------------------------------------------------

describe('draft_email — {{signature}} does not depend on the history landing', () => {
  it('signs a reply that placed no {{quote}} at all', async () => {
    const { client, calls } = spyClient();
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', textBody: 'r\n{{signature}}' }, client,
    );
    assert.equal(calls.draft.textBody, 'r\nKind regards,\nTest User');
    assert.deepEqual(r.notes, [NOTE_REPLY_UNQUOTED]);
  });

  it('signs a reply whose {{quote}} found nothing quotable', async () => {
    // The quote token is removed and reported; the sign-off is a separate expansion and lands.
    const barren = makeOriginal({ textBody: [], htmlBody: [], bodyValues: {} });
    const { client, calls } = spyClient(barren);
    await compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>r</p>{{quote}}{{signature}}' }, client,
    );
    assert.doesNotMatch(calls.draft.htmlBody, /wrote:/);
    assert.match(calls.draft.htmlBody, /Kind regards,/);
  });

  it("signs the caller's own note on an asAttachment forward", async () => {
    const { client, calls } = spyClient();
    await compose(
      {
        mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'],
        asAttachment: true, textBody: 'FYI\n{{signature}}',
      },
      client,
    );
    assert.equal(calls.draft.textBody, 'FYI\nKind regards,\nTest User');
  });

  it('refuses, naming the cause, when the html signature displays an embedded image', async () => {
    const logoIdentity = { ...SIGNED_IDENTITY, htmlSignature: '<div>Regards</div><img src="cid:logo">' };
    const { client, calls } = spyClient(makeOriginal(), { getIdentities: async () => [logoIdentity] });
    const message = await messageFrom(() => compose(
      {
        mode: 'new', to: ['sam@example.com'], htmlBody: '<p>hi</p>{{signature}}',
        attachments: [{ path: 'a.pdf' }],
      },
      client,
      '/tmp/attach',
    ));
    assert.equal(
      message,
      "MCP error -32602: The sending identity's signature displays an embedded image \"logo\", " +
      "and nothing in this call supplies it: the identity holds the signature's html but not " +
      'the image. Write the sign-off into htmlBody yourself in place of {{signature}}, or remove ' +
      "the embedded image from the identity's signature in Fastmail's settings.",
    );
    assert.equal(calls.upload, undefined);
    assert.equal(calls.draft, undefined);
  });

  it('places that signature when an attachments item supplies its cid', async () => {
    const logoIdentity = { ...SIGNED_IDENTITY, htmlSignature: '<div>Regards</div><img src="cid:logo">' };
    const { client, calls } = spyClient(makeOriginal(), {
      getIdentities: async () => [logoIdentity],
      uploadAttachments: async (specs) => {
        calls.upload = { specs };
        return [{ blobId: 'b-logo', type: 'image/png', name: 'logo.png', cid: 'logo' }];
      },
    });
    await compose(
      {
        mode: 'new', to: ['sam@example.com'], htmlBody: '<p>hi</p>{{signature}}',
        attachments: [{ path: 'logo.png', cid: 'logo' }, { path: 'a.pdf' }],
      },
      client,
      '/tmp/attach',
    );
    assert.match(calls.draft.htmlBody, /<img src="cid:logo">/);
  });

  it('still signs a text-only message from that identity, which ships no image', async () => {
    const logoIdentity = { ...SIGNED_IDENTITY, htmlSignature: '<div>Regards</div><img src="cid:logo">' };
    const { client, calls } = spyClient(makeOriginal(), { getIdentities: async () => [logoIdentity] });
    await compose({ mode: 'new', to: ['sam@example.com'], textBody: 'hi\n{{signature}}' }, client);
    assert.equal(calls.draft.textBody, 'hi\nKind regards,\nTest User');
  });

  it('offers the forward remedy only where it applies', async () => {
    // An unsigned identity turns a body of nothing but {{signature}} empty.
    const unsigned = { getIdentities: async () => [UNSIGNED_IDENTITY] };
    const onNew = await messageFrom(() => compose(
      { mode: 'new', to: ['sam@example.com'], textBody: '{{signature}}' },
      spyClient(makeOriginal(), unsigned).client,
    ));
    const onReply = await messageFrom(() => compose(
      { mode: 'reply', originalEmailId: 'o1', textBody: '{{signature}}' },
      spyClient(makeOriginal(), unsigned).client,
    ));
    const onAttachmentForward = await messageFrom(() => compose(
      {
        mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'],
        asAttachment: true, textBody: '{{signature}}',
      },
      spyClient(makeOriginal(), unsigned).client,
    ));
    const onForward = await messageFrom(() => compose(
      {
        mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'],
        // The forward block always has a header, so only markup that hides it leaves the
        // part empty.
        htmlBody: '<!-- {{forward}} -->{{signature}}',
      },
      spyClient(makeOriginal(), unsigned).client,
    ));
    for (const message of [onNew, onReply, onAttachmentForward]) {
      assert.match(message, /empty after expansion/);
      assert.match(message, /the result says so\.$/);
      assert.doesNotMatch(message, /asAttachment|\{\{forward\}\}/);
    }
    assert.match(onForward, /drop \{\{forward\}\} and pass asAttachment:true/);
  });

  it('resolves the identity BEFORE any attachment is uploaded', async () => {
    // The sign-off has to be in the body the upload plan is read against, so the order is
    // load-bearing rather than incidental.
    const order: string[] = [];
    const { client } = spyClient(makeOriginal(), {
      getIdentities: async () => { order.push('identities'); return [SIGNED_IDENTITY]; },
      uploadAttachments: async () => { order.push('upload'); return []; },
    });
    await compose(
      { mode: 'new', to: ['sam@example.com'], textBody: 'hi\n{{signature}}', attachments: [{ path: 'a.pdf' }] },
      client,
      '/tmp/attach',
    );
    assert.deepEqual(order, ['identities', 'upload']);
  });
});

// ---------------------------------------------------------------------------
// A reply or forward prefix typed into a mode:'new' subject (#188)
// ---------------------------------------------------------------------------

describe("draft_email — a reply or forward prefix typed into a mode:'new' subject", () => {
  const REPLY_NOTE = noteComposeSubjectPrefix('reply');
  const FORWARD_NOTE = noteComposeSubjectPrefix('forward');
  const notesOf = (r: any): string[] => r.notes ?? [];
  // A signed identity puts its own note on every one of these results, so silence about
  // the PREFIX is asserted against the two sentences rather than against an empty list.
  const assertNoPrefixNote = (r: any) => {
    const found = notesOf(r).filter((n) => n === REPLY_NOTE || n === FORWARD_NOTE);
    assert.deepEqual(found, [], `notes were ${JSON.stringify(r.notes)}`);
  };

  it('warns on a reply prefix, and stores the subject exactly as written', async () => {
    const { client, calls } = spyClient();

    const r = await compose(
      { mode: 'new', to: ['sam@example.com'], subject: 'RE[2]: pricing', textBody: 'hi' },
      client,
    );

    assert.ok(notesOf(r).includes(REPLY_NOTE), `notes were ${JSON.stringify(r.notes)}`);
    // A note, never a refusal: the draft is saved and the caller's subject is untouched.
    assert.equal(calls.draft.subject, 'RE[2]: pricing');
    assert.equal(r.emailId, 'draft-9');
  });

  it('names the forward mode, not the reply mode, when the prefix is a forward one', async () => {
    const { client } = spyClient();

    const r = await compose(
      { mode: 'new', to: ['sam@example.com'], subject: 'Fwd: pricing', textBody: 'hi' },
      client,
    );

    assert.ok(notesOf(r).includes(FORWARD_NOTE), `notes were ${JSON.stringify(r.notes)}`);
    assert.equal(notesOf(r).includes(REPLY_NOTE), false);
  });

  it('says nothing about a subject that only looks like a prefix', async () => {
    const { client } = spyClient();

    const r = await compose(
      { mode: 'new', to: ['sam@example.com'], subject: 'Rex: pricing', textBody: 'hi' },
      client,
    );

    assertNoPrefixNote(r);
  });

  it('says nothing when no subject was passed at all', async () => {
    const { client } = spyClient();

    const r = await compose({ mode: 'new', to: ['sam@example.com'], textBody: 'hi' }, client);

    assertNoPrefixNote(r);
  });

  it('says nothing for a blank subject, which is no subject at all', async () => {
    // coerceSubjectOverride has already turned a whitespace-only subject into "omitted",
    // so the matcher never sees it — this pins that the two agree on what blank means.
    const { client } = spyClient();

    const r = await compose(
      { mode: 'new', to: ['sam@example.com'], subject: '   ', textBody: 'hi' },
      client,
    );

    assertNoPrefixNote(r);
  });

  it('says nothing when the caller passed inReplyTo, because that draft does thread', async () => {
    const { client, calls } = spyClient();

    const r = await compose(
      {
        mode: 'new', to: ['sam@example.com'], subject: 'Re: pricing', textBody: 'hi',
        inReplyTo: ['<a@x.example>'],
      },
      client,
    );

    assert.deepEqual(calls.draft.inReplyTo, ['<a@x.example>']);
    assertNoPrefixNote(r);
  });

  it('says nothing when the caller passed references alone', async () => {
    const { client } = spyClient();

    const r = await compose(
      {
        mode: 'new', to: ['sam@example.com'], subject: 'Fwd: pricing', textBody: 'hi',
        references: ['<root@x.example>'],
      },
      client,
    );

    assertNoPrefixNote(r);
  });

  it('warns when the threading headers passed are empty, since an empty list writes none', async () => {
    // The premise the note states — this will not thread — is about what gets WRITTEN, and
    // an empty inReplyTo writes no header at all. So the silence is keyed on a header the
    // draft really carries, not on the parameter having been mentioned.
    const { client, calls } = spyClient();

    const r = await compose(
      {
        mode: 'new', to: ['sam@example.com'], subject: 'Re: pricing', textBody: 'hi',
        inReplyTo: [], references: [],
      },
      client,
    );

    assert.deepEqual(calls.draft.inReplyTo, []);
    assert.ok(notesOf(r).includes(REPLY_NOTE), `notes were ${JSON.stringify(r.notes)}`);
  });

  it("says nothing on mode:'reply', whose subject is a Re: by construction", async () => {
    const { client, calls } = spyClient();

    const r = await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'hi {{quote}}' }, client);

    assert.equal(calls.draft.subject, 'Re: Project update');
    assert.equal(notesOf(r).includes(REPLY_NOTE), false);
  });

  it("says nothing on mode:'forward', nor when a reply carries an explicit Re: override", async () => {
    const { client } = spyClient();

    const fwd = await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], textBody: 'fyi {{forward}}' },
      client,
    );
    assert.equal(notesOf(fwd).includes(FORWARD_NOTE), false);

    const rep = await compose(
      { mode: 'reply', originalEmailId: 'o1', subject: 'Re: pricing', textBody: 'hi {{quote}}' },
      client,
    );
    assert.equal(notesOf(rep).includes(REPLY_NOTE), false);
  });
});

describe('draft_email boolean flags', () => {
  it('names the parameter when a boolean flag cannot be read', async () => {
    await assert.rejects(() => composeDraftEmail({ mode: 'forward', asAttachment: 'yes' }, {} as any, undefined, false), /asAttachment must be true or false/);
    await assert.rejects(() => composeDraftEmail({ mode: 'forward', includeOriginalAttachments: 'yes' }, {} as any, undefined, false), /includeOriginalAttachments must be true or false/);
  });
});

describe('draft_email — what a refusal tells the caller to do', () => {
  it('says what it got in place of a mode: nothing, or the value as sent', async () => {
    const { client } = spyClient();
    assert.match(await messageFrom(() => compose({ textBody: 'hi' }, client)), /\(got nothing\)\. /);
    assert.match(
      await messageFrom(() => compose({ mode: 'Reply', textBody: 'hi' }, client)), /\(got "Reply"\)\. /,
    );
  });

  it('names both remedies when a forward places neither {{forward}} nor asAttachment', async () => {
    const { client } = spyClient();
    const message = await messageFrom(() => compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], htmlBody: '<p>FYI</p>' }, client,
    ));
    assert.match(message, /or pass asAttachment:true to send the original whole as a \.eml\./);
    assert.match(message, /The minimal spelling is htmlBody: "\{\{forward\}\}"\.$/);
  });

  it('ends a non-string subject refusal on what omitting it does in this mode', async () => {
    const { client } = plainClient();
    const subjectRefusal = (args: any) => messageFrom(() => compose({ ...args, subject: 42 }, client));
    assert.match(
      await subjectRefusal({ mode: 'new', textBody: 'x' }),
      /received number\. Omit it for a subject-less draft\.$/,
    );
    assert.match(
      await subjectRefusal({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }),
      /received number\. Omit it to inherit "Re: <original subject>"\.$/,
    );
    assert.match(
      await subjectRefusal({ mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], textBody: 'x\n{{forward}}' }),
      /received number\. Omit it to inherit "Fwd: <original subject>"\.$/,
    );
  });

  it('joins two causes when a part was nothing but tokens and both came up empty', async () => {
    const { client, calls } = plainClient(makeOriginal({ textBody: undefined, htmlBody: undefined, bodyValues: {} }));
    const message = await messageFrom(() => compose(
      { mode: 'reply', originalEmailId: 'o1', textBody: '{{signature}}{{quote}}' }, client,
    ));
    assert.ok(
      message.includes(`, and ${CAUSE_SENTENCE['no-signature']}; ${CAUSE_SENTENCE['nothing-quotable']}. `),
      message,
    );
    assert.equal(calls.draft, undefined);
  });

  it('still names a cause when the token expanded but its block displays nothing', async () => {
    // Non-blank markup that displays nothing: the token expands, so no site carries a cause.
    const invisible = { ...UNSIGNED_IDENTITY, mayDelete: false, htmlSignature: '<div><br></div>' };
    const { client, calls } = plainClient(makeOriginal(), { getIdentities: async () => [invisible] });
    const message = await messageFrom(() => compose(
      { mode: 'new', to: ['sam@example.com'], htmlBody: '{{signature}}' }, client,
    ));
    assert.match(message, /it was nothing but tokens, and the block had no content for this part\. Write prose/);
    assert.equal(calls.draft, undefined);
  });

  it('refuses a draft whose body references an image the upload did not return', async () => {
    // The upload hands back the part without the Content-ID the body displays.
    const { client, calls } = plainClient(makeOriginal(), {}, [
      { blobId: 'blob-logo', type: 'image/png', name: 'logo.png', disposition: 'attachment' },
    ]);
    const message = await messageFrom(() => compose(
      {
        mode: 'new', to: ['a@b.example'], htmlBody: '<p>See:</p><img src="cid:logo">',
        attachments: [{ path: 'logo.png', cid: 'logo' }],
      },
      client, '/attach/root',
    ));
    assert.match(message, /references embedded image "logo"/);
    assert.equal(calls.draft, undefined);
  });

  it('does not blame the signature for its image when no {{signature}} was placed', async () => {
    // The <img> sits inside an attribute, where the pre-expansion plan does not see it; the
    // quote's own double quote closes the attribute, so after expansion it is a real image.
    const signed = { ...SIGNED_IDENTITY, htmlSignature: '<div>Regards <img src="cid:sig"></div>' };
    const { client, calls } = spyClient(makeOriginal(), { getIdentities: async () => [signed] });
    const message = await messageFrom(() => compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: `<p title="{{quote}} <img src='cid:sig'>">hi</p>` },
      client,
    ));
    assert.match(message, /references embedded image "sig", but no part of the assembled message supplies it/);
    assert.doesNotMatch(message, /signature/);
    assert.equal(calls.draft, undefined);
  });
});

describe('draft_email — fields a reply or forward reads off an incomplete original', () => {
  it('threads a reply to an original with no References and no subject', async () => {
    const { client, calls } = plainClient(makeOriginal({ references: null, subject: null }));
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, client);
    assert.deepEqual(calls.draft.references, ['orig-msg@example.com']);
    assert.match(calls.draft.subject, /^Re:\s*$/);
  });

  it('refuses with its own message when the original could not be fetched at all', async () => {
    const { client, calls } = plainClient(undefined, { getEmailById: async () => undefined });
    await assert.rejects(
      () => compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, client),
      /Original email does not have a Message-ID; cannot thread reply/,
    );
    await assert.rejects(
      () => compose({ mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], asAttachment: true }, client),
      /Original email has no blobId; cannot attach it as \.eml/,
    );
    assert.equal(calls.draft, undefined);
  });

  it("carries two bcc addresses that only upper-case to the same string as two", async () => {
    // "ß" upper-cases to "SS", so an upper-cased dedupe key would merge these.
    const { client, calls } = plainClient(selfBccOriginal({
      bcc: [{ email: 'ss@example.com' }, { email: 'ß@example.com' }],
    }));
    await compose({ mode: 'reply', originalEmailId: 'o1', textBody: 'x' }, client);
    assert.deepEqual(calls.draft.bcc, ['ss@example.com', 'ß@example.com']);
  });
});

describe('draft_email — what a {{forward}} carries, part by part', () => {
  const FORWARD = { mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], htmlBody: '<p>FYI</p>{{forward}}' };

  it('skips an original part with no blobId', async () => {
    const { client, calls } = plainClient(makeOriginal({
      attachments: [{ partId: '5', type: 'application/pdf', name: 'a.pdf', disposition: 'attachment' }],
    }));
    await compose(FORWARD, client);
    assert.equal('attachments' in calls.draft, false);
  });

  it('writes no name or disposition the original part did not have', async () => {
    const { client, calls } = plainClient(makeOriginal({
      attachments: [{ partId: '5', blobId: 'blob-doc', type: 'application/pdf' }],
    }));
    await compose(FORWARD, client);
    assert.deepEqual(calls.draft.attachments, [{ blobId: 'blob-doc', type: 'application/pdf' }]);
  });

  it('carries a disposition other than inline as it was', async () => {
    const { client, calls } = plainClient(makeOriginal({
      attachments: [{ partId: '5', blobId: 'blob-doc', type: 'application/pdf', disposition: 'x-unknown' }],
    }));
    await compose(FORWARD, client);
    assert.equal(calls.draft.attachments[0].disposition, 'x-unknown');
  });

  it('says nothing about an unreferenced attachment that merely carries a Content-ID', async () => {
    const { client } = plainClient(makeOriginal({
      attachments: [{
        partId: '5', blobId: 'blob-doc', type: 'application/pdf', name: 'a.pdf',
        disposition: 'attachment', cid: 'file-1',
      }],
    }));
    const r = await compose(FORWARD, client);
    assert.equal(r.notes, undefined);
  });

  it('does not call the images a text-form forward carries dropped', async () => {
    const { client } = spyClient(withInlineImage());
    const r = await compose(
      { mode: 'forward', originalEmailId: 'o1', to: ['sam@example.com'], textBody: 'FYI\n{{forward}}' },
      client,
    );
    assert.equal(r.notes!.includes(noteDroppedQuoteImages(1)), false, JSON.stringify(r.notes));
  });

  it('counts every attachment left behind by includeOriginalAttachments:false', async () => {
    const { client } = plainClient(makeOriginal({
      attachments: [
        { partId: '5', blobId: 'blob-a', type: 'application/pdf', name: 'a.pdf', disposition: 'attachment' },
        { partId: '6', blobId: 'blob-b', type: 'application/pdf', name: 'b.pdf', disposition: 'attachment' },
      ],
    }));
    const r = await compose({ ...FORWARD, includeOriginalAttachments: false }, client);
    assert.deepEqual(r.notes, [noteAttachmentsExcluded(2, 0, false)]);
  });
});

describe('draft_email — the result and notes, at their edges', () => {
  it('reports no to and no subject on a new draft that has neither', async () => {
    const { client, calls } = plainClient();
    const r = await compose({ mode: 'new', to: [], textBody: 'hi' }, client);
    assert.equal('to' in r, false);
    assert.equal('subject' in r, false);
    assert.equal('to' in calls.draft, false);
  });

  it('signs a body whose only other part is blank, and does not call it unsigned', async () => {
    const { client, calls } = spyClient();
    const r = await compose(
      { mode: 'new', to: ['sam@example.com'], textBody: '', htmlBody: '<p>hi</p>{{signature}}' }, client,
    );
    assert.match(calls.draft.htmlBody, /Kind regards,/);
    assert.ok((r.notes ?? []).every((n) => !/has a signature; this body has no/.test(n)), JSON.stringify(r.notes));
  });

  it('names no address when the identity with the signature has none', async () => {
    const addressless = { ...SIGNED_IDENTITY, email: '' };
    const { client } = spyClient(makeOriginal(), { getIdentities: async () => [addressless] });
    const r = await compose({ mode: 'new', textBody: 'hi' }, client);
    assert.ok(r.notes!.some((n) => n.startsWith('Identity has a signature; ')), JSON.stringify(r.notes));
  });

  it('names no part when a dropped quoted image has no filename', async () => {
    const { name: _unnamed, ...nameless } = inlinePng;
    const { client } = plainClient(withInlineImage({ attachments: [nameless] }));
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', htmlBody: '<p>hi</p><!-- {{quote}} -->' }, client,
    );
    assert.ok(
      r.notes!.some((n) => n.startsWith('1 image(s) the quoted original displayed were dropped: ')),
      JSON.stringify(r.notes),
    );
  });

  it('reports two empty tokens in one part as two notes and two receipt rows', async () => {
    const { client } = plainClient(makeOriginal({ textBody: undefined, htmlBody: undefined, bodyValues: {} }));
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', textBody: 'Hi {{signature}} {{quote}}' }, client,
    );
    assert.deepEqual(r.tokens!.parts[0].removed, [
      { token: 'signature', count: 1, cause: 'no-signature' },
      { token: 'quote', count: 1, cause: 'nothing-quotable' },
    ]);
    assert.deepEqual(r.notes!.filter((n) => / was removed: /.test(n)), [
      noteTokenEmpty('signature', 'textBody', 'no-signature'),
      noteTokenEmpty('quote', 'textBody', 'nothing-quotable'),
    ]);
  });
});

// ---------------------------------------------------------------------------
// The join around each inserted block (#214)
// ---------------------------------------------------------------------------

describe('draft_email — the join around each inserted block', () => {
  const SIGN_OFF = {
    id: 'id-1', name: 'A. Sender', email: 'me@example.com', mayDelete: false,
    textSignature: 'Kind regards,\nA. Sender\n555 0100',
    htmlSignature: '<div>Kind regards,</div><div>A. Sender</div><div>555 0100</div>',
  };
  const withIdentity = (identity: any, original: any = makeOriginal()) =>
    spyClient(original, { getIdentities: async () => [identity] }).client;
  const SIGN_OFF_LINES = ['Kind regards,', 'A. Sender', '555 0100'];

  it('shows the caller\'s own closing line above a signature that opens with one (the #214 case)', async () => {
    const r = await compose({
      mode: 'new', to: ['sam@example.com'],
      htmlBody: '<p>Hi Sam,</p><p>Attached is the drawing set, could you file it please?</p><p>Regards</p><div>{{signature}}</div>',
    }, withIdentity(SIGN_OFF));
    assert.deepEqual(r.joins, [{
      token: 'signature', part: 'htmlBody',
      above: ['Attached is the drawing set, could you file it please?', 'Regards'],
      markupAbove: '</p><div>',
      block: SIGN_OFF_LINES,
      markupBelow: '</div>',
      below: [],
    }]);
    const rendered = formatDraftEmailResult(r).split('\n');
    assert.ok(rendered.includes(
      '{{signature}} joined in htmlBody: above "Attached is the drawing set, could you file it please?" / "Regards"; ' +
      'markup "</p><div>"; block "Kind regards," / "A. Sender" / "555 0100"; markup "</div>"; below: end of body',
    ), rendered.join('\n'));
  });

  it('reports a canonical reply in both parts: the spacer as markup in html, one blank line in text', async () => {
    const r = await compose({
      mode: 'reply', originalEmailId: 'o1',
      htmlBody: '<p>Agreed, Friday works.</p><div>{{signature}}</div><div><br></div>{{quote}}',
      textBody: 'Agreed, Friday works.\n\n{{signature}}\n\n{{quote}}',
    }, withIdentity(SIGN_OFF));
    const [htmlSig, htmlQuote, textSig, textQuote] = r.joins!;
    // The attribution line carries a date rendered in the server's zone.
    const ATTRIBUTION = /^On .+, Alex Example wrote:$/;
    assert.deepEqual(r.joins!.map((j) => `${j.part}:${j.token}`), [
      'htmlBody:signature', 'htmlBody:quote', 'textBody:signature', 'textBody:quote',
    ]);

    assert.deepEqual(htmlSig.above, ['Agreed, Friday works.']);
    assert.equal(htmlSig.markupBelow, '</div><div><br></div>');
    assert.match(htmlSig.below[0], ATTRIBUTION);
    assert.equal(htmlSig.below[1], '> original html');
    assert.equal(htmlSig.blankBelow, undefined, 'html reports markup, never blank counts');
    assert.deepEqual(htmlQuote.above, ['A. Sender', '555 0100']);
    assert.equal(htmlQuote.markupAbove, '</div><div><br></div>');

    const attribution = textQuote.block[0];
    assert.match(attribution, ATTRIBUTION);
    assert.deepEqual(textSig, {
      token: 'signature', part: 'textBody',
      above: ['Agreed, Friday works.'], blankAbove: 1,
      block: SIGN_OFF_LINES,
      blankBelow: 1, below: [attribution, '> original text'],
    });
    assert.deepEqual(textQuote, {
      token: 'quote', part: 'textBody',
      above: ['A. Sender', '555 0100'], blankAbove: 1,
      block: [attribution, '> original text'],
      blankBelow: 0, below: [],
    });
  });

  it('shows a line the signature shares with the quote as stored, the run-together the caller has to fix', async () => {
    const r = await compose(
      { mode: 'reply', originalEmailId: 'o1', textBody: 'Thanks.\n\n{{signature}}{{quote}}' },
      withIdentity(SIGN_OFF),
    );
    const [sig, quote] = r.joins!;
    const shared = sig.block[2];
    assert.match(shared, /^555 0100On .+, Alex Example wrote:$/);
    assert.deepEqual(sig.block, ['Kind regards,', 'A. Sender', shared]);
    assert.deepEqual(sig.below, ['> original text']);
    assert.deepEqual(quote.above, ['Kind regards,', 'A. Sender']);
    assert.deepEqual(quote.block, [shared, '> original text']);
  });

  it('counts the whole blank run at a text boundary, and still shows the line above it', async () => {
    const r = await compose(
      { mode: 'new', to: ['sam@example.com'], textBody: 'Hi Sam,\n\nRegards\n\n\n{{signature}}' },
      withIdentity(SIGN_OFF),
    );
    assert.deepEqual(r.joins![0].above, ['Hi Sam,', 'Regards']);
    assert.equal(r.joins![0].blankAbove, 2);
    assert.equal(r.joins![0].blankBelow, 0);

    const leadingBlank = { ...SIGN_OFF, textSignature: '\nKind regards,\nA. Sender', htmlSignature: undefined };
    const r2 = await compose(
      { mode: 'new', to: ['sam@example.com'], textBody: 'Hi Sam,\n\nRegards\n\n\n{{signature}}' },
      withIdentity(leadingBlank),
    );
    assert.equal(r2.joins![0].blankAbove, 3, 'the signature\'s own leading blank line adds to the run');
    assert.deepEqual(r2.joins![0].block, ['Kind regards,', 'A. Sender']);
  });

  it('shows a line the token shares with the caller\'s text whole, as the block\'s first line', async () => {
    const r = await compose(
      { mode: 'new', to: ['sam@example.com'], textBody: 'Hi Sam,\n\nThanks, {{signature}}' },
      withIdentity(SIGN_OFF),
    );
    assert.deepEqual(r.joins![0].above, ['Hi Sam,']);
    assert.equal(r.joins![0].blankAbove, 1);
    assert.deepEqual(r.joins![0].block, ['Thanks, Kind regards,', 'A. Sender', '555 0100']);
  });

  it('shows the enclosing tag as the markup when the token sits inside an attribute', async () => {
    const r = await compose(
      { mode: 'new', to: ['sam@example.com'], htmlBody: '<p>Hi</p><p title="{{signature}}">Hello</p>' },
      withIdentity(SIGN_OFF),
    );
    // Neutralised like every echoed value: a `"` would close the quoted rendering early.
    assert.equal(r.joins![0].markupAbove, "</p><p title='");
    assert.equal(r.joins![0].markupBelow, "'>");
  });

  it('shows the first 2 and last 2 lines of a long block, a one-line block whole, and a join per part', async () => {
    const long = { ...SIGN_OFF, textSignature: 'L1\nL2\nL3\nL4\nL5\nL6', htmlSignature: undefined };
    const r = await compose({ mode: 'new', to: ['sam@example.com'], textBody: 'Hi\n{{signature}}' }, withIdentity(long));
    assert.deepEqual(r.joins![0].block, ['L1', 'L2', 'L5', 'L6']);
    assert.equal(r.joins![0].blockOmitted, 2);
    assert.deepEqual(r.joins![0].below, []);

    const one = { ...SIGN_OFF, textSignature: 'Sam', htmlSignature: '<div>Sam</div>' };
    const r2 = await compose(
      { mode: 'new', to: ['sam@example.com'], textBody: 'Hi\n{{signature}}', htmlBody: '<p>Hi</p>{{signature}}' },
      withIdentity(one),
    );
    assert.deepEqual(r2.joins!.map((j) => [j.part, j.block, j.blockOmitted]), [
      ['htmlBody', ['Sam'], undefined], ['textBody', ['Sam'], undefined],
    ]);
  });

  for (const mode of ['reply', 'forward'] as const) {
    it(`shows the ${mode}'s history block by its edges, neutralised, in either part`, async () => {
      const hostile = 'MARKERX' + String.fromCharCode(0x202e) + '"last"' + 'x'.repeat(200);
      const original = makeOriginal({
        bodyValues: {
          t: { value: `MARKERX one\nMARKERX two\nMARKERX three\nMARKERX four\n${hostile}` },
          h: { value: `<p>MARKERX one</p><p>MARKERX two</p><p>MARKERX three</p><p>${hostile}</p>` },
        },
      });
      const token = mode === 'reply' ? '{{quote}}' : '{{forward}}';
      const r = await compose({
        mode, originalEmailId: 'o1', to: ['sam@example.com'],
        htmlBody: `<p>Hi</p><div>{{signature}}</div>${token}<p>after</p>`,
        textBody: `Hi\n{{signature}}\n${token}\nafter`,
      }, withIdentity(SIGN_OFF, original));
      const history = r.joins!.filter((j) => j.token !== 'signature');
      assert.deepEqual(history.map((j) => j.part), ['htmlBody', 'textBody']);
      for (const join of history) {
        assert.ok(join.blockOmitted! > 0, JSON.stringify(join));
        const last = join.block[join.block.length - 1];
        // The last line of the original, neutralised (no format character, quotes swapped)
        // and cut at the line limit.
        assert.ok(/MARKERX'last'x+…$/.test(last), last);
        assert.equal([...last].length, JOIN_LINE_ECHO_LIMIT + 1);
        assert.deepEqual(join.below, ['after']);
      }
      const rendered = formatDraftEmailResult(r);
      assert.ok(rendered.includes("MARKERX'last'"), rendered);
      assert.ok(!rendered.includes(String.fromCharCode(0x202e)), rendered);
    });
  }

  it('neutralises and bounds a caller line, and shows a registered secret in it as written', async () => {
    const hostile = 'A' + String.fromCharCode(0x2028) + 'B' + String.fromCharCode(0x0085) + 'C\rD'
      + String.fromCharCode(0x202e) + 'E"F' + 'x'.repeat(200);
    const r = await compose(
      { mode: 'new', to: ['sam@example.com'], textBody: `${hostile}\n{{signature}}` },
      withIdentity(SIGN_OFF),
    );
    const FORGING = new RegExp(`[${String.fromCharCode(0x2028, 0x0085, 0x0d, 0x0a, 0x202e)}"]`);
    const lines = r.joins![0].above as string[];
    assert.equal(lines.length, 2);
    for (const line of lines) {
      assert.ok(!FORGING.test(line), JSON.stringify(line));
      assert.ok([...line].length <= 121, `${[...line].length} code points`);
    }
    assert.ok(lines[1].startsWith("DE'Fxxx") && lines[1].endsWith('…'), lines[1]);

    registerSecret('zzQX-draft-body-synthetic');
    const split = await compose(
      { mode: 'new', to: ['sam@example.com'], textBody: 'Token: zzQX-draft-body-synthetic\n{{signature}}' },
      withIdentity(SIGN_OFF),
    );
    assert.deepEqual(split.joins![0].above, ['Token: zzQX-draft-body-synthetic']);
  });

  it('reports no join for a token removed for having nothing to expand to', async () => {
    const r = await compose(
      { mode: 'new', to: ['sam@example.com'], textBody: 'Hi\n{{signature}}' },
      withIdentity(UNSIGNED_IDENTITY),
    );
    assert.equal(r.joins, undefined);
  });
});

describe('sanitizeEmlFilename and isSettableMessageId, at their bounds', () => {
  it('trims before the length cap, so leading spaces do not spend it', () => {
    assert.equal(sanitizeEmlFilename(' '.repeat(10) + 'y'.repeat(80)), 'y'.repeat(80) + '.eml');
  });

  it('trims a space the length cap leaves at the end', () => {
    assert.equal(sanitizeEmlFilename('y'.repeat(79) + ' z'), 'y'.repeat(79) + '.eml');
  });

  it('accepts a Message-ID of exactly 998 characters and refuses 999', () => {
    assert.equal(isSettableMessageId('x'.repeat(998)), true);
    assert.equal(isSettableMessageId('x'.repeat(999)), false);
  });
});

// ---------------------------------------------------------------------------
// The body hash the result hands back (#214)
// ---------------------------------------------------------------------------

describe('draft_email — the bodyHash for the first edit of the saved draft', () => {
  const READ = { bodyText: true, bodyHtml: true, stripQuoted: false };

  // The re-read serves DIFFERENT bytes from the ones the call sent, so a hash over the sent
  // params would pass every other assertion here and fail this one.
  it('issues the hash of the RE-READ draft, never of the bytes the call sent', async () => {
    const stored = {
      id: 'draft-9', keywords: { $draft: true },
      textBody: [{ partId: 'text', type: 'text/plain' }],
      htmlBody: [{ partId: 'html', type: 'text/html' }],
      bodyValues: { text: { value: 'what the SERVER stored' }, html: { value: '<p>what the SERVER stored</p>' } },
    };
    const reads: string[] = [];
    const { client, calls } = plainClient(undefined, {
      readDraftBody: async (id) => { reads.push(id); return stored; },
    });
    const r = await compose({ mode: 'new', to: ['a@b.example'], htmlBody: '<p>what the caller wrote</p>' }, client);
    assert.deepEqual(reads, ['draft-9']);
    assert.equal(r.bodyHash, bodyHash(collectDraftBodyParts(stored)));
    assert.notEqual(r.bodyHash, bodyHash(collectDraftBodyParts(savedDraft('draft-9', calls.draft))));
    assert.equal(r.bodyHashWithheld, undefined);
  });

  it('issues it over expanded blocks too: the signature and the quote are in what it covers', async () => {
    const { client, calls } = spyClient();
    const r = await compose({
      mode: 'reply', originalEmailId: 'o1',
      htmlBody: '<p>Agreed.</p><div>{{signature}}</div><div><br></div>{{quote}}',
    }, client);
    assert.match(calls.draft.htmlBody, /Test User/);
    assert.match(calls.draft.htmlBody, /original html/);
    assert.equal(r.bodyHash, bodyHash(collectDraftBodyParts(savedDraft('draft-9', calls.draft))));
  });

  // The asAttachment filler is the one governing part the caller did not write; it is a fixed
  // sentence the receipt reports, so it is not withheld the way a derived part is.
  it('issues it over the asAttachment filler body', async () => {
    const { client, calls } = plainClient();
    const r = await compose({ mode: 'forward', originalEmailId: 'o1', to: ['x@y.example'], asAttachment: true }, client);
    assert.equal(calls.draft.textBody, 'Forwarded message attached.');
    assert.equal(r.tokens?.fillerBody, true);
    assert.equal(r.bodyHash, bodyHash(collectDraftBodyParts(savedDraft('draft-9', calls.draft))));
  });

  it('withholds with the read side\'s own reason when the saved draft is one get_email withholds for', async () => {
    const flagged = {
      id: 'draft-9', keywords: { $draft: true },
      textBody: [{ partId: 'text', type: 'text/plain' }],
      htmlBody: [{ partId: 'text', type: 'text/plain' }],
      bodyValues: { text: { value: 'x', isTruncated: true } },
    };
    const readSide = resolveDraftBodyHash(flagged, READ);
    assert.ok(readSide && 'bodyHashWithheld' in readSide);
    const { client } = plainClient(undefined, { readDraftBody: async () => flagged });
    const r = await compose({ mode: 'new', to: ['a@b.example'], textBody: 'x' }, client);
    assert.equal(r.bodyHash, undefined);
    assert.equal(r.bodyHashWithheld, `the saved draft was re-read to compute one, but ${readSide.bodyHashWithheld}`);
  });

  it('withholds naming get_email when the re-read fails, and the call still succeeds', async () => {
    const { client } = plainClient(undefined, {
      readDraftBody: async () => { throw new Error('network down'); },
    });
    const r = await compose({ mode: 'new', to: ['a@b.example'], textBody: 'x' }, client);
    assert.equal(r.emailId, 'draft-9');
    assert.equal(r.bodyHash, undefined);
    assert.equal(
      r.bodyHashWithheld,
      're-reading the saved draft to compute one failed (network down). Read the draft with get_email to get a bodyHash.',
    );
  });

  it('withholds when the re-read does not come back as a draft', async () => {
    const { client } = plainClient(undefined, {
      readDraftBody: async (id) => ({ ...savedDraft(id, { textBody: 'x' }), keywords: {} }),
    });
    const r = await compose({ mode: 'new', to: ['a@b.example'], textBody: 'x' }, client);
    assert.equal(r.bodyHash, undefined);
    assert.match(r.bodyHashWithheld!, /the saved draft "draft-9" did not read back as a draft/);
  });

  it('prints the hash, or the reason neutralised, in the result text', () => {
    const base = { emailId: 'draft-9', mode: 'new' as const };
    assert.match(
      formatDraftEmailResult({ ...base, bodyHash: 'bh1-abc' }),
      /Use send_draft to transmit it\. Body hash for your next edit of this draft: bh1-abc$/,
    );
    const withheld = formatDraftEmailResult({ ...base, bodyHashWithheld: 'it failed\u202e"here"' });
    assert.match(withheld, /Use send_draft to transmit it\. No body hash was issued: it failed'here'$/);
  });
});
