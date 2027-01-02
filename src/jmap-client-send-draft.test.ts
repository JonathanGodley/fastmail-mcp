import { describe, it, beforeEach, mock } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { callArguments } from './testing/mock-calls.js';
import { type RequestMock, stubRequests } from './testing/jmap-client-request-helpers.js';
import { DRAFTS_MAILBOX, SENT_MAILBOX } from './testing/jmap-client-mailbox-helpers.js';
import { IDENTITY, makeClient, SENDABLE_DRAFT } from './testing/jmap-client-draft-helpers.js';

// ---------- sendDraft ----------

describe('sendDraft', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    mock.method(client, 'getMailboxes', async () => [DRAFTS_MAILBOX, SENT_MAILBOX]);
  });

  it('returns submission ID on success', async () => {
    const makeReq = stubRequests(client, async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [SENDABLE_DRAFT] }, 'getEmail']] };
      }
      return { methodResponses: [['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitDraft']] };
    });

    const { submissionId } = await client.sendDraft('draft-1');
    assert.equal(submissionId, 'sub-1');

    const submitCall = callArguments(makeReq, 1)[0];
    assert.equal(submitCall.methodCalls[0][0], 'EmailSubmission/set');
    assert.equal(submitCall.methodCalls[0][1].create.submission.emailId, 'draft-1');
    assert.equal(submitCall.methodCalls[0][1].create.submission.identityId, IDENTITY.id);

    const rcptTo = submitCall.methodCalls[0][1].create.submission.envelope.rcptTo;
    assert.equal(rcptTo.length, 2);
    assert.deepEqual(rcptTo[0], { email: 'bob@example.com' });
    assert.deepEqual(rcptTo[1], { email: 'cc@example.com' });
  });

  // ---- the Sent filing ----
  //
  // These three read the filing the way the SERVER would, rather than only checking which
  // keys were written, because the property under test is what the message is a member of
  // after the send — not the spelling of the request.
  //
  // applyFiling mirrors the server's two arms (Cyrus, jmap_mail.c): a whole-value
  // `mailboxIds` REPLACES membership and, when present, the `mailboxIds/<id>` keys are not
  // even read; absent it, each `mailboxIds/<id>` key is applied against current membership,
  // `true` adding and `null` removing, with every mailbox not named left alone.
  function applyFiling(before: Record<string, boolean>, update: Record<string, any>): string[] {
    const after = new Set(Object.keys(before).filter(id => before[id] === true));
    if (update.mailboxIds) {
      after.clear();
      for (const id of Object.keys(update.mailboxIds)) {
        if (update.mailboxIds[id] === true) after.add(id);
      }
    } else {
      for (const key of Object.keys(update)) {
        if (!key.startsWith('mailboxIds/')) continue;
        const id = key.slice('mailboxIds/'.length);
        if (update[key] === true) after.add(id);
        else if (update[key] === null) after.delete(id);
      }
    }
    return [...after].sort();
  }

  function filingUpdate(makeReq: RequestMock): Record<string, any> {
    return callArguments(makeReq, 1)[0].methodCalls[0][1].onSuccessUpdateEmail['#submission'];
  }

  function stubSend(draft: any): RequestMock {
    return stubRequests(client, async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [draft] }, 'getEmail']] };
      }
      return { methodResponses: [['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitDraft']] };
    });
  }

  it('files into Sent by patching membership, never by replacing it', async () => {
    const makeReq = stubSend(SENDABLE_DRAFT);
    await client.sendDraft('draft-1');

    const update = filingUpdate(makeReq);
    assert.equal(update['mailboxIds/mb-drafts'], null, 'Drafts membership is removed by name');
    assert.equal(update['mailboxIds/mb-sent'], true, 'Sent membership is added by name');
    // A whole-value key alongside the patch keys is worse than useless: the server reads it
    // and ignores the patch keys entirely, so the replacement would come back unannounced.
    assert.ok(
      !Object.prototype.hasOwnProperty.call(update, 'mailboxIds'),
      'no whole-value mailboxIds key may remain',
    );
  });

  it('leaves a label the draft carried beside Drafts on the message it sends', async () => {
    const labelled = { ...SENDABLE_DRAFT, mailboxIds: { 'mb-drafts': true, 'mb-receipts': true } };
    const makeReq = stubSend(labelled);
    await client.sendDraft('draft-1');

    assert.deepEqual(
      applyFiling(labelled.mailboxIds, filingUpdate(makeReq)),
      ['mb-receipts', 'mb-sent'],
      'the label survives the send; only Drafts is traded for Sent',
    );
  });

  it('files an ordinary Drafts-only draft into Sent and nowhere else', async () => {
    const makeReq = stubSend(SENDABLE_DRAFT);
    await client.sendDraft('draft-1');

    assert.deepEqual(
      applyFiling(SENDABLE_DRAFT.mailboxIds, filingUpdate(makeReq)),
      ['mb-sent'],
      'the ordinary case is unchanged: a draft filed only in Drafts lands only in Sent',
    );
  });

  // sendDraft is the only transmit path, so the envelope must cover every recipient
  // field — including bcc, which appears in the SMTP envelope but not the headers.
  it('includes bcc recipients in the envelope rcptTo', async () => {
    const withBcc = { ...SENDABLE_DRAFT, bcc: [{ email: 'hidden@example.com' }] };
    const makeReq = stubRequests(client, async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [withBcc] }, 'getEmail']] };
      }
      return { methodResponses: [['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitDraft']] };
    });

    await client.sendDraft('draft-1');

    const rcptTo = callArguments(makeReq, 1)[0].methodCalls[0][1].create.submission.envelope.rcptTo;
    assert.deepEqual(rcptTo, [
      { email: 'bob@example.com' },
      { email: 'cc@example.com' },
      { email: 'hidden@example.com' },
    ]);
  });

  it('reports the embedded images the sent message carried', async () => {
    const withImage = {
      ...SENDABLE_DRAFT,
      attachments: [
        { partId: '3', blobId: 'blob-pic', type: 'image/png', name: 'pic.png', cid: 'pic@x', disposition: 'inline', size: 2048 },
        { partId: '4', blobId: 'blob-doc', type: 'application/pdf', name: 'doc.pdf', cid: null, disposition: 'attachment', size: 9999 },
      ],
    };
    const makeReq = stubRequests(client, async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [withImage] }, 'getEmail']] };
      }
      return { methodResponses: [['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitDraft']] };
    });

    const outcome = await client.sendDraft('draft-1');
    assert.deepEqual(outcome.notes, ['Sent with 1 image(s) shown in the body or marked inline (2 KB).']);
    // The receipt needs the part listing, so the pre-send read must ask for it.
    const getParams = callArguments(makeReq)[0].methodCalls[0][1];
    assert.ok(getParams.properties.includes('attachments'));
    for (const p of ['disposition', 'cid', 'name']) assert.ok(getParams.bodyProperties.includes(p));
  });

  it('says nothing about images on a message that carried none', async () => {
    stubRequests(client, async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [SENDABLE_DRAFT] }, 'getEmail']] };
      }
      return { methodResponses: [['EmailSubmission/set', { created: { submission: { id: 'sub-1' } } }, 'submitDraft']] };
    });
    const outcome = await client.sendDraft('draft-1');
    assert.equal(outcome.notes, undefined);
  });

  it('rejects non-draft email', async () => {
    const nonDraft = { ...SENDABLE_DRAFT, keywords: { $seen: true } };
    stubRequests(client, async () => ({
      methodResponses: [['Email/get', { list: [nonDraft] }, 'getEmail']],
    }));

    await assert.rejects(
      () => client.sendDraft('email-1'),
      (err: Error) => {
        assert.match(err.message, /non-draft/i);
        return true;
      },
    );
  });

  it('rejects draft with no recipients', async () => {
    const noRecipients = { ...SENDABLE_DRAFT, to: [], cc: [], bcc: [] };
    stubRequests(client, async () => ({
      methodResponses: [['Email/get', { list: [noRecipients] }, 'getEmail']],
    }));

    await assert.rejects(
      () => client.sendDraft('draft-1'),
      (err: Error) => {
        assert.match(err.message, /no recipients/i);
        return true;
      },
    );
  });

  // sendDraft is the transmit gate for every compose tool, so its identity check is the
  // last line of defence against submitting mail from an unverified address (e.g. a draft
  // created externally, or one whose from was edited after the sending identity was removed).
  it('rejects a draft whose from address matches no sending identity', async () => {
    const foreignFrom = { ...SENDABLE_DRAFT, from: [{ email: 'stranger@other.com' }] };
    const makeReq = stubRequests(client, async () => ({
      methodResponses: [['Email/get', { list: [foreignFrom] }, 'getEmail']],
    }));

    await assert.rejects(
      () => client.sendDraft('draft-1'),
      (err: Error) => {
        assert.match(err.message, /does not match any sending identity/i);
        return true;
      },
    );

    // The reject fires before submission: only the Email/get call was made.
    assert.equal(makeReq.mock.calls.length, 1);
  });

  // ---- resolving Sent ----
  //
  // The send's filing destination is resolved the same way its Drafts gate is: EXACT role,
  // case-insensitive, and a usable id required. The two rows below are what a substring name
  // fallback did instead — it picked a mailbox that merely READ like Sent and filed the sent
  // copy of a transmitted message there, on an account that has no sent-role folder at all.
  const NAMED_NOT_ROLED: [string, any][] = [
    ['is named "Sent" but carries no role', { id: 'mb-named-sent', name: 'Sent', role: null }],
    // 'Presentations' contains "sent" (pre-SENT-ations), so an ordinary user folder was a
    // substring match — the name need not look anything like Sent to have been chosen.
    ['merely contains "sent" in its name', { id: 'mb-preso', name: 'Presentations', role: null }],
  ];

  for (const [label, mailbox] of NAMED_NOT_ROLED) {
    it(`refuses when the only Sent candidate ${label}`, async () => {
      mock.method(client, 'getMailboxes', async () => [DRAFTS_MAILBOX, mailbox]);
      const makeReq = stubSend(SENDABLE_DRAFT);

      await assert.rejects(
        () => client.sendDraft('draft-1'),
        (err: Error) => {
          assert.match(err.message, /"sent" role/i);
          assert.match(err.message, /Nothing was sent/i);
          return true;
        },
      );
      // Refused before submission: only the Email/get went out, so no mail was transmitted
      // and nothing was filed into the wrongly-matched mailbox.
      assert.equal(makeReq.mock.calls.length, 1);
    });
  }

  // A role record with no usable id would otherwise be compared against as the string
  // "undefined" and write the patch key `mailboxIds/undefined` on a message that HAS been
  // transmitted, so it refuses ahead of the submission like the two rows above.
  it('refuses a sent-role mailbox with no usable id rather than filing to "undefined"', async () => {
    mock.method(client, 'getMailboxes', async () => [
      DRAFTS_MAILBOX,
      { name: 'Sent', role: 'sent' },
    ]);
    const makeReq = stubSend(SENDABLE_DRAFT);

    await assert.rejects(() => client.sendDraft('draft-1'), /"sent" role/i);
    assert.equal(makeReq.mock.calls.length, 1);
  });

  it('files into the sent-role mailbox whatever it is called', async () => {
    mock.method(client, 'getMailboxes', async () => [
      DRAFTS_MAILBOX,
      { id: 'mb-outbound', name: 'Archive of outbound', role: 'sent' },
    ]);
    const makeReq = stubSend(SENDABLE_DRAFT);
    await client.sendDraft('draft-1');

    assert.equal(filingUpdate(makeReq)['mailboxIds/mb-outbound'], true);
  });

  it('matches the sent role case-insensitively', async () => {
    mock.method(client, 'getMailboxes', async () => [
      DRAFTS_MAILBOX,
      { id: 'mb-sent-upper', name: 'Outbox', role: 'SENT' },
    ]);
    const makeReq = stubSend(SENDABLE_DRAFT);
    await client.sendDraft('draft-1');

    assert.equal(filingUpdate(makeReq)['mailboxIds/mb-sent-upper'], true);
  });

  it('throws when email not found', async () => {
    stubRequests(client, async () => ({
      methodResponses: [['Email/get', { list: [] }, 'getEmail']],
    }));

    await assert.rejects(
      () => client.sendDraft('missing-id'),
      (err: Error) => {
        assert.match(err.message, /not found/i);
        return true;
      },
    );
  });

  it('throws on JMAP submission error', async () => {
    stubRequests(client, async (req: any) => {
      if (req.methodCalls[0][0] === 'Email/get') {
        return { methodResponses: [['Email/get', { list: [SENDABLE_DRAFT] }, 'getEmail']] };
      }
      return { methodResponses: [['error', { type: 'forbidden', description: 'not allowed' }, 'submitDraft']] };
    });

    await assert.rejects(
      () => client.sendDraft('draft-1'),
      (err: Error) => {
        assert.match(err.message, /forbidden/);
        return true;
      },
    );
  });
});
