// Body-edit fixtures and stubs shared by the update-draft body-hash, body-stored, signature and
// token-notes jmap-client-*.test.ts files. Test-only, and in src/testing/ for the reasons given in
// mock-calls.ts.

import { mock } from 'node:test';
import { JmapClient } from '../jmap-client.js';
import { findCallArguments } from './mock-calls.js';
import { type RequestMock } from './jmap-client-request-helpers.js';
import { MAILBOXES_WITH_TRASH } from './jmap-client-draft-helpers.js';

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
export const RAW_HTML_QUOTE = '<p>my reply</p><div><br></div><div>On Sun, Jun 28, 2026, at 12:46 AM, Example Alerts wrote:</div><blockquote type="cite" style="margin:0 0 0 .8ex;border-left:1px solid #ccc;padding-left:1ex">\n  1 new planning application near 1 Example Street\n</blockquote>';
export const RAW_TEXT_QUOTE = 'my reply\n\nOn Sun, Jun 28, 2026, at 12:46 AM, Example Alerts wrote:\n> 2/2 Example St Sampleton NSW 2000: Change of Use and Fitout of a Studio\n> \n> Contact us if you have questions.';

export const REPLY_BASE = {
  id: 'draft-1', subject: 'Re: Hello',
  from: [{ email: 'me@example.com' }], to: [{ email: 'bob@example.com' }],
  cc: [], bcc: [],
  mailboxIds: { 'mb-drafts': true }, keywords: { $draft: true },
  inReplyTo: ['orig-msg@example.com'], references: ['orig-msg@example.com'],
};
// dual: text/plain + text/html, both quoted (the common shape this server creates).
export const DUAL_REPLY = { ...REPLY_BASE,
  textBody: [{ partId: 't', type: 'text/plain' }], htmlBody: [{ partId: 'h', type: 'text/html' }],
  bodyValues: { t: { value: RAW_TEXT_QUOTE }, h: { value: RAW_HTML_QUOTE } } };
// text-only: the ONE text/plain part aliases into BOTH lists (RFC 8621 §4.1.4), which is
// why the hash dedupes by part identity rather than counting list entries.
export const TEXT_ONLY_REPLY = { ...REPLY_BASE,
  textBody: [{ partId: 't', type: 'text/plain' }], htmlBody: [{ partId: 't', type: 'text/plain' }],
  bodyValues: { t: { value: RAW_TEXT_QUOTE } } };
// html-only: the ONE text/html part aliases into both lists (a foreign-client shape).
export const HTML_ONLY_REPLY = { ...REPLY_BASE,
  textBody: [{ partId: 'h', type: 'text/html' }], htmlBody: [{ partId: 'h', type: 'text/html' }],
  bodyValues: { h: { value: RAW_HTML_QUOTE } } };
export const SIGNING_IDENTITY = {
  id: 'id-1', name: 'Test User', email: 'me@example.com', mayDelete: false,
  textSignature: '-- \nTest User', htmlSignature: '<div>Test User</div>',
};

/**
 * Serve `fixture` as the draft, and serve the draft the create call ACTUALLY WROTE back as
 * the re-read of the new id.
 *
 * The re-read is what makes the returned hash a statement about stored bytes. A harness
 * that echoed the caller's arguments instead would let an implementation hashing the sent
 * bytes pass every test that uses it, so the saved email is reconstructed from the create call
 * and from nothing else. `savedOverride` replaces it, which is how the provenance test in
 * jmap-client-update-draft-body-hash.test.ts makes the two differ on purpose.
 */
export function mockBodyEdit(c: JmapClient, fixture: any, savedOverride?: any) {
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
export function createdDraft(makeReq: RequestMock) {
  const [request] = findCallArguments(
    makeReq,
    ([req]) => req.methodCalls[0][1].create,
    'creating the replacement draft',
  );
  return request.methodCalls[0][1].create.draft;
}
