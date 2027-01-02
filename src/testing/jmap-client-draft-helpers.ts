// Draft fixtures and stubs shared by jmap-client-*.test.ts files, and a makeClient that stubs identities
// and mailboxes as well as the session; the one in jmap-client-mailbox-helpers.ts stubs the session alone.
// Test-only, and in src/testing/ for the reasons given in mock-calls.ts.

import { mock } from 'node:test';
import { JmapClient } from '../jmap-client.js';
import { FastmailAuth } from '../auth.js';
import { bodyHash, collectDraftBodyParts } from '../body-hash.js';
import { callArguments } from './mock-calls.js';
import { ACCOUNT_ID, type RequestMock, stubRequests } from './jmap-client-request-helpers.js';
import { DRAFTS_MAILBOX } from './jmap-client-mailbox-helpers.js';

export const IDENTITY = { id: 'id-1', name: 'Test User', email: 'me@example.com', mayDelete: false };

export function makeClient(): JmapClient {
  const auth = new FastmailAuth({ apiToken: 'fake-token' });
  const client = new JmapClient(auth);

  // Stub getSession so no network call is made
  mock.method(client, 'getSession', async () => ({
    apiUrl: 'https://api.example.com/jmap/api/',
    accountId: ACCOUNT_ID,
    capabilities: {},
  }));

  // Default stubs — tests override as needed
  mock.method(client, 'getIdentities', async () => [IDENTITY]);
  mock.method(client, 'getMailboxes', async () => [DRAFTS_MAILBOX]);

  return client;
}

export const EXISTING_DRAFT = {
  id: 'draft-1',
  subject: 'Old Subject',
  from: [{ email: 'me@example.com' }],
  to: [{ email: 'bob@example.com' }],
  cc: [],
  bcc: [],
  textBody: [{ partId: 'text', type: 'text/plain' }],
  htmlBody: null,
  bodyValues: { text: { value: 'Old body' } },
  mailboxIds: { 'mb-drafts': true },
  keywords: { $draft: true },
};

// A draft with every field populated, for exercising clearFields / empty-reject.
export const RICH_DRAFT = {
  id: 'draft-1',
  subject: 'Old Subject',
  from: [{ email: 'me@example.com' }],
  to: [{ email: 'bob@example.com' }],
  cc: [{ email: 'carol@example.com' }],
  bcc: [],
  replyTo: [{ email: 'reply@example.com' }],
  textBody: [{ partId: '1', type: 'text/plain' }],
  htmlBody: [{ partId: '2', type: 'text/html' }],
  bodyValues: { '1': { value: 'The text' }, '2': { value: '<p>The html</p>' } },
  mailboxIds: { 'mb-drafts': true },
  keywords: { $draft: true },
};

// The mailbox list updateDraft reads to find where the replaced draft should go. (The
// makeClient default deliberately has no trash role — some exclusion tests depend on that —
// so the disposal tests supply their own list.)
export const MAILBOXES_WITH_TRASH = [
  DRAFTS_MAILBOX,
  { id: 'mb-trash', name: 'Trash', role: 'trash' },
];

// Wire makeRequest for create-then-dispose: Email/get returns the fixture; the create-only
// Email/set returns a created id; the destroy-only Email/set removes the old draft.
export function mockUpdate(client: JmapClient, fixture: any, mailboxes: any[] = MAILBOXES_WITH_TRASH) {
  mock.method(client, 'getMailboxes', async () => mailboxes);
  return stubRequests(client, async (req: any) => {
    const [method, params] = req.methodCalls[0];
    if (method === 'Email/get') {
      return { methodResponses: [['Email/get', { list: [fixture] }, 'getEmail']] };
    }
    // Email/set — create-then-dispose issues a create-only call, then a destroy-only call.
    if (params.create) {
      return { methodResponses: [['Email/set', { created: { draft: { id: 'draft-2' } } }, 'createDraft']] };
    }
    return { methodResponses: [['Email/set', { destroyed: ['draft-1'] }, 'destroyOldDraft']] };
  });
}

/**
 * The `bodyHash` `get_email` would issue for a draft fixture — the value a caller reads off
 * that response and passes back to its next body edit.
 *
 * Computed through the same two functions the server uses, deliberately: this is the token's
 * only contract (the same stored body always produces the same string), and a test that
 * spelled out the hash by hand would be pinning the digest rather than the guard.
 */
export function hashOf(fixture: any): string {
  return bodyHash(collectDraftBodyParts(fixture));
}

// Pull the recreated draft object out of the create (second overall) call.
export function draftFromCall(makeReq: RequestMock) {
  return callArguments(makeReq, 1)[0].methodCalls[0][1].create.draft;
}

// In the Drafts folder, because send_draft only sends a draft that is filed there. A
// fixture without mailboxIds is an under-stubbed read, not a draft the send should accept.
export const SENDABLE_DRAFT = {
  id: 'draft-1',
  from: [{ email: 'me@example.com' }],
  to: [{ email: 'bob@example.com' }],
  cc: [{ email: 'cc@example.com' }],
  bcc: [],
  keywords: { $draft: true },
  mailboxIds: { 'mb-drafts': true },
};
