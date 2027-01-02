// Mailbox fixtures shared by most of the jmap-client-*.test.ts files, and a makeClient that stubs the
// session alone; the one in jmap-client-draft-helpers.ts also stubs identities and mailboxes.
// Test-only, and in src/testing/ for the reasons given in mock-calls.ts.

import { mock } from 'node:test';
import { JmapClient } from '../jmap-client.js';
import { FastmailAuth } from '../auth.js';
import { ACCOUNT_ID } from './jmap-client-request-helpers.js';

export const INBOX_MAILBOX = { id: 'mb-inbox', name: 'Inbox', role: 'inbox', totalEmails: 42, unreadEmails: 5 };
export const DRAFTS_MAILBOX = { id: 'mb-drafts', name: 'Drafts', role: 'drafts' };
export const TRASH_MAILBOX = { id: 'mb-trash', name: 'Trash', role: 'trash' };
export const SENT_MAILBOX = { id: 'mb-sent', name: 'Sent', role: 'sent' };
export const ARCHIVE_MAILBOX = { id: 'mb-archive', name: 'Archive', role: 'archive' };
export const JUNK_MAILBOX = { id: 'mb-junk', name: 'Spam', role: 'junk' };

// Default fixture set carries both trash and junk roles (so the default Trash/Spam
// exclusion resolves both) plus archive (a move target).
export const DEFAULT_MAILBOXES = [INBOX_MAILBOX, DRAFTS_MAILBOX, TRASH_MAILBOX, SENT_MAILBOX, ARCHIVE_MAILBOX, JUNK_MAILBOX];

export function makeClient(): JmapClient {
  const auth = new FastmailAuth({ apiToken: 'fake-token' });
  const client = new JmapClient(auth);

  mock.method(client, 'getSession', async () => ({
    apiUrl: 'https://api.example.com/jmap/api/',
    accountId: ACCOUNT_ID,
    capabilities: {},
  }));

  return client;
}

export function stubMailboxes(client: JmapClient, mailboxes: any[] = DEFAULT_MAILBOXES) {
  mock.method(client, 'getMailboxes', async () => mailboxes);
}

// A request-aware Email/query stub: the visible query reads ids/total from `query`, the
// get reads from `emails`, and (when present) the count query reads from `count`. Because
// getMailboxes is stubbed separately in these tests, makeRequest only ever sees the
// Email/query batch, so this returns the same fixed shape regardless of the methodCalls.
export function queryResponse(opts: { ids?: string[]; list?: any[]; total?: number; broaderTotal?: number; position?: number }) {
  const responses: any[] = [
    ['Email/query', { ids: opts.ids ?? [], total: opts.total, position: opts.position }, 'query'],
    ['Email/get', { list: opts.list ?? [] }, 'emails'],
  ];
  if (opts.broaderTotal !== undefined) {
    responses.push(['Email/query', { ids: [], total: opts.broaderTotal }, 'count']);
  }
  return { methodResponses: responses };
}

// Two folders of the same name under different parents: the shape that makes a bare name
// ambiguous and a full path the only unique handle.
export const DUPLICATE_NAME_TREE = [
  { id: 'mb-personal', name: 'Personal' },
  { id: 'mb-work', name: 'Work' },
  { id: 'mb-personal-receipts', name: 'Receipts', parentId: 'mb-personal' },
  { id: 'mb-work-receipts', name: 'Receipts', parentId: 'mb-work' },
];

// A parentId loop: no mailbox in it can be given a root-anchored path.
export const LOOPED_TREE = [
  { id: 'mb-loop-a', name: 'A', parentId: 'mb-loop-b' },
  { id: 'mb-loop-b', name: 'B', parentId: 'mb-loop-a' },
];
