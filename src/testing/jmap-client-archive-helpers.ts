// Shared by jmap-client-archive-emails.test.ts and jmap-client-archive-emails-failures.test.ts.
// Test-only, and in src/testing/ for the reasons given in mock-calls.ts.

import { JmapClient } from '../jmap-client.js';
import type { JmapRequest } from '../jmap-protocol.js';
import { callArguments } from './mock-calls.js';
import { stubRequests } from './jmap-client-request-helpers.js';
import {
  ARCHIVE_MAILBOX, DRAFTS_MAILBOX, INBOX_MAILBOX, JUNK_MAILBOX, SENT_MAILBOX, TRASH_MAILBOX,
} from './jmap-client-mailbox-helpers.js';

export const SNOOZED_MAILBOX = { id: 'mb-snoozed', name: 'Snoozed', role: 'snoozed' };
export const SCHEDULED_MAILBOX = { id: 'mb-scheduled', name: 'Scheduled', role: 'scheduled' };
export const MEMOS_MAILBOX = { id: 'mb-memos', name: 'Notes', role: 'memos' };
// A LABEL: role null, which is what every user-created folder looks like.
export const LABEL_MAILBOX = { id: 'mb-label', name: 'Gmail', role: null };

export const ARCHIVE_MAILBOXES = [
  INBOX_MAILBOX, ARCHIVE_MAILBOX, TRASH_MAILBOX, JUNK_MAILBOX, DRAFTS_MAILBOX,
  SCHEDULED_MAILBOX, SENT_MAILBOX, SNOOZED_MAILBOX, MEMOS_MAILBOX, LABEL_MAILBOX,
];

/**
 * A request-aware stub for the two-request archive shape. getMailboxes() is not used by
 * this path — Mailbox/get rides in the read batch — so stubMailboxes would intercept
 * nothing here, and a test that relied on it would attempt a real network call.
 * The branch is on the FIRST method name, mirroring queryResponse's request-shape switch.
 */
export function stubArchive(
  client: JmapClient,
  opts: { mailboxes?: any[]; emails?: any[]; notFound?: string[]; set?: any; readResponse?: any } = {},
) {
  return stubRequests(client, async (request: JmapRequest) => {
    if (request.methodCalls[0][0] === 'Mailbox/get') {
      return opts.readResponse ?? {
        methodResponses: [
          ['Mailbox/get', { list: opts.mailboxes ?? ARCHIVE_MAILBOXES }, 'mailboxes'],
          ['Email/get', { list: opts.emails ?? [], notFound: opts.notFound ?? [] }, 'emails'],
        ],
      };
    }
    // A compliant server reports every id it was handed in exactly one of `updated` /
    // `notUpdated` (RFC 8620 §5.3), so the default stub acknowledges everything the client
    // actually asked it to write rather than returning a bare `{ updated: {} }` — which
    // would model a server that silently swallowed the batch, which archiveEmails reports
    // as a failure. A test can still hand in its own `set` to model either map,
    // including the non-compliant no-acknowledgement case.
    const written = Object.keys((request.methodCalls[0][1] as any)?.update ?? {});
    const notUpdatedIds = new Set(Object.keys((opts.set as any)?.notUpdated ?? {}));
    const updated = Object.fromEntries(written.filter(id => !notUpdatedIds.has(id)).map(id => [id, null]));
    return { methodResponses: [['Email/set', { updated, ...(opts.set ?? {}) }, 'archiveEmails']] };
  });
}

export const email = (id: string, ...mailboxIds: string[]) => ({
  id,
  mailboxIds: Object.fromEntries(mailboxIds.map(m => [m, true])),
});

// The Email/set update map, or undefined when no write was issued at all.
export function writtenUpdate(makeReq: ReturnType<typeof stubRequests>): any | undefined {
  for (let i = 0; i < makeReq.mock.callCount(); i++) {
    const call = callArguments(makeReq, i)[0];
    if (call.methodCalls[0][0] === 'Email/set') return call.methodCalls[0][1].update;
  }
  return undefined;
}
