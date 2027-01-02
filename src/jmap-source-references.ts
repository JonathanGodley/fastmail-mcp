import type { JmapClientMembers } from './jmap-client-members.js';
import { trimEnd } from './trim-end.js';

export type SourceReferencesClient = Pick<JmapClientMembers, 'getSession' | 'makeRequest' | 'getListResult'>;

// The provenance headers a draft carries about the message it was composed from:
// In-Reply-To (set by draft_email's reply mode and every other client's reply) and
// X-Forwarded-Message-Id (set by its forward mode and Fastmail's own clients). Both are
// arrays of BARE Message-IDs — JMAP MessageIds carry no angle brackets.
export interface SourceReferences {
  inReplyTo: string[];
  forwardedMessageId: string[];
  // The JMAP id of the exact stored instance the draft was composed from. A Message-ID
  // names a MESSAGE, and an account can hold several copies of one. Absent on other
  // clients' drafts; send_draft then falls back to the Message-ID lookup.
  sourceEmailId?: string;
}

// The JMAP header form used to SET and GET the recorded source instance. It is NOT
// stripped on send (EmailSubmission transmits the stored bytes verbatim); the decision is
// recorded in docs/security-model.md.
export const SOURCE_ID_HEADER = 'header:X-Fastmail-MCP-Source-Id:asText';

// Anything that is not an RFC 8620 id is treated as absent rather than risking a
// header-set rejection failing the create.
export function isSettableSourceId(id: unknown): id is string {
  return typeof id === 'string' && /^[A-Za-z0-9_-]{1,255}$/.test(id);
}

// Read the provenance headers off a raw Email, tolerating a server that returns none.
export function readSourceReferences(email: any): SourceReferences {
  const forwarded = email?.['header:X-Forwarded-Message-Id:asMessageIds'];
  const sourceId = email?.[SOURCE_ID_HEADER];
  return {
    inReplyTo: Array.isArray(email?.inReplyTo) ? email.inReplyTo : [],
    forwardedMessageId: Array.isArray(forwarded) ? forwarded : [],
    ...(typeof sourceId === 'string' && sourceId.trim() !== '' && { sourceEmailId: sourceId.trim() }),
  };
}

// Recall cap for the Message-ID lookup. The oldest-first sort puts the owner on the first
// page (see findEmailIdsByMessageId), so this only bounds the extra mentions fetched.
const MESSAGE_ID_LOOKUP_LIMIT = 50;

/**
 * Resolve an RFC 5322 Message-ID to the JMAP id(s) of the message(s) that CARRY it as
 * their own Message-ID. Header values name messages by Message-ID, but every write path
 * needs a JMAP id, so this is the bridge.
 *
 * Two steps: a full-text query on the BARE id for recall (docs/email-bodies.md), which also
 * matches every message that merely mentions it, then an exact `messageId` comparison for
 * precision. The `header` FilterCondition would do it server-side but is unproven beyond
 * Fastmail.
 *
 * The OLDEST-FIRST sort is load-bearing: recall is capped, and the owner predates every
 * message that references it, so it is always on the first page.
 *
 * No Trash/Spam exclusion: this answers "which message is this".
 */
export async function findEmailIdsByMessageId(jmap: SourceReferencesClient, messageId: string): Promise<string[]> {
  const bare = trimEnd(String(messageId ?? '').trim().replace(/^<+/, ''), (ch) => ch === '>').trim();
  if (!bare) return [];

  const session = await jmap.getSession();
  const response = await jmap.makeRequest({
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/query', {
        accountId: session.accountId,
        filter: { text: bare },
        sort: [{ property: 'receivedAt', isAscending: true }],
        limit: MESSAGE_ID_LOOKUP_LIMIT,
      }, 'query'],
      ['Email/get', {
        accountId: session.accountId,
        '#ids': { resultOf: 'query', name: 'Email/query', path: '/ids' },
        properties: ['id', 'messageId'],
      }, 'emails'],
    ],
  });

  return jmap.getListResult(response, 1)
    .filter((e: any) => Array.isArray(e?.messageId) && e.messageId.includes(bare))
    .map((e: any) => e.id);
}

/**
 * Read the Message-ID list of one stored message by its JMAP id; null when no such
 * message exists. Validates a draft's recorded source INSTANCE before send_draft marks it,
 * so a stale pointer falls back to the Message-ID lookup.
 */
export async function getEmailMessageId(jmap: SourceReferencesClient, emailId: string): Promise<string[] | null> {
  const session = await jmap.getSession();
  const response = await jmap.makeRequest({
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/get', {
        accountId: session.accountId,
        ids: [emailId],
        properties: ['id', 'messageId'],
      }, 'getSourceInstance'],
    ],
  });
  const email = jmap.getListResult(response, 0)[0];
  if (!email) return null;
  return Array.isArray(email.messageId) ? email.messageId : [];
}
