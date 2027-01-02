// Shared by the jmap-client-label-*.test.ts files and jmap-client-unacknowledged-writes.test.ts.
// Test-only, and in src/testing/ for the reasons given in mock-calls.ts.

import { JmapClient } from '../jmap-client.js';
import type { JmapRequest } from '../jmap-protocol.js';
import { callArguments } from './mock-calls.js';
import { stubRequests } from './jmap-client-request-helpers.js';
import { DEFAULT_MAILBOXES } from './jmap-client-mailbox-helpers.js';

// A name-only mailbox (no role) so name resolution is provably distinct from the role
// branch — "Archive" resolves via role, so it does NOT exercise name matching.
export const RECEIPTS_MAILBOX = { id: 'mb-receipts', name: 'Receipts' };
export const LABEL_MAILBOXES = [...DEFAULT_MAILBOXES, RECEIPTS_MAILBOX];

/**
 * Request-aware stub for the label-REMOVAL paths, which read each message's current filing
 * before writing. Answers Email/get from `filing` (an id -> mailboxIds map, so a test can
 * hand a message any membership including a malformed one) and Email/set with `setResult`.
 * An id absent from `filing` comes back in notFound, which is how the unknown-message case
 * is exercised.
 */
export function stubRemoval(c: JmapClient, filing: Record<string, any>, setResult: any = {}) {
  // hasOwnProperty throughout, never `id in filing`: '__proto__' and 'constructor' are
  // inherited keys on any object literal, so the loose test would report a filing for an id
  // the fixture never declared — and those are exactly the ids these tests exist to cover.
  const has = (id: string) => Object.prototype.hasOwnProperty.call(filing, id);
  return stubRequests(c, async (request: JmapRequest) => {
    const [method, args, callId] = request.methodCalls[0] as [string, any, string];
    if (method === 'Email/get') {
      const ids: string[] = args.ids;
      return {
        methodResponses: [['Email/get', {
          list: ids.filter(has).map(id => ({ id, mailboxIds: filing[id] })),
          notFound: ids.filter(id => !has(id)),
        }, callId]],
      };
    }
    // A real server acknowledges every id it wrote, so the default stub does too. Omitting
    // `updated` would make every write look unacknowledged, which the client correctly
    // reports as an unknown outcome. A test that wants that case passes `updated` explicitly.
    const acknowledged = Object.prototype.hasOwnProperty.call(setResult, 'updated')
      ? setResult.updated
      : Object.fromEntries(Object.keys(request.methodCalls[0][1].update || {})
          .filter(id => !Object.prototype.hasOwnProperty.call(setResult.notUpdated || {}, id))
          .map(id => [id, null]));
    return { methodResponses: [['Email/set', { ...setResult, updated: acknowledged }, callId]] };
  });
}

// The Email/set update map, found by method NAME rather than call index: the removal paths
// issue an Email/get first, so a positional read would pick up the wrong request.
export function setUpdateOf(makeReq: ReturnType<typeof stubRequests>): any {
  for (let i = 0; i < makeReq.mock.callCount(); i++) {
    const request = callArguments(makeReq, i)[0];
    if (request.methodCalls[0][0] === 'Email/set') return request.methodCalls[0][1].update;
  }
  throw new Error('no Email/set was issued');
}

export function issuedEmailSet(makeReq: ReturnType<typeof stubRequests>): boolean {
  for (let i = 0; i < makeReq.mock.callCount(); i++) {
    if (callArguments(makeReq, i)[0].methodCalls[0][0] === 'Email/set') return true;
  }
  return false;
}
