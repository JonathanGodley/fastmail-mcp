import { describeUntrusted } from './coerce.js';
import type { JmapClientMembers } from './jmap-client-members.js';
import type { JmapResponse, QueryResult } from './jmap-protocol.js';

export type MethodResultsClient = Pick<JmapClientMembers, 'getMethodResult' | 'getListResult'>;

/**
 * Extract the result from a JMAP method response, throwing on method-level errors.
 */
export function getMethodResult(response: JmapResponse, index: number): any {
  if (!response.methodResponses || index >= response.methodResponses.length) {
    throw new Error(
      `JMAP response missing expected method at index ${index} (got ${response.methodResponses?.length ?? 0} responses)`
    );
  }
  const entry = response.methodResponses[index];
  if (!Array.isArray(entry) || entry.length < 2) {
    throw new Error(`JMAP response entry at index ${index} is malformed`);
  }
  const [tag, result] = entry;
  if (tag === 'error') {
    // A method-level `error` (RFC 8620 §3.6.1), a different class from the per-id SetError
    // describeSetError() formats, so intentionally not routed through it. Its fields are
    // still server-authored and rendered untrusted (#134).
    throw new Error(`JMAP error: ${describeUntrusted(result.type)}${result.description ? ' - ' + describeUntrusted(result.description) : ''}`);
  }
  return result;
}

/**
 * Extract the .list array from a JMAP method response, with null safety.
 */
export function getListResult(jmap: MethodResultsClient, response: JmapResponse, index: number): any[] {
  const result = jmap.getMethodResult(response, index);
  return result?.list || [];
}

/**
 * Like getListResult, but returns [] instead of throwing, for an auxiliary method appended
 * to a batch whose primary work must not be turned into a failure. Covers both an absent
 * entry and an `error` ENTRY (RFC 8620 section 3.6.1), the likelier real failure.
 *
 * It cannot say what went wrong, so every caller must state the degradation itself (e.g.
 * `unresolvedMailboxIds`). A caller that swallows the [] silently is the bug.
 */
export function readListResultIfPresent(jmap: MethodResultsClient, response: JmapResponse, index: number): any[] {
  if (!response.methodResponses || index >= response.methodResponses.length) return [];
  const entry = response.methodResponses[index];
  if (!Array.isArray(entry) || entry.length < 2 || entry[0] === 'error') return [];
  return jmap.getListResult(response, index);
}

/**
 * Build a QueryResult from a query + get pair.
 * queryIndex is the /query response; listIndex is the /get response.
 */
export function getQueryResult(jmap: MethodResultsClient, response: JmapResponse, queryIndex: number, listIndex: number): QueryResult {
  const queryResult = jmap.getMethodResult(response, queryIndex);
  const items = jmap.getListResult(response, listIndex);
  const total = queryResult?.total;
  const result: QueryResult = total != null ? { items, total } : { items };
  // Kept only when numeric; the paging callers otherwise fall back to the requested one.
  if (typeof queryResult?.position === 'number') result.position = queryResult.position;
  return result;
}
