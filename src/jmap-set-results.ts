import type { JmapClientMembers } from './jmap-client-members.js';

export type SetResultsClient = Pick<JmapClientMembers, 'setErrorFor' | 'throwSingleSetError'>;

/**
 * Whether a value returned inside a JMAP method response can be read as an id-keyed map.
 *
 * An array or string would answer hasOwnProperty for index-shaped ids ("0", "1"), and
 * fabricate an answer about the write.
 */
export function isPlainResponseMap(value: any): boolean {
  return !!value && typeof value === 'object' && !Array.isArray(value);
}

/**
 * An `Email/set` `update` map keyed by CALLER-SUPPLIED email ids.
 *
 * Object.create(null), not `{}`: on an ordinary object `updates['__proto__'] = patch` hits
 * the prototype SETTER, the entry never reaches the request, and the success text reports a
 * change nothing made. `__proto__` is a legal JMAP id. Read it back with
 * Object.prototype.hasOwnProperty.call, or `constructor` reads as a response.
 */
export function newUpdateMap(): Record<string, any> {
  return Object.create(null);
}

/**
 * Count of `submittedIds` (a bulk write's own `Object.keys(update)`) acknowledged in
 * `updated` and NOT also in `notUpdated`: the success count for `throwBulkSetError`. A
 * non-compliant server can list one id in both maps, which would otherwise double-count it.
 */
export function countAcknowledged(
  submittedIds: string[],
  updated: any,
  notUpdated: Record<string, any>,
): number {
  const acknowledged = isPlainResponseMap(updated) ? updated : {};
  return submittedIds.filter(id =>
    Object.prototype.hasOwnProperty.call(acknowledged, id) &&
    !Object.prototype.hasOwnProperty.call(notUpdated, id)
  ).length;
}

/**
 * A fresh Email/set `notUpdated` map: the server's own map, plus a synthesized
 * `outcomeUnknown` entry for every id in `submittedIds` the server acknowledged in
 * NEITHER `updated` nor its own `notUpdated`: an unconfirmed id is a failure.
 *
 * A FRESH newUpdateMap(), never `{}` or a spread (see newUpdateMap). Membership is
 * `hasOwnProperty`, never truthiness: RFC 8620 §5.3 lets a success come back as null.
 *
 * Must run BEFORE countAcknowledged, so an id this adds is excluded from the success
 * count it computes.
 */
export function withUnaccountedFailures(
  submittedIds: string[],
  updated: any,
  serverNotUpdated: any,
): Record<string, any> {
  const notUpdated: Record<string, any> = newUpdateMap();
  if (isPlainResponseMap(serverNotUpdated)) Object.assign(notUpdated, serverNotUpdated);
  const acknowledged = isPlainResponseMap(updated) ? updated : {};
  for (const id of submittedIds) {
    if (Object.prototype.hasOwnProperty.call(notUpdated, id)) continue;
    if (Object.prototype.hasOwnProperty.call(acknowledged, id)) continue;
    notUpdated[id] = { type: 'outcomeUnknown' };
  }
  return notUpdated;
}

/**
 * Throw unless a single-id Email/set confirmed `id` in `updated`. An id in NEITHER map is a
 * failure, as the bulk tools count it (withUnaccountedFailures), never a silent success.
 */
export function assertSingleUpdated(jmap: SetResultsClient, result: any, id: string, action: string): void {
  const setError = jmap.setErrorFor(result?.notUpdated, id);
  if (setError) jmap.throwSingleSetError(setError, action);
  const updated = isPlainResponseMap(result?.updated) ? result.updated : {};
  if (!Object.prototype.hasOwnProperty.call(updated, id)) {
    jmap.throwSingleSetError(
      { type: 'outcomeUnknown', description: 'the server neither confirmed nor refused the change' },
      action,
    );
  }
}

// A per-id set-error out of a JMAP `notUpdated` map, or undefined when the server did not
// list that id. Three things a bare `notUpdated[id]` gets wrong:
//
// 1. hasOwnProperty: the id is CALLER-supplied, and "constructor" would index a prototype
//    function and fabricate a failure.
// 2. KEY PRESENCE is the refusal, not truthiness: a null value is still a refusal, hence
//    the `?? {}`.
// 3. isPlainResponseMap: an array-shaped map would answer for the id "0".
export function setErrorFor(notUpdated: any, id: string): any | undefined {
  if (!isPlainResponseMap(notUpdated)) return undefined;
  return Object.prototype.hasOwnProperty.call(notUpdated, id) ? (notUpdated[id] ?? {}) : undefined;
}
