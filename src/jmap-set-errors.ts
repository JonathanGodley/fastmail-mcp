import { describeUntrusted, InvalidInputError } from './coerce.js';
import type { JmapClientMembers } from './jmap-client-members.js';

export type SetErrorsClient = Pick<JmapClientMembers, 'describeSetError'>;

/**
 * How many caller-supplied email ids any one error message names before it summarises the
 * rest. ONE cap for every such list (#134).
 */
export const EMAIL_ID_LIST_CAP = 10;

/**
 * Format a JMAP SetError (RFC 8620 §5.3). The single chokepoint every throwing
 * notCreated/notUpdated site routes through. We add no content of our own (a server's
 * description may carry a snippet; that is its text); failing ids are added by the bulk
 * callers.
 *
 * Each field is rendered untrusted SEPARATELY, so the " - " is still our punctuation
 * (#134). Sanitising here covers the returned edit_draft orphan reason too, which never
 * meets the CallTool catch. The cap can cost a long description its tail; accepted, since
 * `type` is what a caller recovers from and is capped separately.
 */
export function describeSetError(entry: { type: string; description?: string }): string {
  const type = describeUntrusted(entry.type);
  return `${type}${entry.description ? ' - ' + describeUntrusted(entry.description) : ''}`;
}

/**
 * The JMAP set-error types a caller can resolve by re-forming the call, and therefore
 * the ones that surface as `InvalidParams` rather than `InternalError`.
 *
 * The dividing question is "what should the caller do next": a type belongs here only when
 * re-forming the request is the route to success. An unknown type stays out. Drawn from RFC
 * 8620 §5.3, plus `invalidArguments` (§3.6.2), which real servers return per record, and
 * RFC 8621 §2.5's `mailboxHasEmail`/`mailboxHasChild` (move the mail or children, then retry).
 *
 * Deliberately OUT: `overQuota` (the fix is freeing capacity, not a new call), `rateLimit`
 * (a pause then retry), `stateMismatch` (re-read then retry), `forbidden`, the server
 * failures, and `willDestroy` (this client never batches update and destroy for one id).
 */
export const CALLER_FIXABLE_SET_ERROR_TYPES: ReadonlySet<string> = new Set([
  'notFound',
  'invalidProperties',
  'invalidArguments',
  'invalidPatch',
  'tooLarge',
  'singleton',
  'mailboxHasEmail',
  'mailboxHasChild',
]);

export function isCallerFixableSetError(type: string): boolean {
  return CALLER_FIXABLE_SET_ERROR_TYPES.has(type);
}

/**
 * Throw the correctly-classified error for a single-id Email/set failure (#22, #41):
 * InvalidInputError for a CALLER_FIXABLE_SET_ERROR_TYPES type, plain Error otherwise.
 * `action` is the verb phrase, e.g. "move email".
 */
export function throwSingleSetError(jmap: SetErrorsClient, entry: { type: string; description?: string }, action: string): never {
  const message = `Failed to ${action}: ${jmap.describeSetError(entry)}`;
  if (isCallerFixableSetError(entry.type)) {
    throw new InvalidInputError(message);
  }
  throw new Error(message);
}

/**
 * Throw the correctly-classified error for a bulk Email/set partial failure: counts plus
 * the failing ids grouped by reason (#22), so an agent can retry exactly the failures. An
 * id in `notUpdated` may be one nobody submitted, so ids go through `nameEmailIds`.
 * Truncation says the list is PARTIAL and points at re-running the full input (these
 * mutators are idempotent). InvalidInputError only when EVERY failure is caller-fixable
 * (#41).
 *
 * `successCount` is the CALLER's (see `countAcknowledged`), never `total - failCount`,
 * which counts an unsubmitted id as done. `effectiveTotal` floors the denominator, since a
 * server can name an id `total` never counted. The "no reported outcome" clause is 0 for
 * every caller in the client (all close `notUpdated` via `withUnaccountedFailures`) and stays for a
 * subclass that does not: an unaccounted id must not vanish from the sentence.
 */
export function throwBulkSetError(
  jmap: SetErrorsClient,
  rawNotUpdated: Record<string, { type: string; description?: string } | null>,
  total: number,
  successCount: number,
  action: string,
  // A side effect the SUCCEEDING messages incurred, which a partial failure must not hide.
  trailingNote?: string,
): never {
  const MAX_REASONS = 5;

  // A server can list an id with a null (or non-object) SetError; it is still a failure,
  // and one no caller can fix, so it takes a type outside CALLER_FIXABLE_SET_ERROR_TYPES.
  const notUpdated: Record<string, { type: string; description?: string }> = {};
  for (const [id, entry] of Object.entries(rawNotUpdated)) {
    notUpdated[id] = entry && typeof entry === 'object' && typeof entry.type === 'string'
      ? entry
      : { type: 'unknown', description: 'the server gave no error details' };
  }

  const failedIds = Object.keys(notUpdated);
  const failCount = failedIds.length;
  const effectiveTotal = Math.max(total, failCount + successCount);
  const unaccountedCount = effectiveTotal - failCount - successCount;

  // Keyed on the RAW type+description, not describeSetError's truncated text, which would
  // merge two different errors into one false shared cause. NUL keeps the key unambiguous.
  type SetErrorEntry = { type: string; description?: string };
  const byReason = new Map<string, { entry: SetErrorEntry; ids: string[] }>();
  for (const id of failedIds) {
    const entry = notUpdated[id];
    const key = `${entry.type}\u0000${entry.description ?? ''}`;
    const group = byReason.get(key);
    if (group) group.ids.push(id);
    else byReason.set(key, { entry, ids: [id] });
  }

  let truncated = false;
  const reasonEntries = [...byReason.values()];
  if (reasonEntries.length > MAX_REASONS) truncated = true;
  const groups = reasonEntries.slice(0, MAX_REASONS).map(({ entry, ids }) => {
    if (ids.length > EMAIL_ID_LIST_CAP) truncated = true;
    return `${jmap.describeSetError(entry)}: ${nameEmailIds(ids)}`;
  });

  const successPhrase = unaccountedCount > 0
    ? `${successCount} succeeded, ${unaccountedCount} with no reported outcome`
    : `${successCount} succeeded`;
  let message = `Failed to ${action} ${failCount} of ${effectiveTotal} emails (${successPhrase}). ${groups.join('; ')}.`;
  if (truncated) {
    message += ' (Partial list — not every failure is shown. These operations are idempotent, so re-run with the full input set to retry every failure safely.)';
  }
  if (trailingNote) message += ` ${trailingNote}`;
  // Said outright: an InvalidParams error otherwise reads as a batch that wrote nothing.
  if (successCount > 0) {
    message += ` The ${successCount} that succeeded were written: this is a partial write, not a rejection of the batch.`;
  }

  if (failedIds.every(id => isCallerFixableSetError(notUpdated[id].type))) {
    throw new InvalidInputError(message);
  }
  throw new Error(message);
}

/** Caller-supplied email ids rendered into prose, capped and made safe. */
export function nameEmailIds(list: string[]): string {
  const shown = list.slice(0, EMAIL_ID_LIST_CAP)
    .map(describeUntrusted).join(', ');
  return list.length > EMAIL_ID_LIST_CAP
    ? `${shown}, …and ${list.length - EMAIL_ID_LIST_CAP} more`
    : shown;
}
