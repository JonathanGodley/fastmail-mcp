import { InvalidInputError, coerceBool, coercePosition, coerceStringArrayStrict, echoCallerText } from './coerce.js';
import { parseEmailFields } from './field-projection.js';
import { attachMemos, wantsMemo } from './memo.js';
import { buildExclusionNote, formatEmailQueryResult, formatRawQueryResult } from './response-formatters.js';
import type { JmapClient } from './jmap-client.js';
import { EMAIL_SORT_VALUES } from './jmap-email-filters.js';
import type { EmailSortBy, KeywordFilters } from './jmap-email-filters.js';
import type { ToolContent } from './contacts-handler.js';

/**
 * The slice of the JMAP client list_emails and search_emails need, so each handler can be
 * exercised with a stub. `JmapClient` satisfies it structurally.
 */
export interface EmailListClient {
  getEmails: JmapClient['getEmails'];
  searchEmails: JmapClient['searchEmails'];
  memoAccess: JmapClient['memoAccess'];
}

// In both handlers: every flag goes through coerceBool, not !!, because a lenient client's
// stringified "false" is truthy (#54). `fields` and `position` are validated before the
// query, so a bad value costs no round trip. `limit` arrives clamped: the clamp stays in the
// index-email-list-calls.ts case, where tool-schema-list-params.test.ts checks it against the advertised
// cap. The exclusion note rides after the JSON on both raw and simplified, so the JSON block stays
// parseable.

// The trim and case-fold are a backstop for a client that skips the schema's enum, and are not
// advertised. Absent and null mean the default order; a blank value is refused, not defaulted.
export function normalizeSortBy(value: unknown): EmailSortBy | undefined {
  if (value === undefined || value === null) return undefined;
  const text = typeof value === 'string' ? value.trim().toLowerCase() : undefined;
  const match = EMAIL_SORT_VALUES.find(v => v.toLowerCase() === text);
  if (!match) {
    const received = typeof value === 'string' ? `got: "${echoCallerText(value)}"`
      : Array.isArray(value) ? 'received an array'
      : `received ${/^[aeiou]/.test(typeof value) ? 'an' : 'a'} ${typeof value}`;
    throw new InvalidInputError(
      `sortBy must be one of ${EMAIL_SORT_VALUES.map(v => `"${v}"`).join(', ')} (${received}). ` +
      'Omit it for the default order, newest first.',
    );
  }
  return match;
}

// No `?? false` here: absent or null must stay undefined, which adds no condition.
function readKeywordFilters(a: any): KeywordFilters {
  return {
    isUnread: coerceBool(a.isUnread, 'isUnread'),
    isPinned: coerceBool(a.isPinned, 'isPinned'),
    isAnswered: coerceBool(a.isAnswered, 'isAnswered'),
    isForwarded: coerceBool(a.isForwarded, 'isForwarded'),
  };
}

export async function listEmailsTool(args: any, limit: number, client: EmailListClient): Promise<ToolContent> {
  const a = args ?? {};
  const { mailbox } = a;
  const ascending = coerceBool(a.ascending, 'ascending') ?? false;
  const sortBy = normalizeSortBy(a.sortBy);
  const raw = coerceBool(a.raw, 'raw') ?? false;
  const fields = parseEmailFields(a.fields, { raw });
  const position = coercePosition(a.position, { ascendingHint: true });
  const result = await client.getEmails({
    mailbox,
    limit,
    position,
    ascending,
    sortBy,
    ...readKeywordFilters(a),
    includeTrash: coerceBool(a.includeTrash, 'includeTrash') ?? false,
    includeSpam: coerceBool(a.includeSpam, 'includeSpam') ?? false,
    excludeDrafts: coerceBool(a.excludeDrafts, 'excludeDrafts') ?? false,
  });
  if (!raw && wantsMemo(fields)) await attachMemos(result.items, () => client.memoAccess());
  const body = raw ? formatRawQueryResult(result) : formatEmailQueryResult(result, { fields });
  return [{ type: 'text', text: body + buildExclusionNote(result.exclusion) }];
}

export async function searchEmailsTool(args: any, limit: number, client: EmailListClient): Promise<ToolContent> {
  const a = args ?? {};
  const { query, from, to, cc, bcc, subject, hasAttachment, mailbox, after, before } = a;
  const ascending = coerceBool(a.ascending, 'ascending') ?? false;
  const sortBy = normalizeSortBy(a.sortBy);
  const raw = coerceBool(a.raw, 'raw') ?? false;
  const fields = parseEmailFields(a.fields, { raw });
  const position = coercePosition(a.position, { ascendingHint: true });
  // STRICT: dropping an uncoercible scope array would silently widen the query.
  const requiredMailboxes = coerceStringArrayStrict(a.requiredMailboxes, 'requiredMailboxes');
  const excludeMailboxes = coerceStringArrayStrict(a.excludeMailboxes, 'excludeMailboxes');
  const result = await client.searchEmails({
    query, from, to, cc, bcc, subject,
    hasAttachment: coerceBool(hasAttachment, 'hasAttachment'),
    ...readKeywordFilters(a),
    mailbox, requiredMailboxes, excludeMailboxes,
    after, before, limit, position,
    ascending,
    sortBy,
    excludeDrafts: coerceBool(a.excludeDrafts, 'excludeDrafts') ?? false,
    includeTrash: coerceBool(a.includeTrash, 'includeTrash') ?? false,
    includeSpam: coerceBool(a.includeSpam, 'includeSpam') ?? false,
  });
  if (!raw && wantsMemo(fields)) await attachMemos(result.items, () => client.memoAccess());
  const body = raw ? formatRawQueryResult(result) : formatEmailQueryResult(result, { fields });
  return [{ type: 'text', text: body + buildExclusionNote(result.exclusion) }];
}
