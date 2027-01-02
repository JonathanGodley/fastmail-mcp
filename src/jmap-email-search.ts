import { coerceUtcDate, relativeDateResolutions } from './coerce.js';
import { getDefaultTimezone } from './email-formatter.js';
import type { JmapClientMembers } from './jmap-client-members.js';
import { computeExclusion, keywordConditions } from './jmap-email-filters.js';
import type { EmailListOptions, EmailSearchFilters, FilteredQuery } from './jmap-email-filters.js';
import { EMAIL_PROPERTIES_COMPACT } from './jmap-email-properties.js';
import { attachMailboxInfo, buildMailboxInfoMap } from './jmap-mailbox-info.js';
import type { QueryResult } from './jmap-protocol.js';

export type EmailSearchClient = Pick<JmapClientMembers,
  'getMailboxes' | 'resolveMailboxId' | 'runFilteredQuery' | 'getSession' | 'makeRequest' | 'getQueryResult'
  | 'getMethodResult' | 'now' | 'resolveMailboxIdList'
>;

// With no explicit `mailbox`, applies the same default Trash/Spam exclusion and hidden
// count as searchEmails.
export async function getEmails(jmap: EmailSearchClient, opts: EmailListOptions = {}): Promise<QueryResult> {
  const mailboxes = await jmap.getMailboxes();
  const resolvedMailboxId = await jmap.resolveMailboxId(opts.mailbox, mailboxes);

  const base: any = {};
  if (resolvedMailboxId) base.inMailbox = resolvedMailboxId;

  const conds: any[] = keywordConditions(opts);
  if (opts.excludeDrafts) conds.push({ notKeyword: '$draft' });

  // searchEmails has its OWN copy of this line; change both when what counts as an
  // explicit scope changes (see computeExclusion).
  const hasExplicitScope = !!resolvedMailboxId;
  const exclusion = computeExclusion(mailboxes, {
    includeTrash: opts.includeTrash,
    includeSpam: opts.includeSpam,
    hasExplicitScope,
  });
  const exclusionIntended = !hasExplicitScope && (!opts.includeTrash || !opts.includeSpam);

  return jmap.runFilteredQuery({
    base,
    conds,
    exclusion,
    exclusionIntended,
    limit: opts.limit ?? 20,
    ascending: opts.ascending ?? false,
    sortBy: opts.sortBy,
    mailboxes,
    position: opts.position,
  });
}

// Shared engine for searchEmails + getEmails: the filter, the default Trash/Spam
// exclusion, the visible query plus a hidden-count query, and QueryResult.exclusion.
export async function runFilteredQuery(jmap: EmailSearchClient, opts: FilteredQuery): Promise<QueryResult> {
  const session = await jmap.getSession();
  const { base, conds, exclusion, exclusionIntended, limit, ascending, mailboxes } = opts;
  const position = opts.position ?? 0;
  const callerExcludeIds = opts.callerExcludeIds ?? [];

  // "The DEFAULT exclusion is active": drives the hidden count and the note, NOTHING
  // else. Gating the filter on it would drop the caller's excludes (fail-open).
  const doExclude = exclusion.excludeIds.length > 0;
  // ONE union array, assigned UNGATED (docs/conventions.md, "Scoping a query").
  // Into `base` BEFORE baseEmpty, or an exclusion-only query drops the exclusion.
  const allExcludeIds = [...exclusion.excludeIds, ...callerExcludeIds];
  if (allExcludeIds.length > 0) base.inMailboxOtherThan = allExcludeIds;

  const combine = (b: any, c: any[], bEmpty: boolean) =>
    c.length === 0 ? b
    : (bEmpty && c.length === 1) ? c[0]
    : { operator: 'AND', conditions: [...(bEmpty ? [] : [b]), ...c] };

  const baseEmpty = Object.keys(base).length === 0;
  const visibleFilter = combine(base, conds, baseEmpty);

  const emailGetParams: any = {
    accountId: session.accountId,
    '#ids': { resultOf: 'query', name: 'Email/query', path: '/ids' },
    properties: [...EMAIL_PROPERTIES_COMPACT],
  };

  const visibleQuery: any = {
    accountId: session.accountId,
    filter: visibleFilter,
    // Tie-break fixed newest-first, not following `ascending` (docs/conventions.md, #223).
    sort: !opts.sortBy || opts.sortBy === 'date'
      ? [{ property: 'receivedAt', isAscending: ascending }]
      : [{ property: opts.sortBy, isAscending: ascending }, { property: 'receivedAt', isAscending: false }],
    limit,
    calculateTotal: true,
  };
  // Paging offset (#51); the hidden count is not a page and takes none.
  if (position > 0) visibleQuery.position = position;

  const methodCalls: [string, any, string][] = [
    ['Email/query', visibleQuery, 'query'],
    ['Email/get', emailGetParams, 'emails'],
  ];

  if (doExclude) {
    // hidden = broaderTotal - visibleTotal, the broader query dropping ONLY the DEFAULT
    // ids (the caller's excludes stay, since includeTrash/includeSpam cannot reveal
    // those). Rebuilt from a COPY of base through the same combine: deleting the key from
    // the assembled filter no-ops under the AND-wrap (fail-open). Same makeRequest, so
    // one atomic snapshot.
    const countBase = { ...base };
    if (callerExcludeIds.length > 0) countBase.inMailboxOtherThan = callerExcludeIds;
    else delete countBase.inMailboxOtherThan;
    const countBaseEmpty = Object.keys(countBase).length === 0;
    const countFilter = combine(countBase, conds, countBaseEmpty);
    methodCalls.push(['Email/query', {
      accountId: session.accountId,
      filter: countFilter,
      limit: 0,
      calculateTotal: true,
    }, 'count']);
  }

  const response = await jmap.makeRequest({
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls,
  });
  const result = jmap.getQueryResult(response, 0, 1);
  if (typeof result.position !== 'number') result.position = position;
  attachMailboxInfo(result.items, buildMailboxInfoMap(mailboxes));

  // Whenever INTENDED, even with no role resolved, so the "not excluded" note fires.
  if (exclusionIntended) {
    let hidden: number | null = 0;
    if (doExclude) {
      // FAIL-CLOSED: "no note => nothing hidden" is a contract, so a missing, errored or
      // negative count is null (degraded note), never clamped to 0.
      const visibleTotal = result.total;
      let broaderTotal: number | undefined;
      try { broaderTotal = jmap.getMethodResult(response, 2)?.total; } catch { broaderTotal = undefined; }
      if (typeof visibleTotal !== 'number' || typeof broaderTotal !== 'number') {
        hidden = null;
      } else {
        const h = broaderTotal - visibleTotal;
        hidden = h < 0 ? null : h;
      }
    }
    result.exclusion = {
      hidden,
      excludedRoles: exclusion.excludedRoles,
      unresolvedRoles: exclusion.unresolvedRoles,
    };
  }

  return result;
}

export async function searchEmails(jmap: EmailSearchClient, filters: EmailSearchFilters): Promise<QueryResult> {
  // Before any network work, so a bad value fails naming its argument (#70).
  // Read in the configured zone, the one the calendar window and the rendered `date` use.
  const zone = getDefaultTimezone();
  const nowMs = jmap.now();
  const after = coerceUtcDate(filters.after, 'after', zone, nowMs);
  const before = coerceUtcDate(filters.before, 'before', zone, nowMs);

  const mailboxes = await jmap.getMailboxes();
  const resolvedMailboxId = await jmap.resolveMailboxId(filters.mailbox, mailboxes);
  // Scope arrays (#26) share the label resolver; duplicates collapse here, since nothing
  // downstream collapses them.
  const resolveAll = async (inputs?: string[]) =>
    inputs && inputs.length > 0
      ? [...new Set(await jmap.resolveMailboxIdList(inputs, mailboxes))]
      : [];
  const requiredMailboxIds = await resolveAll(filters.requiredMailboxes);
  const callerExcludeIds = await resolveAll(filters.excludeMailboxes);

  const base: any = {};
  if (filters.query) base.text = filters.query;
  if (filters.from) base.from = filters.from;
  if (filters.to) base.to = filters.to;
  if (filters.cc) base.cc = filters.cc;
  if (filters.bcc) base.bcc = filters.bcc;
  if (filters.subject) base.subject = filters.subject;
  if (filters.hasAttachment !== undefined) base.hasAttachment = filters.hasAttachment;
  if (after) base.after = after;
  if (before) base.before = before;
  if (resolvedMailboxId) base.inMailbox = resolvedMailboxId;

  const conds: any[] = keywordConditions(filters);
  if (filters.excludeDrafts) conds.push({ notKeyword: '$draft' });
  // inMailbox is SINGULAR (RFC 8621 §4.4.1): N AND-ed conditions, not an array.
  for (const id of requiredMailboxIds) conds.push({ inMailbox: id });

  // Caller excludes are NOT an explicit scope. getEmails carries its own copy of this
  // expression; keep the two in step (docs/conventions.md, "Scoping a query").
  const hasExplicitScope = !!resolvedMailboxId || requiredMailboxIds.length > 0;
  const exclusion = computeExclusion(mailboxes, {
    includeTrash: filters.includeTrash,
    includeSpam: filters.includeSpam,
    hasExplicitScope,
    callerExcludedIds: callerExcludeIds,
  });
  const exclusionIntended = !hasExplicitScope && (!filters.includeTrash || !filters.includeSpam);

  const result = await jmap.runFilteredQuery({
    base,
    conds,
    exclusion,
    exclusionIntended,
    callerExcludeIds,
    limit: Math.min(filters.limit || 20, 100),
    ascending: filters.ascending ?? false,
    sortBy: filters.sortBy,
    mailboxes,
    position: filters.position,
  });
  const relativeDates = relativeDateResolutions([['after', filters.after, after], ['before', filters.before, before]], nowMs, zone);
  if (relativeDates) result.relativeDates = relativeDates;
  return result;
}
