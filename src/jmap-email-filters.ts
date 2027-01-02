export type EmailListOptions = KeywordFilters & {
  mailbox?: string;
  limit?: number;
  position?: number;
  ascending?: boolean;
  sortBy?: EmailSortBy;
  includeTrash?: boolean;
  includeSpam?: boolean;
  excludeDrafts?: boolean;
};

export type EmailSearchFilters = KeywordFilters & {
  query?: string;
  from?: string;
  to?: string;
  cc?: string;
  bcc?: string;
  subject?: string;
  hasAttachment?: boolean;
  mailbox?: string;
  requiredMailboxes?: string[];
  excludeMailboxes?: string[];
  after?: string;
  before?: string;
  limit?: number;
  position?: number;
  ascending?: boolean;
  sortBy?: EmailSortBy;
  excludeDrafts?: boolean;
  includeTrash?: boolean;
  includeSpam?: boolean;
};

export interface FilteredQuery {
  base: any;
  conds: any[];
  exclusion: ExclusionResult;
  exclusionIntended: boolean;
  // Kept apart from exclusion.excludeIds all the way down: includeTrash/includeSpam
  // cannot recover these, and the hidden count depends on telling them apart.
  callerExcludeIds?: string[];
  limit: number;
  ascending: boolean;
  sortBy?: EmailSortBy;
  mailboxes: any[];
  position?: number;
}

// `unresolvedRoles` are roles meant to be excluded but not resolved: fail-loud, never
// silently included.
export interface ExclusionResult {
  excludeIds: string[];
  excludedRoles: string[];
  unresolvedRoles: string[];
}

// Only sorts scripts/probes/sort-properties.probe.mjs measured on Fastmail (#223). Named as the
// simplified fields are, so `date` is JMAP's `receivedAt`.
export const EMAIL_SORT_VALUES = ['date', 'sentAt', 'size', 'from', 'to', 'subject'] as const;
export type EmailSortBy = typeof EMAIL_SORT_VALUES[number];

export interface KeywordFilters {
  isUnread?: boolean;
  isPinned?: boolean;
  isAnswered?: boolean;
  isForwarded?: boolean;
}

// One condition per keyword: a FilterCondition holds at most one hasKeyword and one notKeyword.
export function keywordConditions(f: KeywordFilters): any[] {
  const conds: any[] = [];
  if (f.isUnread === true) conds.push({ notKeyword: '$seen' });
  else if (f.isUnread === false) conds.push({ hasKeyword: '$seen' });
  if (f.isPinned === true) conds.push({ hasKeyword: '$flagged' });
  else if (f.isPinned === false) conds.push({ notKeyword: '$flagged' });
  if (f.isAnswered === true) conds.push({ hasKeyword: '$answered' });
  else if (f.isAnswered === false) conds.push({ notKeyword: '$answered' });
  if (f.isForwarded === true) conds.push({ hasKeyword: '$forwarded' });
  else if (f.isForwarded === false) conds.push({ notKeyword: '$forwarded' });
  return conds;
}

// Compute the default Trash/Spam exclusion. Resolves trash/junk by EXACT role only, NEVER a
// name substring, which could hide real mail in a custom "Junk mail rules". An explicit scope
// turns it off. A role that cannot be resolved goes to unresolvedRoles for the fail-loud note,
// never silently included.
//
// ONE of the two places that decide whether the default exclusion runs; the other is each
// runFilteredQuery caller's `exclusionIntended` (docs/conventions.md). Teach both about any
// new explicit scope.
//
// A role the caller already excluded (`callerExcludedIds`) is dropped from BOTH arrays, or the
// note would prescribe includeTrash/includeSpam, which cannot reveal those messages.
export function computeExclusion(
  mailboxes: any[],
  opts: {
    includeTrash?: boolean;
    includeSpam?: boolean;
    hasExplicitScope?: boolean;
    callerExcludedIds?: string[];
  },
): ExclusionResult {
  const excludeIds: string[] = [];
  const excludedRoles: string[] = [];
  const unresolvedRoles: string[] = [];
  if (opts.hasExplicitScope) {
    return { excludeIds, excludedRoles, unresolvedRoles };
  }
  const list = mailboxes || [];
  const alreadyExcluded = new Set(opts.callerExcludedIds || []);
  const findRole = (role: string) => list.find(mb => mb && typeof mb.role === 'string' && mb.role.toLowerCase() === role);
  const add = (role: string, label: string) => {
    const mb = findRole(role);
    if (!mb) { unresolvedRoles.push(label); return; }
    if (alreadyExcluded.has(mb.id)) return;
    excludeIds.push(mb.id);
    excludedRoles.push(label);
  };
  if (!opts.includeTrash) add('trash', 'Trash');
  if (!opts.includeSpam) add('junk', 'Spam');
  return { excludeIds, excludedRoles, unresolvedRoles };
}
