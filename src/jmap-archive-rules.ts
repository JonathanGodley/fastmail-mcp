import type { MailboxInfo } from './jmap-mailbox-info.js';

// ---------- archive ----------

/** What archiving decided to do to one message, before the write is attempted. */
export type ArchiveBranch = 'movedToArchive' | 'removedFromInbox' | 'notInInbox' | 'refused';

/** What archiving actually did to one message. The two extra buckets are write outcomes. */
export type ArchiveAction = ArchiveBranch | 'notFound' | 'failed';

export interface ArchiveEmailResult {
  id: string;
  action: ArchiveAction;
  /**
   * Where the message is filed. PROJECTED from the pre-write read for movedToArchive and
   * removedFromInbox; OBSERVED for notInInbox and refused. For failed, the filing BEFORE the
   * attempt, or neither field when the filing could not be read. Absent for notFound.
   *
   * INDEPENDENT sets, not parallel arrays: read "did it reach Archive" off
   * roles.includes('archive'), never off the branch name (Inbox+Archive takes
   * removedFromInbox yet ends in Archive).
   */
  mailboxes?: string[];
  roles?: string[];
  /** Ids that could not be resolved to a name. Never omitted silently (#53). */
  unresolvedMailboxIds?: string[];
  reason?: {
    role?: string;
    setErrorType?: string;
    description?: string;
    /**
     * The write was dispatched and the server acknowledged this id in NEITHER its `updated`
     * nor its `notUpdated` map, so nothing confirmed the outcome either way.
     *
     * A STRUCTURAL marker, not inferred from `description`: the renderer hedges its headline
     * on it, and keying off wording would break silently on a rewording or be spoofed by a
     * server description containing the phrase.
     */
    outcomeUnknown?: boolean;
  };
}

export interface ArchiveResult {
  results: ArchiveEmailResult[];
  /** One entry per action, always all six. Sums to the number of DISTINCT ids passed in. */
  counts: Record<ArchiveAction, number>;
}

/**
 * The roles where Fastmail's client offers no Archive action at all, in the fixed order
 * used to pick one when a message sits in two of them.
 *
 * Exactly the set measured to omit Archive IN EACH ROLE'S OWN VIEW; applying it from any
 * view is a deliberate, small extrapolation (docs/fastmail-action-availability.md). Extend
 * it only by measuring a view, never from a role's name. Deliberately not a general
 * "system mailbox" predicate.
 */
export const ARCHIVE_REFUSING_ROLES = ['trash', 'junk', 'drafts', 'scheduled', 'sent', 'snoozed'] as const;

/**
 * Decide what archiving does to one message, from its current membership alone.
 *
 * The order of the tests is the measured rule: Inbox membership FIRST, because the client
 * offers Archive on an Inbox+Trash message.
 *
 * Nothing is added when the surviving memberships are all refusing roles (Inbox+Trash keeps
 * Trash and gains nothing), as the client does. A "rescue" into Archive belongs to #43.
 */
export function decideArchiveBranch(
  currentIds: string[],
  inboxId: string,
  roleById: Map<string, string | null>,
): { branch: ArchiveBranch; keptIds: string[]; refusingRole?: string } {
  if (currentIds.includes(inboxId)) {
    const keptIds = currentIds.filter(id => id !== inboxId);
    return keptIds.length > 0
      ? { branch: 'removedFromInbox', keptIds }
      : { branch: 'movedToArchive', keptIds: [] };
  }

  const presentRoles = new Set(currentIds.map(id => roleById.get(id)).filter((r): r is string => !!r));
  const refusingRole = ARCHIVE_REFUSING_ROLES.find(role => presentRoles.has(role));
  return refusingRole
    ? { branch: 'refused', keptIds: [], refusingRole }
    : { branch: 'notInInbox', keptIds: [] };
}

/**
 * Resolve a set of mailbox ids to names/roles for an archive report, following
 * attachMailboxInfo's never-silent rule (resolved -> name and role, unresolved -> the raw
 * id in unresolvedMailboxIds) but as ORDINARY ENUMERABLE fields.
 *
 * Not attachMailboxInfo's non-enumerable carrier: this result IS serialized, so those
 * fields would silently vanish (#53).
 */
export function describeMailboxIds(
  ids: string[],
  map: Map<string, MailboxInfo>,
): { mailboxes: string[]; roles?: string[]; unresolvedMailboxIds?: string[] } {
  const mailboxes: string[] = [];
  const roles: string[] = [];
  const unresolvedMailboxIds: string[] = [];
  for (const id of ids) {
    const info = map.get(id);
    if (info) {
      mailboxes.push(info.name);
      if (info.role) roles.push(info.role);
    } else {
      unresolvedMailboxIds.push(id);
    }
  }
  return {
    mailboxes,
    ...(roles.length > 0 ? { roles } : {}),
    ...(unresolvedMailboxIds.length > 0 ? { unresolvedMailboxIds } : {}),
  };
}
