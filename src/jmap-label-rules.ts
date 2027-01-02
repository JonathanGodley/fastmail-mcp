import { describeUntrusted, InvalidInputError, joinCapped } from './coerce.js';

/**
 * What remove_labels / bulk_remove_labels report back.
 *
 * `rescued` names the messages left with no mailbox and filed in Archive to keep them from
 * being destroyed: a change of filing the caller did not ask for, so it must be reported.
 * `unchangedCount` is the messages none of the named labels was on, which the write skips,
 * so a call that changed nothing does not read like one that changed everything.
 */
export interface LabelRemovalResult {
  rescued: string[];
  unchangedCount: number;
}

/** Internal shape of the shared removal write; `distinctCount` is post-de-duplication. */
export interface LabelRemovalOutcome extends LabelRemovalResult {
  notUpdated: Record<string, any>;
  distinctCount: number;
  /**
   * Ids submitted in the write's own `update` map, acknowledged in `updated`, and absent
   * from the final `notUpdated`: the success count for `throwBulkSetError`. Never
   * `total - failCount`, which would count a skipped no-op as a success.
   */
  updatedCount: number;
}

/**
 * The mailboxes named for a label write that Fastmail does not treat as labels (#133),
 * rendered name-and-role for the refusal below.
 *
 * MEASURED from the client's pickers: "Labels" offers only the Inbox and user labels, so a
 * role mailbox is a FOLDER, with the Inbox (in both pickers) the sole exception. The test is
 * the ROLE, never a name list, so it stays correct as Fastmail adds roles.
 *
 * Deliberately NOT ARCHIVE_REFUSING_ROLES, which answers a different measured question.
 */
function findNonLabelMailboxes(resolvedIds: string[], mailboxes: any[]): string[] {
  const byId = new Map<string, any>();
  for (const mailbox of mailboxes || []) {
    if (mailbox && typeof mailbox.id === 'string') byId.set(mailbox.id, mailbox);
  }
  const named: string[] = [];
  const seen = new Set<string>();
  for (const id of resolvedIds) {
    // One mailbox named twice (id and name) is one offender.
    if (seen.has(id)) continue;
    seen.add(id);
    const mailbox = byId.get(id);
    const role = mailbox && typeof mailbox.role === 'string' ? mailbox.role.trim().toLowerCase() : '';
    if (!role || role === 'inbox') continue;
    const name = mailbox && typeof mailbox.name === 'string' && mailbox.name.trim() !== ''
      ? mailbox.name
      : id;
    named.push(`"${describeUntrusted(name)}" (${describeUntrusted(role)})`);
  }
  return named;
}

/**
 * The label tools' namespace check, one message for add and remove. Runs AFTER mailbox
 * resolution (a raw-argument check would miss every form but a role) and BEFORE any
 * Email/set. All-or-nothing: serving the rest would report a subset as success.
 */
export function assertLabelNamespace(resolvedIds: string[], mailboxes: any[]): void {
  const offenders = findNonLabelMailboxes(resolvedIds, mailboxes);
  if (offenders.length === 0) return;
  const one = offenders.length === 1;
  throw new InvalidInputError(
    `${joinCapped(offenders)} ${one ? 'is a folder' : 'are folders'} in Fastmail's model, not ` +
    `${one ? 'a label' : 'labels'}, so ${one ? 'it' : 'they'} cannot be added to or removed from a ` +
    'message as a label. Fastmail\'s label picker offers only the Inbox and your own labels; every ' +
    'other role mailbox (Archive, Trash, Spam, Drafts, Sent, Snoozed, Scheduled) is offered under ' +
    '"Move to" instead. Nothing was changed. Use move_email (or bulk_move) to file a message ' +
    `${one ? 'there' : 'in one of them'} instead. The Inbox is the one exception, because it is both: ` +
    'removing the inbox label (which is what archiving a message is) and adding it back are served here.'
  );
}
