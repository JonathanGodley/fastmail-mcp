import { InvalidInputError } from './coerce.js';
import { buildIdCollapseNote } from './id-collapse-note.js';
import type { JmapClientMembers } from './jmap-client-members.js';
import { assertLabelNamespace } from './jmap-label-rules.js';
import type { LabelRemovalOutcome, LabelRemovalResult } from './jmap-label-rules.js';
import type { JmapRequest } from './jmap-protocol.js';
import { nameEmailIds } from './jmap-set-errors.js';
import { countAcknowledged, isPlainResponseMap, newUpdateMap, withUnaccountedFailures } from './jmap-set-results.js';

export type LabelsClient = Pick<JmapClientMembers,
  'getSession' | 'getMailboxes' | 'resolveMailboxIdList' | 'makeRequest' | 'getMethodResult' | 'assertSingleUpdated'
  | 'findByExactRole' | 'applyLabelRemoval' | 'setErrorFor' | 'throwSingleSetError' | 'throwBulkSetError'
>;

export async function addLabels(jmap: LabelsClient, emailId: string, mailboxIds: string[]): Promise<void> {
  const session = await jmap.getSession();
  const mailboxes = await jmap.getMailboxes();
  const resolvedIds = await jmap.resolveMailboxIdList(mailboxIds, mailboxes);
  assertLabelNamespace(resolvedIds, mailboxes);

  const patch: Record<string, any> = {};
  resolvedIds.forEach(mailboxId => {
    patch[`mailboxIds/${mailboxId}`] = true;
  });

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update: {
          [emailId]: patch
        }
      }, 'addLabels']
    ]
  };

  const response = await jmap.makeRequest(request);
  const result = jmap.getMethodResult(response, 0);

  jmap.assertSingleUpdated(result, emailId, 'add labels to email');
}

/**
 * Shared write for remove_labels and bulk_remove_labels.
 *
 * A bare removal of a message's LAST mailbox can DESTROY it: Cyrus's emptiness guard
 * counts tombstoned memberships (scripts/probes/label-emptiness.probe.mjs), and every
 * message archive_email has touched carries one.
 *
 * So, like Fastmail's own client, an emptying removal rehomes into the archive-role
 * mailbox in the same patch, the same rescue archiveEmails applies. Surviving memberships
 * are RE-ASSERTED on every patch (see archiveEmails); do not reduce this to a bare null.
 *
 * Returns notUpdated so each caller keeps its own error shape.
 */
export async function applyLabelRemoval(
  jmap: LabelsClient,
  emailIds: string[],
  mailboxIds: string[],
  callId: string
): Promise<LabelRemovalOutcome> {
  const session = await jmap.getSession();
  const ids = [...new Set(emailIds)];

  // Every failure of THESE READS carries the "Nothing was changed." tell, as in
  // archiveEmails. Scoped to the reads: the resolver below throws its own input error.
  let mailboxes: any[];
  let readResult: any;
  try {
    const [mailboxList, readResponse] = await Promise.all([
      jmap.getMailboxes(),
      jmap.makeRequest({
        using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
        methodCalls: [
          ['Email/get', {
            accountId: session.accountId,
            ids,
            properties: ['id', 'mailboxIds'],
          }, 'currentFiling'],
        ],
      }),
    ]);
    // Array.isArray: see the same read in archiveEmails.
    mailboxes = Array.isArray(mailboxList) ? mailboxList : [];
    readResult = jmap.getMethodResult(readResponse, 0);
  } catch (error: any) {
    const detail = error instanceof Error ? error.message : String(error);
    const suffixed = `${detail} Nothing was changed.`;
    if (error instanceof InvalidInputError) throw new InvalidInputError(suffixed);
    throw new Error(suffixed);
  }

  // Before the resolver, which would blame the caller for a server-side problem.
  if (mailboxes.length === 0) {
    throw new Error(
      'Could not read this account\'s mailboxes, so there is no way to tell which labels these messages carry. Nothing was changed.'
    );
  }

  const resolvedIds = await jmap.resolveMailboxIdList(mailboxIds, mailboxes);
  // Also why no removal can take Archive away or collide with the rescue: a role mailbox
  // never enters `removing`.
  assertLabelNamespace(resolvedIds, mailboxes);
  const removing = new Set(resolvedIds);

  // A non-array `list` or `notFound` must NOT degrade to empty: unknown filing is exactly
  // where a removal destroys a message.
  if (!Array.isArray(readResult?.list) || !Array.isArray(readResult?.notFound)) {
    throw new Error(
      'The server\'s response to the filing read was malformed (list and notFound must both be arrays), so no message\'s current filing is known. Nothing was changed.'
    );
  }
  const byId = new Map<string, any>();
  for (const email of readResult.list) {
    if (email && typeof email.id === 'string') byId.set(email.id, email);
  }
  const notFound = new Set<string>(readResult.notFound);

  const archiveMailbox = jmap.findByExactRole(mailboxes, 'archive');
  const update: Record<string, any> = newUpdateMap();
  // Unaccounted or unreadable filing: fails closed, never reaches the Email/set.
  const unknownFiling: string[] = [];
  // Collected so the error can name the ids. Both abort the WHOLE batch, unlike
  // archiveEmails, only because these tools have no per-message report; if they gain one,
  // move these there.
  const needArchiveRole: string[] = [];
  const rescued: string[] = [];
  const unchanged: string[] = [];

  for (const id of ids) {
    const email = byId.get(id);
    if (!email) {
      if (!notFound.has(id)) {
        // Said nothing is not "does not exist": do NOT fall through to a removal.
        unknownFiling.push(id);
        continue;
      }
      // Omitted from the write; its set-error is synthesized below.
      continue;
    }

    const filing = email.mailboxIds;
    if (!isPlainResponseMap(filing)) {
      unknownFiling.push(id);
      continue;
    }
    // Truthy values only, so a {id: false} entry is never re-asserted as a real membership.
    const currentIds = Object.keys(filing).filter(mbId => filing[mbId]);
    if (currentIds.length === 0) {
      unknownFiling.push(id);
      continue;
    }

    const survivors = currentIds.filter(mbId => !removing.has(mbId));
    // None of the named labels is here: skip, since a re-assert could resurrect a
    // membership a concurrent client just removed. Recorded, so a no-op call does not
    // render like a full relabel.
    if (survivors.length === currentIds.length) {
      unchanged.push(id);
      continue;
    }

    const keptIds = [...survivors];
    if (keptIds.length === 0) {
      if (!archiveMailbox) {
        needArchiveRole.push(id);
        continue;
      }
      keptIds.push(archiveMailbox.id);
      rescued.push(id);
    }

    const patch: Record<string, any> = {};
    for (const mbId of resolvedIds) patch[`mailboxIds/${mbId}`] = null;
    for (const keptId of keptIds) patch[`mailboxIds/${keptId}`] = true;
    update[id] = patch;
  }

  if (unknownFiling.length > 0) {
    throw new Error(
      `The server did not report a readable current filing for ${unknownFiling.length} of the ${ids.length} requested email(s): ${nameEmailIds(unknownFiling)}. ` +
      'Removing a label without knowing what else holds the message risks destroying it, so nothing was changed. Re-read them with get_email and try again.'
    );
  }
  if (needArchiveRole.length > 0) {
    throw new InvalidInputError(
      `This account has no mailbox with the archive role, and removing these labels would leave ${needArchiveRole.length} message(s) filed nowhere, which would destroy them: ${nameEmailIds(needArchiveRole)}. ` +
      'Nothing was changed, for any message in this call. Use move_email (or bulk_move) to file them somewhere else instead.'
    );
  }

  // No Email/set for an empty update, which would advance the account state for nothing.
  //
  // newUpdateMap(), not {}: an id of `__proto__` is assigned into it below.
  const notUpdated: Record<string, any> = newUpdateMap();
  let wroteEmailSet = false;
  let updatedCount = 0;
  if (Object.keys(update).length > 0) {
    wroteEmailSet = true;
    const response = await jmap.makeRequest({
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Email/set', { accountId: session.accountId, update }, callId],
      ],
    });
    const result = jmap.getMethodResult(response, 0);
    // BEFORE countAcknowledged, so an id it adds is excluded from that count.
    Object.assign(notUpdated, withUnaccountedFailures(Object.keys(update), result?.updated, result?.notUpdated));
    updatedCount = countAcknowledged(Object.keys(update), result?.updated, notUpdated);
  }

  // What the server would have reported, written after its own map so a real set-error
  // wins. Keyed off the ids the loop ACTUALLY skipped: an id in both `list` and `notFound`
  // was written.
  for (const id of ids) {
    if (!byId.has(id) && notFound.has(id) &&
        !Object.prototype.hasOwnProperty.call(notUpdated, id)) {
      notUpdated[id] = { type: 'notFound' };
    }
  }

  // A rescue is only a fact once the write carrying it succeeded.
  const confirmedRescued = wroteEmailSet
    ? rescued.filter(id => !Object.prototype.hasOwnProperty.call(notUpdated, id))
    : [];

  return {
    notUpdated,
    rescued: confirmedRescued,
    unchangedCount: unchanged.length,
    distinctCount: ids.length,
    updatedCount,
  };
}

export async function removeLabels(jmap: LabelsClient, emailId: string, mailboxIds: string[]): Promise<LabelRemovalResult> {
  const { notUpdated, rescued, unchangedCount } =
    await jmap.applyLabelRemoval([emailId], mailboxIds, 'removeLabels');

  const setError = jmap.setErrorFor(notUpdated, emailId);
  if (setError) {
    jmap.throwSingleSetError(setError, 'remove labels from email');
  }
  return { rescued, unchangedCount };
}

export async function bulkAddLabels(jmap: LabelsClient, emailIds: string[], mailboxIds: string[]): Promise<void> {
  const session = await jmap.getSession();
  const mailboxes = await jmap.getMailboxes();
  const resolvedIds = await jmap.resolveMailboxIdList(mailboxIds, mailboxes);
  assertLabelNamespace(resolvedIds, mailboxes);

  const patch: Record<string, any> = {};
  resolvedIds.forEach(mailboxId => {
    patch[`mailboxIds/${mailboxId}`] = true;
  });

  const updates: Record<string, any> = newUpdateMap();
  emailIds.forEach(id => {
    updates[id] = patch;
  });

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update: updates
      }, 'bulkAddLabels']
    ]
  };

  const response = await jmap.makeRequest(request);
  const result = jmap.getMethodResult(response, 0);

  // Not emailIds.length: duplicate ids collapse in the map.
  const submittedIds = Object.keys(updates);
  const notUpdated = withUnaccountedFailures(submittedIds, result.updated, result.notUpdated);
  if (Object.keys(notUpdated).length > 0) {
    const successCount = countAcknowledged(submittedIds, result.updated, notUpdated);
    jmap.throwBulkSetError(notUpdated, submittedIds.length, successCount, 'add labels to', buildIdCollapseNote(emailIds));
  }
}

export async function bulkRemoveLabels(jmap: LabelsClient, emailIds: string[], mailboxIds: string[]): Promise<LabelRemovalResult> {
  const { notUpdated, rescued, unchangedCount, distinctCount, updatedCount } =
    await jmap.applyLabelRemoval(emailIds, mailboxIds, 'bulkRemoveLabels');

  if (Object.keys(notUpdated).length > 0) {
    const notes: string[] = [];
    if (rescued.length > 0) {
      // Rides on the error, or a message relocated to Archive is never mentioned.
      notes.push(`Of the messages that did succeed, ${rescued.length} had no mailbox left and ${rescued.length === 1 ? 'was' : 'were'} filed in Archive: ${nameEmailIds(rescued)}.`);
    }
    if (unchangedCount > 0) {
      // Same wording as formatLabelRemoval's success path (response-formatters.ts).
      notes.push(`${unchangedCount} of the messages named did not carry any of these labels and ${unchangedCount === 1 ? 'was' : 'were'} left untouched.`);
    }
    const collapseNote = buildIdCollapseNote(emailIds);
    if (collapseNote) notes.push(collapseNote);
    jmap.throwBulkSetError(
      notUpdated,
      // Unchanged ids were never submitted, so they are out of this total (notFound ids,
      // synthesized as failures, stay in). Deliberately unlike formatLabelRemoval's
      // success-path `total`, which counts every message named.
      distinctCount - unchangedCount,
      updatedCount,
      'remove labels from',
      notes.length > 0 ? notes.join(' ') : undefined,
    );
  }
  return { rescued, unchangedCount };
}
