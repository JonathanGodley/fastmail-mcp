import { describeUntrusted, InvalidInputError } from './coerce.js';
import { decideArchiveBranch, describeMailboxIds } from './jmap-archive-rules.js';
import type { ArchiveAction, ArchiveBranch, ArchiveEmailResult, ArchiveResult } from './jmap-archive-rules.js';
import type { JmapClientMembers } from './jmap-client-members.js';
import { buildMailboxInfoMap } from './jmap-mailbox-info.js';
import type { JmapRequest, JmapResponse } from './jmap-protocol.js';
import { EMAIL_ID_LIST_CAP } from './jmap-set-errors.js';
import { isPlainResponseMap, newUpdateMap } from './jmap-set-results.js';

export type ArchiveClient = Pick<JmapClientMembers, 'getSession' | 'makeRequest' | 'getListResult' | 'getMethodResult' | 'findByExactRole'>;

/**
 * Archive one or more emails the way the Fastmail client does: REMOVE the Inbox
 * membership and leave everything else alone, adding the Archive mailbox only when
 * removing the Inbox would otherwise leave the message filed nowhere.
 *
 * NOT a whole-value membership replace: an Inbox + label message keeps the label and gets
 * no Archive (measured, docs/fastmail-action-availability.md).
 *
 * Archive is resolved by EXACT ROLE ONLY, with deliberately no destination parameter: a
 * mailbox NAMED "archive" can be created by text a model merely read.
 *
 * NO keyword is written, but read state can still change: $seen is reported only when
 * EVERY per-mailbox record carries it, so dropping an unread Inbox record can flip it.
 *
 * Never throws per message; every id lands in one of the six buckets. Throws only
 * account-wide. Before any write, saying "Nothing was archived": the read failed or was
 * incomplete; no `inbox` role (a plain Error, since no other call can do this); an
 * Inbox-only message with no `archive` role (InvalidInputError naming move_email). After
 * dispatch, an Email/set that failed outright, which leaves every id's outcome unknown.
 */
export async function archiveEmails(jmap: ArchiveClient, emailIds: string[]): Promise<ArchiveResult> {
  const session = await jmap.getSession();

  // De-duplicated so one id cannot occupy two buckets.
  const ids = [...new Set(emailIds)];

  // One batch for both reads; getMailboxes() would add a round trip.
  const readRequest: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Mailbox/get', {
        accountId: session.accountId,
        properties: ['id', 'name', 'role'],
      }, 'mailboxes'],
      ['Email/get', {
        accountId: session.accountId,
        ids,
        properties: ['id', 'mailboxIds'],
      }, 'emails'],
    ],
  };

  // Wrapped so EVERY pre-write abort, transport and method errors included, carries the
  // "Nothing was archived." tell the tool description tells callers to key off. Appended,
  // so the server's diagnosis survives; the InvalidInputError arm keeps a future
  // caller-fixable read error in its class.
  let readResponse: JmapResponse;
  let mailboxes: any[];
  let emailsResult: any;
  try {
    readResponse = await jmap.makeRequest(readRequest);
    // Not readListResultIfPresent: neither read is optional. Array.isArray because
    // getListResult hands a non-array `list` straight back, which would die outside this
    // block without the tell; [] routes it to the empty-list guard.
    const rawMailboxes = jmap.getListResult(readResponse, 0);
    mailboxes = Array.isArray(rawMailboxes) ? rawMailboxes : [];
    emailsResult = jmap.getMethodResult(readResponse, 1);
  } catch (error: any) {
    const detail = error instanceof Error ? error.message : String(error);
    const suffixed = `${detail} Nothing was archived.`;
    if (error instanceof InvalidInputError) throw new InvalidInputError(suffixed);
    throw new Error(suffixed);
  }
  if (mailboxes.length === 0) {
    throw new Error(
      'Could not read this account\'s mailboxes, so there is no way to tell which messages are in the Inbox. Nothing was archived.'
    );
  }

  const inboxMailbox = jmap.findByExactRole(mailboxes, 'inbox');
  // Not defensive: without it the tool silently becomes a no-op reporting success, or
  // writes "mailboxIds/undefined", and `any | undefined` hides that from the compiler.
  if (!inboxMailbox) {
    throw new Error(
      'This account has no mailbox with the inbox role, so there is no Inbox membership to remove. Nothing was archived.'
    );
  }
  const inboxId: string = inboxMailbox.id;
  const archiveMailbox = jmap.findByExactRole(mailboxes, 'archive');

  const emails: any[] = Array.isArray(emailsResult?.list) ? emailsResult.list : [];
  // Array.isArray, not `|| []`: a non-array would throw a bare TypeError. Its ids are then
  // reported as unaccounted below, so nothing is swallowed.
  const rawNotFound = emailsResult?.notFound;
  const notFoundIds: string[] = Array.isArray(rawNotFound) ? rawNotFound : [];
  const byId = new Map<string, any>();
  for (const email of emails) {
    if (email && typeof email.id === 'string') byId.set(email.id, email);
  }
  const notFound = new Set<string>(notFoundIds);
  // Fail closed on an id the server accounted for in neither list.
  const unaccounted = ids.filter(id => !byId.has(id) && !notFound.has(id));
  if (unaccounted.length > 0) {
    // Caller-supplied ids: sanitised and capped (docs/conventions.md, untrusted values in prose).
    const shown = unaccounted.slice(0, EMAIL_ID_LIST_CAP).map(describeUntrusted).join(', ');
    const more = unaccounted.length > EMAIL_ID_LIST_CAP ? `, …and ${unaccounted.length - EMAIL_ID_LIST_CAP} more` : '';
    throw new Error(
      `The server returned neither a result nor a not-found entry for ${unaccounted.length} of the ${ids.length} requested email(s): ${shown}${more}. Nothing was archived.`
    );
  }

  const roleById = new Map<string, string | null>();
  for (const mb of mailboxes) {
    if (mb && typeof mb.id === 'string') {
      roleById.set(mb.id, typeof mb.role === 'string' && mb.role ? mb.role.toLowerCase() : null);
    }
  }

  // Decide every branch BEFORE writing, so the missing-Archive guard can ask whether any
  // message needs Archive.
  const decisions = new Map<string, { branch: ArchiveBranch; keptIds: string[]; refusingRole?: string; currentIds: string[] }>();
  // Unreadable filing, per id, with the sentence saying WHY: a per-message `failed`, not a
  // throw, and each way in is a different fact so each gets its own sentence.
  const unreadableFiling = new Map<string, string>();
  for (const id of ids) {
    const email = byId.get(id);
    if (!email) continue;
    // Never default to {}: an empty membership decides `notInInbox` and reports a false
    // "already archived". An array does the same through its index keys.
    const filing = email.mailboxIds;
    if (!isPlainResponseMap(filing)) {
      unreadableFiling.set(id, 'The server returned this message with no readable mailboxIds object, so its current filing is unknown. Nothing was written for it.');
      continue;
    }
    // Truthy values only: every writing branch RE-ASSERTS what it read, so a
    // `{"mb-label": false}` would be written back as a membership it never had.
    const currentIds = Object.keys(filing).filter(mbId => filing[mbId]);
    // An empty membership is a server fault, refused like an absent one. The guard lives
    // here, not in decideArchiveBranch, which is total by design.
    if (currentIds.length === 0) {
      const hadEntries = Object.keys(filing).length > 0;
      unreadableFiling.set(id, hadEntries
        ? 'The server returned a mailboxIds for this message in which no entry is set to true, so it is filed in no mailbox — which is not a state a message can be in. Its current filing is unknown and nothing was written for it.'
        : 'The server returned an empty mailboxIds for this message, which is not a filing a message can have, so its current filing is unknown. Nothing was written for it.');
      continue;
    }
    decisions.set(id, { ...decideArchiveBranch(currentIds, inboxId, roleById), currentIds });
  }

  // Raised only when a message reaches the Inbox-only branch, or a batch this tool can
  // serve would be rejected. Resolving Archive INTO keptIds leaves one destination set for
  // both the write and the report. It rejects the WHOLE batch: an account-wide condition,
  // not a per-message one.
  //
  // DO NOT delete it as a can't-happen path: without it the patch key becomes
  // "mailboxIds/undefined", a silently corrupt write.
  if ([...decisions.values()].some(d => d.branch === 'movedToArchive')) {
    if (!archiveMailbox) {
      throw new InvalidInputError(
        'This account has no mailbox with the archive role, and at least one of these messages is filed only in the Inbox, so removing it from the Inbox would leave it filed nowhere. Nothing was archived. ' +
        'Use move_email with a destination of your choice instead.'
      );
    }
    for (const decision of decisions.values()) {
      if (decision.branch === 'movedToArchive') decision.keptIds = [archiveMailbox.id];
    }
  }

  const update: Record<string, any> = newUpdateMap();
  for (const [id, decision] of decisions) {
    // Remove Inbox, then RE-ASSERT a non-empty destination set. Not redundancy, and not
    // about concurrency: Cyrus's emptiness guard counts mailboxes the message was expunged
    // from, so a lone null can destroy the message. Why this patches where move_email
    // writes whole-value: docs/conventions.md, "The membership-subtracting tools reverse
    // that convention, deliberately".
    if (decision.branch !== 'removedFromInbox' && decision.branch !== 'movedToArchive') continue;
    const patch: Record<string, any> = { [`mailboxIds/${inboxId}`]: null };
    for (const keptId of decision.keptIds) patch[`mailboxIds/${keptId}`] = true;
    update[id] = patch;
  }

  let notUpdated: Record<string, any> = {};
  let updated: Record<string, any> = {};
  const wrote = Object.keys(update).length > 0;
  if (wrote) {
    const writeResponse = await jmap.makeRequest({
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Email/set', { accountId: session.accountId, update }, 'archiveEmails'],
      ],
    });
    const setResult = jmap.getMethodResult(writeResponse, 0);
    // isPlainResponseMap, not `|| {}`: for a STRING, hasOwnProperty('0') is true and would
    // fabricate a set-error (see setErrorFor, which this path cannot call).
    notUpdated = isPlainResponseMap(setResult?.notUpdated) ? setResult.notUpdated : {};
    // An id in neither map has no known outcome. RFC 8620 §5.3 forbids that and Cyrus
    // complies; this makes a server that stops complying a reported failure, not a
    // false success.
    updated = isPlainResponseMap(setResult?.updated) ? setResult.updated : {};
  }

  const infoMap = buildMailboxInfoMap(mailboxes);
  const results: ArchiveEmailResult[] = [];
  for (const id of ids) {
    const unreadable = unreadableFiling.get(id);
    if (unreadable) {
      results.push({ id, action: 'failed', reason: { description: unreadable } });
      continue;
    }

    const decision = decisions.get(id);
    if (!decision) {
      // Email/get put it in notFound; there is no filing to report.
      results.push({ id, action: 'notFound' });
      continue;
    }

    // Only an id this call wrote can carry a set-error. hasOwnProperty on both maps
    // ("constructor"). The KEY's presence is the refusal: a falsy value is still one.
    const wasWritten = Object.prototype.hasOwnProperty.call(update, id);
    const wasRefused = wasWritten && Object.prototype.hasOwnProperty.call(notUpdated, id);
    const setError = wasRefused ? (notUpdated[id] || {}) : undefined;
    if (setError) {
      // A write-time `notFound` is the read's notFound a round trip later, so same bucket.
      // An empty-after-patch is NOT this: it is `invalidProperties` on "mailboxIds"
      // (Cyrus jmap_mail.c:13511), and lands in `failed`.
      const action: ArchiveAction = setError.type === 'notFound' ? 'notFound' : 'failed';
      if (action === 'notFound') {
        results.push({ id, action, reason: { setErrorType: setError.type, description: setError.description } });
      } else {
        results.push({
          id,
          action,
          ...describeMailboxIds(decision.currentIds, infoMap),
          reason: { setErrorType: setError.type, description: setError.description },
        });
      }
      continue;
    }

    if (decision.branch === 'removedFromInbox' || decision.branch === 'movedToArchive') {
      // hasOwnProperty: RFC 8620 §5.3 allows a null value for a successful update.
      if (!Object.prototype.hasOwnProperty.call(updated, id)) {
        results.push({
          id,
          action: 'failed',
          ...describeMailboxIds(decision.currentIds, infoMap),
          reason: {
            outcomeUnknown: true,
            description: 'The server acknowledged this id in neither the updated nor the notUpdated map, so the outcome of the write is unknown. The filing shown is what was read before the write.',
          },
        });
        continue;
      }
      // PROJECTED from the pre-write read, not read back.
      results.push({ id, action: decision.branch, ...describeMailboxIds(decision.keptIds, infoMap) });
      continue;
    }

    // OBSERVED filing, unchanged — nothing was written for these.
    results.push({
      id,
      action: decision.branch,
      ...describeMailboxIds(decision.currentIds, infoMap),
      ...(decision.refusingRole ? { reason: { role: decision.refusingRole } } : {}),
    });
  }

  const counts: Record<ArchiveAction, number> = {
    movedToArchive: 0, removedFromInbox: 0, notInInbox: 0, refused: 0, notFound: 0, failed: 0,
  };
  for (const result of results) counts[result.action]++;

  return { results, counts };
}
