import { describeUntrusted, InvalidInputError, joinCapped, requireNonEmpty } from './coerce.js';
import type { JmapClientMembers } from './jmap-client-members.js';
import { buildMailboxPathMap, MAILBOX_PATH_SEPARATOR, normalizeMailboxSegment } from './jmap-mailbox-paths.js';
import { mailboxesShadowedById, resolveMailbox, scopingMailboxGiven } from './jmap-mailbox-resolve.js';
import type { JmapRequest } from './jmap-protocol.js';

export type MailboxesClient = Pick<JmapClientMembers,
  'readMailboxesWithState' | 'getSession' | 'makeRequest' | 'getListResult' | 'getMethodResult' | 'getMailboxes'
  | 'throwSingleSetError' | 'readListResultIfPresent' | 'getIdentities'
>;

// Narrow a mailbox list to the DIRECT children of one parent. A pure operation rather than a
// getMailboxes option, because list_mailboxes needs the WHOLE tree for paths before narrowing.
export function filterMailboxesByParent(mailboxes: any[], parent?: string): any[] {
  const list = mailboxes || [];
  if (!scopingMailboxGiven(parent, 'parent', 'list every mailbox')) return list;
  const parentId = resolveMailbox(list, parent!).id;
  return list.filter(mb => mb && mb.parentId === parentId);
}

// The mailboxes at the root, by the same falsy-parentId test buildMailboxPathMap uses, so an
// orphan (its parent missing from the account) is not top-level and the path column agrees.
export function filterTopLevelMailboxes(mailboxes: any[]): any[] {
  return (mailboxes || []).filter(mb => mb && !mb.parentId);
}

// A mailbox name is a LEAF name: a "/" would be permanently ambiguous against the path form,
// and is far more likely a caller expressing nesting inline.
export function assertLeafMailboxName(name: string): void {
  if (name.includes(MAILBOX_PATH_SEPARATOR)) {
    throw new InvalidInputError(
      `Mailbox name must not contain "${MAILBOX_PATH_SEPARATOR}": "${describeUntrusted(name)}". ` +
      'Pass the leaf name and nest it with the parent parameter (e.g. name: "2026", parent: "Archive").',
    );
  }
}

// Fetch the account's mailboxes, whole and unprojected. Narrowing to one parent is
// `filterMailboxesByParent`.
export async function getMailboxes(jmap: MailboxesClient): Promise<any[]> {
  return (await jmap.readMailboxesWithState()).mailboxes;
}

// getMailboxes plus the Mailbox state the list was read at; undefined when the server sent none.
export async function readMailboxesWithState(jmap: MailboxesClient): Promise<{ mailboxes: any[]; state?: string }> {
  const session = await jmap.getSession();

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Mailbox/get', { accountId: session.accountId }, 'mailboxes']
    ]
  };

  const response = await jmap.makeRequest(request);
  const mailboxes = jmap.getListResult(response, 0);
  const state = jmap.getMethodResult(response, 0)?.state;
  return { mailboxes, state: typeof state === 'string' ? state : undefined };
}

// Create a mailbox. Returns:
//   - `created`: the server's created object, UNTOUCHED, for the raw path. RFC 8620 §5.3
//     means it often holds just the id.
//   - `mailbox`: that object merged over the create arguments.
//   - `path`: OMITTED when the parent has no computable path, rather than a plausible
//     string that does not resolve.
export async function createMailbox(jmap: MailboxesClient, input: { name: string; parent?: string }): Promise<{ mailbox: any; created: any; path?: string }> {
  const name = requireNonEmpty(input?.name, 'name', 'pass the leaf name of the mailbox to create');
  assertLeafMailboxName(name);

  const session = await jmap.getSession();
  const mailboxes = await jmap.getMailboxes();
  const { paths } = buildMailboxPathMap(mailboxes);

  let parentId: string | null = null;
  // undefined = "the parent has no computable path", unlike the top-level case.
  let parentPath: string | undefined;
  const parentInput = input.parent;
  if (parentInput !== undefined && parentInput !== null && String(parentInput).trim() !== '') {
    const parent = resolveMailbox(mailboxes, parentInput);
    parentId = parent.id;
    parentPath = paths.get(parent.id);
  }

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Mailbox/set', {
        accountId: session.accountId,
        create: {
          newMailbox: { name, parentId },
        },
      }, 'createMailbox']
    ]
  };

  const response = await jmap.makeRequest(request);
  const result = jmap.getMethodResult(response, 0);

  if (result.notCreated && result.notCreated.newMailbox) {
    jmap.throwSingleSetError(result.notCreated.newMailbox, 'create mailbox');
  }

  const created = result.created?.newMailbox;
  if (!created?.id) {
    throw new Error('Mailbox creation reported success but the server returned no mailbox id');
  }
  const mailbox = { name, parentId, ...created };
  const leaf = normalizeMailboxSegment(mailbox.name) || name;
  const path = parentId === null
    ? leaf
    : (parentPath === undefined ? undefined : `${parentPath}${MAILBOX_PATH_SEPARATOR}${leaf}`);
  return { mailbox, created, path };
}

/**
 * The checks run on a read that completes first, because a JMAP batch cannot make the
 * destroy conditional on them; that read's state guards the destroy as `ifInState`. The
 * server's own `mailboxHasEmail`/`mailboxHasChild` refusals are a further layer, not the
 * only one, since neither they nor `ifInState` has been measured on Fastmail.
 *
 * `deletedMailbox` is read inside the destroy batch, so it is the mailbox as destroyed. Its
 * absence after a confirmed destroy is not a failure: the delete has happened.
 */
export async function deleteMailbox(jmap: MailboxesClient, input: string): Promise<{ deleted: string; deletedMailbox?: any; warning?: string }> {
  const ref = requireNonEmpty(input, 'mailbox', 'pass the id, role, name or path of the mailbox to delete');

  const session = await jmap.getSession();
  const { mailboxes, state } = await jmap.readMailboxesWithState();
  const target = resolveMailbox(mailboxes, ref);
  const id: string = target.id;
  const { paths } = buildMailboxPathMap(mailboxes);
  const labelOf = (mb: any) =>
    `mailbox "${describeUntrusted(paths.get(mb.id) ?? mb.name)}" (id "${describeUntrusted(mb.id)}")`;
  const label = labelOf(target);

  if (target.id === ref) {
    const shadowed = mailboxesShadowedById(mailboxes, ref, target);
    if (shadowed.length > 0) {
      // Its path is no way out when it is the refused text itself, or there is none.
      const ownPath = paths.get(id);
      const pathRetry = ownPath !== undefined && ownPath.toLowerCase() !== ref.toLowerCase()
        ? ', or with the path of the one whose id it is'
        : '';
      throw new InvalidInputError(
        `Mailbox "${describeUntrusted(ref)}" is ambiguous: it is the id of one mailbox and the role, name or path of ` +
          `another, so it cannot say which to delete. Nothing was deleted. Retry with the other mailbox's id${pathRetry}. ` +
          `Candidates: ${joinCapped([target, ...shadowed].map(labelOf), '; ')}`,
      );
    }
  }

  // The role and rights refusals come first and alone: acting on the mailbox cannot clear them.
  if (target.role !== null) {
    const why = target.role === undefined
      ? 'the server reported no role for it, so it cannot be shown to be an ordinary folder'
      : `it is a system mailbox with the role "${describeUntrusted(target.role)}"`;
    throw new InvalidInputError(
      `Cannot delete ${label}: ${why}. create_mailbox cannot make a mailbox with a role, so this tool will not ` +
        'destroy one it could never put back.',
    );
  }
  if (target.myRights?.mayDelete !== true) {
    throw new Error(
      `Cannot delete ${label}: the server does not grant this account permission to delete it ` +
        '(myRights.mayDelete is not true). Nothing was deleted.',
    );
  }

  const blockers: string[] = [];
  const remedies: string[] = [];
  const total = target.totalEmails;
  if (!Number.isInteger(total) || total < 0) {
    blockers.push('the server did not report a valid message count for it, so it cannot be shown to be empty');
  } else if (total > 0) {
    blockers.push(`it holds ${total} ${total === 1 ? 'message' : 'messages'}`);
    remedies.push(
      'Move the mail out with move_email or bulk_move, or take the label off with remove_labels or bulk_remove_labels.',
    );
  }
  const children = mailboxes.filter(mb => mb && mb.parentId === id).length;
  if (children > 0) {
    blockers.push(`it has ${children} child ${children === 1 ? 'mailbox' : 'mailboxes'}`);
    remedies.push(`list_mailboxes with parent: "${describeUntrusted(id)}" lists them.`);
  }
  if (blockers.length > 0) {
    throw new InvalidInputError(
      `Cannot delete ${label}: ${blockers.join(', and ')}. This tool deletes one empty mailbox with no ` +
        `children at a time, and never deletes mail.${remedies.length ? ' ' + remedies.join(' ') : ''}`,
    );
  }

  if (state === undefined) {
    throw new Error(
      `The server returned no Mailbox state with the mailbox list, so deleting ${label} could not be guarded ` +
        'against a change made since the read; nothing was deleted.',
    );
  }

  const response = await jmap.makeRequest({
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Mailbox/get', { accountId: session.accountId, ids: [id] }, 'doomedMailbox'],
      ['Mailbox/set', {
        accountId: session.accountId,
        destroy: [id],
        ifInState: state,
        // Explicit: `true` would destroy the mail in the mailbox (RFC 8621 section 2.5).
        onDestroyRemoveEmails: false,
      }, 'deleteMailbox'],
    ],
  });

  // Read by position, as CONTRIBUTING.md ("JMAP properties") says is safe for a batch like this one.
  const setEntry = response.methodResponses?.[1];
  if (setEntry?.[0] === 'error' && setEntry[1]?.type === 'stateMismatch') {
    throw new Error(
      `The mailboxes changed since they were read, so ${label} was not deleted; nothing was deleted. Retry the ` +
        'delete_mailbox call: it re-reads them first. The change may be unrelated to this mailbox, such as new ' +
        'mail arriving.',
    );
  }
  const result = jmap.getMethodResult(response, 1);
  const confirmed = Array.isArray(result.destroyed) && result.destroyed.includes(id);
  const refused = !!result.notDestroyed && typeof result.notDestroyed === 'object' &&
    Object.prototype.hasOwnProperty.call(result.notDestroyed, id);
  if (confirmed && refused) {
    throw new Error(
      `The server's answer on deleting ${label} was contradictory: it both confirmed and refused it. ` +
        'Call list_mailboxes to see whether it still exists.',
    );
  }
  if (refused) {
    const entry = result.notDestroyed[id];
    jmap.throwSingleSetError(
      entry && typeof entry === 'object' && typeof entry.type === 'string'
        ? entry
        : { type: 'unknown', description: 'the server gave no error details' },
      'delete mailbox',
    );
  }
  if (!confirmed) {
    throw new Error(
      `The server neither confirmed nor refused the deletion of ${label}: it reported the id in neither its ` +
        'destroyed list nor its notDestroyed map. Call list_mailboxes to see whether it still exists.',
    );
  }

  // An echo for another id is no echo of this mailbox.
  const deletedMailbox = jmap.readListResultIfPresent(response, 0).find(mb => mb?.id === id);
  if (!deletedMailbox) return { deleted: id };
  // The only sign that a server ignored both the checks above and its own refusals.
  // An absent field, a count of 0 and a null role say nothing; a malformed value is reported
  // as unknown, never quoted as a count or a role.
  const facts: string[] = [];
  const doubts: string[] = [];
  const count = deletedMailbox.totalEmails;
  if (Number.isInteger(count) && count > 0) {
    facts.push(`held ${count} ${count === 1 ? 'message' : 'messages'}`);
  } else if (count !== undefined && count !== 0) {
    doubts.push('The server did not report a valid message count for it at the moment of the destroy, so it cannot be shown to have been empty.');
  }
  const role = deletedMailbox.role;
  if (typeof role === 'string') {
    facts.push(`had the role "${describeUntrusted(role)}"`);
  } else if (role !== undefined && role !== null) {
    doubts.push('The server reported its role in a form that is not a role name, so it cannot be shown to have been an ordinary folder.');
  }
  if (facts.length === 0 && doubts.length === 0) return { deleted: id, deletedMailbox };
  const which = facts.length ? `, which at the moment of the destroy ${facts.join(' and ')}` : '';
  const advice = facts.length
    ? 'Its mail may have been removed with it; check Trash.'
    : 'Check Trash.';
  return {
    deleted: id,
    deletedMailbox,
    warning: [`Warning: the server destroyed ${label}${which}.`, ...doubts, advice].join(' '),
  };
}

export async function getMailboxStats(jmap: MailboxesClient, mailbox?: string): Promise<any> {
  // Reads the stat fields off getMailboxes, which must therefore NOT be narrowed.
  const mailboxes = await jmap.getMailboxes();
  const toStats = (mb: any) => ({
    id: mb.id,
    name: mb.name,
    role: mb.role,
    totalEmails: mb.totalEmails || 0,
    unreadEmails: mb.unreadEmails || 0,
    totalThreads: mb.totalThreads || 0,
    unreadThreads: mb.unreadThreads || 0,
  });

  if (scopingMailboxGiven(mailbox, 'mailbox', 'get the stats of every mailbox')) {
    // A real id absent from the fetched list throws: accepted residual
    // (docs/security-model.md).
    const mb = resolveMailbox(mailboxes, mailbox!);
    return toStats(mb);
  }
  return mailboxes.map(toStats);
}

export async function getAccountSummary(jmap: MailboxesClient): Promise<any> {
  const session = await jmap.getSession();
  const mailboxes = await jmap.getMailboxes();
  const identities = await jmap.getIdentities();

  const totals = mailboxes.reduce((acc, mb) => ({
    totalEmails: acc.totalEmails + (mb.totalEmails || 0),
    unreadEmails: acc.unreadEmails + (mb.unreadEmails || 0),
    totalThreads: acc.totalThreads + (mb.totalThreads || 0),
    unreadThreads: acc.unreadThreads + (mb.unreadThreads || 0)
  }), { totalEmails: 0, unreadEmails: 0, totalThreads: 0, unreadThreads: 0 });

  return {
    accountId: session.accountId,
    mailboxCount: mailboxes.length,
    identityCount: identities.length,
    ...totals,
    mailboxes: mailboxes.map(mb => ({
      id: mb.id,
      name: mb.name,
      role: mb.role,
      totalEmails: mb.totalEmails || 0,
      unreadEmails: mb.unreadEmails || 0
    }))
  };
}
