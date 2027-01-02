import { buildIdCollapseNote } from './id-collapse-note.js';
import type { JmapClientMembers } from './jmap-client-members.js';
import { resolveMailbox } from './jmap-mailbox-resolve.js';
import type { JmapRequest } from './jmap-protocol.js';
import { countAcknowledged, newUpdateMap, withUnaccountedFailures } from './jmap-set-results.js';

export type EmailChangesClient = Pick<JmapClientMembers,
  'getSession' | 'makeRequest' | 'getMethodResult' | 'assertSingleUpdated' | 'getMailboxes' | 'findByExactRole'
  | 'throwBulkSetError'
>;

export async function markEmailRead(jmap: EmailChangesClient, emailId: string, read: boolean = true): Promise<void> {
  const session = await jmap.getSession();

  const update: Record<string, any> = newUpdateMap();
  update[emailId] = read
    ? { 'keywords/$seen': true }
    : { 'keywords/$seen': null };

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update
      }, 'updateEmail']
    ]
  };

  const response = await jmap.makeRequest(request);
  const result = jmap.getMethodResult(response, 0);

  jmap.assertSingleUpdated(result, emailId, `mark email as ${read ? 'read' : 'unread'}`);
}

// Additively set keyword flags without clobbering the others, for the reply path's
// thread-state maintenance (#52/#54).
export async function addKeywords(jmap: EmailChangesClient, emailId: string, keywords: string[]): Promise<void> {
  const session = await jmap.getSession();

  const patch: Record<string, any> = {};
  keywords.forEach(k => {
    patch[`keywords/${k}`] = true;
  });

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update: {
          [emailId]: patch
        }
      }, 'addKeywords']
    ]
  };

  const response = await jmap.makeRequest(request);
  const result = jmap.getMethodResult(response, 0);

  jmap.assertSingleUpdated(result, emailId, 'add keywords to email');
}

export async function pinEmail(jmap: EmailChangesClient, emailId: string, pinned: boolean = true): Promise<void> {
  const session = await jmap.getSession();

  const update: Record<string, any> = newUpdateMap();
  update[emailId] = pinned
    ? { 'keywords/$flagged': true }
    : { 'keywords/$flagged': null };

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update
      }, 'pinEmail']
    ]
  };

  const response = await jmap.makeRequest(request);
  const result = jmap.getMethodResult(response, 0);

  jmap.assertSingleUpdated(result, emailId, `${pinned ? 'pin' : 'unpin'} email`);
}

export async function deleteEmail(jmap: EmailChangesClient, emailId: string): Promise<void> {
  const session = await jmap.getSession();

  const mailboxes = await jmap.getMailboxes();
  const trashMailbox = jmap.findByExactRole(mailboxes, 'trash');

  if (!trashMailbox) {
    throw new Error('Could not find Trash mailbox');
  }

  const trashMailboxIds: Record<string, boolean> = {};
  trashMailboxIds[trashMailbox.id] = true;

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update: {
          [emailId]: {
            mailboxIds: trashMailboxIds
          }
        }
      }, 'moveToTrash']
    ]
  };

  const response = await jmap.makeRequest(request);
  const result = jmap.getMethodResult(response, 0);
  
  jmap.assertSingleUpdated(result, emailId, 'delete email');
}

export async function moveEmail(jmap: EmailChangesClient, emailId: string, target: string): Promise<void> {
  const session = await jmap.getSession();

  // Move-to-any-mailbox stays open by design; a target restriction is #43.
  const mailboxes = await jmap.getMailboxes();
  const targetMailboxId = resolveMailbox(mailboxes, target).id;

  // WHOLE-VALUE, matching the promise ("replaces all mailbox membership"); a read-then-patch
  // races a mailbox added in between. NO keyword is written.
  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update: {
          [emailId]: { mailboxIds: { [targetMailboxId]: true } }
        }
      }, 'moveEmail']
    ]
  };

  const response = await jmap.makeRequest(request);
  const result = jmap.getMethodResult(response, 0);

  jmap.assertSingleUpdated(result, emailId, 'move email');
}

export async function bulkMarkRead(jmap: EmailChangesClient, emailIds: string[], read: boolean = true): Promise<void> {
  const session = await jmap.getSession();

  const updates: Record<string, any> = newUpdateMap();
  emailIds.forEach(id => {
    updates[id] = read
      ? { 'keywords/$seen': true }
      : { 'keywords/$seen': null };
  });

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update: updates
      }, 'bulkUpdate']
    ]
  };

  const response = await jmap.makeRequest(request);
  const result = jmap.getMethodResult(response, 0);
  
  // Same accounting as bulkAddLabels.
  const submittedIds = Object.keys(updates);
  const notUpdated = withUnaccountedFailures(submittedIds, result.updated, result.notUpdated);
  if (Object.keys(notUpdated).length > 0) {
    const successCount = countAcknowledged(submittedIds, result.updated, notUpdated);
    jmap.throwBulkSetError(notUpdated, submittedIds.length, successCount, `mark as ${read ? 'read' : 'unread'}`, buildIdCollapseNote(emailIds));
  }
}

export async function bulkPinEmails(jmap: EmailChangesClient, emailIds: string[], pinned: boolean = true): Promise<void> {
  const session = await jmap.getSession();

  const updates: Record<string, any> = newUpdateMap();
  emailIds.forEach(id => {
    updates[id] = pinned
      ? { 'keywords/$flagged': true }
      : { 'keywords/$flagged': null };
  });

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update: updates
      }, 'bulkFlag']
    ]
  };

  const response = await jmap.makeRequest(request);
  const result = jmap.getMethodResult(response, 0);

  // Same accounting as bulkAddLabels.
  const submittedIds = Object.keys(updates);
  const notUpdated = withUnaccountedFailures(submittedIds, result.updated, result.notUpdated);
  if (Object.keys(notUpdated).length > 0) {
    const successCount = countAcknowledged(submittedIds, result.updated, notUpdated);
    jmap.throwBulkSetError(notUpdated, submittedIds.length, successCount, `${pinned ? 'pin' : 'unpin'}`, buildIdCollapseNote(emailIds));
  }
}

export async function bulkMove(jmap: EmailChangesClient, emailIds: string[], target: string): Promise<void> {
  const session = await jmap.getSession();

  const mailboxes = await jmap.getMailboxes();
  const targetMailboxId = resolveMailbox(mailboxes, target).id;

  // Whole-value, as in moveEmail.
  const updates: Record<string, any> = newUpdateMap();
  emailIds.forEach(id => {
    updates[id] = { mailboxIds: { [targetMailboxId]: true } };
  });

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update: updates
      }, 'bulkMove']
    ]
  };

  const response = await jmap.makeRequest(request);
  const result = jmap.getMethodResult(response, 0);

  // Same accounting as bulkAddLabels.
  const submittedIds = Object.keys(updates);
  const notUpdated = withUnaccountedFailures(submittedIds, result.updated, result.notUpdated);
  if (Object.keys(notUpdated).length > 0) {
    const successCount = countAcknowledged(submittedIds, result.updated, notUpdated);
    jmap.throwBulkSetError(notUpdated, submittedIds.length, successCount, 'move', buildIdCollapseNote(emailIds));
  }
}

export async function bulkDelete(jmap: EmailChangesClient, emailIds: string[]): Promise<void> {
  const session = await jmap.getSession();

  const mailboxes = await jmap.getMailboxes();
  const trashMailbox = jmap.findByExactRole(mailboxes, 'trash');

  if (!trashMailbox) {
    throw new Error('Could not find Trash mailbox');
  }

  const trashMailboxIds: Record<string, boolean> = {};
  trashMailboxIds[trashMailbox.id] = true;

  const updates: Record<string, any> = newUpdateMap();
  emailIds.forEach(id => {
    updates[id] = { mailboxIds: trashMailboxIds };
  });

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        update: updates
      }, 'bulkDelete']
    ]
  };

  const response = await jmap.makeRequest(request);
  const result = jmap.getMethodResult(response, 0);

  // Same accounting as bulkAddLabels.
  const submittedIds = Object.keys(updates);
  const notUpdated = withUnaccountedFailures(submittedIds, result.updated, result.notUpdated);
  if (Object.keys(notUpdated).length > 0) {
    const successCount = countAcknowledged(submittedIds, result.updated, notUpdated);
    jmap.throwBulkSetError(notUpdated, submittedIds.length, successCount, 'delete', buildIdCollapseNote(emailIds));
  }
}
