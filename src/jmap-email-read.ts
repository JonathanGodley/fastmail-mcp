import { describeUntrusted, InvalidInputError } from './coerce.js';
import { htmlValueMissing } from './email-formatter.js';
import type { JmapClientMembers } from './jmap-client-members.js';
import { EMAIL_BODY_PROPERTIES, EMAIL_PROPERTIES_COMPACT, EMAIL_PROPERTIES_VERBOSE } from './jmap-email-properties.js';
import { attachMailboxInfo, buildMailboxInfoMap } from './jmap-mailbox-info.js';
import type { JmapRequest } from './jmap-protocol.js';

export type EmailReadClient = Pick<JmapClientMembers,
  'getSession' | 'makeRequest' | 'getMethodResult' | 'readListResultIfPresent' | 'getListResult'
  | 'fillMissingHtmlValues' | 'findByExactRole'
>;

export async function getEmailById(jmap: EmailReadClient, id: string): Promise<any> {
  const session = await jmap.getSession();

  // No maxBodyValueBytes: Fastmail does not truncate by default, and REJECTS an explicit
  // maxBodyValueBytes:0 with invalidArguments.
  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/get', {
        accountId: session.accountId,
        ids: [id],
        properties: [...EMAIL_PROPERTIES_VERBOSE],
        bodyProperties: [...EMAIL_BODY_PROPERTIES],
        fetchTextBodyValues: true,
        fetchHTMLBodyValues: true,
      }, 'email'],
      ['Mailbox/get', { accountId: session.accountId, properties: ['id', 'name', 'role'] }, 'mailboxes']
    ]
  };

  const response = await jmap.makeRequest(request);
  const result = jmap.getMethodResult(response, 0);

  if (result.notFound && result.notFound.includes(id)) {
    throw new InvalidInputError(`Email with ID "${describeUntrusted(id)}" not found`);
  }

  const email = result.list?.[0];
  if (!email) {
    throw new InvalidInputError(`Email with ID "${describeUntrusted(id)}" not found or not accessible`);
  }

  attachMailboxInfo([email], buildMailboxInfoMap(jmap.readListResultIfPresent(response, 1)));
  return email;
}

/** Sender, subject and date only. An id the account does not hold is absent from the result. */
export async function getEmailSummaries(jmap: EmailReadClient, ids: string[]): Promise<any[]> {
  const session = await jmap.getSession();
  const response = await jmap.makeRequest({
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/get', {
        accountId: session.accountId,
        ids,
        properties: ['id', 'from', 'subject', 'receivedAt'],
      }, 'getEmailSummaries'],
    ],
  });
  return jmap.getListResult(response, 0);
}

export async function getThread(
  jmap: EmailReadClient,
  threadId: string,
  includeDrafts: boolean = false,
  includeBodies: boolean = false,
  fetchMissingHtml: boolean = false,
): Promise<{ emails: any[]; hiddenDraftCount: number }> {
  const session = await jmap.getSession();

  // threadId may be an email id; resolve it to its thread.
  let actualThreadId = threadId;

  try {
    const emailRequest: JmapRequest = {
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Email/get', {
          accountId: session.accountId,
          ids: [threadId],
          properties: ['threadId']
        }, 'checkEmail']
      ]
    };

    const emailResponse = await jmap.makeRequest(emailRequest);
    const email = jmap.getListResult(emailResponse, 0)[0];

    if (email && email.threadId) {
      actualThreadId = email.threadId;
    }
  } catch (error) {
    // If email lookup fails, assume threadId is correct
  }

  const emailGetParams: any = {
    accountId: session.accountId,
    '#ids': { resultOf: 'getThread', name: 'Thread/get', path: '/list/*/emailIds' },
  };

  // includeBodies (#74) reuses VERBOSE rather than a third property list. Only textBody
  // values are fetched, since a thread multiplies body size by the message count; on a
  // message with no text/plain part, textBody holds the HTML part, so its HTML is fetched
  // (#249).
  if (includeBodies) {
    emailGetParams.properties = [...EMAIL_PROPERTIES_VERBOSE];
    emailGetParams.bodyProperties = [...EMAIL_BODY_PROPERTIES];
    emailGetParams.fetchTextBodyValues = true;
  } else {
    emailGetParams.properties = [...EMAIL_PROPERTIES_COMPACT];
  }

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Thread/get', {
        accountId: session.accountId,
        ids: [actualThreadId]
      }, 'getThread'],
      ['Email/get', emailGetParams, 'emails'],
      ['Mailbox/get', { accountId: session.accountId, properties: ['id', 'name', 'role'] }, 'mailboxes']
    ]
  };

  const response = await jmap.makeRequest(request);
  const threadResult = jmap.getMethodResult(response, 0);

  if (threadResult.notFound && threadResult.notFound.includes(actualThreadId)) {
    throw new InvalidInputError(`Thread with ID "${describeUntrusted(actualThreadId)}" not found`);
  }

  // Onto the FULL list, before the draft filter.
  const emails = jmap.getListResult(response, 1);
  const threadMailboxes = jmap.readListResultIfPresent(response, 2);
  attachMailboxInfo(emails, buildMailboxInfoMap(threadMailboxes));

  // Drafts hidden by default, by the $draft keyword (it survives a move out of Drafts),
  // but COUNTED so the handler can announce them: an agent replying must not miss that
  // a draft reply already exists.
  if (includeDrafts) {
    if (includeBodies && fetchMissingHtml) await jmap.fillMissingHtmlValues(session.accountId, emails);
    return { emails, hiddenDraftCount: 0 };
  }
  const filtered = emails.filter((e: any) => !e.keywords?.$draft);
  if (includeBodies && fetchMissingHtml) await jmap.fillMissingHtmlValues(session.accountId, filtered);
  // A draft ONLY in Trash is not counted: a deleted draft keeps `$draft` there. With no
  // resolvable trash role every draft counts, failing toward over-warning.
  const trashMailboxId = jmap.findByExactRole(threadMailboxes, 'trash')?.id;
  const isTrashedDraft = (e: any): boolean => {
    if (trashMailboxId == null) return false;
    const ids = Object.entries(e.mailboxIds || {}).filter(([, v]) => v).map(([id]) => id);
    return ids.length > 0 && ids.every(id => id === trashMailboxId);
  };
  const hiddenDraftCount = emails.filter((e: any) => e.keywords?.$draft && !isTrashedDraft(e)).length;
  return { emails: filtered, hiddenDraftCount };
}

/**
 * Fetch, in one Email/get, the HTML values a textBody-only thread read left out (see
 * htmlValueMissing), and merge them into `emails` in place.
 *
 * Best effort: a message whose value still does not arrive (not found, an error entry,
 * a failed request) is left as it was, and the thread handler says so on that message.
 * The result is matched by call id, not position, because test stubs answer every later
 * request with a fixed batch.
 */
export async function fillMissingHtmlValues(jmap: EmailReadClient, accountId: string, emails: any[]): Promise<void> {
  const targets = emails.filter(htmlValueMissing);
  if (targets.length === 0) return;
  let list: any[] = [];
  try {
    const response = await jmap.makeRequest({
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Email/get', {
          accountId,
          ids: targets.map((e: any) => e.id),
          properties: ['id', 'bodyValues'],
          bodyProperties: [...EMAIL_BODY_PROPERTIES],
          fetchTextBodyValues: false,
          fetchHTMLBodyValues: true,
        }, 'missingHtml'],
      ],
    });
    const entry = response.methodResponses?.find(
      (r: any) => Array.isArray(r) && r[0] === 'Email/get' && r[2] === 'missingHtml',
    );
    if (Array.isArray(entry?.[1]?.list)) list = entry[1].list;
  } catch {
    return;
  }
  const byId = new Map(list.filter((e: any) => typeof e?.id === 'string').map((e: any) => [e.id, e]));
  for (const email of targets) {
    const values = byId.get(email.id)?.bodyValues;
    if (!values || typeof values !== 'object') continue;
    const merged: Record<string, any> = { ...(email.bodyValues ?? {}) };
    for (const [partId, value] of Object.entries(values)) {
      if (!Object.prototype.hasOwnProperty.call(merged, partId)) merged[partId] = value;
    }
    email.bodyValues = merged;
  }
}
