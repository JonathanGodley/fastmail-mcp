import type { JmapClientMembers } from './jmap-client-members.js';
import type { MemoAccess } from './memo.js';

export type MemoAccessClient = Pick<JmapClientMembers, 'getSession' | 'makeRequest'>;

/** The JMAP access the memo lookup and set_email_memo take (src/memo.ts). */
export async function memoAccess(jmap: MemoAccessClient): Promise<MemoAccess> {
  const session = await jmap.getSession();
  return {
    accountId: session.accountId,
    username: session.username,
    maxObjectsInGet: session.capabilities?.['urn:ietf:params:jmap:core']?.maxObjectsInGet,
    call: async (methodCalls) => (await jmap.makeRequest({
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls,
    })).methodResponses,
  };
}
