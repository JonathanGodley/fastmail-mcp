// A MemoAccess for the read handlers' tests: an account whose memos mailbox holds one memo
// per entry, each linked to the message `forId` with that blobId and Message-ID, which shares
// its thread. Every call is recorded.

import type { MemoAccess } from '../memo.js';

export interface FakeMemo { id: string; forId: string; threadId: string; blobId: string; messageId: string; text: string }

export function fakeMemoAccess(memos: FakeMemo[] = []) {
  const calls: any[][] = [];
  const members = memos.map((m, i) => ({
    id: m.id, threadId: m.threadId, mailboxIds: { 'mb-memos': true }, keywords: { $memo: true, $seen: true },
    inReplyTo: [m.messageId], 'header:X-ME-Memo-For:asText': m.blobId, receivedAt: `2026-12-0${i + 1}T00:00:00Z`,
  }));
  const access: MemoAccess = {
    accountId: 'acct',
    username: 'me@example.com',
    async call(methodCalls) {
      calls.push(methodCalls);
      let threadIds: string[] = [];
      return methodCalls.map(([name, args, tag]) => {
        if (name === 'Mailbox/get') return [name, { list: [{ id: 'mb-memos', role: 'memos' }] }, tag];
        if (name === 'Thread/get') {
          threadIds = args.ids;
          const inThread = (id: string) => memos.filter(m => m.threadId === id);
          return [name, { list: threadIds.map(id => ({ id, emailIds: [...inThread(id).map(m => m.forId), ...inThread(id).map(m => m.id)] })) }, tag];
        }
        if (name === 'Email/get' && args.fetchTextBodyValues) {
          const list = memos.filter(m => args.ids.includes(m.id)).map(m => ({
            id: m.id, bodyStructure: { partId: '1', type: 'text/plain' }, textBody: [{ partId: '1', type: 'text/plain' }],
            bodyValues: { 1: { value: m.text } },
          }));
          return [name, { list }, tag];
        }
        if (name === 'Email/get') return [name, { list: members.filter(m => args.ids.includes(m.id)) }, tag];
        throw new Error(`unexpected ${name}`);
      });
    },
  };
  return { access, calls, memoAccess: async () => access };
}
