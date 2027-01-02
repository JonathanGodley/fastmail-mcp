import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { callArguments } from './testing/mock-calls.js';
import { stubRequests } from './testing/jmap-client-request-helpers.js';
import { makeClient, queryResponse, stubMailboxes } from './testing/jmap-client-mailbox-helpers.js';

// ---------- the keyword filters, on both list and search ----------

describe('keyword filters on getEmails and searchEmails', () => {
  const FLAGS = [
    // [flag, keyword, the condition `true` sends]
    ['isUnread', '$seen', 'notKeyword'],
    ['isPinned', '$flagged', 'hasKeyword'],
    ['isAnswered', '$answered', 'hasKeyword'],
    ['isForwarded', '$forwarded', 'hasKeyword'],
  ] as const;
  const METHODS = ['getEmails', 'searchEmails'] as const;

  for (const method of METHODS) {
    for (const [flag, keyword, whenTrue] of FLAGS) {
      const whenFalse = whenTrue === 'hasKeyword' ? 'notKeyword' : 'hasKeyword';
      const onKeyword = async (value: boolean | undefined) => {
        const client = makeClient();
        stubMailboxes(client);
        const makeReq = stubRequests(client, async () => queryResponse({ ids: [], list: [], total: 0 }));
        await client[method]({ [flag]: value, includeTrash: true, includeSpam: true });
        const filter = callArguments(makeReq)[0].methodCalls[0][1].filter;
        const conds: any[] = filter.operator === 'AND' ? filter.conditions : [filter];
        return conds.filter((c) => c.hasKeyword === keyword || c.notKeyword === keyword);
      };

      it(`${method} ${flag}:true => one ${whenTrue} ${keyword}`, async () => {
        assert.deepEqual(await onKeyword(true), [{ [whenTrue]: keyword }]);
      });

      it(`${method} ${flag}:false => one ${whenFalse} ${keyword}`, async () => {
        assert.deepEqual(await onKeyword(false), [{ [whenFalse]: keyword }]);
      });

      it(`${method} ${flag} omitted => no condition on ${keyword}`, async () => {
        assert.deepEqual(await onKeyword(undefined), []);
      });
    }
  }
});
